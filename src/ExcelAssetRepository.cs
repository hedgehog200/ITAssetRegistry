using System.Globalization;
using System.Text;
using ClosedXML.Excel;

namespace ItAssetRegistry;

public sealed class ExcelAssetRepository
{
    private const string LockSuffix = ".lock";
    private const int LockTimeoutSeconds = 30;
    private const int LockRetryMilliseconds = 150;

    private readonly string _databasePath;

    public ExcelAssetRepository(string databasePath)
    {
        if (string.IsNullOrWhiteSpace(databasePath))
        {
            throw new ArgumentException("Путь к базе не должен быть пустым.", nameof(databasePath));
        }

        _databasePath = Path.GetFullPath(databasePath);
        if (!string.Equals(Path.GetExtension(_databasePath), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            throw new AssetValidationException("База данных должна быть файлом .xlsx.");
        }
    }

    public string DatabasePath => _databasePath;

    public bool Initialize(bool includeDemoData, bool force)
    {
        EnsureParentDirectory();

        using var lease = AcquireFileLease();
        var replacingExistingFile = File.Exists(_databasePath);
        if (replacingExistingFile && !force)
        {
            return false;
        }

        using var workbook = new XLWorkbook();
        CreateSheets(workbook);

        if (includeDemoData)
        {
            var demoAssets = DemoData.GetAssets();
            foreach (var input in demoAssets)
            {
                var asset = AssetNormalizer.Normalize(input, DateTime.Now.AddSeconds(-demoAssets.Count));
                AppendAssetRow(workbook.Worksheet(WorkbookSchema.AssetsSheet), asset);
                AppendAuditRow(
                    workbook.Worksheet(WorkbookSchema.AuditSheet),
                    new AuditEntry(
                        asset.CreatedAt,
                        "ДОБАВЛЕНИЕ",
                        asset.InventoryNumber,
                        asset.Name,
                        string.Empty,
                        "demo",
                        "Исходная демонстрационная загрузка"));
            }

            var demoConsumables = DemoData.GetConsumables();
            foreach (var input in demoConsumables)
            {
                var consumable = ConsumableNormalizer.Normalize(input, DateTime.Now.AddSeconds(-demoConsumables.Count));
                AppendConsumableRow(workbook.Worksheet(WorkbookSchema.ConsumablesSheet), consumable);
                AppendAuditRow(
                    workbook.Worksheet(WorkbookSchema.AuditSheet),
                    new AuditEntry(
                        consumable.CreatedAt,
                        "ДОБАВЛЕНИЕ",
                        consumable.Code,
                        consumable.Name,
                        string.Empty,
                        "demo",
                        "Исходная демонстрационная загрузка расходных материалов"));
            }
        }

        SaveWorkbook(workbook, createBackup: replacingExistingFile);
        return true;
    }

    public void EnsureExists()
    {
        if (!File.Exists(_databasePath))
        {
            Initialize(includeDemoData: false, force: false);
        }
    }

    private void EnsureDatabaseExists()
    {
        if (!File.Exists(_databasePath))
        {
            throw new AssetNotFoundException(
                $"Файл базы не найден: {_databasePath}. Откройте существующую книгу или создайте базу.");
        }
    }

    public Asset Add(AssetInput input, string actor, string? comment = null)
    {
        var asset = AssetNormalizer.Normalize(input);
        EnsureParentDirectory();
        EnsureExists();

        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.AssetsSheet);
        EnsureHeaders(worksheet, WorkbookSchema.AssetHeaders);
        var auditWorksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(auditWorksheet, WorkbookSchema.AuditHeaders);

        var duplicate = ReadInventoryNumbers(worksheet)
            .FirstOrDefault(x => string.Equals(x, asset.InventoryNumber,
                StringComparison.OrdinalIgnoreCase));
        if (duplicate is not null)
        {
            throw new AssetValidationException(
                $"Актив с инвентарным номером «{asset.InventoryNumber}» уже существует.");
        }

        AppendAssetRow(worksheet, asset);
        AppendAuditRow(
            auditWorksheet,
            new AuditEntry(
                DateTime.Now,
                "ДОБАВЛЕНИЕ",
                asset.InventoryNumber,
                asset.Name,
                string.Empty,
                string.IsNullOrWhiteSpace(actor) ? "unknown" : actor.Trim(),
                string.IsNullOrWhiteSpace(comment) ? "Добавление записи" : comment.Trim()));

        SaveWorkbook(workbook, createBackup: true);
        return asset;
    }

    public IReadOnlyList<Asset> GetAll()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.AssetsSheet);
        EnsureHeaders(worksheet, WorkbookSchema.AssetHeaders);
        return ReadAssetRows(worksheet);
    }

    public IReadOnlyList<Asset> Search(AssetFilter filter)
    {
        if (filter.Limit is <= 0)
        {
            throw new AssetValidationException("Ограничение выборки должно быть больше нуля.");
        }

        if (filter.Offset < 0)
        {
            throw new AssetValidationException("Смещение выборки не может быть отрицательным.");
        }

        var query = filter.Query?.Trim();
        IEnumerable<Asset> result = GetAll();

        if (!string.IsNullOrWhiteSpace(filter.InventoryNumber))
        {
            result = result.Where(x => string.Equals(
                x.InventoryNumber,
                filter.InventoryNumber.Trim(),
                StringComparison.OrdinalIgnoreCase));
        }

        if (!string.IsNullOrWhiteSpace(query))
        {
            result = result.Where(x => AssetContains(x, query));
        }

        if (!string.IsNullOrWhiteSpace(filter.Category))
        {
            result = result.Where(x => Contains(x.Category, filter.Category));
        }

        if (!string.IsNullOrWhiteSpace(filter.Status))
        {
            result = result.Where(x => Contains(x.Status, filter.Status));
        }

        if (!string.IsNullOrWhiteSpace(filter.Department))
        {
            result = result.Where(x => Contains(x.Department, filter.Department));
        }

        if (!string.IsNullOrWhiteSpace(filter.Assignee))
        {
            result = result.Where(x => Contains(x.Assignee, filter.Assignee));
        }

        result = result.Skip(filter.Offset);
        if (filter.Limit is not null)
        {
            result = result.Take(filter.Limit.Value);
        }

        return result.ToList();
    }

    public Asset Delete(string inventoryNumber, string reason, string actor)
    {
        if (string.IsNullOrWhiteSpace(inventoryNumber))
        {
            throw new AssetValidationException("Для удаления укажите инвентарный номер.");
        }

        if (string.IsNullOrWhiteSpace(reason))
        {
            throw new AssetValidationException("Для удаления укажите причину операции.");
        }

        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.AssetsSheet);
        EnsureHeaders(worksheet, WorkbookSchema.AssetHeaders);
        var auditWorksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(auditWorksheet, WorkbookSchema.AuditHeaders);

        var requestedNumber = inventoryNumber.Trim();
        var rows = ReadAssetRowsWithDiagnostics(worksheet)
            .Where(x => string.Equals(x.InventoryNumber, requestedNumber,
                StringComparison.OrdinalIgnoreCase))
            .ToList();

        if (rows.Count == 0)
        {
            throw new AssetNotFoundException($"Актив «{requestedNumber}» не найден.");
        }

        if (rows.Count > 1)
        {
            throw new AssetValidationException(
                $"В базе обнаружено несколько строк с номером «{requestedNumber}». " +
                "Сначала исправьте дубликаты вручную.");
        }

        var diagnostic = rows[0];
        if (diagnostic.Asset is null)
        {
            throw new AssetValidationException(
                $"Строка {diagnostic.RowNumber} с номером «{requestedNumber}» содержит ошибки: " +
                diagnostic.Error);
        }

        var item = new AssetRow(diagnostic.RowNumber, diagnostic.Asset);
        worksheet.Row(item.RowNumber).Delete();
        AppendAuditRow(
            auditWorksheet,
            new AuditEntry(
                DateTime.Now,
                "УДАЛЕНИЕ",
                item.Asset.InventoryNumber,
                item.Asset.Name,
                item.Asset.Status,
                string.IsNullOrWhiteSpace(actor) ? "unknown" : actor.Trim(),
                reason.Trim()));

        SaveWorkbook(workbook, createBackup: true);
        return item.Asset;
    }

    public IReadOnlyList<AuditEntry> GetAudit()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(worksheet, WorkbookSchema.AuditHeaders);
        return ReadAuditRows(worksheet);
    }

    public AssetStatistics GetStatistics()
    {
        var assets = GetAll();
        return new AssetStatistics(
            assets.Count,
            assets.GroupBy(x => x.Category).ToDictionary(g => g.Key, g => g.Count()),
            assets.GroupBy(x => x.Status).ToDictionary(g => g.Key, g => g.Count()),
            assets.GroupBy(x => x.Department).ToDictionary(g => g.Key, g => g.Count()),
            assets.Sum(x => x.Cost ?? 0m));
    }

    public IReadOnlyList<Consumable> GetConsumables()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.ConsumablesSheet);
        EnsureHeaders(worksheet, WorkbookSchema.ConsumableHeaders);
        return ReadConsumableRows(worksheet);
    }

    public IReadOnlyList<Consumable> SearchConsumables(ConsumableFilter filter)
    {
        if (filter.Limit is <= 0)
        {
            throw new AssetValidationException("Ограничение выборки должно быть больше нуля.");
        }

        if (filter.Offset < 0)
        {
            throw new AssetValidationException("Смещение выборки не может быть отрицательным.");
        }

        var query = filter.Query?.Trim();
        IEnumerable<Consumable> result = GetConsumables();

        if (!string.IsNullOrWhiteSpace(filter.Code))
        {
            result = result.Where(x => string.Equals(x.Code, filter.Code.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        if (!string.IsNullOrWhiteSpace(query))
        {
            result = result.Where(x =>
                Contains(x.Code, query) || Contains(x.Name, query) || Contains(x.Category, query) ||
                Contains(x.Assignee, query) || Contains(x.Location, query) || Contains(x.Note, query));
        }

        if (!string.IsNullOrWhiteSpace(filter.Category))
        {
            result = result.Where(x => Contains(x.Category, filter.Category));
        }

        if (!string.IsNullOrWhiteSpace(filter.Assignee))
        {
            result = result.Where(x => Contains(x.Assignee, filter.Assignee));
        }

        if (filter.NeedsPurchase is not null)
        {
            result = result.Where(x => x.NeedsPurchase == filter.NeedsPurchase.Value);
        }

        result = result.Skip(filter.Offset);
        if (filter.Limit is not null)
        {
            result = result.Take(filter.Limit.Value);
        }

        return result.ToList();
    }

    public Consumable AddConsumable(ConsumableInput input, string actor, string? comment = null)
    {
        var consumable = ConsumableNormalizer.Normalize(input);
        EnsureParentDirectory();
        EnsureExists();

        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.ConsumablesSheet);
        EnsureHeaders(worksheet, WorkbookSchema.ConsumableHeaders);
        var auditWorksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(auditWorksheet, WorkbookSchema.AuditHeaders);

        var duplicate = ReadConsumableCodes(worksheet)
            .FirstOrDefault(x => string.Equals(x, consumable.Code, StringComparison.OrdinalIgnoreCase));
        if (duplicate is not null)
        {
            throw new AssetValidationException(
                $"Расходный материал с кодом «{consumable.Code}» уже существует.");
        }

        AppendConsumableRow(worksheet, consumable);
        AppendAuditRow(
            auditWorksheet,
            new AuditEntry(
                DateTime.Now,
                "ДОБАВЛЕНИЕ",
                consumable.Code,
                consumable.Name,
                string.Empty,
                string.IsNullOrWhiteSpace(actor) ? "unknown" : actor.Trim(),
                string.IsNullOrWhiteSpace(comment) ? "Добавление расходного материала" : comment.Trim()));

        SaveWorkbook(workbook, createBackup: true);
        return consumable;
    }

    public Consumable DeleteConsumable(string code, string reason, string actor)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            throw new AssetValidationException("Для удаления укажите код расходного материала.");
        }

        if (string.IsNullOrWhiteSpace(reason))
        {
            throw new AssetValidationException("Для удаления укажите причину операции.");
        }

        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.ConsumablesSheet);
        EnsureHeaders(worksheet, WorkbookSchema.ConsumableHeaders);
        var auditWorksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(auditWorksheet, WorkbookSchema.AuditHeaders);

        var requestedCode = code.Trim();
        var rows = ReadConsumableRowsWithDiagnostics(worksheet)
            .Where(x => string.Equals(x.Code, requestedCode, StringComparison.OrdinalIgnoreCase))
            .ToList();
        if (rows.Count == 0)
        {
            throw new AssetNotFoundException($"Расходный материал «{requestedCode}» не найден.");
        }

        if (rows.Count > 1)
        {
            throw new AssetValidationException(
                $"В базе обнаружено несколько строк с кодом «{requestedCode}». Сначала исправьте дубликаты вручную.");
        }

        var diagnostic = rows[0];
        if (diagnostic.Consumable is null)
        {
            throw new AssetValidationException(
                $"Строка {diagnostic.RowNumber} с кодом «{requestedCode}» содержит ошибки: {diagnostic.Error}");
        }

        var item = diagnostic.Consumable;
        worksheet.Row(diagnostic.RowNumber).Delete();
        AppendAuditRow(
            auditWorksheet,
            new AuditEntry(
                DateTime.Now,
                "УДАЛЕНИЕ",
                item.Code,
                item.Name,
                $"Остаток {item.Stock}; минимум {item.MinimumStock}",
                string.IsNullOrWhiteSpace(actor) ? "unknown" : actor.Trim(),
                reason.Trim()));

        SaveWorkbook(workbook, createBackup: true);
        return item;
    }

    /// <summary>
    /// Регистрирует фактический остаток, найденный при инвентаризации, и уточняет минимальный запас.
    /// Предыдущий остаток сохраняется в журнале операций.
    /// </summary>
    public Consumable RecordInventory(string code, ConsumableInventoryInput input, string actor)
    {
        if (string.IsNullOrWhiteSpace(code))
        {
            throw new AssetValidationException("Для инвентаризации укажите код расходного материала.");
        }

        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.ConsumablesSheet);
        EnsureHeaders(worksheet, WorkbookSchema.ConsumableHeaders);
        var auditWorksheet = GetWorksheet(workbook, WorkbookSchema.AuditSheet);
        EnsureHeaders(auditWorksheet, WorkbookSchema.AuditHeaders);

        var requestedCode = code.Trim();
        var rows = ReadConsumableRowsWithRows(worksheet)
            .Where(x => string.Equals(x.Consumable.Code, requestedCode, StringComparison.OrdinalIgnoreCase))
            .ToList();
        if (rows.Count == 0)
        {
            throw new AssetNotFoundException($"Расходный материал «{requestedCode}» не найден.");
        }

        if (rows.Count > 1)
        {
            throw new AssetValidationException(
                $"В базе обнаружено несколько строк с кодом «{requestedCode}». Сначала исправьте дубликаты вручную.");
        }

        var row = rows[0];
        var updated = ConsumableNormalizer.WithInventory(row.Consumable, input);
        WriteConsumableRow(worksheet.Row(row.RowNumber), updated);
        AppendAuditRow(
            auditWorksheet,
            new AuditEntry(
                DateTime.Now,
                "ИНВЕНТАРИЗАЦИЯ",
                updated.Code,
                updated.Name,
                $"Остаток {row.Consumable.Stock}; минимум {row.Consumable.MinimumStock}",
                string.IsNullOrWhiteSpace(actor) ? "unknown" : actor.Trim(),
                string.IsNullOrWhiteSpace(input.Note)
                    ? $"Инвентаризация: остаток {updated.Stock}, минимум {updated.MinimumStock}"
                    : input.Note.Trim()));

        SaveWorkbook(workbook, createBackup: true);
        return updated;
    }

    public ConsumableStatistics GetConsumablesStatistics()
    {
        var items = GetConsumables();
        var purchaseList = items.Where(x => x.NeedsPurchase)
            .OrderByDescending(x => x.RecommendedPurchase)
            .ThenBy(x => x.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new ConsumableStatistics(
            items.Count,
            items.Sum(x => x.Stock),
            purchaseList.Count,
            purchaseList.Sum(x => x.RecommendedPurchase),
            items.GroupBy(x => x.Category).ToDictionary(g => g.Key, g => g.Count()),
            purchaseList);
    }

    /// <summary>
    /// Добавляет лист расходных материалов в существующую книгу предыдущей версии.
    /// Раздел «Оборудование» при этом не изменяется.
    /// </summary>
    public bool EnsureConsumablesSheet()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        if (workbook.Worksheets.TryGetWorksheet(WorkbookSchema.ConsumablesSheet, out _))
        {
            return false;
        }

        CreateConsumablesSheet(workbook);
        SaveWorkbook(workbook, createBackup: true);
        return true;
    }

    public IReadOnlyList<string> GetConsumableDataIssues()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        return ReadConsumableIssues(workbook);
    }

    private static IReadOnlyList<string> ReadConsumableIssues(XLWorkbook workbook)
    {
        if (!workbook.Worksheets.TryGetWorksheet(WorkbookSchema.ConsumablesSheet, out var worksheet))
        {
            return Array.Empty<string>();
        }

        EnsureHeaders(worksheet, WorkbookSchema.ConsumableHeaders);

        return ReadConsumableRowsWithDiagnostics(worksheet)
            .Where(x => x.Consumable is null)
            .Select(x => $"Строка {x.RowNumber} листа «{WorkbookSchema.ConsumablesSheet}»: {x.Error}")
            .ToList();
    }

    /// <summary>
    /// Возвращает список некорректных строк листа активов.
    /// Нужные записи продолжают читаться, поэтому оператор может работать с базой,
    /// не имея возможности исправить повреждённые строки без Microsoft Excel.
    /// </summary>
    public IReadOnlyList<string> GetDataIssues()
    {
        EnsureDatabaseExists();
        using var lease = AcquireFileLease();
        using var workbook = LoadWorkbook();
        var worksheet = GetWorksheet(workbook, WorkbookSchema.AssetsSheet);
        EnsureHeaders(worksheet, WorkbookSchema.AssetHeaders);

        var issues = ReadAssetRowsWithDiagnostics(worksheet)
            .Where(x => x.Asset is null)
            .Select(x => $"Строка {x.RowNumber} листа «{WorkbookSchema.AssetsSheet}»: {x.Error}")
            .ToList();
        issues.AddRange(ReadConsumableIssues(workbook));
        return issues;
    }

    public IReadOnlyList<string> Validate()
    {
        var errors = new List<string>();
        if (!File.Exists(_databasePath))
        {
            errors.Add($"Файл базы не найден: {_databasePath}");
            return errors;
        }

        try
        {
            using var lease = AcquireFileLease();
            using var workbook = LoadWorkbook();
            var assets = GetWorksheetForValidation(workbook, WorkbookSchema.AssetsSheet, errors);
            var consumables = GetWorksheetForValidation(workbook, WorkbookSchema.ConsumablesSheet, errors);
            var audit = GetWorksheetForValidation(workbook, WorkbookSchema.AuditSheet, errors);
            var references = GetWorksheetForValidation(workbook, WorkbookSchema.ReferenceSheet, errors);
            var metadata = GetWorksheetForValidation(workbook, WorkbookSchema.MetadataSheet, errors);

            ValidateHeaders(assets, WorkbookSchema.AssetHeaders, errors);
            ValidateHeaders(consumables, WorkbookSchema.ConsumableHeaders, errors);
            ValidateHeaders(audit, WorkbookSchema.AuditHeaders, errors);
            ValidateHeaders(references, WorkbookSchema.ReferenceHeaders, errors);
            ValidateHeaders(metadata, WorkbookSchema.MetadataHeaders, errors);

            if (assets is not null)
            {
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var diagnostic in ReadAssetRowsWithDiagnostics(assets))
                {
                    if (diagnostic.Asset is null)
                    {
                        errors.Add($"Строка {diagnostic.RowNumber}: {diagnostic.Error}");
                        continue;
                    }

                    if (!seen.Add(diagnostic.InventoryNumber))
                    {
                        errors.Add($"Строка {diagnostic.RowNumber}: повторяется инвентарный номер «{diagnostic.InventoryNumber}».");
                    }
                }
            }

            if (consumables is not null)
            {
                var seenCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var diagnostic in ReadConsumableRowsWithDiagnostics(consumables))
                {
                    if (diagnostic.Consumable is null)
                    {
                        errors.Add($"Строка {diagnostic.RowNumber}: {diagnostic.Error}");
                        continue;
                    }

                    if (!seenCodes.Add(diagnostic.Code))
                    {
                        errors.Add($"Строка {diagnostic.RowNumber}: повторяется код расходного материала «{diagnostic.Code}».");
                    }
                }
            }

            if (references is not null)
            {
                ValidateReferenceValues(references, errors);
            }

            if (metadata is not null)
            {
                ValidateMetadataValues(metadata, errors);
            }
        }
        catch (Exception ex) when (ex is AssetValidationException
            or FormatException
            or InvalidDataException
            or IOException
            or UnauthorizedAccessException
            or ArgumentException)
        {
            errors.Add(ex.Message);
        }

        return errors;
    }

    public string ExportCsv(string outputPath)
    {
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            throw new ArgumentException("Путь экспорта не должен быть пустым.", nameof(outputPath));
        }

        var fullPath = Path.GetFullPath(outputPath);
        EnsureSafeExportPath(fullPath);

        EnsureParentDirectory(fullPath);
        var assets = GetAll();
        var builder = new StringBuilder();
        builder.AppendLine(string.Join(";", WorkbookSchema.AssetHeaders.Select(EscapeCsv)));
        foreach (var asset in assets)
        {
            var values = new[]
            {
                asset.InventoryNumber,
                asset.Name,
                asset.Category,
                asset.AssetType,
                asset.Manufacturer,
                asset.Model,
                asset.SerialNumber,
                asset.Assignee,
                asset.Department,
                asset.Location,
                asset.AcquisitionDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                asset.Cost?.ToString("0.00", CultureInfo.InvariantCulture) ?? string.Empty,
                asset.Status,
                asset.LastInventoryDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                asset.Note,
                asset.CreatedAt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
            };
            builder.AppendLine(string.Join(";", values.Select(EscapeCsv)));
        }

        File.WriteAllText(fullPath, builder.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        return fullPath;
    }

    public string ExportConsumablesCsv(string outputPath)
    {
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            throw new ArgumentException("Путь экспорта не должен быть пустым.", nameof(outputPath));
        }

        var fullPath = Path.GetFullPath(outputPath);
        EnsureSafeExportPath(fullPath);
        EnsureParentDirectory(fullPath);

        var items = GetConsumables();
        var builder = new StringBuilder();
        builder.AppendLine(string.Join(";", WorkbookSchema.ConsumableHeaders.Select(EscapeCsv)));
        foreach (var item in items)
        {
            var values = new[]
            {
                item.Code,
                item.Name,
                item.Category,
                item.Unit,
                item.Stock.ToString(CultureInfo.InvariantCulture),
                item.MinimumStock.ToString(CultureInfo.InvariantCulture),
                item.NeedsPurchase ? WorkbookSchema.NeedsPurchaseYes : WorkbookSchema.NeedsPurchaseNo,
                item.RecommendedPurchase.ToString(CultureInfo.InvariantCulture),
                item.LastInventoryDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                item.Assignee,
                item.Location,
                item.Note,
                item.CreatedAt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
            };
            builder.AppendLine(string.Join(";", values.Select(EscapeCsv)));
        }

        File.WriteAllText(fullPath, builder.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        return fullPath;
    }

    private void EnsureSafeExportPath(string fullPath)
    {
        if (string.Equals(fullPath, _databasePath, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(fullPath, _databasePath + ".bak", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(fullPath, _databasePath + LockSuffix, StringComparison.OrdinalIgnoreCase))
        {
            throw new AssetValidationException(
                "Путь экспорта не должен совпадать с файлом базы или его резервной копией. Укажите имя файла .csv.");
        }
    }

    private static IXLWorksheet? GetWorksheetForValidation(
        XLWorkbook workbook,
        string name,
        ICollection<string> errors)
    {
        if (workbook.Worksheets.TryGetWorksheet(name, out var worksheet))
        {
            return worksheet;
        }

        errors.Add($"В книге отсутствует обязательный лист «{name}».");
        return null;
    }

    private static void ValidateHeaders(
        IXLWorksheet? worksheet,
        IReadOnlyList<string> expectedHeaders,
        ICollection<string> errors)
    {
        if (worksheet is null)
        {
            return;
        }

        try
        {
            EnsureHeaders(worksheet, expectedHeaders);
        }
        catch (AssetValidationException ex)
        {
            errors.Add(ex.Message);
        }
    }

    private static void ValidateReferenceValues(IXLWorksheet worksheet, ICollection<string> errors)
    {
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        var rows = Enumerable.Range(2, Math.Max(0, lastRow - 1))
            .Select(row => (
                Kind: ReadText(worksheet.Cell(row, 1)),
                Value: ReadText(worksheet.Cell(row, 2))))
            .ToList();
        var statuses = rows
            .Where(x => string.Equals(x.Kind, "Состояние", StringComparison.OrdinalIgnoreCase))
            .Select(x => x.Value)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        foreach (var status in WorkbookSchema.AllowedStatuses)
        {
            if (!statuses.Contains(status))
            {
                errors.Add($"На листе «{WorkbookSchema.ReferenceSheet}» отсутствует состояние «{status}».");
            }
        }

        if (!rows.Any(x => string.Equals(x.Kind, "Категория", StringComparison.OrdinalIgnoreCase) &&
                           !string.IsNullOrWhiteSpace(x.Value)))
        {
            errors.Add($"На листе «{WorkbookSchema.ReferenceSheet}» отсутствуют значения категорий.");
        }
    }

    private static void ValidateMetadataValues(IXLWorksheet worksheet, ICollection<string> errors)
    {
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        var values = Enumerable.Range(2, Math.Max(0, lastRow - 1))
            .Select(row => (
                Key: ReadText(worksheet.Cell(row, 1)),
                Value: ReadText(worksheet.Cell(row, 2))))
            .ToList();

        foreach (var requiredKey in new[] { "Версия формата", "Создано", "Назначение" })
        {
            if (!values.Any(x => string.Equals(x.Key, requiredKey, StringComparison.OrdinalIgnoreCase) &&
                                 !string.IsNullOrWhiteSpace(x.Value)))
            {
                errors.Add($"На листе «{WorkbookSchema.MetadataSheet}» отсутствует или пуст параметр «{requiredKey}».");
            }
        }
    }

    private XLWorkbook LoadWorkbook()
    {
        try
        {
            return new XLWorkbook(_databasePath);
        }
        catch (Exception ex) when (ex is IOException
            or InvalidDataException
            or UnauthorizedAccessException
            or FormatException)
        {
            throw new AssetValidationException(
                $"Не удалось открыть файл {_databasePath}. Проверьте, что файл не открыт в Excel и не повреждён. {ex.Message}");
        }
    }

    private IXLWorksheet GetWorksheet(XLWorkbook workbook, string name)
    {
        if (!workbook.Worksheets.TryGetWorksheet(name, out var worksheet))
        {
            throw new AssetValidationException(
                $"В книге отсутствует обязательный лист «{name}». Восстановите книгу из резервной копии или создайте новую базу через меню «Файл».");
        }

        return worksheet;
    }

    private static void CreateSheets(XLWorkbook workbook)
    {
        var assets = workbook.Worksheets.Add(WorkbookSchema.AssetsSheet);
        WriteHeaders(assets, WorkbookSchema.AssetHeaders);
        FormatAssetsHeader(assets);
        assets.SheetView.FreezeRows(1);
        SetColumnWidths(assets);
        assets.Range(1, 1, 2, WorkbookSchema.AssetHeaders.Length).SetAutoFilter();

        CreateConsumablesSheet(workbook);

        var audit = workbook.Worksheets.Add(WorkbookSchema.AuditSheet);
        WriteHeaders(audit, WorkbookSchema.AuditHeaders);
        FormatAuditHeader(audit);
        audit.SheetView.FreezeRows(1);
        SetAuditColumnWidths(audit);
        audit.Range(1, 1, 2, WorkbookSchema.AuditHeaders.Length).SetAutoFilter();

        var references = workbook.Worksheets.Add(WorkbookSchema.ReferenceSheet);
        WriteHeaders(references, WorkbookSchema.ReferenceHeaders);
        StyleHeader(references.Range(1, 1, 1, 2));
        var row = 2;
        foreach (var status in WorkbookSchema.AllowedStatuses)
        {
            references.Cell(row++, 1).Value = "Состояние";
            references.Cell(row - 1, 2).Value = status;
        }

        foreach (var category in WorkbookSchema.SuggestedCategories)
        {
            references.Cell(row++, 1).Value = "Категория";
            references.Cell(row - 1, 2).Value = category;
        }

        references.Column(1).Width = 22;
        references.Column(2).Width = 38;
        references.SheetView.FreezeRows(1);

        var metadata = workbook.Worksheets.Add(WorkbookSchema.MetadataSheet);
        WriteHeaders(metadata, WorkbookSchema.MetadataHeaders);
        StyleHeader(metadata.Range(1, 1, 1, 2));
        metadata.Cell(2, 1).Value = "Версия формата";
        metadata.Cell(2, 2).Value = "1.0";
        metadata.Cell(3, 1).Value = "Создано";
        metadata.Cell(3, 2).Value = DateTime.Now;
        metadata.Cell(3, 2).Style.DateFormat.Format = "dd.MM.yyyy HH:mm:ss";
        metadata.Cell(4, 1).Value = "Назначение";
        metadata.Cell(4, 2).Value = "Демонстрационная база ИТ-активов; замените демо-записи корпоративными данными";
        metadata.Column(1).Width = 24;
        metadata.Column(2).Width = 100;
    }

    private static void CreateConsumablesSheet(XLWorkbook workbook)
    {
        var consumables = workbook.Worksheets.Add(WorkbookSchema.ConsumablesSheet);
        WriteHeaders(consumables, WorkbookSchema.ConsumableHeaders);
        StyleHeader(consumables.Range(1, 1, 1, WorkbookSchema.ConsumableHeaders.Length));
        consumables.Row(1).Height = 32;
        consumables.SheetView.FreezeRows(1);
        var widths = new[] { 14d, 32d, 24d, 16d, 12d, 18d, 18d, 20d, 22d, 22d, 26d, 40d, 22d };
        for (var i = 0; i < widths.Length; i++)
        {
            consumables.Column(i + 1).Width = widths[i];
        }

        consumables.Range(1, 1, 2, WorkbookSchema.ConsumableHeaders.Length).SetAutoFilter();
    }

    private static void WriteHeaders(IXLWorksheet worksheet, IReadOnlyList<string> headers)
    {
        for (var column = 1; column <= headers.Count; column++)
        {
            worksheet.Cell(1, column).Value = headers[column - 1];
        }
    }

    private static void EnsureHeaders(IXLWorksheet worksheet, IReadOnlyList<string> expectedHeaders)
    {
        var actualColumnCount = worksheet.LastColumnUsed()?.ColumnNumber() ?? 0;
        if (actualColumnCount != expectedHeaders.Count)
        {
            throw new AssetValidationException(
                $"Количество столбцов не совпадает со схемой: ожидается {expectedHeaders.Count}, получено {actualColumnCount}.");
        }

        for (var column = 1; column <= expectedHeaders.Count; column++)
        {
            var actual = worksheet.Cell(1, column).GetString().Trim();
            if (!string.Equals(actual, expectedHeaders[column - 1], StringComparison.Ordinal))
            {
                throw new AssetValidationException(
                    $"Неверный заголовок в столбце {column}: ожидается «{expectedHeaders[column - 1]}», получено «{actual}».");
            }
        }
    }

    private static void FormatAssetsHeader(IXLWorksheet worksheet)
    {
        StyleHeader(worksheet.Range(1, 1, 1, WorkbookSchema.AssetHeaders.Length));
        worksheet.Row(1).Height = 32;
    }

    private static void FormatAuditHeader(IXLWorksheet worksheet)
    {
        StyleHeader(worksheet.Range(1, 1, 1, WorkbookSchema.AuditHeaders.Length));
        worksheet.Row(1).Height = 30;
    }

    private static void StyleHeader(IXLRange range)
    {
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
        range.Style.Font.FontColor = XLColor.White;
        range.Style.Font.Bold = true;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Alignment.WrapText = true;
    }

    private static void SetColumnWidths(IXLWorksheet worksheet)
    {
        var widths = new[] { 18d, 30d, 28d, 22d, 18d, 22d, 22d, 24d, 24d, 30d, 18d, 16d, 20d, 22d, 45d, 22d };
        for (var i = 0; i < widths.Length; i++)
        {
            worksheet.Column(i + 1).Width = widths[i];
        }
    }

    private static void SetAuditColumnWidths(IXLWorksheet worksheet)
    {
        var widths = new[] { 22d, 16d, 18d, 30d, 20d, 20d, 55d };
        for (var i = 0; i < widths.Length; i++)
        {
            worksheet.Column(i + 1).Width = widths[i];
        }
    }

    private static void AppendAssetRow(IXLWorksheet worksheet, Asset asset)
    {
        // Append after the last used row. Existing rows and their values are never cleared.
        var rowNumber = (worksheet.LastRowUsed()?.RowNumber() ?? 1) + 1;
        var row = worksheet.Row(rowNumber);
        var values = new object?[]
        {
            asset.InventoryNumber,
            asset.Name,
            asset.Category,
            asset.AssetType,
            asset.Manufacturer,
            asset.Model,
            asset.SerialNumber,
            asset.Assignee,
            asset.Department,
            asset.Location,
            asset.AcquisitionDate,
            asset.Cost,
            asset.Status,
            asset.LastInventoryDate,
            asset.Note,
            asset.CreatedAt
        };

        for (var column = 1; column <= values.Length; column++)
        {
            if (values[column - 1] is not null)
            {
                row.Cell(column).Value = XLCellValue.FromObject(values[column - 1]);
            }
        }

        row.Cell(11).Style.DateFormat.Format = "dd.MM.yyyy";
        row.Cell(12).Style.NumberFormat.Format = "#,##0.00";
        row.Cell(14).Style.DateFormat.Format = "dd.MM.yyyy";
        row.Cell(16).Style.DateFormat.Format = "dd.MM.yyyy HH:mm:ss";
        row.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        row.Style.Alignment.WrapText = true;
        row.Style.Fill.BackgroundColor = StatusColor(asset.Status);
        worksheet.Range(1, 1, rowNumber, WorkbookSchema.AssetHeaders.Length).SetAutoFilter();
    }

    private static XLColor StatusColor(string status) => status switch
    {
        "В эксплуатации" => XLColor.FromHtml("#E2F0D9"),
        "На складе" => XLColor.FromHtml("#DDEBF7"),
        "В ремонте" => XLColor.FromHtml("#FFF2CC"),
        "Выдано" => XLColor.FromHtml("#E4DFEC"),
        "Списано" => XLColor.FromHtml("#F4CCCC"),
        _ => XLColor.White
    };

    private static void AppendConsumableRow(IXLWorksheet worksheet, Consumable item)
    {
        // Append after the last used row. Existing rows and their values are never cleared.
        var rowNumber = (worksheet.LastRowUsed()?.RowNumber() ?? 1) + 1;
        WriteConsumableRow(worksheet.Row(rowNumber), item);
        worksheet.Range(1, 1, rowNumber, WorkbookSchema.ConsumableHeaders.Length).SetAutoFilter();
    }

    private static void WriteConsumableRow(IXLRow row, Consumable item)
    {
        var values = new object?[]
        {
            item.Code,
            item.Name,
            item.Category,
            item.Unit,
            item.Stock,
            item.MinimumStock,
            item.NeedsPurchase ? WorkbookSchema.NeedsPurchaseYes : WorkbookSchema.NeedsPurchaseNo,
            item.RecommendedPurchase,
            item.LastInventoryDate,
            item.Assignee,
            item.Location,
            item.Note,
            item.CreatedAt
        };

        for (var column = 1; column <= values.Length; column++)
        {
            if (values[column - 1] is not null)
            {
                row.Cell(column).Value = XLCellValue.FromObject(values[column - 1]);
            }
        }

        row.Cell(9).Style.DateFormat.Format = "dd.MM.yyyy";
        row.Cell(13).Style.DateFormat.Format = "dd.MM.yyyy HH:mm:ss";
        row.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        row.Style.Alignment.WrapText = true;
        row.Style.Fill.BackgroundColor = item.NeedsPurchase
            ? XLColor.FromHtml("#FCE4D6")
            : XLColor.FromHtml("#E2F0D9");
    }

    private static IReadOnlyList<Consumable> ReadConsumableRows(IXLWorksheet worksheet) =>
        ReadConsumableRowsWithRows(worksheet).Select(x => x.Consumable).ToList();

    private static IReadOnlyList<ConsumableRow> ReadConsumableRowsWithRows(IXLWorksheet worksheet) =>
        ReadConsumableRowsWithDiagnostics(worksheet)
            .Where(x => x.Consumable is not null)
            .Select(x => new ConsumableRow(x.RowNumber, x.Consumable!))
            .ToList();

    private static IReadOnlyList<ConsumableRowDiagnostic> ReadConsumableRowsWithDiagnostics(IXLWorksheet worksheet)
    {
        var result = new List<ConsumableRowDiagnostic>();
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var row = 2; row <= lastRow; row++)
        {
            var code = ReadText(worksheet.Cell(row, 1));
            var name = ReadText(worksheet.Cell(row, 2));
            if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(name))
            {
                continue;
            }

            try
            {
                var consumable = ConsumableNormalizer.Normalize(new ConsumableInput(
                    code,
                    name,
                    ReadTextOrDefault(worksheet.Cell(row, 3)),
                    ReadTextOrDefault(worksheet.Cell(row, 4), WorkbookSchema.DefaultUnit),
                    ReadInt(worksheet.Cell(row, 5)),
                    ReadInt(worksheet.Cell(row, 6)),
                    ReadDate(worksheet.Cell(row, 9)),
                    ReadTextOrDefault(worksheet.Cell(row, 10)),
                    ReadTextOrDefault(worksheet.Cell(row, 11)),
                    worksheet.Cell(row, 12).GetString().Trim()),
                    ReadDateTime(worksheet.Cell(row, 13)));
                result.Add(new ConsumableRowDiagnostic(row, consumable, null, consumable.Code));
            }
            catch (Exception ex) when (ex is AssetValidationException
                or FormatException
                or InvalidDataException
                or ArgumentException)
            {
                result.Add(new ConsumableRowDiagnostic(
                    row,
                    null,
                    $"Некорректные данные: {ex.Message}",
                    code));
            }
        }

        return result;
    }

    private static IReadOnlyList<string> ReadConsumableCodes(IXLWorksheet worksheet)
    {
        var result = new List<string>();
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var row = 2; row <= lastRow; row++)
        {
            var code = ReadText(worksheet.Cell(row, 1));
            if (!string.IsNullOrWhiteSpace(code))
            {
                result.Add(code);
            }
        }

        return result;
    }

    private static int ReadInt(IXLCell cell)
    {
        var text = ReadText(cell);
        if (string.IsNullOrWhiteSpace(text))
        {
            return 0;
        }

        if (cell.DataType == XLDataType.Number)
        {
            var number = cell.GetDouble();
            if (number < int.MinValue || number > int.MaxValue || number != Math.Floor(number))
            {
                throw new AssetValidationException(
                    $"Ожидается целое число, получено «{text}».");
            }

            return Convert.ToInt32(number, CultureInfo.InvariantCulture);
        }

        return InputValueParser.ParseInt(text) ?? 0;
    }

    private static void AppendAuditRow(IXLWorksheet worksheet, AuditEntry entry)
    {
        var rowNumber = (worksheet.LastRowUsed()?.RowNumber() ?? 1) + 1;
        var values = new object?[]
        {
            entry.OperationAt,
            entry.Operation,
            entry.InventoryNumber,
            entry.Name,
            entry.PreviousStatus,
            entry.User,
            entry.Comment
        };

        for (var column = 1; column <= values.Length; column++)
        {
            worksheet.Cell(rowNumber, column).Value = XLCellValue.FromObject(values[column - 1]);
        }

        worksheet.Row(rowNumber).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        worksheet.Row(rowNumber).Style.Alignment.WrapText = true;
        worksheet.Cell(rowNumber, 1).Style.DateFormat.Format = "dd.MM.yyyy HH:mm:ss";
        worksheet.Range(1, 1, rowNumber, WorkbookSchema.AuditHeaders.Length).SetAutoFilter();
    }

    private static IReadOnlyList<Asset> ReadAssetRows(IXLWorksheet worksheet) =>
        ReadAssetRowsWithRows(worksheet).Select(x => x.Asset).ToList();

    private static IReadOnlyList<AssetRow> ReadAssetRowsWithRows(IXLWorksheet worksheet)
    {
        return ReadAssetRowsWithDiagnostics(worksheet)
            .Where(x => x.Asset is not null)
            .Select(x => new AssetRow(x.RowNumber, x.Asset!))
            .ToList();
    }

    private static IReadOnlyList<AssetRowDiagnostic> ReadAssetRowsWithDiagnostics(IXLWorksheet worksheet)
    {
        var result = new List<AssetRowDiagnostic>();
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var row = 2; row <= lastRow; row++)
        {
            var inventoryNumber = ReadText(worksheet.Cell(row, 1));
            var name = ReadText(worksheet.Cell(row, 2));
            if (string.IsNullOrWhiteSpace(inventoryNumber) && string.IsNullOrWhiteSpace(name))
            {
                continue;
            }

            try
            {
                var asset = AssetNormalizer.Normalize(new AssetInput(
                    inventoryNumber,
                    name,
                    ReadTextOrDefault(worksheet.Cell(row, 3)),
                    ReadTextOrDefault(worksheet.Cell(row, 4)),
                    ReadTextOrDefault(worksheet.Cell(row, 5)),
                    ReadTextOrDefault(worksheet.Cell(row, 6)),
                    ReadTextOrDefault(worksheet.Cell(row, 7)),
                    ReadTextOrDefault(worksheet.Cell(row, 8)),
                    ReadTextOrDefault(worksheet.Cell(row, 9)),
                    ReadTextOrDefault(worksheet.Cell(row, 10)),
                    ReadDate(worksheet.Cell(row, 11)),
                    ReadDecimal(worksheet.Cell(row, 12)),
                    ReadTextOrDefault(worksheet.Cell(row, 13), WorkbookSchema.DefaultStatus),
                    ReadDate(worksheet.Cell(row, 14)),
                    worksheet.Cell(row, 15).GetString().Trim()),
                    ReadDateTime(worksheet.Cell(row, 16)));
                result.Add(new AssetRowDiagnostic(row, asset, null, asset.InventoryNumber));
            }
            catch (Exception ex) when (ex is AssetValidationException
                or FormatException
                or InvalidDataException
                or ArgumentException)
            {
                result.Add(new AssetRowDiagnostic(
                    row,
                    null,
                    $"Некорректные данные: {ex.Message}",
                    inventoryNumber));
            }
        }

        return result;
    }

    private static IReadOnlyList<string> ReadInventoryNumbers(IXLWorksheet worksheet)
    {
        var result = new List<string>();
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var row = 2; row <= lastRow; row++)
        {
            var inventoryNumber = ReadText(worksheet.Cell(row, 1));
            if (!string.IsNullOrWhiteSpace(inventoryNumber))
            {
                result.Add(inventoryNumber);
            }
        }

        return result;
    }

    private static IReadOnlyList<AuditEntry> ReadAuditRows(IXLWorksheet worksheet)
    {
        var result = new List<AuditEntry>();
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var row = 2; row <= lastRow; row++)
        {
            if (string.IsNullOrWhiteSpace(ReadText(worksheet.Cell(row, 1))))
            {
                continue;
            }

            result.Add(new AuditEntry(
                ReadDateTime(worksheet.Cell(row, 1)) ?? DateTime.Now,
                ReadText(worksheet.Cell(row, 2)),
                ReadText(worksheet.Cell(row, 3)),
                ReadText(worksheet.Cell(row, 4)),
                ReadText(worksheet.Cell(row, 5)),
                ReadText(worksheet.Cell(row, 6)),
                ReadText(worksheet.Cell(row, 7))));
        }

        return result;
    }

    private static string ReadText(IXLCell cell)
    {
        try
        {
            return cell.GetString().Trim();
        }
        catch
        {
            return cell.Value.ToString().Trim();
        }
    }

    private static string ReadTextOrDefault(IXLCell cell, string fallback = WorkbookSchema.UnknownValue)
    {
        var value = ReadText(cell);
        return string.IsNullOrWhiteSpace(value) ? fallback : value;
    }

    private static decimal? ReadDecimal(IXLCell cell)
    {
        if (string.IsNullOrWhiteSpace(ReadText(cell)))
        {
            return null;
        }

        if (cell.DataType == XLDataType.Number)
        {
            return Convert.ToDecimal(cell.GetDouble(), CultureInfo.InvariantCulture);
        }

        return InputValueParser.ParseDecimal(ReadText(cell));
    }

    private static DateTime? ReadDate(IXLCell cell)
    {
        if (string.IsNullOrWhiteSpace(ReadText(cell)))
        {
            return null;
        }

        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime().Date;
        }

        if (cell.DataType == XLDataType.Number)
        {
            if (!LooksLikeDateFormat(cell))
            {
                throw new AssetValidationException(
                    $"В поле даты указано число «{ReadText(cell)}» без формата даты.");
            }

            try
            {
                return DateTime.FromOADate(cell.GetDouble()).Date;
            }
            catch (ArgumentException ex)
            {
                throw new AssetValidationException($"Некорректная дата в ячейке: {ex.Message}");
            }
        }

        return InputValueParser.ParseDate(ReadText(cell));
    }

    private static DateTime? ReadDateTime(IXLCell cell)
    {
        if (string.IsNullOrWhiteSpace(ReadText(cell)))
        {
            return null;
        }

        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime();
        }

        if (cell.DataType == XLDataType.Number)
        {
            if (!LooksLikeDateFormat(cell))
            {
                throw new AssetValidationException(
                    $"В поле даты и времени указано число «{ReadText(cell)}» без формата даты.");
            }

            try
            {
                return DateTime.FromOADate(cell.GetDouble());
            }
            catch (ArgumentException ex)
            {
                throw new AssetValidationException($"Некорректные дата и время: {ex.Message}");
            }
        }

        if (DateTime.TryParse(ReadText(cell), CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces, out var result))
        {
            return result;
        }

        return InputValueParser.ParseDate(ReadText(cell));
    }

    private static bool LooksLikeDateFormat(IXLCell cell)
    {
        var format = cell.Style.NumberFormat.Format;
        if (string.IsNullOrWhiteSpace(format) || format.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        return format.Any(c => c is 'd' or 'm' or 'y' or 'h');
    }

    private static bool Contains(string source, string? value) =>
        !string.IsNullOrWhiteSpace(value) &&
        source.Contains(value.Trim(), StringComparison.OrdinalIgnoreCase);

    private static bool AssetContains(Asset asset, string query) =>
        Contains(asset.InventoryNumber, query) ||
        Contains(asset.Name, query) ||
        Contains(asset.Category, query) ||
        Contains(asset.AssetType, query) ||
        Contains(asset.Manufacturer, query) ||
        Contains(asset.Model, query) ||
        Contains(asset.SerialNumber, query) ||
        Contains(asset.Assignee, query) ||
        Contains(asset.Department, query) ||
        Contains(asset.Location, query) ||
        Contains(asset.Status, query) ||
        Contains(asset.Note, query);

    private static string EscapeCsv(string value) =>
        "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";

    private void SaveWorkbook(XLWorkbook workbook, bool createBackup)
    {
        EnsureParentDirectory();
        var temporaryPath = Path.Combine(
            Path.GetDirectoryName(_databasePath) ?? string.Empty,
            Path.GetFileNameWithoutExtension(_databasePath) + "." + Guid.NewGuid().ToString("N") + ".tmp.xlsx");
        try
        {
            workbook.SaveAs(temporaryPath);
            if (createBackup && File.Exists(_databasePath))
            {
                File.Copy(_databasePath, _databasePath + ".bak", true);
            }

            File.Move(temporaryPath, _databasePath, true);
        }
        finally
        {
            if (File.Exists(temporaryPath))
            {
                File.Delete(temporaryPath);
            }
        }
    }

    private void EnsureParentDirectory()
    {
        var parent = Path.GetDirectoryName(_databasePath);
        if (!string.IsNullOrWhiteSpace(parent))
        {
            Directory.CreateDirectory(parent);
        }
    }

    private static void EnsureParentDirectory(string path)
    {
        var parent = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrWhiteSpace(parent))
        {
            Directory.CreateDirectory(parent);
        }
    }

    private IDisposable AcquireFileLease()
    {
        EnsureParentDirectory();
        var lockPath = _databasePath + LockSuffix;
        var deadline = DateTime.UtcNow.AddSeconds(LockTimeoutSeconds);
        while (true)
        {
            try
            {
                return new FileLease(new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None));
            }
            catch (IOException) when (DateTime.UtcNow < deadline)
            {
                Thread.Sleep(LockRetryMilliseconds);
            }
            catch (IOException ex)
            {
                throw new AssetValidationException(
                    $"База занята другим процессом. Повторите операцию позже: {ex.Message}");
            }
        }
    }

    private sealed record AssetRow(int RowNumber, Asset Asset);

    private sealed record ConsumableRow(int RowNumber, Consumable Consumable);

    private sealed record ConsumableRowDiagnostic(
        int RowNumber,
        Consumable? Consumable,
        string? Error,
        string Code);

    private sealed record AssetRowDiagnostic(
        int RowNumber,
        Asset? Asset,
        string? Error,
        string InventoryNumber);

    private sealed class FileLease : IDisposable
    {
        private readonly FileStream _stream;

        public FileLease(FileStream stream)
        {
            _stream = stream;
        }

        public void Dispose() => _stream.Dispose();
    }
}
