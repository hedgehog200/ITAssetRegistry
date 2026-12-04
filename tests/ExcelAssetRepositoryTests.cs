using ClosedXML.Excel;
using ItAssetRegistry;

namespace ItAssetRegistry.Tests;

public sealed class ExcelAssetRepositoryTests : IDisposable
{
    private readonly string _directory = Directory.CreateTempSubdirectory("it-asset-registry-tests-").FullName;
    private readonly string _databasePath;

    public ExcelAssetRepositoryTests()
    {
        _databasePath = Path.Combine(_directory, "assets.xlsx");
    }

    [Fact]
    public void Initialize_WithDemoData_CreatesExpectedRows()
    {
        var repository = new ExcelAssetRepository(_databasePath);

        var created = repository.Initialize(includeDemoData: true, force: false);

        Assert.True(created);
        Assert.True(File.Exists(_databasePath));
        Assert.Equal(15, repository.GetAll().Count);
        Assert.Equal(8, repository.GetConsumables().Count);
        Assert.Empty(repository.Validate());
        Assert.Equal(23, repository.GetAudit().Count);
    }

    [Fact]
    public void Add_AppendsWithoutReplacingExistingRows()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: true, force: false);
        var firstIds = repository.GetAll().Select(x => x.InventoryNumber).ToArray();

        var added = repository.Add(
            new AssetInput("IT-TEST-001", "Тестовый ноутбук", "Компьютерное оборудование", "Ноутбук", Cost: 1000m),
            "tester");

        var assets = repository.GetAll();
        Assert.Equal("IT-TEST-001", added.InventoryNumber);
        Assert.Equal(16, assets.Count);
        Assert.Equal(firstIds, assets.Take(firstIds.Length).Select(x => x.InventoryNumber));
        Assert.Equal("IT-TEST-001", assets[^1].InventoryNumber);
    }

    [Fact]
    public void Add_WithDuplicateInventoryNumber_IsRejected()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("IT-001", "Первый актив"), "tester");

        var exception = Assert.Throws<AssetValidationException>(() =>
            repository.Add(new AssetInput("it-001", "Второй актив"), "tester"));

        Assert.Contains("уже существует", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Single(repository.GetAll());
    }

    [Fact]
    public void Search_FiltersByTextCategoryAndStatus()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Ноутбук Dell", "Компьютерное оборудование", Status: "В эксплуатации"), "tester");
        repository.Add(new AssetInput("A-02", "Телефон Samsung", "Телефония", Status: "На складе"), "tester");

        var byQuery = repository.Search(new AssetFilter(Query: "Dell"));
        var byCategory = repository.Search(new AssetFilter(Category: "Телефония"));
        var byStatus = repository.Search(new AssetFilter(Status: "На складе"));

        Assert.Single(byQuery);
        Assert.Equal("A-01", byQuery[0].InventoryNumber);
        Assert.Single(byCategory);
        Assert.Equal("A-02", byCategory[0].InventoryNumber);
        Assert.Single(byStatus);
        Assert.Equal("A-02", byStatus[0].InventoryNumber);
    }

    [Fact]
    public void Delete_RemovesActiveRowAndWritesAuditEntry()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив к удалению", Status: "Списано"), "tester");

        var deleted = repository.Delete("A-01", "Списание по акту", "admin");

        Assert.Equal("A-01", deleted.InventoryNumber);
        Assert.Empty(repository.GetAll());
        var audit = repository.GetAudit();
        Assert.Contains(audit, x => x.Operation == "УДАЛЕНИЕ" && x.InventoryNumber == "A-01" && x.User == "admin");
    }

    [Fact]
    public void Delete_WithoutReason_IsRejected()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");

        Assert.Throws<AssetValidationException>(() => repository.Delete("A-01", "   ", "admin"));
        Assert.Single(repository.GetAll());
    }

    [Fact]
    public void ExportCsv_WritesHeaderAndData()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив; с запятой", Note: "Кавычки \"тест\""), "tester");
        var output = Path.Combine(_directory, "export.csv");

        var result = repository.ExportCsv(output);
        var text = File.ReadAllText(result);

        Assert.Equal(result, repository.ExportCsv(output));
        Assert.Contains("\"Инвентарный номер\";\"Наименование\"", text, StringComparison.Ordinal);
        Assert.Contains("Актив; с запятой", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ExportCsv_WritesUtf8Bom()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");
        var output = Path.Combine(_directory, "export-bom.csv");

        repository.ExportCsv(output);
        var bytes = File.ReadAllBytes(output);

        Assert.True(bytes.Length >= 3);
        Assert.Equal(0xEF, bytes[0]);
        Assert.Equal(0xBB, bytes[1]);
        Assert.Equal(0xBF, bytes[2]);
    }

    [Fact]
    public void ExportCsv_ToDatabasePath_IsRejectedAndKeepsDatabaseIntact()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");
        var before = File.ReadAllBytes(_databasePath);

        Assert.Throws<AssetValidationException>(() => repository.ExportCsv(_databasePath));
        Assert.Throws<AssetValidationException>(() => repository.ExportCsv(_databasePath + ".bak"));

        Assert.Equal(before, File.ReadAllBytes(_databasePath));
        Assert.Single(repository.GetAll());
    }

    [Theory]
    [InlineData("99,5", 99.5)]
    [InlineData("1 234,50", 1234.50)]
    [InlineData("1234.5", 1234.5)]
    [InlineData("1234", 1234)]
    [InlineData("0,99", 0.99)]
    [InlineData("-5,25", -5.25)]
    public void ParseDecimal_AcceptsRussianAndInvariantFormats(string text, decimal expected)
    {
        Assert.Equal(expected, InputValueParser.ParseDecimal(text));
    }

    [Theory]
    [InlineData("abc")]
    [InlineData("1.234,50")]
    [InlineData("99,5,1")]
    public void ParseDecimal_RejectsAmbiguousOrInvalidValues(string text)
    {
        Assert.Throws<AssetValidationException>(() => InputValueParser.ParseDecimal(text));
    }

    [Fact]
    public void Add_WithCommaDecimalCost_StoresExactValue()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);

        var added = repository.Add(
            new AssetInput("A-01", "Актив", Cost: InputValueParser.ParseDecimal("1 234,50")),
            "tester");

        Assert.Equal(1234.50m, added.Cost);
        Assert.Equal(1234.50m, repository.GetAll()[0].Cost);
    }

    [Fact]
    public void ReadOperations_OnMissingFile_DoNotCreateDatabase()
    {
        var repository = new ExcelAssetRepository(_databasePath);

        Assert.Throws<AssetNotFoundException>(() => repository.GetAll());
        Assert.Throws<AssetNotFoundException>(() => repository.GetAudit());
        Assert.Throws<AssetNotFoundException>(() => repository.GetStatistics());
        Assert.Throws<AssetNotFoundException>(() => repository.Delete("A-01", "Причина", "tester"));
        Assert.NotEmpty(repository.Validate());
        Assert.False(File.Exists(_databasePath));
    }

    [Fact]
    public void BrokenRow_DoesNotBlockReads_AndIsReportedByDiagnostics()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Рабочий актив"), "tester");
        repository.Add(new AssetInput("A-02", "Повреждённый актив"), "tester");
        MutateRow(_databasePath, row => row.Cell("M").Value = "Неизвестное состояние");

        var assets = repository.GetAll();

        Assert.Single(assets);
        Assert.Equal("A-01", assets[0].InventoryNumber);
        var issues = repository.GetDataIssues();
        Assert.Single(issues);
        Assert.Contains("Строка 3", issues[0], StringComparison.Ordinal);
        Assert.Contains(repository.Validate(), x => x.Contains("Строка 3", StringComparison.Ordinal));
    }

    [Fact]
    public void Validate_ReportsAllProblemsAtOnce()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Первый"), "tester");
        repository.Add(new AssetInput("A-02", "Второй"), "tester");
        Mutate(_databasePath, workbook =>
        {
            var assets = workbook.Worksheet(WorkbookSchema.AssetsSheet);
            assets.Cell("A3").Value = "A-01";
            assets.Cell("B3").Value = "Дубль номера";
            assets.Cell("A4").Value = "A-04";
            assets.Cell("B4").Value = "Недопустимое состояние";
            assets.Cell("M4").Value = "Неизвестное состояние";
            workbook.Worksheet(WorkbookSchema.AuditSheet).Cell("B1").Value = "Тип операции";
            workbook.Worksheet(WorkbookSchema.MetadataSheet).Cell("A2").Value = string.Empty;
        });

        var errors = repository.Validate();

        Assert.Contains(errors, x => x.Contains("повторяется инвентарный номер", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(errors, x => x.Contains("Неверный заголовок", StringComparison.Ordinal));
        Assert.Contains(errors, x => x.Contains("Неизвестное состояние", StringComparison.Ordinal));
        Assert.Contains(errors, x => x.Contains("Метаданные", StringComparison.Ordinal));
    }

    [Fact]
    public void Add_WithBrokenAuditHeader_IsRejected()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        Mutate(_databasePath, workbook => workbook.Worksheet(WorkbookSchema.AuditSheet).Cell("B1").Value = "Тип операции");

        Assert.Throws<AssetValidationException>(() => repository.Add(new AssetInput("A-01", "Актив"), "tester"));
        Assert.Empty(repository.GetAll());
    }

    [Fact]
    public void Initialize_WithoutForce_DoesNotOverwriteExistingDatabase()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");

        var created = repository.Initialize(includeDemoData: true, force: false);

        Assert.False(created);
        Assert.Single(repository.GetAll());
    }

    [Fact]
    public void Add_CreatesBackupContainingPreviousVersion()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);

        repository.Add(new AssetInput("A-01", "Первый"), "tester");
        repository.Add(new AssetInput("A-02", "Второй"), "tester");

        var backupCopy = Path.Combine(_directory, "backup-copy.xlsx");
        File.Copy(_databasePath + ".bak", backupCopy, true);
        var backupRepository = new ExcelAssetRepository(backupCopy);
        var backupRows = backupRepository.GetAll();
        Assert.Single(backupRows);
        Assert.Equal("A-01", backupRows[0].InventoryNumber);
        Assert.Equal(2, repository.GetAll().Count);
    }

    [Fact]
    public void CorruptedWorkbook_ProducesReadableError()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        File.WriteAllText(_databasePath, "Это не книга Excel");

        var exception = Assert.Throws<AssetValidationException>(() => repository.GetAll());

        Assert.Contains("Не удалось открыть файл", exception.Message, StringComparison.Ordinal);
        Assert.Contains(repository.Validate(), x => x.Contains("Не удалось открыть файл", StringComparison.Ordinal));
    }

    [Fact]
    public void NumberInDateColumn_IsReportedInsteadOfSilentlyConverted()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");
        Mutate(_databasePath, workbook =>
        {
            var cell = workbook.Worksheet(WorkbookSchema.AssetsSheet).Cell("K2");
            cell.Value = 45000;
            cell.Style.NumberFormat.Format = "General";
        });

        Assert.Empty(repository.GetAll());
        Assert.Contains(repository.GetDataIssues(), x => x.Contains("без формата даты", StringComparison.Ordinal));
    }

    [Fact]
    public void Delete_OnBrokenRow_ExplainsHowToFixIt()
    {
        var repository = new ExcelAssetRepository(_databasePath);
        repository.Initialize(includeDemoData: false, force: false);
        repository.Add(new AssetInput("A-01", "Актив"), "tester");
        MutateRow(_databasePath, row => row.Cell("M").Value = "Неизвестное состояние");

        var exception = Assert.Throws<AssetValidationException>(() => repository.Delete("A-01", "Причина", "tester"));

        Assert.Contains("содержит ошибки", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ResolveDefaultDatabasePath_PrefersWorkingDirectory()
    {
        var baseDirectory = Path.Combine(_directory, "base");
        var currentDirectory = Path.Combine(_directory, "current");
        Directory.CreateDirectory(Path.Combine(baseDirectory, "data"));
        Directory.CreateDirectory(Path.Combine(currentDirectory, "data"));
        var besideApplication = Path.Combine(baseDirectory, "data", "IT_Assets.xlsx");
        var inCurrent = Path.Combine(currentDirectory, "data", "IT_Assets.xlsx");
        File.WriteAllText(besideApplication, "base");
        File.WriteAllText(inCurrent, "current");

        Assert.Equal(inCurrent, MainForm.ResolveDefaultDatabasePath(baseDirectory, currentDirectory));

        File.Delete(inCurrent);
        Assert.Equal(besideApplication, MainForm.ResolveDefaultDatabasePath(baseDirectory, currentDirectory));

        File.Delete(besideApplication);
        Assert.Equal(inCurrent, MainForm.ResolveDefaultDatabasePath(baseDirectory, currentDirectory));
    }

    [Fact]
    public void ShippedDemoDatabase_IsValid()
    {
        var shippedPath = FindRepositoryFile(Path.Combine("data", "IT_Assets.xlsx"));
        var repository = new ExcelAssetRepository(shippedPath);

        var assets = repository.GetAll();

        Assert.Equal(15, assets.Count);
        Assert.Equal(8, repository.GetConsumables().Count);
        Assert.Equal(23, repository.GetAudit().Count);
        Assert.Empty(repository.GetDataIssues());
        Assert.Empty(repository.Validate());
        Assert.Equal(4, repository.GetConsumablesStatistics().ItemsNeedingPurchase);
        Assert.Equal(15, assets.Select(x => x.InventoryNumber).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.All(assets, x => Assert.Contains(x.Status, WorkbookSchema.AllowedStatuses));
        Assert.True(assets.Select(x => x.Status).Distinct().Count() > 1);
    }

    private static string FindRepositoryFile(string relativePath)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            var candidate = Path.Combine(directory.FullName, relativePath);
            if (File.Exists(candidate) && File.Exists(Path.Combine(directory.FullName, "ITAssetRegistry.sln")))
            {
                return candidate;
            }

            directory = directory.Parent;
        }

        throw new FileNotFoundException($"Не удалось найти файл комплекта: {relativePath}");
    }

    private void Mutate(string path, Action<XLWorkbook> mutation)
    {
        using var workbook = new XLWorkbook(path);
        mutation(workbook);
        workbook.Save();
    }

    private static void MutateRow(string path, Action<IXLRow> mutation)
    {
        using var workbook = new XLWorkbook(path);
        var worksheet = workbook.Worksheet(WorkbookSchema.AssetsSheet);
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
        mutation(worksheet.Row(lastRow));
        workbook.Save();
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(_directory, recursive: true);
        }
        catch
        {
            // Best effort cleanup for a test run.
        }
    }
}
