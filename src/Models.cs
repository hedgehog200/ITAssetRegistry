using System.Globalization;

namespace ItAssetRegistry;

public static class WorkbookSchema
{
    public const string AssetsSheet = "Активы";
    public const string AuditSheet = "История операций";
    public const string ReferenceSheet = "Справочники";
    public const string MetadataSheet = "Метаданные";

    public static readonly string[] AssetHeaders =
    {
        "Инвентарный номер",
        "Наименование",
        "Категория",
        "Тип актива",
        "Производитель",
        "Модель",
        "Серийный номер",
        "Ответственный",
        "Подразделение",
        "Местоположение",
        "Дата постановки на учёт",
        "Стоимость, руб.",
        "Состояние",
        "Дата последней инвентаризации",
        "Примечание",
        "Дата добавления"
    };

    public static readonly string[] AuditHeaders =
    {
        "Дата и время",
        "Операция",
        "Инвентарный номер",
        "Наименование",
        "Прежнее состояние",
        "Пользователь",
        "Комментарий"
    };

    public static readonly string[] ReferenceHeaders =
    {
        "Справочник",
        "Значения"
    };

    public static readonly string[] MetadataHeaders =
    {
        "Параметр",
        "Значение"
    };

    public static readonly string[] AllowedStatuses =
    {
        "В эксплуатации",
        "На складе",
        "В ремонте",
        "Выдано",
        "Списано"
    };

    public static readonly string[] SuggestedCategories =
    {
        "Компьютерное оборудование",
        "Периферия",
        "Сетевое оборудование",
        "Серверное оборудование",
        "Телефония",
        "Программное обеспечение",
        "Оргтехника",
        "Прочее"
    };

    public const string DefaultStatus = "В эксплуатации";
    public const string UnknownValue = "Не указано";
}

public sealed record AssetInput(
    string? InventoryNumber,
    string? Name,
    string? Category = null,
    string? AssetType = null,
    string? Manufacturer = null,
    string? Model = null,
    string? SerialNumber = null,
    string? Assignee = null,
    string? Department = null,
    string? Location = null,
    DateTime? AcquisitionDate = null,
    decimal? Cost = null,
    string? Status = null,
    DateTime? LastInventoryDate = null,
    string? Note = null);

public sealed record Asset(
    string InventoryNumber,
    string Name,
    string Category,
    string AssetType,
    string Manufacturer,
    string Model,
    string SerialNumber,
    string Assignee,
    string Department,
    string Location,
    DateTime? AcquisitionDate,
    decimal? Cost,
    string Status,
    DateTime? LastInventoryDate,
    string Note,
    DateTime CreatedAt);

public sealed record AssetFilter(
    string? InventoryNumber = null,
    string? Query = null,
    string? Category = null,
    string? Status = null,
    string? Department = null,
    string? Assignee = null,
    int? Limit = null,
    int Offset = 0);

public sealed record AuditEntry(
    DateTime OperationAt,
    string Operation,
    string InventoryNumber,
    string Name,
    string PreviousStatus,
    string User,
    string Comment);

public sealed record AssetStatistics(
    int Total,
    IReadOnlyDictionary<string, int> ByCategory,
    IReadOnlyDictionary<string, int> ByStatus,
    IReadOnlyDictionary<string, int> ByDepartment,
    decimal TotalCost);

public sealed class AssetValidationException : Exception
{
    public AssetValidationException(string message) : base(message)
    {
    }
}

public sealed class AssetNotFoundException : Exception
{
    public AssetNotFoundException(string message) : base(message)
    {
    }
}

public static class AssetNormalizer
{
    public static Asset Normalize(AssetInput input, DateTime? createdAt = null)
    {
        var inventoryNumber = Clean(input.InventoryNumber);
        var name = Clean(input.Name);

        if (string.IsNullOrWhiteSpace(inventoryNumber))
        {
            throw new AssetValidationException("Не указан инвентарный номер.");
        }

        if (string.IsNullOrWhiteSpace(name))
        {
            throw new AssetValidationException("Не указано наименование актива.");
        }

        EnsureLength(inventoryNumber, 50, "Инвентарный номер");
        EnsureLength(name, 200, "Наименование");

        var status = string.IsNullOrWhiteSpace(input.Status)
            ? WorkbookSchema.DefaultStatus
            : Clean(input.Status);
        var canonicalStatus = WorkbookSchema.AllowedStatuses
            .FirstOrDefault(x => string.Equals(x, status, StringComparison.OrdinalIgnoreCase));
        if (canonicalStatus is null)
        {
            throw new AssetValidationException(
                $"Недопустимое состояние «{status}». Допустимые значения: " +
                string.Join(", ", WorkbookSchema.AllowedStatuses) + ".");
        }

        status = canonicalStatus;
        if (input.Cost is < 0)
        {
            throw new AssetValidationException("Стоимость не может быть отрицательной.");
        }

        var category = CleanOrDefault(input.Category);
        var assetType = CleanOrDefault(input.AssetType);
        var manufacturer = CleanOrDefault(input.Manufacturer);
        var model = CleanOrDefault(input.Model);
        var serialNumber = CleanOrDefault(input.SerialNumber);
        var assignee = CleanOrDefault(input.Assignee);
        var department = CleanOrDefault(input.Department);
        var location = CleanOrDefault(input.Location);
        var note = CleanOrDefault(input.Note, string.Empty);

        EnsureLength(category, 100, "Категория");
        EnsureLength(assetType, 100, "Тип актива");
        EnsureLength(manufacturer, 100, "Производитель");
        EnsureLength(model, 100, "Модель");
        EnsureLength(serialNumber, 100, "Серийный номер");
        EnsureLength(assignee, 150, "Ответственный");
        EnsureLength(department, 150, "Подразделение");
        EnsureLength(location, 255, "Местоположение");
        EnsureLength(note, 2000, "Примечание");

        return new Asset(
            inventoryNumber,
            name,
            category,
            assetType,
            manufacturer,
            model,
            serialNumber,
            assignee,
            department,
            location,
            input.AcquisitionDate?.Date,
            input.Cost,
            status,
            input.LastInventoryDate?.Date,
            note,
            createdAt ?? DateTime.Now);
    }

    public static string Clean(string? value) => value?.Trim() ?? string.Empty;

    private static string CleanOrDefault(string? value, string fallback = WorkbookSchema.UnknownValue) =>
        string.IsNullOrWhiteSpace(value?.Trim()) ? fallback : value.Trim();

    private static void EnsureLength(string value, int maxLength, string fieldName)
    {
        if (value.Length > maxLength)
        {
            throw new AssetValidationException(
                $"Поле «{fieldName}» содержит {value.Length} символов, максимум — {maxLength}.");
        }
    }
}

public static class InputValueParser
{
    private static readonly string[] SupportedDateFormats =
    {
        "yyyy-MM-dd",
        "dd.MM.yyyy",
        "dd/MM/yyyy",
        "yyyy/MM/dd"
    };

    public static DateTime? ParseDate(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        var text = value.Trim();
        if (DateTime.TryParseExact(text, SupportedDateFormats, CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces, out var exact))
        {
            return exact.Date;
        }

        if (LooksLikeNumericDate(text))
        {
            throw new AssetValidationException(
                $"Не удалось распознать дату «{text}». Используйте формат ГГГГ-ММ-ДД или ДД.ММ.ГГГГ.");
        }

        if (DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out var current))
        {
            return current.Date;
        }

        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var invariant))
        {
            return invariant.Date;
        }

        throw new AssetValidationException(
            $"Не удалось распознать дату «{text}». Используйте формат ГГГГ-ММ-ДД или ДД.ММ.ГГГГ.");
    }

    private static bool LooksLikeNumericDate(string text)
    {
        var hasSeparator = text.Contains('-', StringComparison.Ordinal) ||
                           text.Contains('.', StringComparison.Ordinal) ||
                           text.Contains('/', StringComparison.Ordinal);
        return hasSeparator
               && text.Any(char.IsDigit)
               && text.All(c => char.IsDigit(c) || char.IsWhiteSpace(c) || c is '-' or '.' or '/');
    }

    public static decimal? ParseDecimal(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        var text = new string(value.Trim().Where(c => c is not (' ' or '\u00A0')).ToArray());
        if (text.Contains(',') && text.Contains('.'))
        {
            throw new AssetValidationException(
                $"Непонятный формат стоимости «{value}». Используйте запятую или точку как разделитель дробной части.");
        }

        var hasFractionSeparator = text.Contains(',') || text.Contains('.');
        var normalized = text.Replace(',', '.');
        var styles = hasFractionSeparator
            ? NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint
            : NumberStyles.AllowLeadingSign;

        if (decimal.TryParse(normalized, styles, CultureInfo.InvariantCulture, out var result))
        {
            return result;
        }

        if (decimal.TryParse(text, styles, CultureInfo.CurrentCulture, out result))
        {
            return result;
        }

        throw new AssetValidationException($"Не удалось распознать стоимость «{value}».");
    }

    public static int? ParseInt(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
        {
            return result;
        }

        throw new AssetValidationException($"Не удалось распознать целое число «{value}».");
    }
}
