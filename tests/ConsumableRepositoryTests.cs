using ClosedXML.Excel;
using ItAssetRegistry;

namespace ItAssetRegistry.Tests;

public sealed class ConsumableRepositoryTests : IDisposable
{
    private readonly string _directory = Directory.CreateTempSubdirectory("it-consumables-tests-").FullName;
    private readonly string _databasePath;
    private readonly ExcelAssetRepository _repository;

    public ConsumableRepositoryTests()
    {
        _databasePath = Path.Combine(_directory, "assets.xlsx");
        _repository = new ExcelAssetRepository(_databasePath);
        _repository.Initialize(includeDemoData: false, force: false);
    }

    [Fact]
    public void AddConsumable_AppendsWithoutReplacingExistingRows()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 5, MinimumStock: 10), "tester");

        var added = _repository.AddConsumable(
            new ConsumableInput("РМ-02", "Картридж", Category: "Картриджи и тонер", Unit: "шт.", Stock: 12, MinimumStock: 3),
            "tester");

        var items = _repository.GetConsumables();
        Assert.Equal(2, items.Count);
        Assert.Equal("РМ-01", items[0].Code);
        Assert.Equal("РМ-02", items[^1].Code);
        Assert.Equal(12, added.Stock);
        Assert.False(added.NeedsPurchase);
    }

    [Fact]
    public void AddConsumable_DoesNotTouchEquipmentSection()
    {
        _repository.Add(new AssetInput("IT-01", "Ноутбук"), "tester");

        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4"), "tester");

        Assert.Single(_repository.GetAll());
        Assert.Single(_repository.GetConsumables());
    }

    [Fact]
    public void AddConsumable_WithDuplicateCode_IsRejected()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Первый"), "tester");

        var exception = Assert.Throws<AssetValidationException>(() =>
            _repository.AddConsumable(new ConsumableInput("рм-01", "Второй"), "tester"));

        Assert.Contains("уже существует", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Single(_repository.GetConsumables());
    }

    [Theory]
    [InlineData(5, 10, true, 6)]
    [InlineData(10, 10, true, 1)]
    [InlineData(11, 10, false, 0)]
    [InlineData(0, 0, true, 1)]
    public void NeedsPurchase_WhenStockAtOrBelowMinimum(int stock, int minimum, bool expected, int recommended)
    {
        var item = _repository.AddConsumable(
            new ConsumableInput("РМ-01", "Материал", Stock: stock, MinimumStock: minimum), "tester");

        Assert.Equal(expected, item.NeedsPurchase);
        Assert.Equal(recommended, item.RecommendedPurchase);
    }

    [Fact]
    public void RecordInventory_UpdatesStockAndWritesAudit()
    {
        var original = _repository.AddConsumable(
            new ConsumableInput("РМ-01", "Бумага А4", Stock: 20, MinimumStock: 10), "tester");

        var updated = _repository.RecordInventory(
            "РМ-01", new ConsumableInventoryInput(8, 12, "Акт инвентаризации № 5"), "admin");

        Assert.Equal(8, updated.Stock);
        Assert.Equal(12, updated.MinimumStock);
        Assert.True(updated.NeedsPurchase);
        Assert.Null(original.LastInventoryDate);
        Assert.Equal(DateTime.Now.Date, updated.LastInventoryDate);
        Assert.Contains(_repository.GetAudit(), x =>
            x.Operation == "ИНВЕНТАРИЗАЦИЯ" &&
            x.InventoryNumber == "РМ-01" &&
            x.User == "admin" &&
            x.PreviousStatus == "Остаток 20; минимум 10" &&
            x.Comment == "Акт инвентаризации № 5");
    }

    [Fact]
    public void RecordInventory_WithNegativeStock_IsRejected()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 20), "tester");

        Assert.Throws<AssetValidationException>(() =>
            _repository.RecordInventory("РМ-01", new ConsumableInventoryInput(-1, 10), "admin"));
        Assert.Equal(20, _repository.GetConsumables()[0].Stock);
    }

    [Fact]
    public void DeleteConsumable_RequiresReasonAndWritesAudit()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 4, MinimumStock: 10), "tester");

        Assert.Throws<AssetValidationException>(() => _repository.DeleteConsumable("РМ-01", "  ", "admin"));

        var deleted = _repository.DeleteConsumable("РМ-01", "Списан при инвентаризации", "admin");
        Assert.Equal("РМ-01", deleted.Code);
        Assert.Empty(_repository.GetConsumables());
        Assert.Contains(_repository.GetAudit(), x =>
            x.Operation == "УДАЛЕНИЕ" && x.InventoryNumber == "РМ-01" && x.Comment == "Списан при инвентаризации");
    }

    [Fact]
    public void SearchConsumables_FiltersByNeedCategoryAndText()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", "Канцелярские товары", Stock: 1, MinimumStock: 5), "tester");
        _repository.AddConsumable(new ConsumableInput("РМ-02", "Картридж HP", "Картриджи и тонер", Stock: 20, MinimumStock: 5), "tester");

        Assert.Single(_repository.SearchConsumables(new ConsumableFilter(NeedsPurchase: true)));
        Assert.Single(_repository.SearchConsumables(new ConsumableFilter(NeedsPurchase: false)));
        Assert.Single(_repository.SearchConsumables(new ConsumableFilter(Query: "HP")));
        Assert.Single(_repository.SearchConsumables(new ConsumableFilter(Category: "Канцелярские товары")));
        Assert.Single(_repository.SearchConsumables(new ConsumableFilter(Code: "рм-02")));
    }

    [Fact]
    public void Statistics_ListsItemsNeedingPurchase()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 1, MinimumStock: 5), "tester");
        _repository.AddConsumable(new ConsumableInput("РМ-02", "Картридж", Stock: 20, MinimumStock: 5), "tester");

        var stats = _repository.GetConsumablesStatistics();

        Assert.Equal(2, stats.TotalItems);
        Assert.Equal(21, stats.TotalUnits);
        Assert.Equal(1, stats.ItemsNeedingPurchase);
        Assert.Equal(5, stats.UnitsToPurchase);
        Assert.Equal("РМ-01", Assert.Single(stats.PurchaseList).Code);
    }

    [Fact]
    public void ExportConsumablesCsv_WritesBomHeadersAndPurchaseFlag()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 1, MinimumStock: 5), "tester");
        var output = Path.Combine(_directory, "consumables.csv");

        var result = _repository.ExportConsumablesCsv(output);
        var bytes = File.ReadAllBytes(result);
        var text = File.ReadAllText(result);

        Assert.Equal(0xEF, bytes[0]);
        Assert.Equal(0xBB, bytes[1]);
        Assert.Equal(0xBF, bytes[2]);
        Assert.Contains("\"Код\";\"Наименование\"", text, StringComparison.Ordinal);
        Assert.Contains("\"Да\";\"5\"", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ExportConsumablesCsv_ToDatabasePath_IsRejected()
    {
        var before = File.ReadAllBytes(_databasePath);

        Assert.Throws<AssetValidationException>(() => _repository.ExportConsumablesCsv(_databasePath));
        Assert.Throws<AssetValidationException>(() => _repository.ExportConsumablesCsv(_databasePath + ".bak"));

        Assert.Equal(before, File.ReadAllBytes(_databasePath));
    }

    [Fact]
    public void EnsureConsumablesSheet_AddsSheetToLegacyWorkbookWithoutTouchingEquipment()
    {
        _repository.Add(new AssetInput("IT-01", "Ноутбук"), "tester");
        Mutate(workbook => workbook.Worksheet(WorkbookSchema.ConsumablesSheet).Delete());

        Assert.Contains(_repository.Validate(), x => x.Contains(WorkbookSchema.ConsumablesSheet, StringComparison.Ordinal));

        Assert.True(_repository.EnsureConsumablesSheet());

        Assert.Empty(_repository.Validate());
        Assert.Single(_repository.GetAll());
        Assert.Empty(_repository.GetConsumables());
        Assert.False(_repository.EnsureConsumablesSheet());
    }

    [Fact]
    public void Validate_DetectsBrokenConsumableRow()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4", Stock: 5, MinimumStock: 2), "tester");
        Mutate(workbook => workbook.Worksheet(WorkbookSchema.ConsumablesSheet).Cell(2, 5).Value = "не число");

        var errors = _repository.Validate();

        Assert.Contains(errors, x => x.Contains("Строка 2", StringComparison.Ordinal));
        Assert.Contains(_repository.GetDataIssues(), x => x.Contains("Расходные материалы", StringComparison.Ordinal));
    }

    [Fact]
    public void Validate_DetectsDuplicateConsumableCodes()
    {
        _repository.AddConsumable(new ConsumableInput("РМ-01", "Бумага А4"), "tester");
        _repository.AddConsumable(new ConsumableInput("РМ-02", "Картридж"), "tester");
        Mutate(workbook => workbook.Worksheet(WorkbookSchema.ConsumablesSheet).Cell(3, 1).Value = "РМ-01");

        var errors = _repository.Validate();

        Assert.Contains(errors, x => x.Contains("повторяется код", StringComparison.Ordinal));
        Assert.Contains(errors, x => x.Contains("Строка 3", StringComparison.Ordinal));
    }

    private void Mutate(Action<XLWorkbook> mutation)
    {
        using var workbook = new XLWorkbook(_databasePath);
        mutation(workbook);
        workbook.Save();
    }

    public void Dispose()
    {
        Directory.Delete(_directory, recursive: true);
    }
}
