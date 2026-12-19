using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class ExcelSheetSnapshotServiceTests
{
  [TestMethod]
  public void UsedRangeValidation_RejectsInvalidCoordinatesButAcceptsExcelSizedRanges()
  {
    Assert.IsTrue(ExcelSheetSnapshotService.IsValidUsedRange(1, 1, 1_048_576, 16_384));
    Assert.IsTrue(ExcelSheetSnapshotService.IsValidUsedRange(1_048_576, 16_384, 1, 1));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(0, 1, 1, 1));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(1, 1, 0, 1));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(1, 1, 1, 0));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(2, 2, 1_048_576, 1));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(1, 2, 1, 16_384));
    Assert.IsFalse(ExcelSheetSnapshotService.IsValidUsedRange(int.MaxValue, 1, int.MaxValue, 1));
  }

  [TestMethod]
  public void LargeCaseBatches_CoverAllRowsWithoutExceedingTransferLimit()
  {
    const int columns = 30;
    var batches = ExcelSheetSnapshotService.EnumerateRowBatches(3, 20_000, columns).ToArray();
    CollectionAssert.AreEqual(new[] { (3, 8335), (8336, 16668), (16669, 20_000) }, batches);
    Assert.IsTrue(batches.All(batch =>
      (batch.LastRow - batch.FirstRow + 1) * columns <= ExcelSheetSnapshotService.MaximumReadCells));
    CollectionAssert.AreEqual(new[] { (7, 7) },
      ExcelSheetSnapshotService.EnumerateRowBatches(7, 7, 16_384).ToArray());
  }

  [TestMethod]
  public void ScopeBudget_AllowsChunkedCasesAndRejectsExcessiveTargets()
  {
    Assert.IsTrue(ExcelSheetSnapshotService.IsSafeCaseRead(3, 50_002, 3, 42));
    Assert.IsFalse(ExcelSheetSnapshotService.IsSafeCaseRead(3, 50_003, 3, 3));
    Assert.IsFalse(ExcelSheetSnapshotService.IsSafeCaseRead(3, 50_002, 3, 43));
  }

  [TestMethod]
  public void Placement_ReadsNumberingHeaderAndOnlyTheTargetCaseOnFormattedSheets()
  {
    Assert.IsFalse(ExcelSheetSnapshotService.UseBulkRead(1, 1602, 32, navigationOnly: false));
    var sheet = new FormattedSheet();
    var anchors = ExcelSheetSnapshotService.ReadScopedAnchors(sheet, 1, 1602, 1, 32);
    CollectionAssert.AreEqual(new[] { 3, 13 }, anchors.Select(anchor => anchor.Row).ToArray());
    Assert.IsTrue(anchors[1].HasValueInColumnA); // Formula displaying an empty string.
    var header = ExcelSheetSnapshotService.ReadScopedHeader(sheet, anchors[0].Row - 1, 1, 1602, 1, 32);
    CollectionAssert.AreEqual(new[] { 3, 18 }, header.ToArray());
    var cells = ExcelSheetSnapshotService.ReadScopedOccupancy(sheet, [(4, 5)], [(12, 32)],
      anchors[0].Row, anchors[1].Row - 1, 3, 32);
    CollectionAssert.AreEqual(new[]
    {
      new SnapshotCell(4, 5, false, true, false, false),
      new SnapshotCell(12, 32, true, false, true, false),
    }, cells.ToArray());
    Assert.AreEqual(7_038, sheet.TransferredCells); // Two full matrices would transfer 102,528.
  }

  [TestMethod]
  public void BulkRead_PreservesNavigationSmallSheetsAndPreviouslyAcceptedTallCases()
  {
    Assert.IsTrue(ExcelSheetSnapshotService.UseBulkRead(1, 1602, 32, navigationOnly: true));
    Assert.IsTrue(ExcelSheetSnapshotService.UseBulkRead(1, 40, 32, navigationOnly: false));
    Assert.IsTrue(ExcelSheetSnapshotService.UseBulkRead(1, 60_000, 4, navigationOnly: false));
    Assert.IsFalse(ExcelSheetSnapshotService.UseBulkRead(1, 60_000, 5, navigationOnly: false));
  }

  private sealed class FormattedSheet
  {
    public int TransferredCells { get; private set; }

    [System.Runtime.CompilerServices.IndexerName("Range")]
    public Block this[string address]
    {
      get
      {
        var numbers = new object[1602, 2];
        numbers[2, 0] = numbers[2, 1] = 1;
        numbers[12, 1] = 2;
        var formulas = new object[1602, 2];
        formulas[12, 0] = "=\"\"";
        var header = new object[1, 30];
        header[0, 0] = "NEW";
        header[0, 15] = "OLD";
        var evidence = new object[10, 30];
        evidence[9, 29] = "=\"\"";
        return address switch
        {
          "A1:B1602" => new(this, numbers, formulas),
          "C2:AF2" => new(this, header, header),
          "C3:AF12" => new(this, new object[10, 30], evidence),
          _ => throw new InvalidOperationException(address),
        };
      }
    }

    public sealed class Block(FormattedSheet sheet, object[,] values, object[,] formulas)
    {
      public object[,] Value2 => Transfer(values);
      public object[,] Formula => Transfer(formulas);
      private object[,] Transfer(object[,] cells)
      {
        sheet.TransferredCells += cells.Length;
        return cells;
      }
    }
  }

  [TestMethod]
  public void ScopedOccupancy_KeepsEveryContentKindAcrossRangeBatches()
  {
    var worksheet = new WorksheetRows();
    var cells = ExcelSheetSnapshotService.ReadScopedOccupancy(worksheet,
      [(8336, 5)], [(8336, 6)], 3, 8336, 3, 32);

    CollectionAssert.AreEqual(new[] { "C3:AF8335", "C8336:AF8336" }, worksheet.ReadRanges.ToArray());
    CollectionAssert.AreEqual(new[]
    {
      new SnapshotCell(8335, 32, true, false, false, false),
      new SnapshotCell(8336, 4, true, false, false, false),
      new SnapshotCell(8336, 5, false, true, false, false),
      new SnapshotCell(8336, 6, false, false, true, false),
    }, cells.ToArray());
  }

  public sealed class WorksheetRows
  {
    public List<string> ReadRanges { get; } = [];

    [System.Runtime.CompilerServices.IndexerName("Range")]
    public RangeValues this[string address]
    {
      get
      {
        ReadRanges.Add(address);
        return address switch
        {
          "C3:AF8335" => new RangeValues(8333, 30, occupiedValue: true),
          "C8336:AF8336" => new RangeValues(1, 30, occupiedValue: false),
          _ => throw new InvalidOperationException($"Unexpected range: {address}"),
        };
      }
    }
  }

  public sealed class RangeValues(int rows, int columns, bool occupiedValue)
  {
    public Array Value2
    {
      get
      {
        var result = Array.CreateInstance(typeof(object), [rows, columns], [1, 1]);
        if (occupiedValue) result.SetValue("keep", rows, columns);
        return result;
      }
    }

    public Array Formula
    {
      get
      {
        var result = Array.CreateInstance(typeof(object), [rows, columns], [1, 1]);
        if (!occupiedValue) result.SetValue("=IF(TRUE,\"\",1)", 1, 2);
        return result;
      }
    }
  }

  [TestMethod]
  public void ResolveScopeRow_ReturnsOnlyUniqueNormalizedCase()
  {
    CaseAnchorSignal[] anchors =
    [
      new(3, true, true, false, "１", "１"),
      new(33, false, true, false, null, "2"),
      new(63, true, true, false, "2", "1"),
    ];

    Assert.AreEqual(33, ExcelSheetSnapshotService.ResolveScopeRow(anchors, "1-2"));
    Assert.IsNull(ExcelSheetSnapshotService.ResolveScopeRow(anchors, "invalid"));

    anchors = [.. anchors, new(93, true, true, false, "1", "2")];
    Assert.IsNull(ExcelSheetSnapshotService.ResolveScopeRow(anchors, "1-2"));
  }
}
