using System.Globalization;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

public sealed partial class ExcelSessionCatalogIntegrationTests
{
  private static void VerifyLargeUsedRangePlacement(object workbook, WorkbookIdentity identity, string imagePath)
  {
    const string sheetName = "LargeUsedRange";
    var sheets = GetRequiredProperty(workbook, "Worksheets");
    object? sheet = null;
    object? extent = null;
    object? formula = null;
    object? merge = null;
    try
    {
      sheet = InvokeMethod(sheets, "Add")!;
      SetProperty(sheet, "Name", sheetName);
      extent = GetRequiredProperty(sheet, "Range", "A1:AF10000");
      SetProperty(extent, "NumberFormat", "0.00");
      SetCellValue(sheet, 2, 3, "NEW");
      SetCellValue(sheet, 2, 18, "OLD");
      SetCellValue(sheet, 3, 1, 1);
      SetCellValue(sheet, 3, 2, 1);
      SetCellValue(sheet, 33, 2, 2);
      formula = GetRequiredProperty(sheet, "Range", "D5");
      SetProperty(formula, "Formula", "=IF(TRUE,\"\",1)");

      var snapshots = new ExcelSheetSnapshotService();
      var captured = snapshots.Capture(identity, sheetName, scopeCaseLabel: "1-1");
      Assert.IsTrue(captured.Succeeded, captured.Message);
      Assert.IsNotNull(captured.Snapshot);
      Assert.IsGreaterThan(250_000L, (long)captured.Snapshot.RawUsedLastRow * captured.Snapshot.RawUsedLastColumn);
      Assert.IsTrue(captured.Snapshot.Cells.Any(cell => cell.Row == 5 && cell.Column == 4 && cell.HasValueOrFormula),
        "A formula returning an empty string must still block placement.");
      Assert.IsTrue(snapshots.CaptureForNavigation(identity, sheetName, includeShapes: false).Succeeded);

      var automatic = new ExcelAutomaticPlacementService();
      var placed = automatic.PlaceImages(identity, sheetName, EvidenceSide.New,
        [new AutomaticPlacementImage(imagePath, new ImageDimensions(120, 30))], requestedCaseLabel: "1-1");
      Assert.IsTrue(placed.Succeeded, placed.Message);
      Assert.IsGreaterThan(5, placed.PlacedImages[0].FocusCell.Row);
      Assert.IsEmpty(placed.AppliedInsertions);
      Assert.AreEqual("=IF(TRUE,\"\",1)", Convert.ToString(GetRequiredProperty(formula, "Formula"), CultureInfo.InvariantCulture));

      // The merge check is still sheet-wide, even outside the Case that was read.
      merge = GetRequiredProperty(sheet, "Range", "C9000:D9000");
      _ = InvokeMethod(merge, "Merge");
      var blocked = snapshots.Capture(identity, sheetName, scopeCaseLabel: "1-1");
      Assert.IsFalse(blocked.Succeeded);
      StringAssert.Contains(blocked.Message, "結合セル");
    }
    finally
    {
      Release(merge);
      Release(formula);
      Release(extent);
      if (sheet is not null) _ = InvokeMethod(sheet, "Delete");
      Release(sheet);
      Release(sheets);
    }
  }
}
