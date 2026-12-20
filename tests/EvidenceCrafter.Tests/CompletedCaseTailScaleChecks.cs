using System.Globalization;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

public sealed partial class ExcelSessionCatalogIntegrationTests
{
  [TestMethod]
  [TestCategory("ExcelIntegration")]
  public void CompletedCaseTail_RechecksLargeDrawingCollectionAfterBackup()
  {
    RunSupervisedScenario(Scenario.SameSidePerformance, (sheet, identity, _) =>
    {
      SetRangeProperty(sheet, "A1:AF120", "NumberFormat", "0.00");
      SetRangeProperty(sheet, "A1:AF120", "RowHeight", 15);
      SetCellValue(sheet, 2, 3, "NEW");
      SetCellValue(sheet, 2, 18, "OLD");
      SetCellValue(sheet, 3, 1, 1);
      SetCellValue(sheet, 3, 2, 1);
      SetCellValue(sheet, 35, 1, 1);
      SetCellValue(sheet, 35, 2, 2);
      SetCellValue(sheet, 37, 8, "keep next CASE");
      var shapes = GetRequiredProperty(sheet, "Shapes");
      object? moving = null;
      var previousStage = ExcelRowMutationService.StageReached;
      var previousBounds = ExcelRowMutationService.ShapeBoundsReadObserved;
      try
      {
        foreach (var (side, column) in new[] { (EvidenceSide.New, 4), (EvidenceSide.Old, 19) })
        {
          var cell = GetRequiredProperty(sheet, "Cells", 5, column);
          try
          {
            var left = Convert.ToSingle(GetRequiredProperty(cell, "Left"), CultureInfo.InvariantCulture);
            var shape = InvokeMethod(shapes, "AddShape", 1, left + 1, 61f, 10f, 8f)!;
            try
            {
              SetProperty(shape, "Name", $"EST_IMG_{column:X32}");
              SetProperty(shape, "AlternativeText", new ManagedShapeMetadata(1, side, new CellReference(5, column)).Serialize());
            }
            finally { Release(shape); }
          }
          finally { Release(cell); }
        }
        for (var index = 0; index < 200; index++)
        {
          var shape = InvokeMethod(shapes, "AddShape", 1, 85f, 750f + index * 15, 10f, 8f)!;
          if (index == 0) moving = shape;
          else Release(shape);
        }

        var scans = new List<int>();
        ExcelRowMutationService.ShapeBoundsReadObserved = (top, _) => scans.Add(top);
        var moved = false;
        ExcelRowMutationService.StageReached = stage =>
        {
          if (stage != "Rows.FinalSafety") return;
          SetProperty(moving!, "Top", 15f * 19 + 1);
          moved = true;
        };

        var cleanup = new ExcelCaseMaintenanceService().TrimCompletedCaseTail(identity, "OtherTarget", 5);
        Assert.IsTrue(moved, "Automatic trim must reach the post-backup verification.");
        Assert.IsTrue(cleanup.Succeeded && !cleanup.Changed, cleanup.Message);
        Assert.IsFalse(cleanup.MutationMayHaveOccurred);
        Assert.IsNull(cleanup.DeletionSnapshot);
        CollectionAssert.AreEqual(new[] { 202, 202 }, scans.ToArray(), "Both live scans must read every shape.");

        var marker = GetRequiredProperty(sheet, "Cells", 37, 8);
        try { Assert.AreEqual("keep next CASE", GetRequiredProperty(marker, "Value2")); }
        finally { Release(marker); }
      }
      finally
      {
        ExcelRowMutationService.StageReached = previousStage;
        ExcelRowMutationService.ShapeBoundsReadObserved = previousBounds;
        Release(moving);
        Release(shapes);
      }
    });
  }
  [TestMethod]
  [TestCategory("ExcelIntegration")]
  public void ShapeCoverage_TallOverlapsAndShortBandsMatchLiveExcelRows()
  {
    RunSupervisedScenario(Scenario.SameSidePerformance, (sheet, _, _) =>
    {
      SetRangeProperty(sheet, "A1:AF120", "RowHeight", 15);
      var shapes = GetRequiredProperty(sheet, "Shapes");
      try
      {
        foreach (var (start, end) in new[] { (12, 55), (4, 47), (58, 59), (82, 84) })
        {
          var shape = InvokeMethod(shapes, "AddShape", 1, 85f, (start - 1) * 15f + 1f,
            10f, (end - start + 1) * 15f - 2f)!;
          Release(shape);
        }
        var protectedRows = ExcelRowMutationService.ReadRowsWithShapesCore(sheet, 6, 60, null, null, allowEnumeration: false);
        Assert.IsTrue(protectedRows.SetEquals(Enumerable.Range(6, 50).Concat([58, 59])));
      }
      finally { Release(shapes); }
    });
  }

}
