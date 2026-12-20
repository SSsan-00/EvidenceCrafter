using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class PlacementGeometryPropertyTests
{
  [TestMethod]
  public void RoundedGeometry_MatchesIntegerTenthsOracle()
  {
    // The inputs are exact tenths in the specification, not rounding midpoint inputs.
    // Exercise both orders: Matches is symmetric, while Exceeds is directional.
    for (var expected = -30; expected <= 30; expected++)
    for (var actual = -30; actual <= 30; actual++)
    {
      var delta = actual - expected;
      Assert.AreEqual(Math.Abs(delta) <= 10, PlacementGeometryComparison.Matches(expected / 10d, actual / 10d));
      Assert.AreEqual(delta > 10, PlacementGeometryComparison.Exceeds(actual / 10d, expected / 10d));
    }
  }

  [TestMethod]
  public void RoundedGeometry_ToleranceIsNotTransitive()
  {
    Assert.IsTrue(PlacementGeometryComparison.Matches(10, 11));
    Assert.IsTrue(PlacementGeometryComparison.Matches(11, 12));
    Assert.IsFalse(PlacementGeometryComparison.Matches(10, 12));
  }

  [TestMethod]
  public void HistoryTarget_RejectsEditsWithinTheMorePermissivePlacementTolerance()
  {
    var metadata = new ManagedShapeMetadata(1, EvidenceSide.New, new(5, 4));
    var original = new ManagedShapeTarget($"EST_IMG_{1:X32}", "Evidence", metadata.Serialize(),
      metadata, metadata.AnchorCell, 64, 128, 120, 60);
    bool Unchanged(ManagedShapeTarget current) => ExcelManagedShapeService.TargetUnchanged(original, current);

    // Binary fractions keep the test independent of rounding when adding to a large coordinate.
    foreach (var delta in new[] { -1d, -0.0625, -0.03125, 0, 0.03125, 0.0625, 1d })
    {
      Assert.IsTrue(PlacementGeometryComparison.Matches(original.WidthPoints, original.WidthPoints + delta));
      ManagedShapeTarget[] edits =
      [
        original with { LeftPoints = original.LeftPoints + delta },
        original with { TopPoints = original.TopPoints + delta },
        original with { WidthPoints = original.WidthPoints + delta },
        original with { HeightPoints = original.HeightPoints + delta },
        original with { Rotation = delta },
        original with { CropLeft = delta },
        original with { CropTop = delta },
        original with { CropRight = delta },
        original with { CropBottom = delta },
      ];
      foreach (var edit in edits)
        Assert.AreEqual(Math.Abs(delta) <= 0.05, Unchanged(edit), edit.ToString());
    }

    Assert.IsTrue(Unchanged(original with { CropTop = 0.05 }));
    Assert.IsFalse(Unchanged(original with { CropTop = Math.BitIncrement(0.05) }));
    Assert.IsFalse(Unchanged(original with { TopLeftCell = new(6, 4) }));
    Assert.IsFalse(Unchanged(original with { WorksheetName = "evidence" }));
    Assert.IsFalse(Unchanged(original with { ShapeName = original.ShapeName.ToLowerInvariant() }));
    Assert.IsFalse(Unchanged(original with { AlternativeText = original.AlternativeText + " " }));
  }

  [TestMethod]
  public void VerticalOffset_ClampsOnlyThePermittedNegativeInterval()
  {
    for (var hundredths = -125; hundredths <= 125; hundredths++)
    {
      var offset = hundredths / 100d;
      if (hundredths < -100)
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => PlacementPlanner.NormalizeVerticalOffset(offset));
      else
        Assert.AreEqual(hundredths < 0 ? 0d : offset, PlacementPlanner.NormalizeVerticalOffset(offset));
    }
  }
}
