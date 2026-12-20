using EvidenceCrafter.Core.Services;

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
