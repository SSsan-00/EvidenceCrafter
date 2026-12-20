using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class PlacementInvariantTests
{
  private static readonly EvidenceCaseLayout Layout = new(3, 52, new(3, 17), new(18, 32));
  private readonly PlacementPlanner planner = new(new ImageSizingService());

  [TestMethod]
  public void TailPlacement_PreservesReservedImageBandAndUsesOnlyRelevantSides()
  {
    var sides = new EvidenceSide?[] { null, EvidenceSide.New, EvidenceSide.Old };
    foreach (var side in sides)
    foreach (var kind in Enum.GetValues<ContentKind>())
    foreach (var endRow in Enumerable.Range(8, 8))
    foreach (var gap in new[] { 2, 3, 5 })
    {
      ContentSpan[] spans = [new(side, endRow, endRow, kind), new(EvidenceSide.New, 7, 10, ContentKind.Shape)];
      var bandEnd = 10 + gap;
      // Oracle simulates the existing image's reserve: content inside it can
      // share that reserve; content below it starts a fresh clearance band.
      var expected = side == EvidenceSide.Old || endRow <= bandEnd ? bandEnd + 1 : endRow + gap + 1;
      if (side != EvidenceSide.Old && kind is ContentKind.Shape or ContentKind.ManagedImage)
        expected = Math.Max(10, endRow) + gap + 1;
      var request = Request(spans) with { ImageGapRows = gap };
      Assert.AreEqual(expected, planner.Plan(request).StartRow, $"{side}/{kind}/{endRow}/{gap}");
      Assert.AreEqual(expected, planner.Plan(request with { Contents = spans.Reverse().ToArray() }).StartRow);
    }
  }

  [TestMethod]
  public void GapPlacement_UsesEarliestConflictAndSmallestSafeShift()
  {
    foreach (var cellRow in Enumerable.Range(11, 8))
    foreach (var shapeRow in Enumerable.Range(11, 8))
    foreach (var gap in new[] { 2, 3, 5 })
    {
      ContentSpan[] spans =
      [
        new(null, shapeRow, shapeRow, ContentKind.Shape),
        new(EvidenceSide.Old, 11, 11, ContentKind.ManagedImage),
        new(EvidenceSide.New, cellRow, cellRow, ContentKind.Cell),
      ];
      var request = Request(spans) with { PreferActiveGap = true, ImageGapRows = gap };
      var plan = planner.Plan(request);
      Assert.AreEqual(PlacementMode.Gap, plan.Mode);
      Assert.AreEqual(10, plan.StartRow);
      var end = plan.EndRow;
      if (cellRow > end && shapeRow > end + gap)
      {
        Assert.IsEmpty(plan.Insertions);
      }
      else
      {
        // Brute-force the latest possible anchor and smallest safe shift.
        var expected = (from anchor in Enumerable.Range(11, 8).Reverse()
                        from shift in Enumerable.Range(1, 16)
                        where cellRow + (cellRow >= anchor ? shift : 0) > end &&
                          shapeRow + (shapeRow >= anchor ? shift : 0) > end + gap
                        select (anchor, shift)).First();
        var insertion = plan.Insertions.Single();
        Assert.AreEqual(expected.anchor, insertion.AtRow);
        Assert.AreEqual(expected.shift, insertion.Count);
      }

      CollectionAssert.AreEqual(plan.Insertions.ToArray(),
        planner.Plan(request with { Contents = spans.Reverse().ToArray() }).Insertions.ToArray());
    }
  }

  [TestMethod]
  public void GapPlacement_MovesOppositeSideEndBeforeComputingRequiredTail()
  {
    ContentSpan[] spans =
    [
      new(EvidenceSide.New, 12, 12, ContentKind.Shape),
      new(EvidenceSide.Old, 50, 51, ContentKind.Cell),
    ];
    var plan = planner.Plan(Request(spans) with { PreferActiveGap = true });
    Assert.AreEqual(13, plan.EndRow);
    CollectionAssert.AreEqual(new[] { (12, 4), (57, 3) },
      plan.Insertions.Select(insertion => (insertion.AtRow, insertion.Count)).ToArray());
  }

  [TestMethod]
  public void PlacementDoesNotInsertThroughAnExistingOppositeSidePicture()
  {
    foreach (var kind in new[] { ContentKind.ManagedImage, ContentKind.Shape })
    foreach (var blockedRow in Enumerable.Range(11, 3))
    foreach (var pictureStart in Enumerable.Range(8, 3))
    foreach (var pictureEnd in Enumerable.Range(blockedRow, 4))
    {
      ContentSpan[] contents =
      [
        new(EvidenceSide.New, blockedRow, blockedRow, ContentKind.Cell),
        new(EvidenceSide.Old, pictureStart, pictureEnd, kind),
      ];
      var request = Request(contents);
      foreach (var variant in new[]
      {
        request with { PreferActiveGap = true },
        request with { PreferredStartRow = 10 },
      })
      {
        var plan = planner.Plan(variant);
        Assert.AreEqual(PlacementMode.Tail, plan.Mode, $"{kind}/{blockedRow}/{pictureStart}/{pictureEnd}");
        Assert.IsTrue(plan.Insertions.All(i => i.AtRow <= pictureStart || i.AtRow > pictureEnd));
      }
    }
  }


  private static PlacementRequest Request(ContentSpan[] contents) =>
    new(Layout, EvidenceSide.New, new(100, 48), 150, 10, false, contents, new Dictionary<int, double>());
}
