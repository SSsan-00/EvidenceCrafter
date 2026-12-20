using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class CaseSelectionPropertyTests
{
  private readonly ExcelAutomaticPlacementService service = new();
  private readonly AutomaticPlacementImage image = new("capture.png", new(120, 60));

  [TestMethod]
  public void Navigation_ExplicitCaseOverridesActiveRowAndMissingLabelStopsTheSearch()
  {
    var navigation = new ExcelCaseNavigationService();
    foreach (var both in new[] { false, true })
    foreach (var sameCase in new[] { false, true })
    foreach (var requested in new[] { EvidenceSide.New, EvidenceSide.Old })
    {
      var snapshot = Snapshot([new(6, true, true, false, "１", "01"),
        new(26, false, true, false, null, "２"), new(46, false, true, false, null, "3")], both);
      var blocks = navigation.AvailableBlocks(snapshot, requested, sameCase);
      var side = both ? requested : EvidenceSide.New;
      int Find(string? label, int activeRow = 50) =>
        ExcelCaseNavigationService.FindCurrentIndex(blocks, activeRow, label, side);

      var first = blocks[Find("1-01")];
      Assert.AreEqual((6, side), (first.Anchor.Row, first.Side));
      Assert.AreEqual(-1, Find("1-1"));
      Assert.AreEqual(-1, Find("1-4"));
      var middle = blocks[Find(null, 45)];
      Assert.AreEqual((26, side), (middle.Anchor.Row, middle.Side));
      Assert.AreEqual(0, Find(null, 1));
    }
  }

  [TestMethod]
  public void SplitNumbers_UseMinorRowsForNavigationPlacementAndDuplicateDetection()
  {
    foreach (var firstGap in new[] { 0, 1, 4 })
    foreach (var secondGap in new[] { 0, 1, 4 })
    foreach (var major in new[] { "2", " ２ ", "02" })
    foreach (var reverse in new[] { false, true })
    {
      var rows = new List<CaseAnchorSignal>
      {
        new(1, false, true, false, null, "9"), // No major yet.
        new(16, true, true, false, "Notes", "3"),
        new(26, true, true, false, " ", "２"),
      };
      AddCase(6, firstGap, "１");
      AddCase(46, secondGap, major);
      if (reverse) rows.Reverse();
      var snapshot = Snapshot(rows);
      var label = major == "02" ? "02-1" : "2-1";
      var expected = new[] { ("1-1", 6, 25), ("1-2", 26, 45), (label, 46, 65) };
      var blocks = new ExcelCaseNavigationService().AvailableBlocks(snapshot, EvidenceSide.New, false);
      CollectionAssert.AreEqual(expected, blocks.Select(b =>
        (ExcelAutomaticPlacementService.FormatCaseLabel(b.Anchor), b.Layout.StartRow, b.Layout.EndRow)).ToArray());
      foreach (var (number, start, end) in expected)
      {
        var result = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, [image], requestedCaseLabel: number);
        Assert.IsTrue(result.Succeeded, result.Message);
        Assert.AreEqual(start, result.AnalysisRow);
        Assert.AreEqual(end, result.LayoutAnalysis!.Layout!.EndRow);
      }

      var duplicate = Snapshot([.. rows, new(60, false, true, false, null, "１")]);
      Assert.IsEmpty(new ExcelCaseNavigationService().AvailableBlocks(duplicate, EvidenceSide.New, false));
      var rejected = service.AnalyzeSnapshot(duplicate, EvidenceSide.New, [image], requestedCaseLabel: label);
      Assert.IsFalse(rejected.Succeeded);
      StringAssert.Contains(rejected.Message, "46, 60");

      void AddCase(int minorRow, int gap, string value)
      {
        if (gap > 0) rows.Add(new(minorRow - gap, true, false, false, value, null));
        rows.Add(new(minorRow, gap == 0, true, false, gap == 0 ? value : null, "1"));
      }
    }
  }

  [TestMethod]
  public void OutsideCases_InvalidSideThrowsOnlyWhenTryingBothSidesOfASafeCase()
  {
    const EvidenceSide invalid = (EvidenceSide)99;
    var snapshot = Snapshot([new(6, true, true, false, "1", "1")]);
    Assert.ThrowsExactly<InvalidOperationException>(() =>
      service.AnalyzeSnapshot(snapshot, invalid, [image], sameCaseThenNext: true));
    var duplicate = Snapshot([new(6, true, true, false, "1", "1"), new(26, true, true, false, "1", "1")]);
    Assert.IsFalse(service.AnalyzeSnapshot(duplicate, invalid, [image], sameCaseThenNext: true).Succeeded);

    foreach (var (both, sameCase) in new[] { (true, false), (false, true), (false, false) })
    {
      var result = service.AnalyzeSnapshot(Snapshot(snapshot.LayoutSignals.Anchors, both), invalid, [image],
        sameCaseThenNext: sameCase);
      Assert.IsTrue(result.Succeeded, result.Message);
      Assert.AreEqual(EvidenceSide.New, result.ResolvedSide);
    }
  }

  [TestMethod]
  public void OutsideCases_FirstFreeSideMatchesIndependentRectangleSearch()
  {
    var random = new Random(12020);
    int[] edges = [1, 3, 4, 17, 18, 19, 32, 33];
    foreach (var both in new[] { false, true })
    foreach (var sameCase in new[] { false, true })
    foreach (var side in new[] { EvidenceSide.New, EvidenceSide.Old })
    for (var sample = 0; sample < 100; sample++)
    {
      var shapes = Enumerable.Range(0, sample % 12).Select(i =>
      {
        int Edge() => edges[random.Next(edges.Length)];
        var x = Edge();
        var y = Edge();
        var row = random.Next(1, 66);
        return new SnapshotShape($"s{i}", row, row + random.Next(40), Math.Min(x, y), Math.Max(x, y), i % 2 == 0);
      }).ToArray();
      var snapshot = Snapshot([new(6, true, true, false, "1", "1"), new(26, false, true, false, null, "2"),
        new(46, false, true, false, null, "3")], both) with { Shapes = shapes };
      EvidenceSide[] sides = !both ? [EvidenceSide.New] : !sameCase ? [side] :
        [side, side == EvidenceSide.New ? EvidenceSide.Old : EvidenceSide.New];
      var expected = (from row in new[] { 6, 26, 46 }
                      from candidate in sides
                      let left = candidate == EvidenceSide.New ? 4 : 19
                      let right = both && candidate == EvidenceSide.New ? 17 : 32
                      where !shapes.Any(s => s.StartRow <= row + 19 && s.EndRow >= row + 1 &&
                        s.StartColumn <= right && s.EndColumn >= left)
                      select (row, candidate)).FirstOrDefault();
      var result = service.AnalyzeSnapshot(snapshot, side, [image], sameCaseThenNext: sameCase);
      var context = $"both={both}, sameCase={sameCase}, side={side}, sample={sample}: {result.Message}";
      Assert.AreEqual(expected.row != 0, result.Succeeded, context);
      if (result.Succeeded) Assert.AreEqual(expected, (result.AnalysisRow, result.ResolvedSide), context);
      else StringAssert.Contains(result.Message, "未配置", context);
    }
  }

  [TestMethod]
  public void PairedReanalysis_TracksNamedImageAndUsesFreshAbsoluteTopAfterReordering()
  {
    const double rowHeight = 409.5;
    var snapshot = Snapshot([new(6, true, true, false, "1", "1")]) with
    {
      RowHeights = Enumerable.Range(6, 60).ToDictionary(row => row, _ => rowHeight),
    };
    foreach (var side in new[] { EvidenceSide.New, EvidenceSide.Old })
    foreach (var preserve in new[] { false, true })
    foreach (var offset in new[] { -2.5, -0.5, 0, 7.5, 9.5, 405 })
    {
      var column = side == EvidenceSide.New ? 19 : 4;
      SnapshotShape Reference(string name, int row, double delta) =>
        new(name, row, row + (delta + image.Dimensions.HeightPoints > rowHeight ? 1 : 0), column, column + 6, true)
        {
          TopPoints = (row - 1) * rowHeight + delta, VerticalOffsetPoints = delta,
          WidthPoints = 120, HeightPoints = 60, SourceDimensions = image.Dimensions,
        };
      var other = Reference("other", 18, 2);
      var first = service.AnalyzeSnapshot(snapshot with { Shapes = [other, Reference("match", 8, 2)] },
        side, [image with { PreserveReferenceSize = preserve }], requestedCaseLabel: "1-1");
      Assert.IsTrue(first.Succeeded, first.Message);
      var retained = first.Steps.Single().Image;
      Assert.AreEqual("match", retained.ReferenceShapeName);
      var moved = Reference("match", 30, offset);
      var replay = service.AnalyzeSnapshot(snapshot with { Shapes = [moved, other] },
        side, [retained], requestedCaseLabel: "1-1");
      Assert.IsTrue(replay.Succeeded, replay.Message);
      var step = replay.Steps.Single();
      Assert.AreEqual("match", step.Pair!.ShapeName);
      Assert.AreEqual(moved.TopPoints, step.Pair.TargetTopPoints);
      Assert.AreEqual(moved.StartRow, step.Plan.StartRow);
      Assert.AreEqual(Math.Max(0, offset), step.Plan.VerticalOffsetPoints);
      Assert.AreEqual(moved.EndRow, step.Plan.EndRow);
      Assert.IsEmpty(step.Plan.Insertions);
    }
  }

  [TestMethod]
  public void Backfill_TailExpansionLeavesLastContentInPlaceAndMovesNextAnchorOnce()
  {
    foreach (var end in new[] { 16, 26, 40 })
    foreach (var side in new[] { EvidenceSide.New, EvidenceSide.Old })
    foreach (var column in new[] { 4, 19 })
    {
      var marker = new SnapshotCell(end, column, true, false, false, false);
      AutomaticPlacementAnalysisResult Analyze(int nextRow) =>
        service.AnalyzeSnapshot(Snapshot([new(6, true, true, false, "1", "1"),
          new(nextRow, false, true, false, null, "2")]) with { Cells = [marker] },
          side, [image], requestedCaseLabel: "1-1");

      var before = Analyze(end + 1);
      Assert.IsTrue(before.Succeeded, before.Message);
      var layout = before.LayoutAnalysis!.Layout!;
      var plan = before.Steps.Single().Plan;
      var tail = plan.Insertions.Single();
      var applied = ExcelAutomaticPlacementService.ResolveAppliedInsertion(
        layout.EndRow, tail, layout.CanDeleteTrailingRows);
      Assert.AreEqual(end + 1, applied.AtRow);
      Assert.AreEqual(Math.Max(end, plan.EndRow) + 4 - end, applied.Count);

      // Only the next anchor shifts. Moving the marker too would require another expansion.
      var after = Analyze(end + 1 + applied.Count);
      Assert.IsTrue(after.Succeeded, after.Message);
      Assert.IsEmpty(after.Steps.Single().Plan.Insertions);
      Assert.AreEqual(plan.StartRow, after.Steps.Single().Plan.StartRow);

      var final = ExcelAutomaticPlacementService.ResolveAppliedInsertion(end, tail, hasNextCase: false);
      Assert.AreEqual(end, final.AtRow);
      var gap = tail with { AtRow = end - 1 };
      Assert.AreEqual(gap, ExcelAutomaticPlacementService.ResolveAppliedInsertion(end, gap, hasNextCase: false));
    }
  }

  private static SheetSnapshot Snapshot(IReadOnlyList<CaseAnchorSignal> anchors, bool both = true) =>
    new("Evidence", new(1, 1), 1, 65, 1, 32, false, false,
      new(1, 65, 65, 3, 32, anchors, [], [], both ? [18] : []) { NewHeaderColumns = [3] },
      [], [], Enumerable.Range(6, 60).ToDictionary(i => i, _ => 15d),
      Enumerable.Range(3, 30).ToDictionary(i => i, _ => 20d));
}
