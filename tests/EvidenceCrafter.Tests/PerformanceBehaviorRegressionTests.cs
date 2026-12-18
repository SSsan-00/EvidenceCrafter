using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class PerformanceBehaviorRegressionTests
{
  [TestMethod]
  public void Occupancy_MatchesOriginalOrderingAndIntervalsAcrossWorkloads()
  {
    var random = new Random(74123);
    var layout = new EvidenceCaseLayout(3, 102, new(3, 17), new(18, 32));
    foreach (var count in new[] { 0, 8, 200, 3000 })
    {
      var cells = Enumerable.Range(0, count).Select(_ => new SnapshotCell(random.Next(1, 105),
        random.Next(1, 35), random.Next(4) != 0, random.Next(3) == 0, random.Next(3) == 0,
        random.Next(4) == 0)).ToArray();
      var shapes = Enumerable.Range(0, count / 20).Select(i =>
      {
        var row = random.Next(1, 105); var column = random.Next(1, 35);
        return new SnapshotShape($"s{i}", row, row + random.Next(8), column,
          column + random.Next(8), random.Next(2) == 0);
      }).ToArray();
      var snapshot = new SheetSnapshot("Bench", new(3, 3), 1, 110, 1, 40, false, false,
        new(3, 110, 110, 3, 32, [], [], [], []), cells, shapes,
        new Dictionary<int, double>(), new Dictionary<int, double>());
      var expected = OriginalOccupancy(snapshot, layout);
      var analyzer = new ContentOccupancyAnalyzer();
      for (var repetition = 0; repetition < 3; repetition++)
        CollectionAssert.AreEqual(expected, analyzer.Analyze(snapshot, layout).ToArray(), $"count={count}");
    }
  }

  [TestMethod]
  public void Occupancy_KeepsOriginalTieOrderEvenWithAnInvertedSourceSpan()
  {
    var layout = new EvidenceCaseLayout(3, 102, new(3, 17), null);
    var shapes = Enumerable.Range(0, 48)
      .Select(i => new SnapshotShape($"s{i}", 10, i % 3 == 0 ? 8 : 11, 3, 4, false)).ToArray();
    var snapshot = new SheetSnapshot("Bench", new(3, 3), 1, 110, 1, 17, false, false,
      new(3, 110, 110, 3, 17, [], [], [], []), [], shapes,
      new Dictionary<int, double>(), new Dictionary<int, double>());
    CollectionAssert.AreEqual(OriginalOccupancy(snapshot, layout),
      new ContentOccupancyAnalyzer().Analyze(snapshot, layout).ToArray());
  }

  [TestMethod]
  public void Layout_DuplicateDiagnosticUsesFirstGroupAndIncludesAllRows()
  {
    var anchors = new[] {
      new CaseAnchorSignal(3, true, true, false, "1", "1"),
      new CaseAnchorSignal(6, true, true, false, "1", "2"),
      new CaseAnchorSignal(9, true, true, false, "1", "2"),
      new CaseAnchorSignal(12, true, true, false, "1", "1"),
      new CaseAnchorSignal(15, true, true, false, "1", "1") };
    var signals = new SheetLayoutSignals(15, 20, 20, 3, 32, anchors, [], [], [18]) { NewHeaderColumns = [3] };
    var result = new CaseLayoutAnalyzer().Analyze(signals);
    Assert.IsFalse(result.IsSafe);
    CollectionAssert.AreEqual(new[] { "Case '1-1' is duplicated at rows 3, 12, 15." }, result.Reasons.ToArray());
  }

  private static ContentSpan[] OriginalOccupancy(SheetSnapshot snapshot, EvidenceCaseLayout layout)
  {
    EvidenceSide? Side(int first, int last) => first >= layout.NewRegion.FirstColumn && last <= layout.NewRegion.LastColumn
      ? EvidenceSide.New : layout.OldRegion is { } old && first >= old.FirstColumn && last <= old.LastColumn
        ? EvidenceSide.Old : null;
    var spans = new List<ContentSpan>();
    foreach (var cell in snapshot.Cells)
      if (cell.IsOccupied && cell.Row >= layout.StartRow && cell.Row <= layout.EndRow && Side(cell.Column, cell.Column) is { } side)
        spans.Add(new(side, cell.Row, cell.Row, cell.IntersectsMerge ? ContentKind.Merge : ContentKind.Cell));
    foreach (var shape in snapshot.Shapes)
      if (shape.EndRow >= layout.StartRow && shape.StartRow <= layout.EndRow &&
          shape.EndColumn >= layout.NewRegion.FirstColumn && shape.StartColumn <= layout.LastEvidenceColumn)
        spans.Add(new(Side(shape.StartColumn, shape.EndColumn), Math.Max(shape.StartRow, layout.StartRow),
          Math.Min(shape.EndRow, layout.EndRow), shape.IsManagedImage ? ContentKind.ManagedImage : ContentKind.Shape));
    var merged = new List<ContentSpan>();
    foreach (var group in spans.OrderBy(s => s.Side).ThenBy(s => s.Kind).ThenBy(s => s.StartRow).GroupBy(s => (s.Side, s.Kind)))
    {
      ContentSpan? current = null;
      foreach (var span in group)
      {
        if (current is null || (long)span.StartRow > current.EndRow + 1L)
        {
          if (current is not null) merged.Add(current);
          current = span;
        }
        else if (span.EndRow > current.EndRow) current = current with { EndRow = span.EndRow };
      }
      if (current is not null) merged.Add(current);
    }
    return merged.OrderBy(s => s.StartRow).ThenBy(s => s.EndRow).ToArray();
  }
}
