using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class ContentOccupancyAnalyzerTests
{
  [TestMethod]
  public void Analyze_DuplicateCellsAndClippedShapes_PreservePerSideKindCoverage()
  {
    var random = new Random(8577726);
    var analyzer = new ContentOccupancyAnalyzer();
    for (var sample = 0; sample < 250; sample++)
    {
      var bothSides = sample % 2 == 0;
      var layout = new EvidenceCaseLayout(3, 12, new(3, 5), bothSides ? new ColumnRange(6, 8) : null);
      var cells = Enumerable.Range(0, 55).Select(_ => new SnapshotCell(random.Next(1, 15),
        random.Next(1, 11), random.Next(2) == 0, random.Next(4) == 0, random.Next(4) == 0,
        random.Next(3) == 0)).ToArray();
      var shapes = Enumerable.Range(0, 20).Select(i =>
      {
        var row = random.Next(1, 15);
        var column = random.Next(1, 11);
        return new SnapshotShape($"shape{i}", row, row + random.Next(5),
          column, column + random.Next(5), random.Next(2) == 0);
      }).ToArray();
      var snapshot = new SheetSnapshot("B1", new(3, 3), 1, 18, 1, 15, false, false,
        new(3, 18, 18, 3, 8, [], [], [], []), cells, shapes, new Dictionary<int, double>(),
        new Dictionary<int, double>());
      var expected = new HashSet<(int Row, EvidenceSide? Side, ContentKind Kind)>();
      for (var row = 3; row <= 12; row++)
      {
        foreach (var cell in cells.Where(c => c.Row == row && c.IsOccupied &&
          c.Column >= 3 && c.Column <= (bothSides ? 8 : 5)))
          expected.Add((row, cell.Column <= 5 ? EvidenceSide.New : EvidenceSide.Old,
            cell.IntersectsMerge ? ContentKind.Merge : ContentKind.Cell));
        foreach (var shape in shapes.Where(s => s.StartRow <= row && s.EndRow >= row &&
          s.StartColumn <= (bothSides ? 8 : 5) && s.EndColumn >= 3))
        {
          EvidenceSide? side = shape.StartColumn >= 3 && shape.EndColumn <= 5 ? EvidenceSide.New
            : bothSides && shape.StartColumn >= 6 && shape.EndColumn <= 8 ? EvidenceSide.Old : null;
          expected.Add((row, side, shape.IsManagedImage ? ContentKind.ManagedImage : ContentKind.Shape));
        }
      }

      var actual = analyzer.Analyze(snapshot, layout);
      var points = actual.SelectMany(span => Enumerable.Range(span.StartRow, span.EndRow - span.StartRow + 1)
        .Select(row => (row, span.Side, span.Kind))).ToArray();
      Assert.HasCount(expected.Count, points, $"sample={sample}");
      Assert.IsTrue(expected.SetEquals(points), $"sample={sample}");
      foreach (var group in actual.GroupBy(span => (span.Side, span.Kind)))
      {
        var ordered = group.OrderBy(span => span.StartRow).ToArray();
        for (var i = 1; i < ordered.Length; i++)
          Assert.IsGreaterThan(ordered[i - 1].EndRow + 1, ordered[i].StartRow, $"sample={sample}");
      }
      CollectionAssert.AreEqual(actual.ToArray(), analyzer.Analyze(snapshot with
      {
        Cells = cells.Concat(cells).Reverse().ToArray(),
        Shapes = shapes.Concat(shapes).Reverse().ToArray(),
      }, layout).ToArray(), $"sample={sample}");
    }
  }

  [TestMethod]
  public void Analyze_NewOnly_ProtectsCrossingShapesAndIgnoresOutsideShapes()
  {
    var layout = new EvidenceCaseLayout(3, 52, new ColumnRange(3, 17), null);
    var snapshot = new SheetSnapshot("B1", new CellReference(3, 3), 1, 52, 1, 20, false, false,
      new SheetLayoutSignals(3, 52, 52, 3, 17, [], [], [], []),
      [new SnapshotCell(10, 5, true, false, false, false), new SnapshotCell(11, 18, true, false, false, false)],
      [new("inside", 20, 25, 4, 8, true), new("crossing", 30, 35, 16, 20, false), new("outside", 40, 45, 18, 20, false)],
      new Dictionary<int, double>(), new Dictionary<int, double>());
    var spans = new ContentOccupancyAnalyzer().Analyze(snapshot, layout);
    Assert.HasCount(3, spans);
    Assert.IsTrue(spans.Any(span => span.StartRow == 10 && span.Side == EvidenceSide.New));
    Assert.IsTrue(spans.Any(span => span.StartRow == 20 && span.Side == EvidenceSide.New));
    Assert.IsTrue(spans.Any(span => span.StartRow == 30 && span.Side is null));
  }
}
