using System.Diagnostics;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;

var occupancy = new ContentOccupancyAnalyzer();
var planner = new PlacementPlanner(new ImageSizingService());
var heights = new Dictionary<int, double>();
foreach (var (rows, repetitions) in new[] { (30, 500), (5000, 6) })
{
  var layout = new EvidenceCaseLayout(3, rows + 2, new(3, 17), new(18, 32));
  var cells = (from row in Enumerable.Range(3, rows)
               from column in Enumerable.Range(3, 30)
               select new SnapshotCell(row, column, true, false, false, false)).ToArray();
  var spans = (from row in Enumerable.Range(3, rows)
               select new ContentSpan(row % 3 == 0 ? null : EvidenceSide.New, row, row,
                 row % 5 == 0 ? ContentKind.Shape : ContentKind.Cell)).Reverse().ToArray();
  var snapshot = new SheetSnapshot("Bench", new(3, 3), 1, rows + 2, 1, 32, false, false,
    new(3, rows + 2, rows + 2, 3, 32, [], [], [], []), cells, [], heights, heights);
  var request = new PlacementRequest(layout, EvidenceSide.New, new(100, 55), 150, 3, false, spans, heights);
  Measure($"occupancy/{rows}x30", repetitions, () =>
  {
    var result = occupancy.Analyze(snapshot, layout);
    return result.Count * 31 + result[^1].EndRow;
  });
  var sparse = snapshot with { Cells = cells.Where(cell => cell.Column == 3 && cell.Row % 5 == 0).ToArray() };
  Measure($"occupancy/{rows}-sparse", repetitions, () =>
  {
    var result = occupancy.Analyze(sparse, layout);
    return result.Count * 31 + result[^1].EndRow;
  });
  Measure($"tail/{rows}", repetitions, () =>
  {
    var result = planner.Plan(request);
    return result.StartRow * 31 + result.Insertions.Sum(item => item.Count);
  });
}

var layoutAnalyzer = new CaseLayoutAnalyzer();
foreach (var (count, repetitions) in new[] { (30, 500), (5000, 6) })
{
  var anchors = Enumerable.Range(1, count)
    .Select(i => new CaseAnchorSignal(i * 3, true, true, false, "1", i.ToString())).ToArray();
  var signals = new SheetLayoutSignals(count * 3, count * 3 + 2, count * 3 + 2, 3, 32,
    anchors, [], [], [18]) { NewHeaderColumns = [3] };
  Measure($"layout/{count}", repetitions, () =>
  {
    var result = layoutAnalyzer.Analyze(signals);
    return result.Layout!.StartRow * 31 + result.Layout.EndRow;
  });
}

static void Measure(string name, int repetitions, Func<int> measure)
{
  for (var i = 0; i < 12; i++) _ = measure();
  var samples = new List<double>();
  long allocation = 0, checksum = 0;
  for (var sample = 0; sample < 21; sample++)
  {
    var start = Stopwatch.GetTimestamp();
    var before = GC.GetAllocatedBytesForCurrentThread();
    for (var i = 0; i < repetitions; i++) checksum += measure();
    allocation += GC.GetAllocatedBytesForCurrentThread() - before;
    samples.Add(Stopwatch.GetElapsedTime(start).TotalMilliseconds / repetitions);
  }
  samples.Sort();
  Console.WriteLine(FormattableString.Invariant(
    $"{name}: median={samples[10]:F4} ms p95={samples[19]:F4} ms alloc={allocation / (21 * repetitions)} B checksum={checksum}"));
}
