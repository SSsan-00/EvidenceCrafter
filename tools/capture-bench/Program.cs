using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

var service = new ExcelAutomaticPlacementService();
if (args.Contains("--confirm"))
{
  // Explicit CASE after preview. Only the target CASE supplies shape geometry and measured rows.
  foreach (var (cases, count, mixed) in new[] { (10, 2, false), (500, 2, false), (5000, 2, false),
    (1, 6, false), (1, 100, false), (1, 1000, false), (1, 1000, true) })
  {
    var anchors = Enumerable.Range(1, cases).Select(i =>
      new CaseAnchorSignal(3 + (i - 1) * 20, true, true, false, "1", i.ToString())).ToArray();
    var start = anchors[^1].Row;
    var end = cases == 1 ? 7 * count + 6 : start + 19;
    var shapes = Enumerable.Range(0, count).Reverse().Select(i =>
    {
      var row = cases == 1 ? 5 + 7 * i : start + 2;
      var column = cases == 1 || i == 0 ? 4 : 19;
      return new SnapshotShape($"EST_IMG_{i:X32}", row, row + 4, column, column + 6, true)
      {
        TopPoints = row * 15 + 2, WidthPoints = 120, HeightPoints = 60, SourceDimensions = new(120, 60),
      };
    }).ToArray();
    var snapshot = new SheetSnapshot("Bench", new(1, 1), 1, end, 1, 32, false, false,
      new(1, end, end, 3, 32, anchors, [], [], [18]) { NewHeaderColumns = [3] }, [], shapes,
      Enumerable.Range(start, end - start + 1).ToDictionary(i => i, i => mixed ? 14.25 + i % 4 : 15d),
      Enumerable.Range(3, 30).ToDictionary(i => i, _ => 20d)) { ShapeScope = cases == 1 ? null : (start, end) };
    AutomaticPlacementImage[] incoming = [new("capture.png", new(120, 80))];
    var label = $"1-{cases}";
    AutomaticPlacementAnalysisResult Analyze() =>
      service.AnalyzeSnapshot(snapshot, EvidenceSide.New, incoming, requestedCaseLabel: label, sameCaseThenNext: true);
    var result = Analyze();
    if (!result.Succeeded || result.CaseLabel != label || result.AnalysisRow != start)
      throw new InvalidOperationException(result.Message);
    Measure($"confirm/{cases}/{count}/{(mixed ? "mixed" : "uniform")}", Analyze, result,
      Math.Max(cases, count) switch { < 20 => 50, < 500 => 10, <= 1000 => 3, _ => 1 });
  }
  return;
}
if (args.Contains("--first-free"))
{
  foreach (var count in new[] { 10, 500, 2500, 5000 })
  foreach (var free in new[] { 1, count })
  {
    // Selection above the CASEs, one NEW/OLD pair per completed CASE, in reverse drawing order.
    var anchors = Enumerable.Range(1, count).Select(i =>
      new CaseAnchorSignal(3 + (i - 1) * 20, true, true, false, "1", i.ToString())).ToArray();
    var shapes = anchors.Reverse().Where(a => a != anchors[free - 1]).SelectMany(a =>
      new[] { 19, 4 }.Select(column => new SnapshotShape($"capture-{a.Row}-{column}",
        a.Row + 2, a.Row + 6, column, column + 6, true)
      {
        TopPoints = (a.Row + 1) * 15 + 2, WidthPoints = 120, HeightPoints = 60, SourceDimensions = new(120, 60),
      })).ToArray();
    var end = anchors[^1].Row + 19;
    var snapshot = new SheetSnapshot("Bench", new(1, 1), 1, end, 1, 32, false, false,
      new(1, end, end, 3, 32, anchors, [], [], [18]) { NewHeaderColumns = [3] }, [], shapes,
      Enumerable.Range(anchors[free - 1].Row, 20).ToDictionary(i => i, _ => 15d),
      Enumerable.Range(3, 30).ToDictionary(i => i, _ => 20d));
    AutomaticPlacementImage[] incoming = [new("capture.png", new(120, 60))];
    AutomaticPlacementAnalysisResult Analyze() =>
      service.AnalyzeSnapshot(snapshot, EvidenceSide.New, incoming, sameCaseThenNext: true);
    var result = Analyze();
    if (!result.Succeeded || result.CaseLabel != $"1-{free}" || result.ResolvedSide != EvidenceSide.New)
      throw new InvalidOperationException(result.Message);
    Measure($"first-free/{free}/{count}", Analyze, result, count == 10 ? 100 : 1);
  }
  return;
}
var readShapes = args.Contains("--read-shapes");
var sameSide = args.Contains("--same-side");
int[] counts = sameSide ? [6, 100, 1000] : [1, 20, 100, 1000, 5000, 5001];
int[] batches = sameSide && !readShapes ? [1, 6, 100, 500] : [1];
foreach (var multipleCases in new[] { false, true })
{
  if (multipleCases && sameSide) continue;
  foreach (var count in counts)
  foreach (var batch in batches)
  {
    AutomaticPlacementImage[] incoming = sameSide
      ? Enumerable.Range(0, batch).Select(i => new AutomaticPlacementImage($"capture-{i}.png", new(120, 80))).ToArray()
      : [new("capture.png", new(120, 60))];
    var shapes = Enumerable.Range(0, count).Reverse().Select(i =>
    {
      var row = sameSide ? 5 + i * 7 : 5 + i / 2 * 7 + (multipleCases && i >= 2 ? 60 : 0);
      var column = !sameSide && i % 2 == 0 ? 19 : 4;
      var name = readShapes || sameSide ? $"EST_IMG_{i:X32}" : $"撮影📷-{i}";
      return new SnapshotShape(name, row, row + (sameSide ? 4 : 3), column, column + 6, true)
      {
        TopPoints = row * 15 + 2, WidthPoints = 120, HeightPoints = 60, SourceDimensions = new(120, 60),
      };
    }).ToArray();
    var lastRow = sameSide ? shapes[0].EndRow + 4 : Math.Max(shapes[0].EndRow + 15, 100);
    CaseAnchorSignal[] anchors = multipleCases
      ? [new(3, true, true, true, "1", "1"), new(60, true, true, true, "1", "2")]
      : [new(3, true, true, true, "1", "1")];
    var signals = new SheetLayoutSignals(3, lastRow, lastRow, 3, 32, anchors, [], [], [18]) { NewHeaderColumns = [3] };
    var rowHeights = Enumerable.Range(3, (multipleCases ? 59 : lastRow) - 2).ToDictionary(i => i, _ => 15d);
    var snapshot = new SheetSnapshot("Bench", new(3, 3), 1, lastRow, 1, 32, false, false,
      signals, [], shapes, rowHeights, Enumerable.Range(3, 30).ToDictionary(i => i, _ => 20d));

    AutomaticPlacementAnalysisResult Analyze()
    {
      var result = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, incoming,
        requestedCaseLabel: sameSide ? "1-1" : null);
      return result.Succeeded ? result : throw new InvalidOperationException(result.Message);
    }

    Func<object> measure = Analyze;
    if (readShapes)
    {
      var worksheet = new ShapeWorksheet(shapes);
      var end = multipleCases ? 59 : lastRow;
      IReadOnlyList<SnapshotShape> Read() => worksheet.Read(3, end);
      var actual = Read();
      var expected = shapes.Where(shape => shape.StartRow <= end).ToArray();
      // Shapes + Count, three calls per shape, eight more per included image, then shared cell origins.
      var originReads = expected.Select(shape => shape.StartRow).Distinct().Count() +
        expected.Select(shape => shape.StartColumn).Distinct().Count();
      if (!actual.SequenceEqual(expected) || worksheet.Calls != 2 + 3 * count + 8 * expected.Length + originReads)
        throw new InvalidOperationException($"Unexpected shape snapshot or call count ({worksheet.Calls}).");
      Console.Write($"read-shapes calls={worksheet.Calls} ");
      snapshot = snapshot with { Shapes = actual, ShapeScope = (3, end) };
      measure = Read;
    }
    if (sameSide) Console.Write($"new={batch} ");
    var repetitions = sameSide ? (batch >= 100 ? 1 : count >= 1000 ? 5 : 50) : count < 1000 ? 150 : 15;
    Measure($"{(multipleCases ? "multiple-case" : "same-case")}/{count}", measure, Analyze(), repetitions);
  }
}

static void Measure(string label, Func<object> measure, AutomaticPlacementAnalysisResult result, int repetitions)
{
  var hash = Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(result)));
  for (var i = 0; i < repetitions * 4; i++) _ = measure();
  var samples = new double[21];
  long bytes = 0;
  for (var i = 0; i < samples.Length; i++)
  {
    var start = Stopwatch.GetTimestamp();
    var before = GC.GetAllocatedBytesForCurrentThread();
    for (var j = 0; j < repetitions; j++) _ = measure();
    bytes += GC.GetAllocatedBytesForCurrentThread() - before;
    samples[i] = Stopwatch.GetElapsedTime(start).TotalMilliseconds / repetitions;
  }

  Array.Sort(samples);
  Console.WriteLine(FormattableString.Invariant(
    $"{label}: median={samples[10]:F4} ms p95={samples[19]:F4} ms alloc={bytes / (samples.Length * repetitions)} B result={hash}"));
}
