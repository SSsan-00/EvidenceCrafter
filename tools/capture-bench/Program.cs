using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

var service = new ExcelAutomaticPlacementService();
var readShapes = args.Contains("--read-shapes");
AutomaticPlacementImage[] incoming = [new("capture.png", new(120, 60))];
foreach (var multipleCases in new[] { false, true })
{
  foreach (var count in new[] { 1, 20, 100, 1000, 5000, 5001 })
  {
    var shapes = Enumerable.Range(0, count).Reverse().Select(i =>
    {
      var row = 5 + i / 2 * 7 + (multipleCases && i >= 2 ? 60 : 0);
      var column = i % 2 == 0 ? 19 : 4;
      var name = readShapes ? $"EST_IMG_{i:X32}" : $"撮影📷-{i}";
      return new SnapshotShape(name, row, row + 3, column, column + 6, true)
      {
        TopPoints = row * 15 + 2, WidthPoints = 120, HeightPoints = 60, SourceDimensions = new(120, 60),
      };
    }).ToArray();
    var lastRow = Math.Max(shapes[0].EndRow + 15, 100);
    CaseAnchorSignal[] anchors = multipleCases
      ? [new(3, true, true, true, "1", "1"), new(60, true, true, true, "1", "2")]
      : [new(3, true, true, true, "1", "1")];
    var signals = new SheetLayoutSignals(3, lastRow, lastRow, 3, 32, anchors, [], [], [18]) { NewHeaderColumns = [3] };
    var rowHeights = Enumerable.Range(3, (multipleCases ? 59 : lastRow) - 2).ToDictionary(i => i, _ => 15d);
    var snapshot = new SheetSnapshot("Bench", new(3, 3), 1, lastRow, 1, 32, false, false,
      signals, [], shapes, rowHeights, Enumerable.Range(3, 30).ToDictionary(i => i, _ => 20d));

    AutomaticPlacementAnalysisResult Analyze()
    {
      var result = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, incoming);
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
    var hash = Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(Analyze())));
    var repetitions = count < 1000 ? 150 : 15;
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
      $"{(multipleCases ? "multiple-case" : "same-case")}/{count}: median={samples[10]:F4} ms p95={samples[19]:F4} ms alloc={bytes / (samples.Length * repetitions)} B result={hash}"));
  }
}
