using System.Collections;
using System.Reflection;
using System.Runtime.InteropServices;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class RowShapeSafetyTests
{
  private static readonly EvidenceCaseLayout Layout = new(3, 12, new(3, 17), new ColumnRange(18, 32));

  [TestMethod]
  public void Safety_MatchesInclusiveBoundsAndRechecksMovedShapesAndSides()
  {
    var crossing = new Shape(1, 4, 4);
    var old = new Shape(5, 5, 19);
    var drawing = new Shape(13, 14, 4) { Managed = false };
    var shapes = new[] { crossing, old, drawing, new Shape(1, 2, 4), new Shape(5, 6, 3) };
    var sheet = new Sheet(shapes);

    void Check(int last, EvidenceSide[] expectedSides, int[] expectedPlan)
    {
      var sides = new HashSet<EvidenceSide>();
      var rows = Capture(sheet, sides, out var lastContent);
      foreach (var row in rows)
      {
        var covered = shapes.Any(s => s.Start <= row.Row && row.Row <= s.End);
        Assert.AreEqual(covered, row.HasShape);
        Assert.AreEqual(!covered, row.CanDelete);
      }
      Assert.AreEqual(last, lastContent);
      CollectionAssert.AreEquivalent(expectedSides, sides.ToArray());
      CollectionAssert.AreEqual(expectedPlan, new TrailingRowDeletionPlanner().Plan(3, 12, lastContent, 2, rows).ToArray());
    }

    Check(6, [EvidenceSide.New, EvidenceSide.Old], [9, 10, 11]);
    Assert.AreEqual(0, drawing.BottomReads);
    drawing.Start = 11;
    old.Column = 18; // The marker column is outside the usable OLD region.
    Check(12, [EvidenceSide.New], []);
    Assert.AreEqual(1, drawing.BottomReads);
    drawing.Start = 13;
    old.Column = 19;
    crossing.End = 3; // A header-only overlap cannot establish a managed side.
    Check(6, [EvidenceSide.Old], [9, 10, 11]);
    Assert.AreEqual(1, drawing.BottomReads);
  }

  [TestMethod]
  [DataRow("Item")]
  [DataRow("TopLeftCell")]
  [DataRow("Top.Row")]
  [DataRow("BottomRightCell")]
  [DataRow("Bottom.Row")]
  [DataRow("Column")]
  [DataRow("Name")]
  [DataRow("NullItem")]
  [DataRow("NullTop")]
  [DataRow("NullBottom")]
  [DataRow("NullRow")]
  public void Safety_LateRequiredReadFailureBlocksEveryRowAndClearsBothSides(string failure)
  {
    var last = new Shape(7, 7, 4) { Failure = failure };
    var sheet = new Sheet(new Shape(4, 4, 4), new Shape(5, 5, 19), last);
    var sides = new HashSet<EvidenceSide>();
    var rows = Capture(sheet, sides, out var lastContent);
    Assert.IsEmpty(sides);
    Assert.AreEqual(12, lastContent);
    Assert.IsTrue(rows.All(row => row.HasShape && !row.CanDelete));
    Assert.AreEqual(1, last.Failures, "A transient failure must not be retried.");
  }

  [TestMethod]
  public void Safety_OptionalMetadataFailureStillProtectsRowsAndExactDeletionSkipsMetadata()
  {
    var image = new Shape(8, 9, 19) { Failure = "AlternativeText" };
    var sheet = new Sheet(image);
    var sides = new HashSet<EvidenceSide>();
    var rows = Capture(sheet, sides, out var last);
    Assert.AreEqual(9, last);
    Assert.IsEmpty(sides);
    CollectionAssert.AreEqual(new[] { 8, 9 }, rows.Where(row => !row.CanDelete).Select(row => row.Row).ToArray());
    image.Failure = "Name";
    CollectionAssert.AreEqual(rows.ToArray(), Capture(sheet, null, out _).ToArray());
    Assert.AreEqual(1, image.Failures);
  }

  [TestMethod]
  public void Enumeration_MatchesIndexedSafetyAndReadsEveryShapeAgainAfterMovement()
  {
    var moving = new Shape(13, 14, 4) { Managed = false };
    var sheet = LargeSheet(moving);
    var drawings = sheet.Shapes;
    var sides = new HashSet<EvidenceSide>();
    var indexed = Capture(sheet, sides, out _);
    Assert.AreEqual(200, drawings.ItemReads, "Managed sheets must stay on Item by default.");
    Assert.AreEqual(0, drawings.Enumerations);

    var first = Enumerate(sheet, out var firstSides);
    CollectionAssert.AreEquivalent(indexed.Where(row => row.HasShape).Select(row => row.Row).ToArray(), first.ToArray());
    CollectionAssert.AreEquivalent(sides.ToArray(), firstSides.ToArray());
    Assert.HasCount(2, firstSides);
    Assert.AreEqual(0, moving.BottomReads);

    moving.Start = 11;
    var second = Enumerate(sheet, out var secondSides);
    CollectionAssert.AreEquivalent(new[] { 3, 4, 5, 11, 12 }, second.ToArray());
    Assert.HasCount(2, secondSides);
    Assert.AreEqual(1, moving.BottomReads);
    Assert.AreEqual(2, drawings.Enumerations);
    Assert.AreEqual(2, drawings.Disposals);
    Assert.AreEqual(200, drawings.ItemReads);
  }

  [TestMethod]
  [DataRow("Truncated")]
  [DataRow("Extra")]
  [DataRow("Null")]
  [DataRow("MoveNext")]
  [DataRow("FinalMoveNext")]
  [DataRow("CountChanged")]
  [DataRow("CountFailed")]
  [DataRow("TopLeftCell")]
  [DataRow("GetEnumerator")]
  [DataRow("NullEnumerator")]
  public void Enumeration_IncompleteReadBlocksAllRowsAndDiscardsSidesWithoutRetry(string failure)
  {
    var sheet = LargeSheet(new Shape(7, 8, 4) { Failure = failure });
    sheet.Shapes.Failure = failure;
    var rows = Enumerate(sheet, out var sides);
    CollectionAssert.AreEquivalent(Enumerable.Range(3, 10).ToArray(), rows.ToArray());
    Assert.IsEmpty(sides);
    Assert.AreEqual(0, sheet.Shapes.ItemReads);
    Assert.AreEqual(1, sheet.Shapes.Enumerations);
    Assert.AreEqual(failure is "GetEnumerator" or "NullEnumerator" ? 0 : 1, sheet.Shapes.Disposals);
  }

  [TestMethod]
  public void Enumeration_SmallOrUnsupportedCollectionUsesItem()
  {
    var small = new Sheet(new Shape(4, 4, 4));
    CollectionAssert.AreEquivalent(new[] { 4 }, Enumerate(small, out _).ToArray());
    Assert.AreEqual(0, small.Shapes.Enumerations);
    var large = LargeSheet(new Shape(8, 9, 4));
    large.Shapes.Failure = "Unsupported";
    CollectionAssert.AreEquivalent(new[] { 3, 4, 5, 8, 9 }, Enumerate(large, out _).ToArray());
    Assert.AreEqual(200, large.Shapes.ItemReads);
  }

  [TestMethod]
  public void ShapeCoverage_EqualsRowWiseOracleForEveryTripleOfClippedBands()
  {
    var bands = (from start in Enumerable.Range(1, 7)
                 from end in Enumerable.Range(start, 8 - start)
                 select (Start: start, End: end)).ToArray();
    foreach (var a in bands)
    foreach (var b in bands)
    foreach (var c in bands)
    {
      (int Start, int End)[] original = [a, b, c];
      var clipped = original.Select(x => (Start: Math.Max(2, x.Start), End: Math.Min(6, x.End)))
        .Where(x => x.Start <= x.End).ToList();
      var expected = Enumerable.Range(2, 5)
        .Where(row => original.Any(band => band.Start <= row && row <= band.End)).ToHashSet();
      var rows = new HashSet<int> { 13 };
      ExcelRowMutationService.AddLongShapeBands(clipped, rows);
      Assert.IsTrue(rows.SetEquals(expected.Append(13)), $"{a}/{b}/{c}");
    }
  }

  [TestMethod]
  public void ShapeCoverage_ProtectsGapsBoundariesAndLateFailuresWithManyOverlappingShapes()
  {
    var drawings = Enumerable.Range(0, 240).Select(i => new Shape(3 + i % 3, 49, 4)).ToArray();
    // An identical overlap must not suppress a later live read or its failure.
    var late = new Shape(55, 56, 4);
    var sheet = new Sheet([.. drawings, late]);
    HashSet<int> Read() => ExcelRowMutationService.ReadRowsWithShapesCore(
      sheet, 3, 60, null, null, allowEnumeration: true);
    var expected = Enumerable.Range(3, 47).Concat([55, 56]).ToHashSet();
    Assert.IsTrue(expected.SetEquals(Read()));
    late.Start = 53;
    Assert.IsTrue(expected.Union([53, 54]).ToHashSet().SetEquals(Read()));
    late.Failure = "Bottom.Row";
    Assert.IsTrue(Enumerable.Range(3, 58).ToHashSet().SetEquals(Read()));
    Assert.AreEqual(3, late.BottomReads);
  }


  private static Sheet LargeSheet(Shape last) =>
    new([new Shape(1, 4, 4), new Shape(5, 5, 19), .. Enumerable.Range(1, 197).Select(i => new Shape(12 + i, 13 + i, 4)), last]);

  private static HashSet<int> Enumerate(Sheet sheet, out HashSet<EvidenceSide> sides) =>
    ExcelRowMutationService.ReadRowsWithShapesCore(sheet, 3, 12, Layout, sides = [], allowEnumeration: true);

  private static IReadOnlyList<RowSafetyState> Capture(Sheet sheet, HashSet<EvidenceSide>? sides, out int last)
  {
    var read = typeof(ExcelRowMutationService).GetMethod("CaptureRowSafetySnapshot", BindingFlags.Static | BindingFlags.NonPublic)!;
    object?[] args = [sheet, 3, 12, 0, sides is null ? null : Layout, sides];
    var rows = (IReadOnlyList<RowSafetyState>)read.Invoke(null, args)!;
    last = (int)args[3]!;
    return rows;
  }

  // Empty sheet except for the drawings. UsedRange ends before the inspected rows.
  private sealed class Sheet(params Shape[] shapes)
  {
    public object Comments => new { Count = 0 };
    public object Hyperlinks => new { Count = 0 };
    public object UsedRange => new { Row = 1, Column = 1, Rows = new { Count = 1 }, Columns = new { Count = 1 } };
    public Sheet Rows => this;
    public object this[int row] => new { MergeCells = false };
    public DrawingCollection Shapes { get; } = new(shapes);
  }

  private sealed class DrawingCollection(Shape[] items) : IEnumerable
  {
    public string? Failure;
    public int ItemReads, Enumerations, Disposals;
    public int Count => Enumerations == 0 ? items.Length : Failure switch
    {
      "CountChanged" => items.Length + 1,
      "CountFailed" => throw new COMException(),
      _ => items.Length,
    };

    public Shape? Item(int index)
    {
      ItemReads++;
      return items[index - 1].Read("Item", items[index - 1], "NullItem");
    }

    public IEnumerator GetEnumerator()
    {
      Enumerations++;
      return Failure switch
      {
        "Unsupported" => throw new NotSupportedException(),
        "GetEnumerator" => throw new COMException(),
        "NullEnumerator" => null!,
        _ => Drawings(),
      };
    }

    private IEnumerator Drawings()
    {
      try
      {
        for (var i = 0; i < items.Length - 1; i++) yield return items[i];
        if (Failure == "Truncated") yield break;
        if (Failure == "MoveNext") throw new COMException();
        yield return Failure == "Null" ? null : items[^1];
        if (Failure == "Extra") yield return items[0];
        if (Failure == "FinalMoveNext") throw new COMException();
      }
      finally { Disposals++; }
    }
  }

  private sealed class Shape(int start, int end, int column)
  {
    public int Start = start, End = end, Column = column;
    public bool Managed = true;
    public string? Failure;
    public int Failures;
    public int BottomReads;
    public string? Name => Read("Name", Managed ? "EST_IMG_00000000000000000000000000000001" : "Drawing");
    public string? AlternativeText => Read("AlternativeText", "CraftEvidence:v1|Side=New|Cell=R4C4");
    public Cell? TopLeftCell => Read("TopLeftCell", new Cell(this, true), "NullTop");
    public Cell? BottomRightCell
    {
      get { BottomReads++; return Read("BottomRightCell", new Cell(this, false), "NullBottom"); }
    }

    public T? Read<T>(string member, T value, string nullFailure = "") where T : class
    {
      if (Failure != member && Failure != nullFailure) return value;
      Failures++;
      var returnNull = Failure == nullFailure;
      Failure = null;
      return returnNull ? null : throw new COMException(member, unchecked((int)0x80010001));
    }
  }

  private sealed class Cell(Shape shape, bool top)
  {
    public object? Row => shape.Read<object>(top ? "Top.Row" : "Bottom.Row", top ? shape.Start : shape.End, "NullRow");
    public object? Column => shape.Read<object>("Column", shape.Column);
  }
}
