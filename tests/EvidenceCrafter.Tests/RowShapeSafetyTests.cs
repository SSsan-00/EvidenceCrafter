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

  private sealed class DrawingCollection(Shape[] items)
  {
    public int Count => items.Length;
    public Shape? Item(int index) => items[index - 1].Read("Item", items[index - 1], "NullItem");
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
