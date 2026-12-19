using System.Reflection;
using System.Runtime.CompilerServices;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class ShapeSnapshotReadTests
{
  [TestMethod]
  public void ReadShapes_SharesOnlyCellOriginsWithinOneScan()
  {
    var first = new Shape(1, new Cell(5, 4, 73.5, 126), 72, 128);
    var paired = new Shape(2, new Cell(5, 19, 73.5, 820), 76, 826);
    var reference = new Shape(3, new Cell(22, 4, 350, 126), 351, 129);
    var invalid = new Shape(4, new Cell(9, 8, 140, 300), 141, 302) { AlternativeText = "invalid" };
    var sheet = new Sheet(first, paired, invalid, reference);
    var reader = typeof(ExcelSheetSnapshotService).GetMethod("ReadShapesCore", BindingFlags.NonPublic | BindingFlags.Static)!;
    SnapshotShape[] Read() => ((IReadOnlyList<SnapshotShape>)reader.Invoke(null, [sheet, 7, 12, reference.Name])!).ToArray();

    // Two shapes cross the start of the CASE. The named reference is outside it.
    SnapshotShape[] expected =
    [
      new(first.Name, 5, 8, 4, 10, true)
        { TopPoints = 72, WidthPoints = 120, HeightPoints = 60, VerticalOffsetPoints = -1.5, HorizontalOffsetPoints = 2 },
      new(paired.Name, 5, 8, 19, 25, true)
        { TopPoints = 76, WidthPoints = 120, HeightPoints = 60, VerticalOffsetPoints = 2.5, HorizontalOffsetPoints = 6 },
      new(invalid.Name, 9, 12, 8, 14, false) { TopPoints = 141, WidthPoints = 120, HeightPoints = 60 },
      new(reference.Name, 22, 25, 4, 10, true)
        { TopPoints = 351, WidthPoints = 120, HeightPoints = 60, VerticalOffsetPoints = 1, HorizontalOffsetPoints = 3 },
    ];
    CollectionAssert.AreEqual(expected, Read());
    Assert.AreEqual((1, 1), first.TopLeftCell.Reads);
    Assert.AreEqual((0, 1), paired.TopLeftCell.Reads);
    Assert.AreEqual((1, 0), reference.TopLeftCell.Reads);
    Assert.AreEqual((0, 0), invalid.TopLeftCell.Reads);

    first.TopLeftCell.RowTop = paired.TopLeftCell.RowTop = 74;
    first.TopLeftCell.ColumnLeft = reference.TopLeftCell.ColumnLeft = 125;
    expected[0] = expected[0] with { VerticalOffsetPoints = -2, HorizontalOffsetPoints = 3 };
    expected[1] = expected[1] with { VerticalOffsetPoints = 2 };
    expected[3] = expected[3] with { HorizontalOffsetPoints = 4 };
    CollectionAssert.AreEqual(expected, Read());
    Assert.AreEqual((2, 2), first.TopLeftCell.Reads);
  }

  private sealed class Sheet(params Shape[] items)
  {
    public Sheet Shapes => this;
    public int Count => items.Length;
    public Shape Item(int index) => items[index - 1];
  }

  private sealed class Shape(int id, Cell start, double top, double left)
  {
    public string Name => $"EST_IMG_{id:X32}";
    public string AlternativeText { get; init; } = "CraftEvidence:v1|Side=New|Cell=R5C4";
    public Cell TopLeftCell => start;
    public Cell BottomRightCell { get; } = new(start.Row + 3, start.Column + 6, 0, 0);
    public double Top => top;
    public double Left => left;
    public double Width => 120;
    public double Height => 60;
  }

  private sealed class Cell(int row, int column, double top, double left)
  {
    public int Row => row;
    public int Column => column;
    public double RowTop { get; set; } = top;
    public double ColumnLeft { get; set; } = left;
    public (int Top, int Left) Reads;
    public double Top { get { Reads.Top++; return RowTop; } }
    public double Left { get { Reads.Left++; return ColumnLeft; } }

    [IndexerName("Address")]
    public string this[bool rowAbsolute, bool columnAbsolute, int style, bool external] => $"R{row}C{column}";
  }
}
