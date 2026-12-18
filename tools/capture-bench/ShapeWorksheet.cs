using System.Reflection;
using System.Runtime.CompilerServices;
using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Excel;

// Exercise the product's late-bound worksheet reader without Excel. All strings
// and cell objects are built outside the timed loop.
internal sealed class ShapeWorksheet
{
  private static readonly Func<object, int, int, string?, IReadOnlyList<SnapshotShape>> ReadShapes =
    typeof(ExcelSheetSnapshotService).GetMethod("ReadShapesCore", BindingFlags.NonPublic | BindingFlags.Static)!
      .CreateDelegate<Func<object, int, int, string?, IReadOnlyList<SnapshotShape>>>();

  private readonly Shape[] items;
  public int Calls { get; private set; }

  public ShapeWorksheet(SnapshotShape[] shapes) =>
    items = shapes.Select(shape => new Shape(this, shape)).ToArray();

  public IReadOnlyList<SnapshotShape> Read(int firstRow, int lastRow)
  {
    Calls = 0;
    return ReadShapes(this, firstRow, lastRow, null);
  }

  private T CountCall<T>(T value)
  {
    Calls++;
    return value;
  }

  public ShapeWorksheet Shapes => CountCall(this);
  public int Count => CountCall(items.Length);
  public object Item(int index) => CountCall(items[index - 1]);

  private sealed class Shape(ShapeWorksheet sheet, SnapshotShape shape)
  {
    private readonly Cell start = new(sheet, shape.StartRow, shape.StartColumn);
    private readonly Cell end = new(sheet, shape.EndRow, shape.EndColumn);
    private readonly string metadata = new ManagedShapeMetadata(1,
      shape.StartColumn == 4 ? EvidenceSide.New : EvidenceSide.Old, new(shape.StartRow, shape.StartColumn))
    {
      SourceDimensions = shape.SourceDimensions,
      AppliedScale = 1,
    }.Serialize();

    public Cell TopLeftCell => sheet.CountCall(start);
    public Cell BottomRightCell => sheet.CountCall(end);
    public string Name => sheet.CountCall(shape.Name);
    public string AlternativeText => sheet.CountCall(metadata);
    public double Top => sheet.CountCall(shape.TopPoints);
    public double Left => sheet.CountCall(shape.StartColumn * 20d);
    public double Width => sheet.CountCall(shape.WidthPoints);
    public double Height => sheet.CountCall(shape.HeightPoints);
  }

  private sealed class Cell(ShapeWorksheet sheet, int row, int column)
  {
    private readonly string address = $"R{row}C{column}";
    public double Top => sheet.CountCall(row * 15d);
    public double Left => sheet.CountCall(column * 20d);

    [IndexerName("Address")]
    public string this[bool rowAbsolute, bool columnAbsolute, int style, bool external] =>
      sheet.CountCall(address);
  }
}
