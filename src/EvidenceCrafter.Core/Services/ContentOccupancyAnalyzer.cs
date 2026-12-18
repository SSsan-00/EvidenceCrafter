using EvidenceCrafter.Core.Models;

namespace EvidenceCrafter.Core.Services;

/// <summary>Converts captured cells and Shapes into the row spans consumed by placement planning.</summary>
public sealed class ContentOccupancyAnalyzer
{
  public IReadOnlyList<ContentSpan> Analyze(SheetSnapshot snapshot, EvidenceCaseLayout layout)
  {
    ArgumentNullException.ThrowIfNull(snapshot);
    ArgumentNullException.ThrowIfNull(layout);

    return MergeSpans(OccupiedSpans(snapshot, layout));
  }

  private static List<(EvidenceSide? Side, ContentKind Kind, int Start, int End, int Order)> OccupiedSpans(SheetSnapshot snapshot, EvidenceCaseLayout layout)
  {
    var spans = new List<(EvidenceSide? Side, ContentKind Kind, int Start, int End, int Order)>();
    // On dense sheets, collapse equal cell spans before sorting. Sparse
    // sheets can skip the set: the interval merge below also removes duplicates.
    var rowCount = (long)layout.EndRow - layout.StartRow + 1;
    var seen = rowCount is > 0 and <= ExcelWorksheetLimits.MaximumRow && snapshot.Cells.Count > rowCount
      ? new byte[(int)rowCount] : null;
    foreach (var cell in snapshot.Cells)
    {
      if (!cell.IsOccupied || cell.Row < layout.StartRow || cell.Row > layout.EndRow ||
        ResolveSide(cell.Column, cell.Column, layout) is not { } side)
        continue;
      var kind = cell.IntersectsMerge ? ContentKind.Merge : ContentKind.Cell;
      if (seen is not null)
      {
        // At most four combinations: New/Old, each with or without merge.
        var bit = 1 << ((side == EvidenceSide.New ? 0 : 2) + (cell.IntersectsMerge ? 1 : 0));
        ref var flags = ref seen[cell.Row - layout.StartRow];
        if ((flags & bit) != 0) continue;
        flags |= (byte)bit;
      }
      spans.Add((side, kind, cell.Row, cell.Row, spans.Count));
    }

    foreach (var shape in snapshot.Shapes)
    {
      if (shape.EndRow < layout.StartRow || shape.StartRow > layout.EndRow ||
        shape.EndColumn < layout.NewRegion.FirstColumn || shape.StartColumn > layout.LastEvidenceColumn)
        continue;
      spans.Add((ResolveSide(shape.StartColumn, shape.EndColumn, layout),
        shape.IsManagedImage ? ContentKind.ManagedImage : ContentKind.Shape,
        Math.Max(shape.StartRow, layout.StartRow), Math.Min(shape.EndRow, layout.EndRow), spans.Count));
    }
    return spans;
  }

  private static EvidenceSide? ResolveSide(
    int firstColumn,
    int lastColumn,
    EvidenceCaseLayout layout)
  {
    if (firstColumn >= layout.NewRegion.FirstColumn && lastColumn <= layout.NewRegion.LastColumn)
    {
      return EvidenceSide.New;
    }

    if (layout.OldRegion is { } old && firstColumn >= old.FirstColumn && lastColumn <= old.LastColumn)
    {
      return EvidenceSide.Old;
    }

    return null;
  }

  private static IReadOnlyList<ContentSpan> MergeSpans(
    List<(EvidenceSide? Side, ContentKind Kind, int Start, int End, int Order)> source)
  {
    source.Sort(static (a, b) =>
    {
      var side = ((int?)a.Side ?? -1).CompareTo((int?)b.Side ?? -1);
      if (side != 0) return side;
      var kind = ((int)a.Kind).CompareTo((int)b.Kind);
      if (kind != 0) return kind;
      var start = a.Start.CompareTo(b.Start);
      return start != 0 ? start : a.Order.CompareTo(b.Order);
    });
    var merged = new List<ContentSpan>();
    for (var i = 0; i < source.Count;)
    {
      var current = source[i++];
      while (i < source.Count && source[i].Side == current.Side && source[i].Kind == current.Kind &&
        (long)source[i].Start <= (long)current.End + 1)
      {
        current.End = Math.Max(current.End, source[i++].End);
      }
      merged.Add(new ContentSpan(current.Side, current.Start, current.End, current.Kind));
    }

    return merged.OrderBy(span => span.StartRow).ThenBy(span => span.EndRow).ToArray();
  }
}
