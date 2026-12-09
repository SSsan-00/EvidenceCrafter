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

  private static IEnumerable<ContentSpan> OccupiedSpans(SheetSnapshot snapshot, EvidenceCaseLayout layout)
  {
    // On dense sheets, collapse equal cell spans before sorting. Sparse
    // sheets can skip the set: the interval merge below also removes duplicates.
    HashSet<(EvidenceSide Side, int Row, ContentKind Kind)>? seen =
      snapshot.Cells.Count > (long)layout.EndRow - layout.StartRow + 1 ? [] : null;
    foreach (var cell in snapshot.Cells)
    {
      if (!cell.IsOccupied || cell.Row < layout.StartRow || cell.Row > layout.EndRow ||
        ResolveSide(cell.Column, cell.Column, layout) is not { } side)
        continue;
      var kind = cell.IntersectsMerge ? ContentKind.Merge : ContentKind.Cell;
      if (seen is null || seen.Add((side, cell.Row, kind)))
        yield return new ContentSpan(side, cell.Row, cell.Row, kind);
    }

    foreach (var shape in snapshot.Shapes)
    {
      if (shape.EndRow < layout.StartRow || shape.StartRow > layout.EndRow ||
        shape.EndColumn < layout.NewRegion.FirstColumn || shape.StartColumn > layout.LastEvidenceColumn)
        continue;
      yield return new ContentSpan(ResolveSide(shape.StartColumn, shape.EndColumn, layout),
        Math.Max(shape.StartRow, layout.StartRow), Math.Min(shape.EndRow, layout.EndRow),
        shape.IsManagedImage ? ContentKind.ManagedImage : ContentKind.Shape);
    }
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

  private static IReadOnlyList<ContentSpan> MergeSpans(IEnumerable<ContentSpan> source)
  {
    var merged = new List<ContentSpan>();
    foreach (var group in source
      .OrderBy(span => span.Side)
      .ThenBy(span => span.Kind)
      .ThenBy(span => span.StartRow)
      .GroupBy(span => (span.Side, span.Kind)))
    {
      ContentSpan? current = null;
      foreach (var span in group)
      {
        if (current is null || (long)span.StartRow > current.EndRow + 1L)
        {
          if (current is not null)
          {
            merged.Add(current);
          }

          current = span;
          continue;
        }

        if (span.EndRow > current.EndRow)
        {
          current = current with { EndRow = span.EndRow };
        }
      }

      if (current is not null)
      {
        merged.Add(current);
      }
    }

    return merged
      .OrderBy(span => span.StartRow)
      .ThenBy(span => span.EndRow)
      .ToArray();
  }
}
