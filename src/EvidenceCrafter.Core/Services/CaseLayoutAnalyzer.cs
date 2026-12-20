using EvidenceCrafter.Core.Models;

namespace EvidenceCrafter.Core.Services;

/// <summary>Resolves Case regions from numbering and Side headers; borders are optional diagnostics.</summary>
public sealed class CaseLayoutAnalyzer
{
  public LayoutAnalysisResult Analyze(SheetLayoutSignals signals)
  {
    var failure = ValidateSheet(signals, checkActiveRow: true, out var anchors);
    if (failure is not null) return failure;

    var index = Array.FindLastIndex(anchors, anchor => anchor.Row <= signals.ActiveRow);
    return index < 0
      ? LayoutAnalysisResult.Unsafe("No Case anchor with numeric X-X numbering exists at or above the active row.")
      : AnalyzeCase(signals, anchors, index);
  }

  /// <summary>Visits the safe Cases in row order, validating the entire numbering once per snapshot.</summary>
  public IEnumerable<(CaseAnchorSignal Anchor, EvidenceCaseLayout Layout)> EnumerateCases(SheetLayoutSignals signals)
  {
    // Each confirmed anchor replaces the selection, which may be outside the Evidence region.
    if (ValidateSheet(signals, checkActiveRow: false, out var anchors) is not null || anchors.Length == 0 ||
      ResolveRegions(signals, out var newRegion, out var oldRegion) is not null) yield break;
    // Unique sorted anchors are inside their own CASE. Only Analyze needs border warnings and reasons.
    for (var index = 0; index < anchors.Length; index++)
    {
      yield return (anchors[index], CreateLayout(signals, anchors, index, newRegion, oldRegion));
    }
  }

  private static LayoutAnalysisResult? ValidateSheet(
    SheetLayoutSignals signals, bool checkActiveRow, out CaseAnchorSignal[] anchors)
  {
    anchors = [];
    ArgumentNullException.ThrowIfNull(signals);
    ArgumentNullException.ThrowIfNull(signals.Anchors);
    ArgumentNullException.ThrowIfNull(signals.VerticalBoundaries);
    ArgumentNullException.ThrowIfNull(signals.HorizontalBoundaries);
    ArgumentNullException.ThrowIfNull(signals.OldHeaderColumns);
    ArgumentNullException.ThrowIfNull(signals.NewHeaderColumns);

    if ((checkActiveRow && signals.ActiveRow is < 1 or > ExcelWorksheetLimits.MaximumRow) ||
      signals.RawUsedLastRow is < 1 or > ExcelWorksheetLimits.MaximumRow ||
      signals.LogicalEvidenceLastRow is < 1 or > ExcelWorksheetLimits.MaximumRow ||
      signals.LogicalEvidenceLastRow > signals.RawUsedLastRow ||
      signals.NewFirstColumn is < 1 or > ExcelWorksheetLimits.MaximumColumn ||
      signals.ObservedLastEvidenceColumn is < 1 or > ExcelWorksheetLimits.MaximumColumn)
    {
      return LayoutAnalysisResult.Unsafe("Worksheet coordinates exceed the Excel worksheet limits.");
    }

    if (signals.Anchors.Any(anchor => anchor.Row < 1 || anchor.Row > signals.LogicalEvidenceLastRow) ||
      signals.VerticalBoundaries.Any(boundary =>
        boundary.RightColumn is < 1 or > ExcelWorksheetLimits.MaximumColumn ||
        boundary.StartRow < 1 || boundary.EndRow < boundary.StartRow ||
        boundary.EndRow > ExcelWorksheetLimits.MaximumRow) ||
      signals.HorizontalBoundaries.Any(boundary =>
        boundary.Row is < 1 or > ExcelWorksheetLimits.MaximumRow ||
        boundary.FirstColumn < 1 || boundary.LastColumn < boundary.FirstColumn ||
        boundary.LastColumn > ExcelWorksheetLimits.MaximumColumn) ||
      signals.NewHeaderColumns.Concat(signals.OldHeaderColumns)
        .Any(column => column is < 1 or > ExcelWorksheetLimits.MaximumColumn))
    {
      return LayoutAnalysisResult.Unsafe("Layout signals contain invalid or out-of-range worksheet coordinates.");
    }

    anchors = CaseAnchorNormalizer.ConfirmedAnchors(signals);
    var firstByLabel = new Dictionary<string, int>();
    string? duplicateLabel = null;
    var duplicateFirstIndex = int.MaxValue;
    for (var i = 0; i < anchors.Length; i++)
    {
      var label = $"{anchors[i].ColumnAValue}-{anchors[i].ColumnBValue}";
      if (!firstByLabel.TryAdd(label, i) && firstByLabel[label] < duplicateFirstIndex)
      {
        duplicateLabel = label;
        duplicateFirstIndex = firstByLabel[label];
      }
    }
    if (duplicateLabel is not null)
    {
      return LayoutAnalysisResult.Unsafe(
        $"Case '{duplicateLabel}' is duplicated at rows {string.Join(", ", anchors.Where(anchor => $"{anchor.ColumnAValue}-{anchor.ColumnBValue}" == duplicateLabel).Select(anchor => anchor.Row))}.");
    }

    var anchorRows = new HashSet<int>();
    if (anchors.Any(anchor => !anchorRows.Add(anchor.Row)))
    {
      return LayoutAnalysisResult.Unsafe("Multiple Case numbers occupy the same anchor row.");
    }

    return null;
  }

  private static LayoutAnalysisResult? ResolveRegions(
    SheetLayoutSignals signals, out ColumnRange newRegion, out ColumnRange? oldRegion)
  {
    newRegion = default;
    oldRegion = null;
    var newHeaders = signals.NewHeaderColumns.Distinct().ToArray();
    var oldHeaders = signals.OldHeaderColumns.Distinct().ToArray();
    if (newHeaders.Length != 1 || newHeaders[0] != signals.NewFirstColumn || oldHeaders.Length > 1 ||
      oldHeaders.Any(column => column <= signals.NewFirstColumn))
    {
      return LayoutAnalysisResult.Unsafe("Side headers require one New header at the Evidence start and at most one Old header to its right.");
    }

    if (signals.ObservedLastEvidenceColumn is not { } lastColumn)
    {
      return LayoutAnalysisResult.Unsafe("The Evidence right edge cannot be determined safely; border right edges cannot replace it.");
    }

    newRegion = new ColumnRange(signals.NewFirstColumn, oldHeaders.Length == 0 ? lastColumn : oldHeaders[0] - 1);
    oldRegion = oldHeaders.Length == 0 ? null : new ColumnRange(oldHeaders[0], lastColumn);
    if (newRegion.Count < 2 || oldRegion is { Count: < 2 })
    {
      return LayoutAnalysisResult.Unsafe("Each available Side must contain at least two columns for the image inset.");
    }

    return null;
  }

  private static int EndRow(SheetLayoutSignals signals, CaseAnchorSignal[] anchors, int index) =>
    index + 1 < anchors.Length ? anchors[index + 1].Row - 1 : signals.LogicalEvidenceLastRow;

  private static EvidenceCaseLayout CreateLayout(SheetLayoutSignals signals, CaseAnchorSignal[] anchors,
    int index, ColumnRange newRegion, ColumnRange? oldRegion) =>
    new(anchors[index].Row, EndRow(signals, anchors, index), newRegion, oldRegion)
    {
      CanDeleteTrailingRows = index + 1 < anchors.Length,
    };

  private static LayoutAnalysisResult AnalyzeCase(SheetLayoutSignals signals, CaseAnchorSignal[] anchors, int index)
  {
    if (signals.ActiveRow > EndRow(signals, anchors, index))
    {
      return LayoutAnalysisResult.Unsafe("The active row is below the resolved Case boundary.");
    }

    var failure = ResolveRegions(signals, out var newRegion, out var oldRegion);
    if (failure is not null) return failure;

    var current = anchors[index];
    var next = index + 1 < anchors.Length ? anchors[index + 1] : null;
    var layout = CreateLayout(signals, anchors, index, newRegion, oldRegion);
    var endRow = layout.EndRow;
    var lastColumn = layout.LastEvidenceColumn;
    var reasons = new List<string>
    {
      $"Case {current.ColumnAValue}-{current.ColumnBValue} resolved at row {current.Row}.",
      next is null
        ? $"Final Case ends at logical Evidence row {endRow}; automatic trailing-row deletion is disabled."
        : $"Case end resolved from the next anchor at row {next.Row}.",
      oldRegion is null ? "Side headers identify New only." : "Side headers identify New/Old.",
    };
    if (signals.VerticalBoundaries.Any(boundary =>
      boundary.StartRow <= current.Row && boundary.EndRow >= current.Row &&
      (boundary.RightColumn != newRegion.LastColumn || boundary.EndRow < endRow)) ||
      signals.HorizontalBoundaries.Any(boundary =>
        boundary.Row > current.Row && boundary.Row <= endRow &&
        (boundary.Row != endRow || boundary.LastColumn != lastColumn)))
    {
      reasons.Add("Warning: border signals disagree with numbering or Side headers; numbering and headers take precedence.");
    }

    return new LayoutAnalysisResult(layout, LayoutConfidence.High, reasons);
  }
}
