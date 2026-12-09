using EvidenceCrafter.Core.Models;

namespace EvidenceCrafter.Core.Services;

/// <summary>Creates a side-effect-free plan for image placement and required row insertions.</summary>
public sealed class PlacementPlanner(ImageSizingService imageSizingService)
{
  public const double VerticalInsetPoints = 2.0;
  private const int MinimumImageGapRows = 2;
  private const int MinimumTailRows = 4;
  // Leave two rows below the case header before placing the image.
  private const int PlacementRowInset = 2;
  private const int PlacementColumnInset = 1;
  private const int MaximumWorksheetRow = ExcelWorksheetLimits.MaximumRow;

  public static double NormalizeVerticalOffset(double offset)
  {
    if (!double.IsFinite(offset) || offset < -PlacementGeometryComparison.TolerancePoints)
      throw new ArgumentOutOfRangeException(nameof(offset), "The vertical offset must be finite and no less than -1pt.");
    return Math.Max(0, offset);
  }

  public PlacementPlan Plan(PlacementRequest request)
  {
    ArgumentNullException.ThrowIfNull(request);
    ArgumentNullException.ThrowIfNull(request.Layout);
    ArgumentNullException.ThrowIfNull(request.Contents);
    ArgumentNullException.ThrowIfNull(request.RowHeights);
    request = request with { VerticalOffsetPoints = NormalizeVerticalOffset(request.VerticalOffsetPoints) };

    if (request.ImageGapRows < MinimumImageGapRows ||
      request.ImageGapRows > MaximumWorksheetRow ||
      request.TailRows < MinimumTailRows ||
      request.TailRows > MaximumWorksheetRow)
    {
      throw new ArgumentOutOfRangeException(
        nameof(request),
        $"Placement requires at least {MinimumImageGapRows} image-gap rows and {MinimumTailRows} tail rows.");
    }

    if (!double.IsFinite(request.DefaultRowHeightPoints) || request.DefaultRowHeightPoints <= 0)
    {
      throw new ArgumentOutOfRangeException(nameof(request), "The default row height must be finite and positive.");
    }

    ValidateLayoutAndContents(request);
    var fittedImage = request.ScaleOverride is { } scale
      ? imageSizingService.AtScale(request.Image, request.AvailableWidthPoints, scale)
      : imageSizingService.FitToWidth(request.Image, request.AvailableWidthPoints);
    // ValidateLayoutAndContents already requires every span to be inside the Case.
    var caseContents = request.Contents;
    var relevantContents = caseContents.Where(content => content.Side is null || content.Side == request.Side).ToArray();

    var firstPlacementRow = checked(request.Layout.StartRow + PlacementRowInset);

    var mode = PlacementMode.Tail;
    var reason = "Placed after the last content in the selected side.";
    int startRow;

    if (request.PreferredStartRow is { } preferredStartRow)
    {
      // A paired image must align with its counterpart even when that image starts
      // above the normal two-row placement inset.  The occupied-content check below
      // still prevents overwriting the CASE header or other existing content.
      if (preferredStartRow < request.Layout.StartRow || preferredStartRow > request.Layout.EndRow)
      {
        // A manually moved reference may have left its Case. Keep the new image
        // in the current Case and let the caller relocate the matching reference
        // to this shared free band instead of rejecting an otherwise safe placement.
        startRow = relevantContents.Length == 0
          ? firstPlacementRow
          : Math.Max(firstPlacementRow, ResolveTailStart(relevantContents, request.ImageGapRows));
        mode = PlacementMode.Tail;
        reason = "The aligned image is outside the CASE; moved the pair to a free band.";
      }
      else if (relevantContents.Any(content => Covers(content, preferredStartRow)) ||
        !HasRequiredGapBefore(preferredStartRow, relevantContents, request.ImageGapRows))
      {
        // Keep existing content intact; the normal tail expansion below reserves
        // enough rows when the matching start is already occupied.
        startRow = Math.Max(firstPlacementRow, ResolveTailStart(relevantContents, request.ImageGapRows));
        mode = PlacementMode.Tail;
        reason = "The aligned start is occupied; placed below existing content.";
      }
      else
      {
        startRow = preferredStartRow;
        mode = preferredStartRow == firstPlacementRow ? PlacementMode.CaseStart : PlacementMode.Gap;
        reason = "Aligned with the corresponding image on the opposite side.";
      }
    }
    else if (request.PreferActiveGap && request.ActiveRow >= firstPlacementRow &&
      request.ActiveRow <= request.Layout.EndRow &&
      !relevantContents.Any(content => Covers(content, request.ActiveRow)) &&
      HasRequiredGapBefore(request.ActiveRow, relevantContents, request.ImageGapRows))
    {
      startRow = request.ActiveRow;
      mode = PlacementMode.Gap;
      reason = "ActiveCell identifies an unused gap in the selected side.";
    }
    else if (relevantContents.Length == 0)
    {
      startRow = firstPlacementRow;
      mode = PlacementMode.CaseStart;
      reason = "The selected side has no existing content.";
    }
    else
    {
      startRow = Math.Max(firstPlacementRow, ResolveTailStart(relevantContents, request.ImageGapRows));
    }

    if (startRow < 1 || startRow > MaximumWorksheetRow)
    {
      throw new InvalidOperationException("The placement start would exceed the Excel worksheet row limit.");
    }

    var requiredRows = CountRowsForHeight(
      startRow,
      fittedImage.HeightPoints + request.VerticalOffsetPoints,
      request.RowHeights,
      request.DefaultRowHeightPoints);
    var imageEndValue = (long)startRow + requiredRows - 1;
    if (imageEndValue > MaximumWorksheetRow)
    {
      throw new InvalidOperationException("The placement would exceed the Excel worksheet row limit.");
    }

    var imageEndRow = (int)imageEndValue;
    var insertions = new List<RowInsertion>();

    if (request.PreferredStartRow is not null || mode is PlacementMode.Gap)
    {
      var insertion = ResolveGapInsertion(startRow, imageEndRow, relevantContents, request.ImageGapRows);

      if (insertion is not null)
      {
        // Inserting through an existing picture leaves that picture covering the
        // inserted rows, so those rows cannot safely be removed by Undo.
        if (request.PreferredStartRow is not null && caseContents.Any(content =>
          IsImageLike(content) && content.StartRow < insertion.AtRow && content.EndRow >= insertion.AtRow))
          return Plan(request with { PreferredStartRow = null, PreferActiveGap = false });
        insertions.Add(insertion);
      }
    }

    var effectiveCaseEnd = (long)request.Layout.EndRow + insertions.Sum(insertion => (long)insertion.Count);
    if (effectiveCaseEnd > MaximumWorksheetRow)
    {
      throw new InvalidOperationException("The row insertion would exceed the Excel worksheet row limit.");
    }

    var lastExistingContentRow = (long)request.Layout.StartRow - 1;
    foreach (var content in caseContents)
    {
      lastExistingContentRow = Math.Max(lastExistingContentRow, content.EndRow);
    }
    // At this point only the gap insertion may exist. Moving rows at or
    // after its anchor preserves their order, so move only the maximum.
    if (insertions.Count != 0 && lastExistingContentRow >= insertions[0].AtRow)
    {
      lastExistingContentRow += insertions[0].Count;
    }
    var requiredCaseEnd = Math.Max(imageEndRow, lastExistingContentRow) + request.TailRows;
    if (requiredCaseEnd > MaximumWorksheetRow)
    {
      throw new InvalidOperationException("The placement would exceed the Excel worksheet row limit.");
    }

    if (requiredCaseEnd > effectiveCaseEnd)
    {
      insertions.Add(new RowInsertion(
        (int)effectiveCaseEnd + 1,
        (int)(requiredCaseEnd - effectiveCaseEnd),
        "Preserve the minimum Case tail after the new image."));
    }

    var sideColumns = request.Layout.RegionFor(request.Side);

    return new PlacementPlan(
      mode,
      startRow,
      imageEndRow,
      fittedImage,
      insertions,
      new CellReference(startRow, checked(sideColumns.FirstColumn + PlacementColumnInset)),
      reason) { VerticalOffsetPoints = request.VerticalOffsetPoints };
  }

  private static bool Covers(ContentSpan content, int row) =>
    content.StartRow <= row && content.EndRow >= row;

  private static bool HasRequiredGapBefore(
    int startRow,
    IReadOnlyList<ContentSpan> contents,
    int imageGapRows)
  {
    var previousImageEnd = contents
      .Where(content => IsImageLike(content) && content.EndRow < startRow)
      .Select(content => content.EndRow)
      .DefaultIfEmpty(int.MinValue)
      .Max();
    return previousImageEnd == int.MinValue || startRow > previousImageEnd + imageGapRows;
  }

  private static RowInsertion? ResolveGapInsertion(
    int startRow, int imageEndRow, IReadOnlyList<ContentSpan> contents, int imageGapRows)
  {
    var earliest = int.MaxValue;
    long requiredCount = 0;
    foreach (var content in contents)
    {
      if (content.StartRow <= startRow) continue;
      var clearance = IsImageLike(content) ? imageGapRows : 0;
      var required = (long)imageEndRow + clearance - content.StartRow + 1;
      if (required <= 0) continue;
      earliest = Math.Min(earliest, content.StartRow);
      requiredCount = Math.Max(requiredCount, required);
    }

    return requiredCount == 0 ? null : new RowInsertion(earliest, checked((int)requiredCount),
      "Create enough room at the ActiveCell gap without overwriting content or image spacing.");
  }

  private static bool IsImageLike(ContentSpan content) =>
    content.Kind is ContentKind.ManagedImage or ContentKind.Shape;

  private static int ResolveTailStart(IReadOnlyList<ContentSpan> contents, int imageGapRows)
  {
    var lastContentEnd = 0;
    var lastImageEnd = 0;
    foreach (var content in contents)
    {
      lastContentEnd = Math.Max(lastContentEnd, content.EndRow);
      if (IsImageLike(content)) lastImageEnd = Math.Max(lastImageEnd, content.EndRow);
    }

    var reservedBandEnd = (long)lastImageEnd + imageGapRows;
    return CheckedStartRow(lastImageEnd > 0 && lastContentEnd <= reservedBandEnd
      ? reservedBandEnd + 1
      : (long)lastContentEnd + imageGapRows + 1);
  }

  private static int CheckedStartRow(long row)
  {
    if (row < 1 || row > MaximumWorksheetRow)
    {
      throw new InvalidOperationException("The placement start would exceed the Excel worksheet row limit.");
    }

    return (int)row;
  }

  private static int CountRowsForHeight(
    int startRow,
    double requiredHeight,
    IReadOnlyDictionary<int, double> rowHeights,
    double defaultRowHeight)
  {
    var total = 0.0;
    var row = startRow;
    while (total < requiredHeight)
    {
      var height = rowHeights.GetValueOrDefault(row, defaultRowHeight);
      if (!double.IsFinite(height) || height < 0)
      {
        throw new InvalidOperationException($"Row {row} has an invalid height.");
      }

      total += height;
      if (row >= MaximumWorksheetRow && total < requiredHeight)
      {
        throw new InvalidOperationException("The image height exceeds the Excel worksheet row limit.");
      }

      row++;
    }

    return row - startRow;
  }

  private static void ValidateLayoutAndContents(PlacementRequest request)
  {
    if (request.Layout.StartRow < 1 ||
      request.Layout.EndRow < request.Layout.StartRow ||
      request.Layout.EndRow > MaximumWorksheetRow ||
      request.ActiveRow is < 1 or > MaximumWorksheetRow ||
      request.Layout.NewRegion.FirstColumn < 1 ||
      request.Layout.NewRegion.Count < 2 ||
      request.Layout.NewRegion.LastColumn > ExcelWorksheetLimits.MaximumColumn ||
      (request.Layout.OldRegion is { } old &&
        (old.FirstColumn < 1 || old.Count < 2 || old.LastColumn > ExcelWorksheetLimits.MaximumColumn ||
          (long)request.Layout.NewRegion.LastColumn + 1 != old.FirstColumn)))
    {
      throw new ArgumentException("The Case layout contains invalid worksheet coordinates.", nameof(request));
    }

    _ = request.Layout.RegionFor(request.Side);

    if (request.Contents.Any(content =>
      content.StartRow < request.Layout.StartRow ||
      content.EndRow > request.Layout.EndRow ||
      content.EndRow < content.StartRow))
    {
      throw new ArgumentException("Content spans must be fully contained by the selected Case.", nameof(request));
    }
  }
}
