using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class AutomaticPlacementServiceTests
{
  [TestMethod]
  public void AnalyzeSnapshot_ExposesCurrentCaseLabelForPreview()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(signals with
    {
      Anchors = [new CaseAnchorSignal(3, true, true, false, "1", "1")],
    });

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("1-1", result.CaseLabel);
    Assert.AreEqual(snapshot.LayoutSignals with { ActiveRow = 3 }, result.LayoutSignals);
  }

  [TestMethod]
  public void FormatCaseLabel_CombinesBothCaseColumns()
  {
    var anchor = new CaseAnchorSignal(3, true, true, false, "1", "2");

    Assert.AreEqual("1-2", ExcelAutomaticPlacementService.FormatCaseLabel(anchor));
  }

  [TestMethod]
  public void ConfirmedAnchors_KeepCanonicalLabelsForInheritedMajorNumber()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with
    {
      Anchors =
      [
        new CaseAnchorSignal(3, true, true, false, "1", "1"),
        new CaseAnchorSignal(33, false, true, true, null, "2"),
        new CaseAnchorSignal(63, true, true, true, "2", "1"),
        new CaseAnchorSignal(93, false, true, true, null, "2"),
      ],
    };

    var labels = ExcelAutomaticPlacementService.ConfirmedAnchors(signals)
      .Select(ExcelAutomaticPlacementService.FormatCaseLabel)
      .ToArray();

    CollectionAssert.AreEqual(new[] { "1-1", "1-2", "2-1", "2-2" }, labels);
  }

  [TestMethod]
  public void AnalyzeSnapshot_PartialCaseLabel_IsRejected()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json"));

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))],
      requestedCaseLabel: "2");

    Assert.IsFalse(result.Succeeded);
    StringAssert.Contains(result.Message, "X-X形式");
  }

  [TestMethod]
  public void NormalizeCaseLabel_AcceptsCommonFullWidthDash()
  {
    Assert.AreEqual("2-3", ExcelAutomaticPlacementService.NormalizeCaseLabel(" 2－3 "));
  }

  [TestMethod]
  public void AnalyzeSnapshot_CanonicalDuplicate_FailsClosedWithRows()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(source with
    {
      Anchors =
      [
        new CaseAnchorSignal(3, true, true, false, "1", "1"),
        new CaseAnchorSignal(53, true, true, true, "1", "1"),
      ],
    });

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))],
      requestedCaseLabel: "1-1");

    Assert.IsFalse(result.Succeeded);
    StringAssert.Contains(result.Message, "行: 3, 53");
  }

  [TestMethod]
  public void AnalyzeSnapshot_RequestedCaseLabel_OverridesActiveCase()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(source with
    {
      Anchors =
      [
        new CaseAnchorSignal(3, true, true, false, "1", "1"),
        new CaseAnchorSignal(53, true, true, true, "1", "2"),
      ],
    });

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))],
      requestedCaseLabel: "1-1");

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("1-1", result.CaseLabel);
    Assert.AreEqual(3, result.AnalysisRow);
    Assert.AreEqual(3, result.LayoutAnalysis!.Layout!.StartRow);
  }

  [TestMethod]
  public void AnalyzeSnapshot_ActiveCellAboveFirstCase_UsesFirstUnoccupiedCase()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with
    {
      ActiveRow = 1,
      Anchors =
      [
        new CaseAnchorSignal(3, true, true, false, "1", "1"),
        new CaseAnchorSignal(53, true, true, true, "1", "2"),
      ],
    };
    var snapshot = Snapshot(signals) with
    {
      ActiveCell = new CellReference(1, 1),
      Shapes = [new SnapshotShape("existing", 4, 20, 4, 10, true)],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("1-2", result.CaseLabel);
    Assert.AreEqual(53, result.AnalysisRow);
    Assert.AreEqual(new CellReference(55, 4), result.Steps[0].Plan.FocusCell);
  }

  [TestMethod]
  public void AnalyzeSnapshot_OutsideCases_SameCaseModeUsesEmptyOppositeSideFirst()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with { ActiveRow = 1 };
    var snapshot = Snapshot(signals) with
    {
      ActiveCell = new CellReference(1, 1),
      Shapes = [new SnapshotShape("existing-new", 4, 20, 4, 10, true)],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))],
      sameCaseThenNext: true);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("1-1", result.CaseLabel);
    Assert.AreEqual(EvidenceSide.Old, result.ResolvedSide);
    Assert.AreEqual(new CellReference(5, 19), result.Steps[0].Plan.FocusCell);
  }

  [TestMethod]
  public void AnalyzeSnapshot_ActiveCellBelowEvidence_UsesFirstUnoccupiedCase()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with { ActiveRow = 200 };
    var snapshot = Snapshot(signals) with { ActiveCell = new CellReference(200, 1) };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("1-1", result.CaseLabel);
    Assert.AreEqual(3, result.AnalysisRow);
  }

  [TestMethod]
  public void AnalyzeSnapshot_ActiveCellOutsideCases_FailsWhenEveryCaseIsOccupied()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with { ActiveRow = 1 };
    var snapshot = Snapshot(signals) with
    {
      ActiveCell = new CellReference(1, 1),
      Shapes =
      [
        new SnapshotShape("first", 4, 20, 4, 10, true),
        new SnapshotShape("second", 54, 70, 4, 10, true),
      ],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsFalse(result.Succeeded);
    StringAssert.Contains(result.Message, "未配置のCaseがありません");
  }

  [TestMethod]
  public void AnalyzeSnapshot_UnknownRequestedCaseLabel_FailsClearly()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(source with
    {
      Anchors =
      [
        new CaseAnchorSignal(3, true, true, false, "1", "1"),
        new CaseAnchorSignal(53, true, true, true, "1", "2"),
      ],
    });

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))],
      requestedCaseLabel: "9-9");

    Assert.IsFalse(result.Succeeded);
    StringAssert.Contains(result.Message, "Case '9-9' が見つかりません");
  }

  [TestMethod]
  public void AnalyzeSnapshot_DefaultPlacement_IgnoresActiveCellGap()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(signals);

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.HasCount(1, result.Steps);
    Assert.AreEqual(PlacementMode.CaseStart, result.Steps[0].Plan.Mode);
    Assert.AreEqual(55, result.Steps[0].Plan.StartRow);
    Assert.AreEqual(new CellReference(55, 4), result.Steps[0].Plan.FocusCell);
    Assert.IsFalse(string.IsNullOrWhiteSpace(result.SnapshotFingerprint));
  }

  [TestMethod]
  [DataRow(EvidenceSide.New, false)]
  [DataRow(EvidenceSide.Old, true)]
  public void AnalyzeSnapshot_SameSideBatchMatchesFullOccupancyAfterEveryInsertion(
    EvidenceSide side, bool includeFollowingCaseHeights)
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json");
    var heights = Enumerable.Range(3, includeFollowingCaseHeights ? 100 : 50)
      .ToDictionary(row => row, row => row % 7 == 0 ? 0d : row % 3 == 0 ? 18.75 : 13.5);
    var original = heights.ToArray();
    var selected = side == EvidenceSide.New ? 4 : 19;
    var opposite = side == EvidenceSide.New ? 19 : 4;
    var snapshot = Snapshot(signals) with
    {
      RowHeights = heights,
      Shapes =
      [
        new("opposite", 45, 51, opposite, opposite + 6, true),
        new("crossing", 13, 18, 16, 20, false),
        new("existing", 5, 10, selected, selected + 6, true),
      ],
      Cells = [new(19, selected, false, true, false, false)],
    };
    var images = Enumerable.Range(0, 64).Select(i =>
      new AutomaticPlacementImage($"{i}.png", new(120 + i, 30 + i % 5 * 20))
      { ScaleOverride = i % 3 == 0 ? 0.75 : null }).ToArray();
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot, side, images, preferActiveGap: true, horizontalMarginPoints: 8, requestedCaseLabel: "1-1");

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.HasCount(images.Length, result.Steps);
    Assert.IsTrue(result.CompletesCaseAfterPlacement);
    CollectionAssert.AreEqual(original, heights.ToArray());
    // Independent model: retain every span and rebuild every measured row after each insertion.
    var layout = new EvidenceCaseLayout(3, 52, new(3, 17), new(18, 32));
    var contents = new ContentOccupancyAnalyzer().Analyze(snapshot, layout).ToList();
    var planner = new PlacementPlanner(new ImageSizingService());
    const double width = 14 * 20 - 2 * 8;
    for (var i = 0; i < images.Length; i++)
    {
      var expected = planner.Plan(new PlacementRequest(layout, side, images[i].Dimensions, width,
        i == 0 ? 3 : layout.EndRow, i == 0, contents, heights, ScaleOverride: images[i].ScaleOverride));
      var actual = result.Steps[i];
      Assert.AreEqual(new AutomaticPlacementStep(i, images[i],
        expected with { Insertions = actual.Plan.Insertions }, width), actual, $"Image {i}");
      CollectionAssert.AreEqual(expected.Insertions.ToArray(), actual.Plan.Insertions.ToArray());
      foreach (var insertion in expected.Insertions)
      {
        Assert.AreEqual(layout.EndRow + 1, insertion.AtRow);
        layout = layout with { EndRow = layout.EndRow + insertion.Count };
        heights = heights.ToDictionary(pair => pair.Key < insertion.AtRow ? pair.Key : pair.Key + insertion.Count,
          pair => pair.Value);
      }
      contents.Add(new(side, expected.StartRow, expected.EndRow, ContentKind.ManagedImage));
    }
  }

  [TestMethod]
  public void BatchImageFailure_UnverifiedRollbackPreservesEarlierImagesAndAllInsertedRows()
  {
    var service = new ExcelAutomaticPlacementService();
    foreach (var side in new[] { EvidenceSide.New, EvidenceSide.Old })
    foreach (var nextRow in new[] { 13, 53 })
    foreach (var count in new[] { 2, 3, 4 })
    {
      var signals = FixtureLoader.LoadLayout("default-final-case.json") with
      {
        Anchors = [new(3, true, true, false, "1", "1"), new(nextRow, true, true, false, "1", "2")],
      };
      var images = Enumerable.Range(0, count).Select(i =>
        new AutomaticPlacementImage($"{i}.png", new(120, 80))).ToArray();
      var analysis = service.AnalyzeSnapshot(Snapshot(signals), side, images, requestedCaseLabel: "1-1");
      Assert.IsTrue(analysis.Succeeded, analysis.Message);
      Assert.HasCount(count, analysis.Steps);

      // The final picture failed after its own row insertions, before joining the verified images.
      var rows = analysis.Steps.SelectMany(step => step.Plan.Insertions)
        .Select(row => new AppliedRowInsertion("Evidence", row.AtRow, row.Count, row.Reason)).ToArray();
      Assert.AreEqual(nextRow == 13, analysis.Steps[^1].Plan.Insertions.Count > 0);
      var placed = analysis.Steps.Take(count - 1).Select(step =>
      {
        var cell = step.Plan.FocusCell;
        var metadata = new ManagedShapeMetadata(1, side, cell);
        var target = new ManagedShapeTarget($"EST_IMG_{step.Index:X32}", "Evidence", metadata.Serialize(),
          metadata, cell, 0, (cell.Row - 1) * 15 + 2, 120, 80);
        return new AutomaticPlacedImage(step.Index, target.ShapeName, "Evidence", cell, true, target, step.Plan);
      }).ToArray();

      foreach (var (unknown, recovered) in new[] { (true, false), (false, true), (false, false) })
      {
        var failure = ImagePlacementResult.Failed($"image {count}") with { MutationMayHaveOccurred = unknown };
        var calls = 0;
        var compensation = new AutomaticPlacementResult(false, recovered, analysis, placed, rows,
          recovered ? [] : ["delete failed"], recovered ? "compensated" : "stop");
        var result = ExcelAutomaticPlacementService.HandleImageFailure(analysis, [.. placed], [.. rows], failure, () =>
        {
          calls++;
          return compensation;
        });
        Assert.AreEqual(unknown ? 0 : 1, calls, $"{side}, next CASE row {nextRow}, image {count}");
        Assert.IsFalse(result.Succeeded);
        Assert.AreEqual(recovered, result.CompensationSucceeded);
        Assert.AreSame(failure, result.ImageFailure);
        Assert.AreSame(analysis, result.Analysis);
        if (!unknown)
        {
          Assert.AreEqual(compensation with { ImageFailure = failure }, result);
          continue;
        }
        CollectionAssert.AreEqual(placed, result.PlacedImages.ToArray());
        CollectionAssert.AreEqual(rows, result.AppliedInsertions.ToArray());
        CollectionAssert.AreEqual(new[] { failure.Message }, result.CompensationErrors.ToArray());
        Assert.AreEqual(failure.Message, result.Message);
      }
    }
  }

  [TestMethod]
  public void AnalyzeSnapshot_SameSideBatchRejectsInvalidHeightReachedByLaterImage()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(signals) with { RowHeights = new Dictionary<int, double> { [62] = double.NaN } };
    var image = new AutomaticPlacementImage("image.png", new(120, 60));
    var service = new ExcelAutomaticPlacementService();
    Assert.IsTrue(service.AnalyzeSnapshot(snapshot, EvidenceSide.New, [image]).Succeeded);
    var failed = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, [image, image]);
    Assert.IsFalse(failed.Succeeded);
    Assert.IsEmpty(failed.Steps);
    StringAssert.Contains(failed.Message, "Row 62");
  }

  [TestMethod]
  public void AnalyzeSnapshot_ProtectedSheet_FailsWithoutPlan()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json")) with
    {
      IsProtected = true,
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))]);

    Assert.IsFalse(result.Succeeded);
    Assert.IsEmpty(result.Steps);
    StringAssert.Contains(result.Message, "保護");
  }

  [TestMethod]
  public void AnalyzeSnapshot_CustomMargin_ReducesAvailableWidthOnBothSides()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json"));
    var image = new[] { new AutomaticPlacementImage("image.png", new ImageDimensions(1_000, 500)) };
    var service = new ExcelAutomaticPlacementService();

    var defaultMargin = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, image, horizontalMarginPoints: 6);
    var wideMargin = service.AnalyzeSnapshot(snapshot, EvidenceSide.New, image, horizontalMarginPoints: 20);

    Assert.IsTrue(defaultMargin.Succeeded, defaultMargin.Message);
    Assert.IsTrue(wideMargin.Succeeded, wideMargin.Message);
    Assert.AreEqual(28, defaultMargin.Steps[0].AvailableWidthPoints - wideMargin.Steps[0].AvailableWidthPoints, 0.001);
  }

  [TestMethod]
  public void AnalyzeSnapshot_PairsOppositeImageByOrdinal_AtTheLargerDisplayedWidth()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var snapshot = Snapshot(signals) with
    {
      Shapes = [new SnapshotShape("old-1", 5, 10, 19, 25, true)
      {
        WidthPoints = 100,
        HeightPoints = 50,
        SourceDimensions = new ImageDimensions(200, 100),
        VerticalOffsetPoints = 7.25,
      }],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("new.png", new ImageDimensions(100, 50))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    var pair = result.Steps[0].Pair ?? throw new AssertFailedException("Expected an opposite-side pair.");
    Assert.AreEqual("old-1", pair.ShapeName);
    Assert.AreEqual(1, pair.Scale, 0.001);
    Assert.AreEqual(0.5, pair.ReferenceScale!.Value, 0.001);
    Assert.AreEqual(100, pair.Width, 0.001);
    Assert.AreEqual(100, result.Steps[0].Plan.Image.WidthPoints, 0.001);
    Assert.AreEqual(5, result.Steps[0].Plan.StartRow);
    Assert.AreEqual(7.25, result.Steps[0].Plan.VerticalOffsetPoints);
    Assert.AreEqual(7.25, pair.VerticalOffsetPoints);
  }

  [TestMethod]
  [DataRow(false)]
  [DataRow(true)]
  public void AnalyzeSnapshot_UsesActualPairTopAndReservesSpaceForNegativeOffsets(bool preserveReferenceSize)
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    foreach (var offset in new[] { -2.5, -1d, -0.3, 0, 7.25, -1.001, double.NaN, double.PositiveInfinity, double.NegativeInfinity })
    {
      var snapshot = Snapshot(signals) with
      {
        Shapes = [new SnapshotShape("old-1", 5, 10, 19, 25, true)
        {
          WidthPoints = 100, HeightPoints = 50, TopPoints = 60,
          SourceDimensions = new ImageDimensions(200, 100), VerticalOffsetPoints = offset,
        }],
      };
      var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.New,
        [new AutomaticPlacementImage("new.png", new ImageDimensions(100, 50)) { PreserveReferenceSize = preserveReferenceSize }]);
      var accepted = double.IsFinite(offset);
      Assert.AreEqual(accepted, result.Succeeded, $"Offset={offset}: {result.Message}");
      if (accepted)
      {
        Assert.AreEqual(Math.Max(0, offset), result.Steps[0].Plan.VerticalOffsetPoints);
        Assert.AreEqual(snapshot.Shapes[0].TopPoints, result.Steps[0].Pair!.TargetTopPoints);
        Assert.AreEqual(offset, snapshot.Shapes[0].VerticalOffsetPoints);
      }
    }
  }

  [TestMethod]
  public void AnalyzeSnapshot_RejectsCaseOutsideShapeScope()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json")) with
    {
      ShapeScope = (20, 30),
    };
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(100, 50))]);
    Assert.IsFalse(result.Succeeded);
  }

  [TestMethod]
  public void AnalyzeSnapshot_PairedWidthUsesTheLargerImageButRespectsBothSides()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var snapshot = Snapshot(signals) with
    {
      Shapes = [new SnapshotShape("old-1", 5, 10, 19, 25, true)
      {
        WidthPoints = 120,
        HeightPoints = 60,
        SourceDimensions = new ImageDimensions(120, 60),
      }],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("new.png", new ImageDimensions(500, 250))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    var pair = result.Steps[0].Pair ?? throw new AssertFailedException("Expected an opposite-side pair.");
    Assert.AreEqual(268, pair.Width, 0.001);
    Assert.AreEqual(268d / 500d, pair.Scale, 0.001);
    Assert.AreEqual(268d / 120d, pair.ReferenceScale!.Value, 0.001);
    Assert.AreEqual(268, result.Steps[0].Plan.Image.WidthPoints, 0.001);
  }

  [TestMethod]
  public void AnalyzeSnapshot_PairsSecondImageByOrdinal_NotNearestImage()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var snapshot = Snapshot(signals) with
    {
      Shapes =
      [
        new SnapshotShape("new-2", 20, 25, 4, 10, true) { WidthPoints = 120, HeightPoints = 60, SourceDimensions = new ImageDimensions(120, 60) },
        new SnapshotShape("new-1", 5, 10, 4, 10, true) { WidthPoints = 80, HeightPoints = 40, SourceDimensions = new ImageDimensions(100, 50) },
        new SnapshotShape("old-1", 5, 10, 19, 25, true) { WidthPoints = 90, HeightPoints = 45, SourceDimensions = new ImageDimensions(90, 45) },
      ],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.Old,
      [new AutomaticPlacementImage("old.png", new ImageDimensions(60, 30))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    var pair = result.Steps[0].Pair ?? throw new AssertFailedException("Expected the second opposite-side image.");
    Assert.AreEqual("new-2", pair.ShapeName);
    Assert.AreEqual(2, pair.Scale, 0.001);
    Assert.AreEqual(20, result.Steps[0].Plan.StartRow);
  }

  [TestMethod]
  public void AnalyzeSnapshot_LegacyPairMatchesDisplayedWidth()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var snapshot = Snapshot(signals) with
    {
      Shapes = [new SnapshotShape("legacy-old", 5, 10, 19, 25, true)
      {
        WidthPoints = 100,
        HeightPoints = 50,
      }],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(
      snapshot,
      EvidenceSide.New,
      [new AutomaticPlacementImage("new.png", new ImageDimensions(50, 25))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    var pair = result.Steps[0].Pair ?? throw new AssertFailedException("Expected a legacy opposite-side pair.");
    Assert.IsTrue(pair.Legacy);
    Assert.AreEqual(2, pair.Scale, 0.001);
    Assert.AreEqual(100, pair.Width, 0.001);
  }

  [TestMethod]
  public void AnalyzeSnapshot_NextBandStartsBelowBothSides()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      Shapes = [new SnapshotShape("new-1", 5, 10, 4, 10, true),
        new SnapshotShape("old-1", 5, 20, 19, 25, true)],
    };
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.New,
      [new AutomaticPlacementImage("new.png", new ImageDimensions(60, 30))]);
    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual(23, result.Steps[0].Plan.StartRow);
  }

  [TestMethod]
  public void AnalyzeSnapshot_RecoveryKeepsReferenceGeometryAndBandSpacing()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      Shapes = [new SnapshotShape("new-1", 5, 10, 4, 10, true)
        { WidthPoints = 60, HeightPoints = 30, SourceDimensions = new ImageDimensions(120, 60) },
        new SnapshotShape("new-2", 15, 20, 4, 10, true)],
    };
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.Old,
      [new AutomaticPlacementImage("old.png", new ImageDimensions(120, 600)) { PreserveReferenceSize = true }]);
    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual(0.5, result.Steps[0].Plan.Image.Scale, 0.001);
    Assert.AreEqual(60d, result.Steps[0].Pair!.Width);
    Assert.AreEqual(30d, result.Steps[0].Pair!.Height);
    Assert.AreEqual(5, result.Steps[0].Plan.StartRow);
    var insertion = result.Steps[0].Plan.Insertions.Single(row => row.AtRow == 15);
    Assert.IsGreaterThan(result.Steps[0].Plan.EndRow + 2, 15 + insertion.Count);
    Assert.IsFalse(new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot with { IsProtected = true },
      EvidenceSide.Old, [new AutomaticPlacementImage("old.png", new ImageDimensions(120, 600))
        { PreserveReferenceSize = true }]).Succeeded);
  }

  [TestMethod]
  public void AnalyzeSnapshot_ReanalysisKeepsTheOriginalPairedShapeAfterItsOrderChanges()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      // new-1 was relocated below new-2 while making room for the matching OLD image.
      Shapes =
      [
        new SnapshotShape("new-2", 5, 10, 4, 10, true),
        new SnapshotShape("new-1", 30, 35, 4, 10, true)
        {
          WidthPoints = 60, HeightPoints = 30, SourceDimensions = new ImageDimensions(120, 60),
        },
      ],
    };

    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.Old,
      [new AutomaticPlacementImage("old.png", new ImageDimensions(120, 60))
      {
        ReferenceShapeName = "new-1",
      }]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("new-1", result.Steps[0].Pair!.ShapeName);
    Assert.AreEqual(30, result.Steps[0].Plan.StartRow);
  }

  [TestMethod]
  public void AnalyzeSnapshot_OrdinalKeepsTopAndNameTieBreakers()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      Shapes =
      [
        Original("a-last", 91),
        Original("z-second", 90),
        Original("b-first", 90),
        new SnapshotShape("old", 5, 9, 19, 25, true),
      ],
    };
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.Old,
      [new AutomaticPlacementImage("image.png", new(120, 60))]);

    Assert.IsTrue(result.Succeeded, result.Message);
    Assert.AreEqual("z-second", result.Steps[0].Pair?.ShapeName);

    static SnapshotShape Original(string name, double top) =>
      new(name, 20, 24, 4, 10, true) { TopPoints = top, WidthPoints = 120, HeightPoints = 60 };
  }

  [TestMethod]
  public void AnalyzeSnapshot_KeepsLargeUnicodeFingerprintAndDetectsGeometryChanges()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var snapshot = Snapshot(signals) with
    {
      WorksheetName = new string('名', 15) + "📷",
      Shapes = Enumerable.Range(0, 180).Reverse()
        .Select(i => new SnapshotShape($"画像📷-{i}", 60, 61, 4, 5, false) { TopPoints = 0.25 }).ToArray(),
    };
    var service = new ExcelAutomaticPlacementService();
    AutomaticPlacementImage[] images = [new("image.png", new(120, 60))];

    var baseline = service.AnalyzeSnapshot(snapshot, EvidenceSide.Old, images);
    Assert.IsTrue(baseline.Succeeded, baseline.Message);
    Assert.AreEqual("2FF324BEFF467007BCA87BFAA0518399A914F207BAEA4126455E7DEE7757632C", baseline.SnapshotFingerprint);
    var changed = snapshot.Shapes.ToArray();
    changed[0] = changed[0] with { TopPoints = 0.5 };
    var updated = service.AnalyzeSnapshot(snapshot with { Shapes = changed }, EvidenceSide.Old, images);
    Assert.IsTrue(updated.Succeeded, updated.Message);
    Assert.AreNotEqual(baseline.SnapshotFingerprint, updated.SnapshotFingerprint);
  }

  [TestMethod]
  public void AnalyzeSnapshot_PairedPlacementMakesRoomForExistingCells()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      Shapes = [new SnapshotShape("new-1", 5, 7, 4, 10, true)
        { WidthPoints = 60, HeightPoints = 30, SourceDimensions = new ImageDimensions(120, 60) }],
      Cells = [new SnapshotCell(12, 19, true, false, false, false)],
    };
    var service = new ExcelAutomaticPlacementService();
    var images = new[] { new AutomaticPlacementImage("old.png", new ImageDimensions(120, 240)) };
    var recovered = service.AnalyzeSnapshot(snapshot, EvidenceSide.Old, images);
    Assert.IsTrue(recovered.Succeeded, recovered.Message);
    var plan = recovered.Steps[0].Plan;
    Assert.AreEqual(5, plan.StartRow);
    var insertion = plan.Insertions.Single(row => row.AtRow == 12);
    Assert.IsGreaterThan(plan.EndRow, 12 + insertion.Count);
    var blocked = service.AnalyzeSnapshot(snapshot with
    {
      Cells = [new SnapshotCell(5, 19, true, false, false, false)],
    }, EvidenceSide.Old, images);
    Assert.IsTrue(blocked.Succeeded, blocked.Message);
    Assert.IsGreaterThan(5, blocked.Steps[0].Plan.StartRow,
      "An occupied starting cell must be preserved by placing below it.");
    Assert.AreEqual(blocked.Steps[0].Plan.StartRow, blocked.Steps[0].Pair!.TargetStartRow,
      "The existing reference and the new image must move to the same start row.");
  }

  [TestMethod]
  public void AnalyzeSnapshot_TallBackfillReservesRowsBeforeOppositeSecondImage()
  {
    var snapshot = Snapshot(FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 }) with
    {
      Shapes = [new SnapshotShape("new-1", 5, 10, 4, 10, true)
        { WidthPoints = 120, HeightPoints = 60, SourceDimensions = new ImageDimensions(120, 60) },
        new SnapshotShape("new-2", 15, 20, 4, 10, true)],
    };
    var result = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.Old,
      [new AutomaticPlacementImage("old.png", new ImageDimensions(120, 240))]);
    Assert.IsTrue(result.Succeeded, result.Message);
    var plan = result.Steps[0].Plan;
    Assert.AreEqual(5, plan.StartRow);
    var insertion = plan.Insertions.Single(row => row.AtRow == 15);
    Assert.IsGreaterThan(plan.EndRow + 2, 15 + insertion.Count);
  }

  [TestMethod]
  public void ManagedShapeMetadata_RoundTripsScaleAndKeepsLegacyFormatReadable()
  {
    var modern = new ManagedShapeMetadata(1, EvidenceSide.New, new CellReference(5, 4))
    {
      SourceDimensions = new ImageDimensions(800, 400),
      AppliedScale = 0.5,
    };
    Assert.IsTrue(ManagedShapeMetadata.TryParse(modern.Serialize(), out var parsed));
    Assert.AreEqual(new ImageDimensions(800, 400), parsed.SourceDimensions);
    Assert.AreEqual(0.5, parsed.AppliedScale!.Value, 0.001);

    var legacy = new ManagedShapeMetadata(1, EvidenceSide.Old, new CellReference(5, 19)).Serialize();
    Assert.IsTrue(ManagedShapeMetadata.TryParse(legacy, out var legacyParsed));
    Assert.IsNull(legacyParsed.SourceDimensions);
    Assert.IsNull(legacyParsed.AppliedScale);
  }

  [TestMethod]
  public void ManagedShapeMetadata_RequiresExactPrefixAndCompactGuid()
  {
    const string id = "0123456789abcdef0123456789ABCDEF";
    Assert.IsTrue(ManagedShapeMetadata.IsManagedName("EST_IMG_" + id));
    Assert.IsFalse(ManagedShapeMetadata.IsManagedName("est_img_" + id));
    Assert.IsFalse(ManagedShapeMetadata.IsManagedName("EST_IMG_" + id + "x"));
    Assert.IsFalse(ManagedShapeMetadata.IsManagedName("EST_IMG_01234567-89ab-cdef-0123-456789abcdef"));
  }

  [TestMethod]
  public void ManagedShapeMetadata_UsesLastValidIdentityAndFirstNumericFields()
  {
    const string text = ManagedShapeMetadata.Prefix +
      "|SourceH=4e2|Side=New|Cell=R5C4|Scale= 0.5 |Unknown=x||SourceW=800|" +
      "Side=Old|Cell=R1048576C16384|Side=2|Cell=R1048577C4|SourceW=1|SourceH=2|Scale=3|";
    Assert.IsTrue(ManagedShapeMetadata.TryParse(text, out var parsed));
    Assert.AreEqual(new ManagedShapeMetadata(1, EvidenceSide.Old, new(1048576, 16384))
    {
      SourceDimensions = new(800, 400),
      AppliedScale = 0.5,
    }, parsed);
  }

  [TestMethod]
  [DataRow("SourceW=|SourceW=800|SourceH=400|Scale=|Scale=1")]
  [DataRow("SourceW=800|SourceH=NaN|SourceH=400|Scale=Infinity")]
  [DataRow("SourceW=-1|SourceH=400|Scale=0")]
  public void ManagedShapeMetadata_InvalidOptionalFieldsDoNotOverrideIdentity(string fields)
  {
    Assert.IsTrue(ManagedShapeMetadata.TryParse(
      ManagedShapeMetadata.Prefix + "Side=New|Cell=R5C4|" + fields, out var parsed));
    Assert.AreEqual(new ManagedShapeMetadata(1, EvidenceSide.New, new(5, 4)), parsed);
  }

  [TestMethod]
  [DataRow("Side=new|Cell=R5C4")]
  [DataRow("Side=2|Cell=R5C4")]
  [DataRow("Side=Old|Cell=R0C4")]
  [DataRow("Side=Old|Cell=R5C16385")]
  [DataRow("Side=Old|Cell=R5C4C2")]
  public void ManagedShapeMetadata_RejectsInvalidIdentity(string fields)
  {
    Assert.IsFalse(ManagedShapeMetadata.TryParse(ManagedShapeMetadata.Prefix + fields, out var parsed));
    Assert.IsNull(parsed);
  }

  [TestMethod]
  public void ContentOccupancy_IgnoresShapeOutsideEvidenceColumns_ButKeepsCrossSideShape()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json");
    var snapshot = Snapshot(signals) with
    {
      Shapes =
      [
        new SnapshotShape("outside", 60, 61, 1, 2, false),
        new SnapshotShape("cross-side", 62, 63, 17, 18, false),
      ],
    };
    var layout = new CaseLayoutAnalyzer().Analyze(signals).Layout!;

    var spans = new ContentOccupancyAnalyzer().Analyze(snapshot, layout);

    Assert.HasCount(1, spans);
    Assert.AreEqual("cross-side", snapshot.Shapes[1].Name);
    Assert.IsNull(spans[0].Side);
    Assert.AreEqual(62, spans[0].StartRow);
  }

  [TestMethod]
  public void CompletedCase_RequiresManagedImageOnEachSide()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var layout = new CaseLayoutAnalyzer().Analyze(signals).Layout!;
    var newOnly = Snapshot(signals) with
    {
      Shapes =
      [
        new SnapshotShape("new", 5, 10, 4, 10, true),
        new SnapshotShape("unmanaged-old", 5, 10, 19, 25, false),
      ],
    };
    var bothSides = newOnly with
    {
      Shapes = newOnly.Shapes.Append(new SnapshotShape("old", 5, 10, 19, 25, true)).ToArray(),
    };

    Assert.IsFalse(ExcelCaseMaintenanceService.HasBothSides(newOnly, layout));
    Assert.IsTrue(ExcelCaseMaintenanceService.HasBothSides(bothSides, layout));
  }

  [TestMethod]
  public void AnalyzeSnapshot_ReportsWhetherPlacementCanCompleteCase()
  {
    var signals = FixtureLoader.LoadLayout("default-final-case.json") with { ActiveRow = 3 };
    var image = new[] { new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60)) };
    var withoutOpposite = Snapshot(signals);
    var withOld = withoutOpposite with
    {
      Shapes = [new SnapshotShape("old", 5, 10, 19, 25, true)],
    };

    var incomplete = new ExcelAutomaticPlacementService().AnalyzeSnapshot(withoutOpposite, EvidenceSide.New, image);
    var complete = new ExcelAutomaticPlacementService().AnalyzeSnapshot(withOld, EvidenceSide.New, image);

    Assert.IsFalse(incomplete.CompletesCaseAfterPlacement);
    Assert.IsTrue(complete.CompletesCaseAfterPlacement);
  }

  [TestMethod]
  public void ManyCases_NavigationAndPreviewDoNotRescanAllAnchorsForEachCase()
  {
    const int count = 500;
    var anchors = new CountingList<CaseAnchorSignal>(Enumerable.Range(1, count).Select(i =>
      new CaseAnchorSignal(3 + (i - 1) * 10, i == 1, true, false, i == 1 ? "１" : null, i.ToString())).ToArray());
    var headers = new CountingList<int>([18]);
    var signals = new SheetLayoutSignals(1, 5002, 5002, 3, 32, anchors, [], [], headers) { NewHeaderColumns = [3] };
    var shapes = new CountingList<SnapshotShape>([new SnapshotShape("crossing", 4, 4992, 4, 25, false)]);
    var snapshot = Snapshot(signals) with
    {
      ActiveCell = new CellReference(1, 1),
      Shapes = shapes,
    };

    var blocks = new ExcelCaseNavigationService().AvailableBlocks(snapshot, EvidenceSide.Old, sameCaseThenNext: true);
    var navigationPasses = anchors.Passes;
    var headerPasses = headers.Passes;
    Assert.HasCount(2 * count, blocks);
    Assert.AreEqual(EvidenceSide.New, blocks[^2].Side);
    Assert.AreEqual(EvidenceSide.Old, blocks[^1].Side);
    Assert.AreEqual(4993, blocks[^1].Layout.StartRow);
    Assert.IsFalse(blocks[^1].Layout.CanDeleteTrailingRows);

    var preview = new ExcelAutomaticPlacementService().AnalyzeSnapshot(snapshot, EvidenceSide.New,
      [new AutomaticPlacementImage("image.png", new ImageDimensions(120, 60))], sameCaseThenNext: true);
    var previewPasses = anchors.Passes - navigationPasses;
    Assert.IsTrue(preview.Succeeded, preview.Message);
    Assert.AreEqual("1-500", preview.CaseLabel);
    Assert.AreEqual(new CellReference(4995, 4), preview.Steps[0].Plan.FocusCell);
    Console.WriteLine($"Anchor passes: navigation={navigationPasses}, preview={previewPasses}. Shape passes: {shapes.Passes}");
    Assert.IsTrue(navigationPasses <= 3 && previewPasses <= 8);
    Assert.IsLessThanOrEqualTo(10, shapes.Passes, "Repeated shape scans");
    Assert.IsLessThanOrEqualTo(3, headerPasses, "Repeated header scans during navigation");
    Assert.IsLessThanOrEqualTo(8, headers.Passes - headerPasses, "Repeated header scans during preview");
  }

  private sealed class CountingList<T>(T[] items) : IReadOnlyList<T>
  {
    public int Passes { get; private set; }
    public int Count => items.Length;
    public T this[int index] => items[index];
    public IEnumerator<T> GetEnumerator()
    {
      Passes++;
      return ((IEnumerable<T>)items).GetEnumerator();
    }
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
  }

  [TestMethod]
  public void CaseNavigation_ResolvesConfirmedPreviousAndNextAnchors()
  {
    var source = FixtureLoader.LoadLayout("default-final-case.json");
    var signals = source with
    {
      ActiveRow = 60,
      Anchors = source.Anchors.Append(new CaseAnchorSignal(103, false, true, true, null, "3")).ToArray(),
    };

    var previous = ExcelCaseNavigationService.ResolveTargetRow(signals, CaseNavigationDirection.Previous);
    var next = ExcelCaseNavigationService.ResolveTargetRow(signals, CaseNavigationDirection.Next);

    Assert.AreEqual(3, previous);
    Assert.AreEqual(103, next);
  }

  [TestMethod]
  public void CaseNavigation_CrossesSheetsInTabOrderWithoutWrapping()
  {
    string[] names = ["表紙", "B10", "帳票", "B2"];
    CollectionAssert.AreEqual(new[] { "帳票" },
      ExcelCaseNavigationService.AdjacentWorksheetNames(names, "B10", CaseNavigationDirection.Next).ToArray());
    CollectionAssert.AreEqual(new[] { "B10" },
      ExcelCaseNavigationService.AdjacentWorksheetNames(names, "帳票", CaseNavigationDirection.Previous).ToArray());
    Assert.HasCount(0, ExcelCaseNavigationService.AdjacentWorksheetNames(names, "B2", CaseNavigationDirection.Next));
    Assert.HasCount(0, ExcelCaseNavigationService.AdjacentWorksheetNames(names, "表紙", CaseNavigationDirection.Previous));
  }

  private static SheetSnapshot Snapshot(SheetLayoutSignals signals) =>
    new(
      "Evidence",
      new CellReference(signals.ActiveRow, 3),
      1,
      signals.RawUsedLastRow,
      1,
      signals.ObservedLastEvidenceColumn ?? 32,
      false,
      false,
      signals,
      [],
      [],
      Enumerable.Range(1, signals.RawUsedLastRow).ToDictionary(row => row, _ => 15.0),
      Enumerable.Range(3, 30).ToDictionary(column => column, _ => 20.0));
}
