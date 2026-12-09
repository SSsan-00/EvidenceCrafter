using EvidenceCrafter.Core.Models;
using EvidenceCrafter.Core.Services;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class TrailingRowDeletionPlannerTests
{
  private readonly TrailingRowDeletionPlanner planner = new();

  [TestMethod]
  public void Plan_ExhaustiveSmallSuffix_StopsOnEveryOccupancyKindOrMissingRow()
  {
    // 0=verified free, 1=missing, 2..6=each independent reason not to delete.
    const int first = 7, last = 10;
    for (var sample = 0; sample < 2401; sample++)
    {
      var remaining = sample;
      var rows = new List<RowSafetyState>();
      var lastBlocked = first - 1;
      for (var row = first; row <= last; row++)
      {
        var state = remaining % 7;
        remaining /= 7;
        if (state != 0) lastBlocked = row;
        if (state != 1)
          rows.Add(new(row, state == 2, state == 3, state == 4, state == 5, state == 6));
      }

      rows.Add(new(last + 1, false, false, false, false, false)); // structural boundary
      rows.Add(new(first - 1, false, false, false, false, false)); // required tail
      rows.Reverse();
      var actual = planner.Plan(3, last + 1, 4, 2, rows);
      CollectionAssert.AreEqual(Enumerable.Range(lastBlocked + 1, last - lastBlocked).ToArray(),
        actual.ToArray(), $"state={sample}");
    }
  }

  [TestMethod]
  public void Plan_DeletesOnlyRowsBeyondTail()
  {
    var rows = Enumerable.Range(15, 6)
      .Select(row => new RowSafetyState(row, false, false, false, false, false))
      .ToArray();

    var result = planner.Plan(caseStartRow: 3, caseEndRow: 20, lastContentRow: 10, tailRows: 4, rows);

    CollectionAssert.AreEqual(new[] { 15, 16, 17, 18, 19 }, result.ToArray());
  }

  [TestMethod]
  public void Plan_CompletedCase_LeavesTwoTrailingRows()
  {
    var rows = Enumerable.Range(13, 8)
      .Select(row => new RowSafetyState(row, false, false, false, false, false))
      .ToArray();

    var result = planner.Plan(caseStartRow: 3, caseEndRow: 20, lastContentRow: 10, tailRows: 2, rows);

    CollectionAssert.AreEqual(new[] { 13, 14, 15, 16, 17, 18, 19 }, result.ToArray());
  }

  [TestMethod]
  public void Plan_StopsAtFirstUnsafeTrailingRow()
  {
    RowSafetyState[] rows =
    [
      new(15, false, false, false, false, false),
      new(16, false, false, false, false, false),
      new(17, true, false, false, false, false),
      new(18, false, false, false, false, false),
      new(19, false, false, false, false, false),
      new(20, false, false, false, false, false),
    ];

    var result = planner.Plan(caseStartRow: 3, caseEndRow: 20, lastContentRow: 10, tailRows: 4, rows);

    CollectionAssert.AreEqual(new[] { 18, 19 }, result.ToArray());
  }

  [TestMethod]
  public void Plan_MissingSafetySnapshot_PreventsFurtherDeletion()
  {
    RowSafetyState[] rows =
    [
      new(18, false, false, false, false, false),
      new(19, false, false, false, false, false),
    ];

    var result = planner.Plan(caseStartRow: 3, caseEndRow: 20, lastContentRow: 10, tailRows: 4, rows);

    CollectionAssert.AreEqual(new[] { 18, 19 }, result.ToArray());
  }

  [TestMethod]
  public void Plan_EmptyLaterCase_NeverDeletesEarlierCaseRows()
  {
    var rows = Enumerable.Range(5, 98)
      .Select(row => new RowSafetyState(row, false, false, false, false, false))
      .ToArray();

    var result = planner.Plan(
      caseStartRow: 53,
      caseEndRow: 102,
      lastContentRow: 0,
      tailRows: 4,
      rows);

    Assert.IsTrue(result.All(row => row >= 57));
    CollectionAssert.DoesNotContain(result.ToArray(), 52);
  }

  [TestMethod]
  public void Plan_TailRowsBeyondExcelLimit_IsRejectedWithoutOverflow()
  {
    var rows = Enumerable.Range(11, 10)
      .Select(row => new RowSafetyState(row, false, false, false, false, false))
      .ToArray();

    Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => planner.Plan(
      caseStartRow: 3,
      caseEndRow: 20,
      lastContentRow: 10,
      tailRows: int.MaxValue,
      rows));
  }
}
