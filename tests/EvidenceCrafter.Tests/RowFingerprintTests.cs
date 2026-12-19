using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using EvidenceCrafter.Excel;

namespace EvidenceCrafter.Tests;

[TestClass]
public sealed class RowFingerprintTests
{
  private static readonly Func<object, int, int, bool, string> Capture = typeof(ExcelRowMutationService)
    .GetMethod("CaptureRowFingerprint", BindingFlags.Static | BindingFlags.NonPublic)!
    .CreateDelegate<Func<object, int, int, bool, string>>();

  private static string Hash(string text) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));

  [TestMethod]
  public void Fingerprint_BulkAndFallbackKeepExactFieldsAndReadLiveRows()
  {
    const string extent = "3|12|26|1;";
    const string cell = "日本;語|📷;=A7;0.00;標準;False;-4131;-4108;Calibri;11.5;True;False;0;255;-4142;" +
      "<unsupported>;<unsupported>;<unsupported>;0;";
    var sheet = new Sheet();
    Assert.AreEqual(Hash(extent + "15.25;False;2;-4142;" + cell), Capture(sheet, 7, 1, true));
    Assert.AreEqual(2, sheet.CellReads, "Only block endpoints should be requested.");

    sheet.RejectBlock = true;
    sheet.Rows.IsHidden = true;
    Assert.AreEqual(Hash("15.25;True;2;-4142;" + cell), Capture(sheet, 7, 1, false));
    Assert.AreEqual(5, sheet.CellReads, "The rejected block requires a fresh cell read.");
    Assert.AreEqual(2, sheet.Rows.Reads);
  }

  [TestMethod]
  public void Fingerprint_TransientReadFailureIsEncodedOnceAndItemFailureEscapes()
  {
    var sheet = new Sheet { RejectBlock = true };
    sheet.Rows.FailHidden = true;
    sheet.Cell.FailFormat = true;
    const string expected = "15.25;<unsupported>;2;-4142;日本;語|📷;=A7;<unsupported>;標準;False;-4131;-4108;" +
      "Calibri;11.5;True;False;0;255;-4142;<unsupported>;<unsupported>;<unsupported>;0;";
    Assert.AreEqual(Hash(expected), Capture(sheet, 7, 1, false));
    Assert.AreNotEqual(Hash(expected), Capture(sheet, 7, 1, false));
    sheet.Rows.FailItem = true;
    var error = Assert.ThrowsExactly<TargetInvocationException>(() => Capture(sheet, 7, 1, true));
    Assert.IsInstanceOfType<COMException>(error.InnerException);
    Assert.AreEqual(3, sheet.Rows.Reads);
  }

  private class RangeReader
  {
    public bool RejectBlock;
    public Cell Cell { get; } = new();
    [IndexerName("Range")]
    public Cell this[Cell first, Cell last] => RejectBlock ? throw new COMException() : Cell;
  }

  private sealed class Sheet : RangeReader
  {
    public object UsedRange => new { Row = 3, Column = 26, Rows = new { Count = 12 }, Columns = new { Count = 1 } };
    public Rows Rows { get; } = new();
    public int CellReads;
    [IndexerName("Cells")]
    public Cell this[int row, int column]
    {
      get
      {
        CellReads++;
        return (row, column) == (7, 26) ? Cell : throw new COMException();
      }
    }
  }

  private sealed class Rows
  {
    public int Reads;
    public bool FailItem, FailHidden;
    public bool IsHidden;
    public double RowHeight => 15.25;
    public bool Hidden => ReadOnce(ref FailHidden, IsHidden);
    public int OutlineLevel => 2;
    public int PageBreak => -4142;
    public object this[int row]
    {
      get
      {
        Reads++;
        if (FailItem || row != 7) throw new COMException();
        return this;
      }
    }
  }

  private static T ReadOnce<T>(ref bool fail, T value)
  {
    if (!fail) return value;
    fail = false;
    throw new COMException();
  }

  private sealed class Cell
  {
    public bool FailFormat;
    public string Value2 => "日本;語|📷";
    public string Formula => "=A7";
    public string NumberFormat => ReadOnce(ref FailFormat, "0.00");
    public string Style => "標準";
    public bool WrapText => false;
    public int HorizontalAlignment => -4131;
    public int VerticalAlignment => -4108;
    public object Font => new { Name = "Calibri", Size = 11.5, Bold = true, Italic = false, Color = 0d };
    public object Interior => new { Color = 255d, Pattern = -4142 };
    public object FormatConditions => new { Count = 0 };
    public object Validation => new { };
    public object SpecialCells(int type) => throw new COMException("No cells were found.", unchecked((int)0x800A03EC));
  }
}
