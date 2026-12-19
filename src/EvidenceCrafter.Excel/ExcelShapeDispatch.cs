using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;

namespace EvidenceCrafter.Excel;

internal static class ExcelShapeDispatch
{
  // Excel type library DISPIDs for Shapes, Shape and Range only. InvokeMember can
  // skip GetIDsOfNames on each COM call. Every Invoke still reads the live object.
  // Managed readers use the corresponding names. Never retry a failed COM read.
  internal static object? Item(object shapes, int index) =>
    Invoke(shapes, "Item", "[DISPID=170]", BindingFlags.InvokeMethod, index);

  internal static object TopLeftCell(object shape) =>
    RequiredProperty(shape, "TopLeftCell", "[DISPID=620]");

  internal static object BottomRightCell(object shape) =>
    RequiredProperty(shape, "BottomRightCell", "[DISPID=615]");

  internal static string Name(object shape) =>
    Convert.ToString(RequiredProperty(shape, "Name", "[DISPID=110]"), CultureInfo.CurrentCulture) ?? string.Empty;

  // Keep the optional property on the snapshot reader's TryGetProperty path.
  internal static string AlternativeTextProperty(object shape) =>
    Marshal.IsComObject(shape) ? "[DISPID=1891]" : "AlternativeText";

  // Excel.Shape and Excel.Range share the Top and Left DISPIDs.
  internal static double Top(object shapeOrCell) =>
    Convert.ToDouble(RequiredProperty(shapeOrCell, "Top", "[DISPID=126]"), CultureInfo.InvariantCulture);

  internal static double Left(object shapeOrCell) =>
    Convert.ToDouble(RequiredProperty(shapeOrCell, "Left", "[DISPID=127]"), CultureInfo.InvariantCulture);

  internal static double Width(object shape) =>
    Convert.ToDouble(RequiredProperty(shape, "Width", "[DISPID=122]"), CultureInfo.InvariantCulture);

  internal static double Height(object shape) =>
    Convert.ToDouble(RequiredProperty(shape, "Height", "[DISPID=123]"), CultureInfo.InvariantCulture);

  internal static int Row(object cell) =>
    Convert.ToInt32(RequiredProperty(cell, "Row", "[DISPID=257]"), CultureInfo.InvariantCulture);

  internal static object? AbsoluteR1C1Address(object cell) =>
    Invoke(cell, "Address", "[DISPID=236]", BindingFlags.GetProperty, true, true, -4150, false);

  private static object RequiredProperty(object target, string name, string dispId) =>
    Invoke(target, name, dispId, BindingFlags.GetProperty) ??
    throw new InvalidOperationException($"COM property returned null: {name}");

  private static object? Invoke(object target, string name, string dispId, BindingFlags flags, params object[] arguments) =>
    target.GetType().InvokeMember(Marshal.IsComObject(target) ? dispId : name,
      flags, binder: null, target, arguments, CultureInfo.CurrentCulture);
}
