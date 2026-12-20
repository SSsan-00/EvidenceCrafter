using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using EvidenceCrafter.Core.Models;

namespace EvidenceCrafter.Excel;

internal static class ExcelDispatch
{
  internal static bool ReadBoolean(object target, string propertyName) =>
    Convert.ToBoolean(GetRequiredProperty(target, propertyName), CultureInfo.InvariantCulture);

  internal static bool IsWorksheetProtected(object worksheet) =>
    ReadBoolean(worksheet, "ProtectContents") ||
    ReadBoolean(worksheet, "ProtectDrawingObjects") ||
    ReadBoolean(worksheet, "ProtectScenarios");

  internal static bool IsWorkbookReadOnly(object workbook) => ReadBoolean(workbook, "ReadOnly");

  internal static bool WorkbookMatches(object workbook, WorkbookIdentity identity)
  {
    var name = Convert.ToString(GetRequiredProperty(workbook, "Name"), CultureInfo.CurrentCulture);
    var fullName = Convert.ToString(GetRequiredProperty(workbook, "FullName"), CultureInfo.CurrentCulture);
    return string.Equals(name, identity.Name, StringComparison.OrdinalIgnoreCase) &&
      string.Equals(fullName, identity.FullPath, StringComparison.OrdinalIgnoreCase);
  }

  internal static object ResolveWorksheet(
    object activeSheetOwner,
    object workbook,
    string worksheetName,
    out string resolvedName)
  {
    if (string.Equals(worksheetName, "ActiveSheet", StringComparison.OrdinalIgnoreCase))
    {
      var activeSheet = GetRequiredProperty(activeSheetOwner, "ActiveSheet");
      try
      {
        resolvedName = Convert.ToString(GetRequiredProperty(activeSheet, "Name"), CultureInfo.CurrentCulture) ??
          throw new InvalidOperationException("The active Excel sheet has no name.");
        return activeSheet;
      }
      catch
      {
        ComRelease.Release(activeSheet);
        throw;
      }
    }

    var worksheets = GetRequiredProperty(workbook, "Worksheets");
    try
    {
      var worksheet = InvokeProperty(worksheets, "Item", worksheetName) ??
        throw new InvalidOperationException($"Worksheet was not found: {worksheetName}");
      try
      {
        resolvedName = Convert.ToString(GetRequiredProperty(worksheet, "Name"), CultureInfo.CurrentCulture) ??
          throw new InvalidOperationException("The selected Excel sheet has no name.");
        return worksheet;
      }
      catch
      {
        ComRelease.Release(worksheet);
        throw;
      }
    }
    finally
    {
      ComRelease.Release(worksheets);
    }
  }

  internal static object GetRequiredProperty(object target, string propertyName, params object[] arguments) =>
    InvokeProperty(target, propertyName, arguments) ??
    throw new InvalidOperationException($"COM property returned null: {propertyName}");

  internal static bool TryGetProperty(object target, string propertyName, out object? value)
  {
    try
    {
      value = InvokeProperty(target, propertyName);
      return true;
    }
    catch (Exception exception) when (IsAutomationFailure(exception))
    {
      value = null;
      return false;
    }
  }

  internal static object? InvokeProperty(object target, string propertyName, params object[]? arguments) =>
    target.GetType().InvokeMember(propertyName, BindingFlags.GetProperty, binder: null, target, arguments,
      CultureInfo.CurrentCulture);

  internal static object? InvokeMethod(object target, string methodName, params object[] arguments) =>
    target.GetType().InvokeMember(methodName, BindingFlags.InvokeMethod, binder: null, target, arguments,
      CultureInfo.CurrentCulture);

  internal static void SetProperty(object target, string propertyName, object value) =>
    _ = target.GetType().InvokeMember(propertyName, BindingFlags.SetProperty, binder: null, target, [value],
      CultureInfo.CurrentCulture);

  // Unwrap one dispatch call. Snapshot capture separately unwraps nested invocations.
  internal static int GetAutomationHResult(Exception exception) =>
    exception is TargetInvocationException { InnerException: not null } invocationException
      ? invocationException.InnerException!.HResult
      : exception.HResult;

  internal static bool IsAutomationFailure(Exception exception) =>
    exception is COMException or TargetInvocationException or MissingMemberException or InvalidOperationException;
}
