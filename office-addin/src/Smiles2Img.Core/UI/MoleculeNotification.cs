using System;

namespace Smiles2Img.UI;

/// <summary>
/// Unified notification manager for func_SMILES2IMG actions across Excel, Word, and PowerPoint.
/// Displays a lightweight non-blocking in-app floating toast prefixed with func_SMILES2IMG
/// near the mouse cursor without stealing focus.
/// </summary>
public static class MoleculeNotification
{
    /// <summary>
    /// Notify successful clipboard copy of a molecular property.
    /// </summary>
    /// <param name="label">Title of the property (e.g. "SMILES", "InChI", "Substance Name")</param>
    /// <param name="value">The copied string value</param>
    public static void NotifyCopied(string label, string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return;

        CopiedToast.Show(label, value, ToastKind.Copied);
    }

    /// <summary>
    /// Notify an informational status change (e.g. Online Lookup enabled, Batch Style applied, cache rebuilt).
    /// </summary>
    /// <param name="label">Action or status title</param>
    /// <param name="message">Status details</param>
    /// <param name="durationMs">Optional display duration in milliseconds</param>
    public static void NotifyInfo(string label, string message, int? durationMs = null)
    {
        if (string.IsNullOrWhiteSpace(message)) return;

        CopiedToast.Show(label, message, ToastKind.Info, durationMs);
    }

    /// <summary>
    /// Notify user of a warning or security notice without blocking modal popups.
    /// </summary>
    /// <param name="label">Context or warning title</param>
    /// <param name="message">Warning / notice message</param>
    /// <param name="durationMs">Optional display duration in milliseconds</param>
    public static void NotifyWarning(string label, string message, int? durationMs = null)
    {
        if (string.IsNullOrWhiteSpace(message)) return;

        CopiedToast.Show(label, message, ToastKind.Warning, durationMs);
    }
}
