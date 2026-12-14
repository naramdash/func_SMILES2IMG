using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

/// <summary>
/// Interactive atom/bond/ring/marquee highlight selection, SMARTS motif insertion,
/// and alignment scaffold extraction logic for <see cref="StyleEditorDialog"/>.
/// </summary>
public sealed partial class StyleEditorDialog
{
    private HighlightPickMode ResolveInitialHighlightMode(string? initialHighlight)
    {
        var trimmed = (initialHighlight ?? "").Trim();
        if (RenderOptions.ContainsAtomIndexHighlight(trimmed))
            return HighlightPickMode.ExactAtoms;
        if (!string.IsNullOrEmpty(trimmed))
            return HighlightPickMode.SubstructureSmarts;

        bool isMultiTarget = _rbScopeAll.Checked || _request.IsMultiSelection;
        return isMultiTarget ? HighlightPickMode.SubstructureSmarts : HighlightPickMode.ExactAtoms;
    }

    private void SetHighlightPickMode(HighlightPickMode mode, bool convertCurrentSelection)
    {
        bool changed = _highlightPickMode != mode;
        _highlightPickMode = mode;
        _rbModeExact.Checked = mode == HighlightPickMode.ExactAtoms;
        _rbModeSmarts.Checked = mode == HighlightPickMode.SubstructureSmarts;
        _txtHighlight.Placeholder = mode == HighlightPickMode.ExactAtoms
            ? "Click/drag preview (@1-6) or SMARTS"
            : "Click/drag, pick Motifs, or SMARTS";

        if (convertCurrentSelection && changed && _previewMap != null)
        {
            if (mode == HighlightPickMode.ExactAtoms)
            {
                if (_previewMap.HighlightedAtoms.Count > 0)
                    _interactiveSelectedAtoms = new HashSet<int>(_previewMap.HighlightedAtoms);
                if (_interactiveSelectedAtoms.Count > 0)
                    ApplyInteractiveAtomSelection();
            }
            else
            {
                if (_interactiveSelectedAtoms.Count == 0 && _previewMap.HighlightedAtoms.Count > 0)
                    _interactiveSelectedAtoms = new HashSet<int>(_previewMap.HighlightedAtoms);
                if (_interactiveSelectedAtoms.Count > 0)
                    ApplyInteractiveAtomSelection();
            }
        }

        UpdateQueryActionButtons();
        UpdatePreviewHintText();
    }

    private void OnCanvasAtomClicked(int atomIndex)
    {
        if (_previewMap == null) return;
        _preSingleClickSelection = new HashSet<int>(_interactiveSelectedAtoms);
        _lastSingleClickAtom = atomIndex;
        _lastSingleClickTickMs = Environment.TickCount;

        if (!_interactiveSelectedAtoms.Remove(atomIndex))
            _interactiveSelectedAtoms.Add(atomIndex);
        ApplyInteractiveAtomSelection();
    }

    private void OnCanvasBondClicked(int atomA, int atomB)
    {
        if (_previewMap == null) return;
        _preSingleClickSelection = null;
        _lastSingleClickAtom = -1;

        if (_interactiveSelectedAtoms.Contains(atomA) && _interactiveSelectedAtoms.Contains(atomB))
        {
            _interactiveSelectedAtoms.Remove(atomA);
            _interactiveSelectedAtoms.Remove(atomB);
        }
        else
        {
            _interactiveSelectedAtoms.Add(atomA);
            _interactiveSelectedAtoms.Add(atomB);
        }
        ApplyInteractiveAtomSelection();
    }

    private void OnCanvasAtomDoubleClicked(int atomIndex, CanvasSelectionOp op)
    {
        if (_previewMap == null) return;

        // Roll back the preceding single-click toggle from the 1st click of a real WinForms double-click sequence.
        uint elapsed = unchecked((uint)(Environment.TickCount - _lastSingleClickTickMs));
        if (_preSingleClickSelection != null &&
            _lastSingleClickAtom == atomIndex &&
            elapsed <= (uint)Math.Max(650, SystemInformation.DoubleClickTime + 150))
        {
            _interactiveSelectedAtoms = new HashSet<int>(_preSingleClickSelection);
        }
        _preSingleClickSelection = null;
        _lastSingleClickAtom = -1;

        var ringAtoms = _previewMap.GetSmallestRingForAtom(atomIndex);
        if (ringAtoms.Length == 0) return;

        if (op == CanvasSelectionOp.Remove)
        {
            foreach (var a in ringAtoms) _interactiveSelectedAtoms.Remove(a);
        }
        else if (op == CanvasSelectionOp.Add)
        {
            foreach (var a in ringAtoms) _interactiveSelectedAtoms.Add(a);
        }
        else if (ringAtoms.All(a => _interactiveSelectedAtoms.Contains(a)) && _interactiveSelectedAtoms.Count == ringAtoms.Length)
        {
            _interactiveSelectedAtoms.Clear();
        }
        else
        {
            _interactiveSelectedAtoms = new HashSet<int>(ringAtoms);
        }
        ApplyInteractiveAtomSelection();
    }

    private void OnCanvasAtomsMarqueeSelected(List<int> hitAtoms, CanvasSelectionOp op)
    {
        if (_previewMap == null || hitAtoms.Count == 0) return;
        _preSingleClickSelection = null;
        _lastSingleClickAtom = -1;

        if (op == CanvasSelectionOp.Remove)
        {
            foreach (var a in hitAtoms)
                _interactiveSelectedAtoms.Remove(a);
        }
        else
        {
            if (op == CanvasSelectionOp.Replace)
                _interactiveSelectedAtoms.Clear();
            foreach (var a in hitAtoms)
                _interactiveSelectedAtoms.Add(a);
        }
        ApplyInteractiveAtomSelection();
    }

    private void ApplyInteractiveAtomSelection()
    {
        if (_previewMap == null) return;
        var query = _highlightPickMode == HighlightPickMode.ExactAtoms
            ? _previewMap.FormatExactAtomHighlight(_interactiveSelectedAtoms)
            : _previewMap.ExtractHighlightQuery(_interactiveSelectedAtoms);

        _previewCanvas.SetPendingSelection(_interactiveSelectedAtoms);
        _preserveInteractiveSelectionOnNextRender = true;
        _selectionFromCanvas = true;
        try
        {
            if (!string.Equals(_txtHighlight.Text.Trim(), query, StringComparison.Ordinal))
                _txtHighlight.Text = query;
            else
                EnqueuePreviewRender();
        }
        finally
        {
            _selectionFromCanvas = false;
        }
        UpdateQueryActionButtons();
        UpdatePreviewHintText();
    }

    private void AppendHighlightMotif(string query)
    {
        if (string.IsNullOrWhiteSpace(query)) return;
        var token = query.Trim();
        var current = _txtHighlight.Text.Trim();
        if (string.IsNullOrEmpty(current))
        {
            _txtHighlight.Text = token;
            return;
        }

        var existing = current.Split([' '], StringSplitOptions.RemoveEmptyEntries);
        foreach (var part in existing)
        {
            if (string.Equals(part, token, StringComparison.Ordinal))
                return;
        }
        _txtHighlight.Text = current + " " + token;
    }

    private void ApplyAlignmentScaffold(string smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return;
        _txtAlign.Text = smiles.Trim();
    }

    private void UseHighlightAsAlignmentScaffold()
    {
        var scaffold = GetAlignmentScaffoldFromHighlight();
        if (!string.IsNullOrEmpty(scaffold))
            _txtAlign.Text = scaffold!;
    }

    private string? GetSingleNonAtomHighlightToken()
    {
        var hl = _txtHighlight.Text.Trim();
        if (string.IsNullOrWhiteSpace(hl)) return null;
        var parts = hl.Split([' '], StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length != 1) return null;
        return RenderOptions.IsAtomIndexToken(parts[0]) ? null : parts[0];
    }

    private bool CanUseHighlightForAlign()
    {
        if (GetSingleNonAtomHighlightToken() != null)
            return true;
        if (_previewMap == null)
            return false;
        var atoms = _interactiveSelectedAtoms.Count >= 2
            ? _interactiveSelectedAtoms
            : _previewMap.HighlightedAtoms;
        return _previewMap.CanExtractAlignmentScaffold(atoms);
    }

    private string? GetAlignmentScaffoldFromHighlight()
    {
        var singleSmarts = GetSingleNonAtomHighlightToken();
        if (!string.IsNullOrEmpty(singleSmarts))
            return singleSmarts;
        if (_previewMap == null)
            return null;
        var atoms = _interactiveSelectedAtoms.Count >= 2
            ? _interactiveSelectedAtoms
            : _previewMap.HighlightedAtoms;
        return _previewMap.ExtractAlignmentScaffold(atoms);
    }

    private void UpdateQueryActionButtons()
    {
        _btnClearHighlight.Enabled = !string.IsNullOrWhiteSpace(_txtHighlight.Text);
        _btnClearAlign.Enabled = !string.IsNullOrWhiteSpace(_txtAlign.Text);
        _btnUseHighlightForAlign.Enabled = CanUseHighlightForAlign();
    }

    private void UpdatePreviewHintText()
    {
        if (_lblPreviewHint == null || _txtHighlight == null) return;

        bool isMultiBroadcastExact =
            (_rbScopeAll.Checked || _request.IsMultiSelection) &&
            !_chkPreservePerItem.Checked &&
            RenderOptions.ContainsAtomIndexHighlight(_txtHighlight.Text);

        if (isMultiBroadcastExact)
        {
            _lblPreviewHint.ForeColor = UiTheme.WarningText;
            _lblPreviewHint.Text = "Tip: @indices target atom #1..N per molecule — use Pattern (SMARTS) for sheets.";
            return;
        }

        _lblPreviewHint.ForeColor = SystemColors.GrayText;
        if (_previewMap == null)
        {
            _lblPreviewHint.Text = "Use Motifs or the Highlight box for reaction formulas.";
            return;
        }

        int count = _highlightPickMode == HighlightPickMode.ExactAtoms
            ? _interactiveSelectedAtoms.Count
            : _previewMap.HighlightedAtoms.Count;
        if (_highlightPickMode == HighlightPickMode.ExactAtoms)
        {
            _lblPreviewHint.Text = count > 0
                ? $"Exact (@ · {count} {(count == 1 ? "atom" : "atoms")}): Click atom/bond, dbl-click ring, drag (Shift+ / Alt+)"
                : "Exact (@): Click atom/bond, dbl-click ring, drag (Shift+ add, Alt+ remove)";
        }
        else
        {
            _lblPreviewHint.Text = count > 0
                ? $"SMARTS ({count} matched): Matches identical groups · Click/drag (Shift+ / Alt+)"
                : "SMARTS: Matches identical groups · Click/drag (Shift+ add, Alt+ remove)";
        }
    }
}
