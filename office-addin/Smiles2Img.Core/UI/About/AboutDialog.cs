using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Office;

namespace Smiles2Img.UI;

/// <summary>
/// Standard Windows Forms About &amp; License dialog displaying version info,
/// update check status, bundled open-source components, full license notices,
/// and live-synchronized Network &amp; Privacy controls.
/// </summary>
public sealed partial class AboutDialog : Form
{
    public string TargetDocsUrl { get; }

    private readonly Image? _logoBitmap;
    private readonly List<Font> _ownedFonts = new();
    private Action<bool, bool>? _policyChangedHandler;

    public static string GetDocsUrl(string? appName = null) => ReleaseUpdateService.GetDocsUrl(appName);
    public static string GetProductVersion() => ReleaseUpdateService.GetProductVersion();
    public static string BuildFullNoticesText() => ThirdPartyComponentCatalog.BuildFullNoticesText();
    public static bool IsNewerVersion(string? latestVersion, string? currentVersion)
        => ReleaseUpdateService.IsNewerVersion(latestVersion, currentVersion);
    internal static void SplitVersion(string verStr, out string baseVer, out string preRelease)
        => ReleaseUpdateService.SplitVersion(verStr, out baseVer, out preRelease);
    internal static int CompareNumericParts(string a, string b)
        => ReleaseUpdateService.CompareNumericParts(a, b);

    public AboutDialog(string? appName = null)
    {
        TargetDocsUrl = GetDocsUrl(appName);

        float dpiScale = DialogHelper.ConfigureStandardForm(
            this,
            "About func_SMILES2IMG",
            UiIcons.AboutIcon,
            baseWidth: 780,
            baseHeight: 650,
            minWidth: 620,
            minHeight: 480);

        int pad = (int)(14 * dpiScale);
        int btnH = Math.Max(28, (int)(28 * dpiScale));

        int iconSize = (int)(36 * dpiScale);
        _logoBitmap = UiIcons.CreateAppLogoBitmap(Math.Max(64, iconSize));
        var picLogo = new PictureBox
        {
            Size = new Size(iconSize, iconSize),
            SizeMode = PictureBoxSizeMode.Zoom,
            Image = _logoBitmap,
            Margin = new Padding(0, 2, (int)(12 * dpiScale), 0)
        };

        var headerContainer = DialogHelper.CreateHeaderStrip(
            dpiScale,
            "func_SMILES2IMG",
            $"{GetProductVersion()}  ·  MIT License  ·  Chemical Structure & 3D Add-in for Excel, Word & PowerPoint",
            leftVisual: picLogo);

        var leftActions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = Padding.Empty
        };

        var btnCheckUpdate = DialogHelper.CreateStandardButton("Check for Updates", (int)(120 * dpiScale), btnH, new Padding(0, 0, (int)(10 * dpiScale), 0));
        var lblUpdateStatus = new Label
        {
            Text = "",
            UseMnemonic = false,
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, (int)(6 * dpiScale), 0, 0)
        };
        btnCheckUpdate.Click += async (_, _) => await CheckForUpdatesAsync(btnCheckUpdate, lblUpdateStatus);
        leftActions.Controls.Add(btnCheckUpdate);
        leftActions.Controls.Add(lblUpdateStatus);

        var rightActions = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = Padding.Empty
        };

        var btnClose = DialogHelper.CreateStandardButton("Close", (int)(88 * dpiScale), btnH);
        btnClose.DialogResult = DialogResult.OK;
        btnClose.Click += (_, _) => Close();

        var btnOpenGitHub = DialogHelper.CreateStandardButton("Open GitHub", (int)(105 * dpiScale), btnH, new Padding(0, 0, (int)(8 * dpiScale), 0));
        btnOpenGitHub.Click += (_, _) => DialogHelper.OpenUrl(ReleaseUpdateService.RepoUrl);

        var btnOpenDocs = DialogHelper.CreateStandardButton("Open Docs", (int)(100 * dpiScale), btnH, new Padding(0, 0, (int)(8 * dpiScale), 0));
        btnOpenDocs.Click += (_, _) => DialogHelper.OpenUrl(TargetDocsUrl);

        rightActions.Controls.Add(btnClose);
        rightActions.Controls.Add(btnOpenGitHub);
        rightActions.Controls.Add(btnOpenDocs);

        var bottomContainer = DialogHelper.CreateBottomActionBar(dpiScale, leftActions, rightActions);

        // Center native TabControl
        var contentHost = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(pad, (int)(10 * dpiScale), pad, (int)(8 * dpiScale))
        };

        var tabControl = new TabControl { Dock = DockStyle.Fill };

        var tabOverview = new TabPage("Overview & Author") { UseVisualStyleBackColor = true, Padding = new Padding(pad) };
        BuildOverviewTab(tabOverview, dpiScale, TargetDocsUrl);

        var tabComponents = new TabPage("Third-Party Components") { UseVisualStyleBackColor = true, Padding = new Padding(pad) };
        BuildComponentsTab(tabComponents, dpiScale);

        var tabNotices = new TabPage("License Notices (Full Text)") { UseVisualStyleBackColor = true, Padding = new Padding(pad) };
        BuildFullNoticesTab(tabNotices, dpiScale, btnH, _ownedFonts);

        var tabNetwork = new TabPage("Network & Privacy") { UseVisualStyleBackColor = true, Padding = new Padding(pad) };
        BuildNetworkPrivacyTab(tabNetwork, dpiScale, btnH);

        tabControl.TabPages.AddRange(new[] { tabOverview, tabComponents, tabNotices, tabNetwork });
        contentHost.Controls.Add(tabControl);

        Controls.Add(contentHost);
        Controls.Add(bottomContainer);
        Controls.Add(headerContainer);

        AcceptButton = btnClose;
        CancelButton = btnClose;
    }

    private async Task CheckForUpdatesAsync(Button btnCheckUpdate, Label lblStatus)
    {
        try
        {
            if (!NetworkPolicyManager.CanCheckUpdates)
            {
                lblStatus.ForeColor = UiTheme.WarningText;
                if (NetworkPolicyManager.IsPolicyLocked)
                    lblStatus.Text = "Blocked by administrator policy (Offline Only).";
                else if (!NetworkPolicyManager.IsOnlineEnabled)
                    lblStatus.Text = "Offline Mode — enable Online Lookup to check updates.";
                else
                    lblStatus.Text = "Update check disabled in Network & Privacy.";
                return;
            }

            btnCheckUpdate.Enabled = false;
            lblStatus.ForeColor = SystemColors.GrayText;
            lblStatus.Text = "Checking GitHub Releases...";
            var currentVerStr = GetProductVersion();

            var latestTag = await ReleaseUpdateService.FetchLatestGitHubReleaseTagAsync();
            if (IsDisposed) return;

            btnCheckUpdate.Enabled = true;
            if (string.IsNullOrWhiteSpace(latestTag))
            {
                lblStatus.Text = "Could not reach GitHub Releases.";
                DialogHelper.ShowInfo("Could not reach GitHub Releases API. Opening releases page in browser.", Handle);
                DialogHelper.OpenUrl(ReleaseUpdateService.RepoUrl + "/releases");
                return;
            }

            var cleanLatest = latestTag!.Trim().TrimStart('v', 'V');
            var cleanCurrent = currentVerStr.Trim().TrimStart('v', 'V');

            if (IsNewerVersion(cleanLatest, cleanCurrent))
            {
                lblStatus.ForeColor = UiTheme.WarningText;
                lblStatus.Text = $"Update available: v{cleanLatest}";

                const string updateCmd = "irm https://github.com/naramdash/func_SMILES2IMG/releases/latest/download/install.ps1 | iex";
                var dr = DialogHelper.ConfirmYesNo(
                    $"A new version (v{cleanLatest}) is available! (Current: v{cleanCurrent})\n\n" +
                    "Click [Yes] to copy the 1-line PowerShell update command to your clipboard and open the release page.",
                    this);

                if (dr == DialogResult.Yes)
                {
                    try { SafeClipboard.SetText(updateCmd); } catch { }
                    DialogHelper.OpenUrl(ReleaseUpdateService.RepoUrl + "/releases/latest");
                }
            }
            else
            {
                lblStatus.ForeColor = UiTheme.SuccessText;
                lblStatus.Text = $"Up to date (v{cleanCurrent})";
            }
        }
        catch
        {
            if (!IsDisposed)
            {
                btnCheckUpdate.Enabled = true;
                lblStatus.Text = "";
            }
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (_policyChangedHandler != null)
            {
                NetworkPolicyManager.PolicyChanged -= _policyChangedHandler;
                _policyChangedHandler = null;
            }
            _logoBitmap?.Dispose();
            foreach (var font in _ownedFonts)
                font.Dispose();
            _ownedFonts.Clear();
        }
        base.Dispose(disposing);
    }

    public static void ShowModal(IWin32Window? owner = null, string? appName = null)
    {
        try
        {
            using var dlg = new AboutDialog(appName);
            DialogHelper.ShowModalDialog(dlg, owner);
        }
        catch
        {
            DialogHelper.OpenUrl(ReleaseUpdateService.RepoUrl);
        }
    }
}
