# Enterprise Offline Lock (Environment Variable & GPO)

IT administrators can **permanently lock `Online Lookup` to `OFF`** for `func_SMILES2IMG` across Excel, Word, and PowerPoint. Once the lock is active, end users cannot turn external lookups back on from the ribbon, from `About func_SMILES2IMG` ➔ `Network & Privacy`, or by opening a file saved with `Online Lookup: ON`.

This page explains where and how to configure the lock. There is intentionally **no in-app switch and no `install.ps1` option** for it—the lock is read only from the Windows environment and the policy registry, so ordinary users cannot remove it from inside Office.

## What the Lock Blocks

| Blocked (external network) | Still available (100% local) |
| :--- | :--- |
| PubChem name / CAS lookups (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `Molecule Info` ➔ `[Lookup Name & CAS on PubChem]`) | RDKit descriptors, SMARTS, InChI calculations |
| Mol\* remote fetch from RCSB PDB / PDBe / AlphaFold | Indigo 2D rendering, Ketcher 2D editing, Style Presets, SVG/CDXML/KET copy |
| GitHub update check (`About` ➔ `[Check for Updates]`) | Built-in 115-compound catalog & local 30-day cache |
| | Local Mol\* `.pdb` / `.cif` / `.sdf` files |

The lock **overrides** every per-file `Online Lookup: ON` flag stored in `CustomXMLParts` (`.xlsx` / `.docx` / `.pptx`), and the Chromium WebView2 `403` firewall inside Ketcher and Mol\* keeps blocking external requests.

## Lock Sources & Evaluation Order

`func_SMILES2IMG` checks the following sources in order. **If any one of them is set, the lock is active.**

| Order | Source | Value that locks | Reason shown to users |
| :--- | :--- | :--- | :--- |
| 1 | Environment variable `SMILES2IMG_OFFLINE` | `1`, `true`, `yes`, `on` (case-insensitive) | `Environment variable SMILES2IMG_OFFLINE=1` |
| 2 | `HKLM\SOFTWARE\Policies\func_SMILES2IMG` ➔ `OfflineOnly` | `REG_DWORD` / `REG_QWORD` non-zero, or `REG_SZ` `1`/`true`/`yes`/`on` | `Administrator Policy (HKLM GPO)` |
| 3 | `HKCU\SOFTWARE\Policies\func_SMILES2IMG` ➔ `OfflineOnly` | Same as above | `Administrator Policy (HKCU GPO)` |

::: tip Which option should I choose?
* **Organization-wide enforcement:** Use **HKLM** via domain GPO or Intune (Method 3 or 4). Standard users cannot modify `HKLM\SOFTWARE\Policies`.
* **Specific users only:** Use **HKCU** via GPO *User Configuration*.
* **Personal PC / quick test:** Use the environment variable (Method 1). A user-level environment variable can be removed by that user, so it is not a tamper-proof control.
:::

::: info 32-bit and 64-bit Office
`HKLM\SOFTWARE\Policies` is a **shared** registry key under WOW64, so the same value applies to both the `func_SMILES2IMG-x64` and `func_SMILES2IMG-x86` packages. You do not need to write anything under `WOW6432Node`.
:::

## Method 1: Environment Variable

**Using Windows Settings**
1. Open **Start** ➔ search **"Edit the system environment variables"** ➔ **Environment Variables...**
2. Under **User variables** (current user only) or **System variables** (all users, admin rights required), click **New...**
3. Variable name: `SMILES2IMG_OFFLINE`, Variable value: `1` ➔ **OK**.

**Using PowerShell**
```powershell
# Current user only
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", "1", "User")

# All users on this PC (run PowerShell as Administrator)
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", "1", "Machine")
```

## Method 2: Registry on a Single PC

Run **PowerShell as Administrator**:
```powershell
New-Item -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -Force | Out-Null
New-ItemProperty -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" `
  -Name "OfflineOnly" -PropertyType DWord -Value 1 -Force | Out-Null
```

Or from an elevated Command Prompt:
```bat
reg add "HKLM\SOFTWARE\Policies\func_SMILES2IMG" /v OfflineOnly /t REG_DWORD /d 1 /f
```

## Method 3: Domain Group Policy (GPO)

`func_SMILES2IMG` does not ship an ADMX template, so deploy the value with a **Group Policy Preferences registry item**:

1. Open **Group Policy Management** (`gpmc.msc`) ➔ right-click the target GPO ➔ **Edit**.
2. Go to **Computer Configuration** ➔ **Preferences** ➔ **Windows Settings** ➔ **Registry**.
   *(To target users instead, use **User Configuration** ➔ … ➔ **Registry** with hive `HKEY_CURRENT_USER`.)*
3. Right-click ➔ **New** ➔ **Registry Item**, and enter:

   | Field | Value |
   | :--- | :--- |
   | Action | `Update` |
   | Hive | `HKEY_LOCAL_MACHINE` |
   | Key Path | `SOFTWARE\Policies\func_SMILES2IMG` |
   | Value name | `OfflineOnly` |
   | Value type | `REG_DWORD` |
   | Value data | `1` |

4. Link the GPO to the target OU, then run `gpupdate /force` on a client PC (or wait for the next policy refresh).

## Method 4: Microsoft Intune

Deploy the same registry value with an Intune **PowerShell script** (run in the system context, 64-bit PowerShell):
```powershell
$key = "HKLM:\SOFTWARE\Policies\func_SMILES2IMG"
New-Item -Path $key -Force | Out-Null
New-ItemProperty -Path $key -Name "OfflineOnly" -PropertyType DWord -Value 1 -Force | Out-Null
```

## Applying the Change

::: warning Restart Office after changing the policy
Office reads environment variables only when the process starts, and ribbon controls are not refreshed until the add-in reloads. **Fully close every Excel, Word, and PowerPoint window** (check Task Manager for leftover `EXCEL.EXE` / `WINWORD.EXE` / `POWERPNT.EXE`) and start Office again. If an environment variable still does not apply, sign out of Windows and sign back in.
:::

## Verifying the Lock

After restarting Office, the lock is active when:
* The ribbon **`[SMILES]` ➔ `Network`** group shows **`Online Lookup (Locked)`**, the toggle is greyed out, and its tooltip reads `Online Lookup Disabled (Administrator Policy)`.
* **`About func_SMILES2IMG` ➔ `Network & Privacy`** shows the banner **`Locked Offline by …`** and all service checkboxes are disabled.
* Unlisted compound names in Excel return `#N/A` with a **`func_SMILES2IMG | Offline Policy Active`** toast (`Blocked by …`), and the `Diagnostics Log` records the reason.

<FeatureMedia id="common-about-dialog" />

You can also confirm the configured values from PowerShell:
```powershell
[Environment]::GetEnvironmentVariable("SMILES2IMG_OFFLINE", "User")
[Environment]::GetEnvironmentVariable("SMILES2IMG_OFFLINE", "Machine")
Get-ItemProperty "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -ErrorAction SilentlyContinue
Get-ItemProperty "HKCU:\SOFTWARE\Policies\func_SMILES2IMG" -ErrorAction SilentlyContinue
```

## Removing the Lock

Remove **every** source that is set, then restart Office:
```powershell
# Environment variables (use "Machine" from an elevated PowerShell)
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", $null, "User")
[Environment]::SetEnvironmentVariable("SMILES2IMG_OFFLINE", $null, "Machine")

# Registry (elevated PowerShell)
Remove-ItemProperty -Path "HKLM:\SOFTWARE\Policies\func_SMILES2IMG" -Name "OfflineOnly" -ErrorAction SilentlyContinue
```
Setting `OfflineOnly` to `0` also unlocks. If the value was deployed by GPO or Intune, remove or disable it there—otherwise the next policy refresh writes it back.

After unlocking, every file returns to its own saved `Online Lookup` state (files without a saved state stay `OFF` by default).

## Related Pages

- [**Local-First Privacy & Offline-by-Default**](/guide/#privacy) — How per-file `Online Lookup` works without a policy lock.
- [**Offline PDB Files**](/editor/troubleshooting/offline-pdb) — Opening local `.pdb` / `.cif` files when remote fetch is blocked.
- [**Frequently Asked Questions (FAQ)**](/guide/faq) — Network usage, privacy, and updates.
