# WSUS Automatic Approval/Declination

## Overview

This PowerShell script automates the approval and declination of updates in a **WSUS (Windows Server Update Services)** server. It builds upon the original script **`wsus-approval.ps1`**, acquired from [this GitHub repository](https://github.com/hkbakke/wsus-helpers), and introduces several key improvements.

## Policy management and maintenance

WSUS-Approver manages update policy by approving and declining updates. It does not permanently delete update metadata, remove update content, perform database maintenance, or run WSUS cleanup tools. Declining an update changes its policy state; it does not guarantee immediate cleanup from WSUS.

Use native WSUS cleanup or a complementary maintenance tool separately when server maintenance is needed. The `-DeclineOnly` option skips approvals; it does not enable or perform deletion.

## Runtime requirements and diagnostics

Run WSUS-Approver on Windows with **64-bit Windows PowerShell 5.1 Desktop** and the
WSUS Administration Console's `UpdateServices` PowerShell module. PowerShell 7,
other PowerShell editions or versions, non-Windows systems, and 32-bit processes
are rejected before any WSUS-specific type or API is used. The script does not
relaunch itself; start it explicitly with 64-bit `powershell.exe`.

The script attempts to create a uniquely named log in its root `logs` directory
before checking runtime prerequisites. It records the detected OS,
PowerShell edition and version, process architecture, failure details,
remediation guidance, and final exit code. Failures are also written to the
PowerShell error stream. If the log cannot be created or written, diagnostics
fall back to standard error; ensure the account running the script can write to
the `logs` directory.

After successful log initialization, the script attempts to remove its own
per-execution logs with a last-write time older than 30 days. Other filenames
and directories are left untouched. Cleanup failures are reported but do not
stop the run or replace its exit code. Legacy rotating logs are not removed.

WSUS connection and permission checks use the `UpdateServices` module and
read-only server operations. The script does not perform a write to test
permissions. For access failures, use an account with the required WSUS
administration rights. For module failures, install or repair the WSUS
Administration Console on the computer running the script.

### Exit codes

| Code | Meaning | Status |
| ---- | ------- | ------ |
| 0 | Completed successfully | Implemented |
| 1 | Unexpected failure | Implemented |
| 10 | Unsupported operating system | Implemented |
| 11 | Unsupported PowerShell edition | Implemented |
| 12 | Unsupported PowerShell version | Implemented |
| 13 | Unsupported process architecture | Implemented |
| 14 | `UpdateServices` module unavailable | Implemented |
| 15 | `UpdateServices` module failed to import | Implemented |
| 20 | Invalid WSUS parameter configuration | Implemented |
| 30 | WSUS connection failure | Implemented |
| 31 | WSUS permission failure | Implemented |
| 40 | Synchronization failure | Implemented |
| 41 | Synchronization timeout | Reserved for a future issue; timeout handling is not implemented |
| 50 | Update processing failure before a mutation was attempted | Implemented |
| 51 | Update processing failure after a mutation was attempted | Implemented |

PowerShell parameter-binding errors (for example, a non-numeric `-Port` value)
occur before the script body runs. PowerShell reports those errors directly;
they cannot be recorded by the script's startup logger or assigned one of its
standardized exit codes. Code 20 applies to invalid values that reach the
script's own configuration validation.

### **Original Script Source:**

- **File Name:** `wsus-approval.ps1`
- **Repository:** [hkbakke/wsus-helpers](https://github.com/hkbakke/wsus-helpers)
- **Purpose:** Automate WSUS update approvals and declinations

## 🚀 Key Enhancements & New Features

### **1️⃣ Improved Documentation & Code Structure**

✅ Added **structured help comments** (`.SYNOPSIS`, `.DESCRIPTION`, `.PARAMETER`, `.EXAMPLE`, `.NOTES`)

✅ Enhanced code readability with **better modularization**

### **2️⃣ New & Improved Parameters**

| Parameter | Description |
| ------------ | ---------------- |
| `-DeclineOnly` | Skips approvals, only declines updates |
| `-IncludeUpgrades` | Optionally includes "Upgrades" classification in approvals |
| `-RestrictToLanguages` | Limits updates to specific languages/locales (default: en-us, en-gb). If empty, all language versions of an update will be approved. |

### **3️⃣ Enhanced Logging System**

✅ **Timestamped logging** with **colored console output** for better readability

✅ A unique log per run with **30-day best-effort retention**

✅ More structured logging for **debugging and traceability**

### **4️⃣ Smarter Update Filtering & Approval Process**

✅ **New function:** `TestUpdateTitleLanguageMatch` - identifies language-specific updates.

✅ **Replaced inefficient `if-else` conditions** with a **PowerShell `switch` statement** for better performance

✅ **Declines superseded/expired updates only after approving new ones**

✅ **Handles license agreement acceptance more explicitly** before approving updates

### **5️⃣ Optimized Execution & Error Handling**

✅ Sets **default error action to `Stop`** to ensure failures are caught

✅ Keeps update approval and declination separate from WSUS maintenance

✅ **More modular functions** for better maintenance

## 🛠️ Available Parameters

| **Parameter** | **Description** |
| -------------- | ---------------- |
| `-WsusServer` | Specifies the WSUS server to connect to (default: `localhost`) |
| `-Port` | Sets the port to use for WSUS (default: `8530`) |
| `-UseSSL` | Enables SSL for WSUS connection |
| `-NoSync` | Prevents synchronization before processing updates |
| `-Reset` | Includes previously declined updates in processing; does not delete update metadata |
| `-DryRun` | Skips update changes; synchronization can still start |
| `-DeclineOnly` | Only declines updates, skipping approvals |
| `-IncludeUpgrades` | Includes "Upgrades" classification in approvals |
| `-DeclineIA64` | Declines IA64 updates (default: `true`) |
| `-DeclineARM64` | Declines ARM64 updates (default: `true`) |
| `-DeclineX86` | Declines x86 updates (default: `true`) |
| `-DeclineX64` | Declines x64 updates (default: `false`) |
| `-DeclinePreview` | Declines preview updates (default: `true`) |
| `-DeclineBeta` | Declines beta updates (default: `true`) |
| `-RestrictToLanguages` | Limits updates to specific languages/locales (default: en-us, en-gb). If empty, all language versions of an update will be approved. |

`-DryRun` skips update changes but can still start synchronization. Use
`-NoSync` as well to prevent a new synchronization.

## 🔧 How to Use

### **Basic Example:**

```powershell
# Connects to WSUS and runs a dry run without making any changes
.\WSUS-Approver.ps1 -DeclineOnly -DryRun
```

### **Advanced Example:**

```powershell
# Approve updates including upgrades, decline non-English (US) updates, and perform real changes
.\WSUS-Approver.ps1 -IncludeUpgrades -RestrictToLanguages @("en-us")
```

## 🧪 Development and Tests

Pester 6.3.0 is a development/testing dependency only; it is not required to run
WSUS-Approver. Use Windows PowerShell 5.1 as the authoritative testing
environment. PowerShell 7 may also be used as a secondary compatibility check.

From the repository root, explicitly import Pester, report the PowerShell and
Pester versions, and execute the tests:

```powershell
Import-Module Pester -RequiredVersion 6.3.0 -Force
Write-Output "PowerShell: $($PSVersionTable.PSVersion)"
Write-Output "Pester: $((Get-Module Pester).Version)"
Invoke-Pester -Path .\tests\WSUS-Approver.Tests.ps1
```
