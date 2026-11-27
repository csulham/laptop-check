# Used Laptop Check

A portable, read-only checkup to run on a used Windows laptop **before you buy it**. Nothing to install, and it changes nothing on the seller's machine.

## How to use

1. Copy `LaptopCheck.ps1` and `Run-LaptopCheck.bat` to a USB stick.
2. On the seller's laptop, plug it in **to the charger**, open the USB stick and double-click **`Run-LaptopCheck.bat`**. Accept the administrator prompt.
3. Wait about 1.5 minutes (including a 45-second CPU load test; listen to the fan).
4. A report opens in the browser and is saved to `Reports\` on the stick, along with Windows' own battery report.
5. Do the **hands-on tests** at the bottom of the report (keyboard, dead pixels, speakers, webcam/mic, touchpad) and go through the physical checklist.

Options (run from PowerShell):

```powershell
.\LaptopCheck.ps1 -SkipStress          # skip the CPU load test
.\LaptopCheck.ps1 -StressSeconds 120   # longer load test
.\LaptopCheck.ps1 -OutputDir D:\out -NoOpen
```

## What it checks

| Area | What it looks for |
| --- | --- |
| Identity | Make, model, **serial** (compare with the sticker, then look it up on the maker's warranty site), BIOS version |
| Windows | Edition and version, activation, embedded OEM key, install date, Windows 10 end-of-support |
| Battery | **Health %** (full-charge vs. design capacity), cycle count, whether it charges |
| Storage | SMART health, **SSD wear %**, power-on hours, temperature, uncorrectable errors, size vs. listing |
| CPU / RAM | Model, cores, RAM amount, modules, free slots |
| **Ownership locks** | Entra ID / domain join, **Intune/MDM enrollment**, **Autopilot** registration, SCCM, Absolute/Computrace anti-theft, BitLocker, TPM, Secure Boot |
| Devices | Device Manager errors and **disabled devices** (a common way to hide broken hardware); camera, mic, speakers, Wi-Fi, Bluetooth, touchpad, fingerprint reader present |
| Display | GPU and driver, panel maker and manufacture year (a much newer panel suggests a screen replacement) |
| History | Blue screens, unexpected shutdowns, WHEA hardware errors, disk errors, reliability index |
| Load test | Effective CPU speed under full load, to catch **thermal throttling** from dust, dried paste or a bad fan |

## Limits

- It can't detect a **BIOS supervisor password**. Reboot into BIOS setup and check yourself.
- Logs only go back to the last Windows reset, so a freshly wiped laptop always looks clean.
- Autopilot registration lives in Microsoft's cloud. The only sure test is watching the seller do **Reset this PC > Remove everything**: setup should come up without a company sign-in screen.
- The ACPI temperature sensor is often inaccurate. Use HWiNFO for real temperatures.

## Free tools that complement it

- **Manufacturer pre-boot diagnostics**: Dell (F12 > Diagnostics), HP (Esc > F2), Lenovo (F10 / Lenovo Diagnostics), Surface Diagnostic Toolkit. These are the most thorough hardware tests, with nothing to install.
- **HWiNFO** (portable): real CPU/GPU temperatures, fan speeds, battery wear, SMART.
- **CrystalDiskInfo** / **CrystalDiskMark** (portable): drive health and speed.
- **OCCT** or **Cinebench**: 10+ minute stress tests.
- **MemTest86** (bootable) or Windows Memory Diagnostic (`mdsched.exe`): RAM test.
- **Reliability Monitor** (`perfmon /rel`): crash timeline.
