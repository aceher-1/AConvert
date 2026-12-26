# AConvert

Offline engineering unit conversions while writing in Microsoft Word for Windows.

[Download the Windows preview](https://github.com/aceher-1/AConvert/releases/download/v0.2.1/AConvert.msi) · [Releases](https://github.com/aceher-1/AConvert/releases)

## Getting started

1. Install the per-user MSI and launch **AConvert** from Start. It stays in the notification area until you choose **Exit**. It does not start at login.
2. Open desktop Word. If AConvert is waiting for Word, switch out of Word and back once so Word registers its automation interface.
3. Type `24 inches` and pause. Click **60.96 cm** to append the result. Keep typing or move away to dismiss. You can also type `24 inches [` or `24 inches []` to complete the brackets.
   Use **‹** and **›** to browse additional units. Hover to keep suggestions open. Click a value to insert it. For `90 minutes`, the default choices include seconds, hours and days.
4. Select a complete measurement and right-click to choose a target and append or replace it. Hold Shift when right-clicking to keep the usual Word menu.
5. Right-click the tray icon for settings or **Review conversions**. Review scans the selection or main document body on request. Check individual proposals before applying, especially in equations or technical documents. Use Word Undo to revert.

Requires Windows 11 x64, .NET Framework 4.8 and 64-bit Microsoft 365 desktop Word with Office interop assemblies. Tested on one Windows 11 Enterprise computer. This preview is unsigned. Exit AConvert before updating or removing it in Windows Settings.

## Add a unit for everyone

[Suggest a conversion](https://github.com/aceher-1/AConvert/issues/new?template=unit.yml) or [edit the shared unit list](https://github.com/aceher-1/AConvert/edit/main/Units.txt). The [contribution guide](CONTRIBUTING.md) shows how to add weeks with one line.

## Conversion behavior

- Starts with a 350 ms pause and four decimal places. Set the delay and precision in settings. Very small results use scientific notation. The most recently chosen target for each source unit is remembered locally.
- Supports lengths, area, volume, mass, time, temperature, speed, force, pressure, energy, power, torque, density, electrical prefixes, data sizes and rates. See [Units.txt](Units.txt) and [Engine.cs](Engine.cs) for exact symbols and generated combinations.
- Examples include `5 ft + 12 cm`, `5'11"`, `2 1/2 in`, `12 × 24 in`, `32 ± 9 °F`, `4.7e-6 F`, and `80 Mbps`. Use US gallons, a decimal point, and case-sensitive symbols. GB and GiB have different values. Use Δ°C for temperature differences.
- Custom linear units use one definition per line, e.g. `smoot 1.7018 m`. Use a new symbol and a positive multiplier. No exchange rates or network service.
- The companion uses Word automation. While Word is active it checks the insertion point and reads nearby text. Settings are stored under HKCU\Software\AConvert. Document text is not sent to a server.

## Preview limitations

The companion targets one running Word instance. Use a click to accept. Tab keeps its usual behavior. Suggestions appear in a temporary Word-owned popup. AConvert tracks the caret in physical screen pixels. The tray icon uses a message-only window. At 150% scaling, testing confirmed the popup followed the active window across two documents in one Word instance. Mixed-DPI monitor transitions remain unverified. Review skips measurements followed by unfinished brackets. Review compares formatted results, so differences in precision can appear alongside incorrect values. AConvert does not maintain live links between quantities. Expressions are limited to supported patterns, including simple addition and subtraction of compatible quantities. Unsupported syntax, localized numbers and ambiguous symbols may be missed or only partially recognized. Review may skip fields, equations or complex ranges. Replacing mixed formatting may change it.

## Building

On Windows with the Office 15 interop assemblies in the GAC, run `./build.ps1` in PowerShell. The script compiles and runs [Checks.cs](Checks.cs), builds the companion and an experimental COM library, and packages the companion as `build/AConvert.msi`. It downloads a checksum-pinned WiX 3.14.1 toolset on first build.

The separate [native installer definition](native.wxs) is experimental. The native COM variant includes a Home ribbon control, but was blocked by endpoint policy in testing. It is excluded from the downloadable installer. The released companion uses a notification area menu instead.
