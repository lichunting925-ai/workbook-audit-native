# Workbook Audit Native Explorer

Experimental, independently developed floating formula explorer for 64-bit Windows desktop Excel. Not affiliated with Arixcel or Microsoft.

An Excel ribbon command opens a movable, modeless window owned by Excel. The prototype displays the selected cell's formula and value, explicit A1 precedents/dependents, Back history and navigation to worksheet results. It does not edit worksheet contents or formatting, upload workbook data, or start a local web server.

**Status: alpha, native runtime acceptance blocked by Windows application control on the initial test machine. No successful native Excel loading or Arixcel feature parity is claimed.** Source compiles; core tests compile. CI and signed-build acceptance are pending. The separate Office.js prototype is outside this repository.

## Build

Windows x64 with .NET Framework 4.x compiler: run `./build.ps1` in PowerShell. The library and a separate core test executable are written to `bin/`. The GitHub Actions workflow builds and runs core tests on a Windows development runner. Core tests do not exercise Office COM lifecycle or UI. Do not use alternate loaders or change application-control settings if local execution is blocked.

## Installation and removal

Use a trusted, Authenticode-signed release only. No signed release is available yet.

1. Place the released DLL and scripts in a permanent folder you control. Preserve the release signature.
2. Close any native explorer window and unload this add-in before replacing its DLL. Save your Excel work before restarting Excel if needed.
3. Run `register-user.ps1`. It verifies signature validity, writes only this project's current-user COM registration and Excel add-in entry, and refuses to overwrite an existing registration. It does not alter security settings. Registry registration persists and refers to that DLL path.
4. In Excel, Developer > COM Add-ins, select Workbook Audit Native Popup Prototype. The Audit Popup tab should appear after a successful load. Select a populated cell and choose Explore selection.
5. To remove: uncheck this add-in in Excel, close its window, then run `unregister-user.ps1`. It removes only the project's own ProgID, CLSID and Excel registration after checking the class identity. Excel and workbooks are not closed by the script. Delete the release folder manually when no longer needed.

## Coverage and limitations

Dependency analysis covers explicit A1 references to populated cells. Names, tables, external/3D references, whole columns/rows and dynamic references are not fully resolved. Unquoted Unicode sheet qualifiers and spaces around a range colon are known parser concerns. Blank referenced cells are omitted. Results are snapshots; refresh after editing Excel. Used range limit:250,000 cells, including formatting. No expression evaluation, recursive graph, worksheet colouring, row alignment, popup comparison or custom global shortcuts yet.

## Code signing policy

See [CODE_SIGNING.md](CODE_SIGNING.md). SignPath Foundation support is being explored; no acceptance, signing sponsorship or signed release is claimed. Unsigned CI candidates are development artifacts, not trusted releases.

## Privacy, reporting and licence

See [PRIVACY.md](PRIVACY.md) and [SECURITY.md](SECURITY.md). Report reproducible issues with synthetic data only. MIT licensed; all included source is project code, with Windows/.NET/Excel used as system dependencies. No third-party binaries are distributed here.
