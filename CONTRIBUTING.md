# Contributing

Contributions are welcome!

## Development Setup
1. Install [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) on Windows.
2. Restore and build:
   ```powershell
   dotnet restore ExcelImagePreview.sln --configfile NuGet.Config --locked-mode
   dotnet build ExcelImagePreview.sln -c Release --no-restore
   dotnet test ExcelImagePreview.sln -c Release --no-build --no-restore
   ```
3. Before opening a PR, please ensure:
   - Zero compiler warnings (`TreatWarningsAsErrors` is enabled).
   - All unit and UI tests pass.
   - `./build/Package-Release.ps1`, `./tests/install/Test-Installer.ps1`, and `./build/Verify-Release.ps1` succeed.
   - Any COM/hook changes keep the mouse hook callback free of COM calls and clean up resources in `AutoClose()`.
