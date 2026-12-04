# .NET 8 build

The repo builds with the .NET 11 SDK (see the root `global.json`). This folder
is for a machine that only has the .NET 8 SDK and no internet.

Run every command from this folder, so this `global.json` wins over the root one:

```sh
cd eng/net8
dotnet restore Sheetwright.sln
dotnet build Sheetwright.sln --no-restore
dotnet ../../tests/Sheetwright.Tests/bin/Debug/net8.0/Sheetwright.Tests.dll
```

The last line runs the test app directly. xunit v3 runs on Microsoft Testing
Platform. Running the app works on any SDK; `dotnet test` on the
.NET 8 SDK may not.

- `Directory.Build.rsp` builds net8.0 only and caps the language at C# 12,
  which is what the .NET 8 SDK compiles.
- `NuGet.config` restores from `feed/`, a flat folder of .nupkg files. It is
  not in git; unpack the offline feed there first.
