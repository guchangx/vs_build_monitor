# VS Build Monitor

Native C++20 console monitor for Visual Studio DTE `BuildEvents`.

## Build

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

Output:

```text
build\vs_build_monitor.exe
```

## Run

```powershell
.\build\vs_build_monitor.exe
```

The monitor scans the COM Running Object Table every 2 seconds and attaches to
running `VisualStudio.DTE.*` instances. Press `Ctrl+C` to stop.

## Manual Verification

1. Start `vs_build_monitor.exe`.
2. Open a solution in Visual Studio.
3. Click `Build Solution`, `Rebuild Solution`, or `Build Project`.
4. Watch the console for:

```text
BUILD_BEGIN
PROJECT_CONFIG_BEGIN
PROJECT_CONFIG_DONE
BUILD_DONE
```

If Visual Studio is running as administrator, run this monitor as administrator
too. COM ROT access is affected by Windows integrity levels.

## Diagnostics

```powershell
.\build\vs_build_monitor.exe --dump-rot
```

This prints the monitor process context, visible `devenv.exe` processes, and COM
ROT display names. If `devenv.exe` shows `elevation=elevated`, the monitor must
also be started from an elevated console.
