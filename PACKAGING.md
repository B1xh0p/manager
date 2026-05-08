# Canvas Task Center Packaging Guide

This project can be packaged as a local desktop launcher that starts the Streamlit app and opens it in the user's browser.

## What gets packaged

- `app_launcher.py` starts the app
- `dashboard.py` and `sync_canvas.py` stay as bundled resources
- `accounts_template.xlsx` is bundled as the first-launch roster template
- `tasks.db` is created in the user data folder when sync first runs

The packaged app stores runtime data here:

- Windows: `%APPDATA%\CanvasTaskCenter`
- macOS: `~/Library/Application Support/CanvasTaskCenter`

## Important build rule

Build each platform on that platform.

- Build the Windows app on Windows
- Build the macOS app on a Mac

Do not expect a Windows machine to produce a usable `.app`, and do not expect a Mac build to produce a usable `.exe`.

## Windows build

1. Open the project folder on a Windows machine.
2. Make sure `.venv` exists and the app runs locally.
3. Run:

```bat
build_windows.bat
```

4. After it finishes, collect:

```text
dist\CanvasTaskCenter\
```

5. Zip that folder and send it to users.

## macOS build

1. Copy the project to a Mac.
2. Install Python 3.
3. In Terminal, run:

```bash
chmod +x build_mac.sh
./build_mac.sh
```

4. After it finishes, collect:

```text
dist/CanvasTaskCenter.app
```

5. Zip the `.app` and send it to users.

## First launch behavior

On first launch, the packaged app:

- creates the runtime data folder
- copies bundled `accounts_template.xlsx` into `accounts.xlsx` if the user does not already have one
- starts Streamlit on a free local port
- opens the browser automatically

## Recommended release flow

1. Clean up test data before packaging.
2. Build on Windows for Windows users.
3. Build on macOS for Mac users.
4. Smoke-test each packaged build once.
5. Zip the final app folder or `.app`.

## Notes

- If you want a fully polished signed macOS app, code signing and notarization are a separate step.
- If you want a Windows installer instead of a zipped folder, add Inno Setup after the `.exe` build is stable.
