# SOP Runner

This repository is prepared for GitHub + PyInstaller + GitHub Releases auto-update workflow.

## Files

- `sop_runner_with_updater.py` - main application with update check integrated
- `version.py` - app version and GitHub release settings
- `updater.py` - release check, download, and installer launch logic
- `scripts/build_release.bat` - PyInstaller build helper
- `docs/README_update_packaging.md` - release and packaging notes

## Before first use

1. Edit `version.py`
2. Set:
   - `APP_VERSION`
   - `GITHUB_REPO`
   - `RELEASE_ASSET_NAME`
3. Put your Word templates into `sop_templates/`
4. Run locally to verify Outlook / Word / Excel dependencies
5. Build with `scripts/build_release.bat`

## GitHub Releases

Use tags like:

- `v1.0.0`
- `v1.0.1`

Upload installer asset with the fixed name:

- `SOPRunner_Setup.exe`

## Suggested local runtime folder

The program's default runtime path is:

- `D:\SOP_Automation`

That path is already used inside the current codebase.
