# Release Checklist

1. Update `version.py`:
   - `APP_VERSION = "x.y.z"`
   - `GITHUB_REPO = "yourname/yourrepo"`
2. Commit and push to GitHub
3. Run `scripts/build_release.bat`
4. Package `dist/SOPRunner.exe` into installer:
   - Inno Setup or NSIS
5. Name the installer:
   - `SOPRunner_Setup.exe`
6. Create GitHub tag:
   - `vx.y.z`
7. Create GitHub Release
8. Upload `SOPRunner_Setup.exe`
9. Verify update check from an older installed version
