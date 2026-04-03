# GitHub Releases + PyInstaller 更新方案

## 1. 你要改的地方

在 `version.py` 里改这几个值：

```python
APP_VERSION = "1.0.0"
GITHUB_REPO = "yourname/yourrepo"
RELEASE_ASSET_NAME = "SOPRunner_Setup.exe"
```

## 2. GitHub 发布规则

- Tag 统一用：`v1.0.0`
- 每次 Release 上传固定安装包名：`SOPRunner_Setup.exe`
- 程序会去读 `/releases/latest`

## 3. 打包流程

```bash
pyinstaller --noconfirm --clean --onefile --windowed --name SOPRunner sop_runner_with_updater.py
```

然后把 `dist/SOPRunner.exe` 再做成安装包，比如：

- Inno Setup
- NSIS

最终上传 `SOPRunner_Setup.exe` 到 GitHub Releases。

## 4. 程序里的更新行为

- 启动后自动检查更新
- 也可点击“检查更新”
- 发现新版本后提示用户下载
- 下载完成后提示退出并启动安装包

## 5. 注意

- 运行中的 exe 不直接覆盖自身
- 建议始终发布安装包，而不是裸 exe
- `GITHUB_REPO` 没改之前，检查更新会提示你先配置
