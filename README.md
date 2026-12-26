# Excel款式统计工具

一个基于 Python + tkinter 的桌面工具，用于从 Excel 中统计款式销量数据，提供三种统计维度，界面采用 Excel 绿色系主题，简洁清爽。

## 功能

本工具集成三个统计功能，共用同一个源 Excel 文件：

1. **款式统计** — 无额外筛选，直接按「款式 + 颜色」分类统计全部数据（颜色自动去除尺寸、括号说明）。
2. **未发货款式统计** — 统计「未发货」款式的销量：状态 ∈ {发货中、已发货、异常、已付款待审核}，退款状态 = 未申请退款，实称重量 = 0；款式总计 ≥ 1 才输出。
3. **未申退款式统计** — 状态 ∈ {发货中、已发货、异常、已付款待审核}，退款状态 = 未申请退款；排除含关键词（定做、枕套、吊牌、定制、枕芯）的规格；款式总计 ≥ 1 才输出。

## 环境要求

- Windows 系统
- 源码运行需 Python 3.11 及依赖：`openpyxl`、`Pillow`

## 使用方式

### 直接运行（推荐）

从 [最新正式版](https://github.com/JaylonChun10/ExcelStyleStatistics/releases/latest) 下载 `ExcelStyleStatistics.exe`，双击运行即可，无需安装 Python 环境。

### 源码运行

```bash
pip install openpyxl Pillow
python main.py
```

### Windows 本地打包

```powershell
python -m pip install pyinstaller
python -m unittest -v
python -m PyInstaller --onefile --noconsole --icon app_icon.ico --add-data "app_icon.ico;." --add-data "version.json;." --name ExcelStyleStatistics main.py
```

## 更新与发布

从 1.2.2 起，程序启动一秒后在后台读取 GitHub 最新正式版，也可以在左下角点击「检查更新」。只有版本高于本机且附件已上传，才会提示下载。确认后程序会自动下载并校验 EXE，退出旧版，替换自身后自动重启。源码运行时提示使用打包后的 EXE。网络异常时仍可统计，手动检查会显示错误。

客户端直接读取最新 Release 的 update.json，失败时从主分支取得候选版本号，再读取该版本的 Release 清单。两条路径均无需 GitHub REST API 或令牌。构建时根据 EXE 生成 SHA-256，客户端校验通过才替换文件。若旧版本遇到 403，请先手动下载一次新版 EXE。

发布时只需递增根目录 `version.json` 的三段数字版本号并填写 `note`，随代码推送到 `main`。GitHub Actions 的 Windows Release 工作流会测试、打包并以 `v版本号` 创建 Release。构建失败可在 Actions 重试。已发布的版本请使用新版本号。1.0.0 客户端仍读取主分支文件，可能在构建完成前提示更新。

## 许可证

仅供个人/内部使用。
