# Excel款式统计工具

一个基于 Python + tkinter 的桌面工具，用于从 Excel 中统计款式销量数据，提供三种统计维度，界面采用 Excel 绿色系主题，简洁清爽。

## 功能

本工具集成三个统计功能，共用同一个源 Excel 文件：

1. **款式统计** — 无额外筛选，直接按「款式 + 颜色」分类统计全部数据（颜色自动去除尺寸、括号说明）。
2. **未发款式销量** — 统计「未发货」款式的销量：状态 ∈ {发货中、已发货、异常、已付款待审核}，退款状态 = 未申请退款，实称重量 = 0；款式总计 ≥ 3 才输出。
3. **未申请退款款式销量** — 状态 ∈ {发货中、已发货、异常、已付款待审核}，退款状态 = 未申请退款；排除含关键词（定做、枕套、吊牌、定制、枕芯）的规格；款式总计 > 5 才输出。

## 环境要求

- Windows 系统
- 源码运行需 Python 3.8+ 及依赖：`openpyxl`、`Pillow`

## 使用方式

### 直接运行（推荐）

下载 `dist` 目录下的 `Excel款式统计工具.exe`（或 Releases 中的最新版），双击运行即可，无需安装 Python 环境。

### 源码运行

```bash
pip install openpyxl Pillow
python main.py
```

### 打包

```bash
pip install pyinstaller
pyinstaller --noconfirm --clean --onefile --noconsole \
  --icon app_icon.ico --add-data "app_icon.ico;." \
  --name "Excel款式统计工具" main.py
```

## 更新机制

软件启动后会在后台自动检查 GitHub 上的 `version.json`，若发现新版本会弹窗提示，用户可选择前往 [Releases](https://github.com/JaylonChun10/ExcelStyleStatistics/releases) 下载更新。

发布新版本时，需同步更新：

1. `main.py` 中的 `APP_VERSION`
2. 根目录 `version.json` 中的 `version` 字段

两者不一致时，用户启动即会收到更新提示。

## 项目结构

```
.
├── main.py            # 主程序（GUI + 统计逻辑 + 更新检查）
├── version.json       # 最新版本信息（供更新检查）
├── app_icon.ico       # 应用图标
├── README.md          # 项目说明
└── dist/              # 打包产物（构建生成）
```

## 许可证

仅供个人/内部使用。
