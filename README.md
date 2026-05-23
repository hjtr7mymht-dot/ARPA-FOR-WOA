# ARPA Route Finder v4.0

**ARPA 航空数据库 — 交互式航线查询工具**

基于 ARPA（Aircraft Route Profit Analyzer）完整数据库，支持 227,020 条航线 × 102 种机型的多维度筛选、排序、详情查看与 CSV 导出。

🌐 **作者主页：** [hjtr7mymht-dot.github.io](https://hjtr7mymht-dot.github.io/)

---

## ✨ 功能特性

- 🔍 **多维度筛选** — 出发/到达机场可搜索下拉框 + 机型按 ICAO 尺寸等级/制造商/载荷类型联动过滤
- 📊 **10 种排序方式** — 预测利润、净往返利润、距离、往返时间、每小时净利润等升降序
- 🏷️ **列头点击排序** — 点击表格列头即可切换排序
- 📋 **机型规格详情** — 双击航线弹出完整机型参数弹窗（7 大分类 40+ 字段）
- 📁 **CSV 导出** — 含 emoji 国旗，UTF-8 BOM 编码
- 🎨 **专业暗色 UI** — "Midnight Flight Deck" 午夜驾驶舱主题，航空蓝点缀
- 💾 **双数据源** — 优先 SQLite（秒级加载），自动回退 XLSX
- 🖥️ **跨平台** — Windows / macOS 兼容，DPI 自适应

---

## 📸 截图

![主界面](screenshots/main.png)

---

## 🚀 快速开始

### 方式一：直接运行（推荐）

下载 `dist/ARPA_Route_Finder.exe`，确保同目录下有 `arpa_database.db`（或 `ARPA_Full_Database_CN.xlsx`），双击运行。

### 方式二：Python 运行

```bash
# 安装依赖
pip install pandas openpyxl

# 运行
python arpa_route_finder.py
```

### 数据源说明

| 数据源 | 文件 | 加载速度 |
|--------|------|----------|
| SQLite | `arpa_database.db` (~260 MB) | ⚡ 秒级 |
| XLSX | `ARPA_Full_Database_CN.xlsx` (~75 MB) | 🐢 约 20-30 秒 |

程序启动时自动检测：优先使用 SQLite，不存在则回退到 XLSX。

---

## 📦 自行打包

```bash
pip install pyinstaller
pyinstaller arpa_route_finder.spec --clean --noconfirm
```

打包产物位于 `dist/ARPA_Route_Finder.exe`，内含数据库文件。

---

## 🗺️ 国家代码说明

- Taiwan（台湾）、Hong Kong（香港）、Macao（澳门）统一归属 **CN**
- GUI 表格显示 `[CN]` ISO 格式，CSV 导出使用完整 emoji 国旗 🇨🇳

---

## 🛠️ 技术栈

- **Python 3.10+** — 核心语言
- **tkinter / ttk** — 桌面 GUI
- **pandas** — 数据处理
- **SQLite** — 快速数据源
- **openpyxl** — XLSX 回退支持
- **PyInstaller** — 打包为独立 exe

---

## 📂 项目结构

```
├── arpa_route_finder.py          # 桌面版主程序
├── arpa_route_finder.spec        # PyInstaller 打包配置
├── arpa_database.db              # SQLite 数据库（优先）
├── ARPA_Full_Database_CN.xlsx    # XLSX 数据库（回退）
├── arpa_database.sql             # 数据库建表 SQL
├── dist/
│   └── ARPA_Route_Finder.exe     # 打包好的可执行文件
└── README.md
```

---

## 🌐 相关链接

- 作者主页：[hjtr7mymht-dot.github.io](https://hjtr7mymht-dot.github.io/)
- GitHub 仓库：[ARPA-FOR-WOA](https://github.com/hjtr7mymht-dot/ARPA-FOR-WOA)

---

## 📄 License

MIT License
