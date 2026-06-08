# QQ空间历史数据爬取与频率分析

扫码登录获取QQ空间历史动态数据，并自动生成**发布频率分析图表和报告**。

## 功能

| 模块 | 说明 |
|------|------|
| **数据爬取** (`main.py`) | 扫码登录 → 获取好友列表、说说、转发、留言 → 导出 Excel + HTML 网页版 |
| **频率分析** (`frequency_analysis.py`) | 读取爬取数据 → 计算8项指标 → 生成6张图表 + Markdown 分析报告 |

### 频率分析输出

**数值指标**: 总动态数、有动态天数、时间跨度、单日峰值、日均发布、Top 10 排行、零发布日期、活跃度

**图表**: 每日时间线柱状图、分布直方图、24小时活跃度、星期分布、日历热力图、Top 10 排行

**输出文件**:
- `动态频率分析图表.png` — 6合1总览图表
- `01_每日发布数量时间线.png` ~ `06_Top10排行.png` — 6张单独图表
- `QQ空间动态频率分析报告.md` — 完整文本报告

## 目录结构

```text
project/
├── resource/                 # 资源目录
│   ├── config/               # 配置目录
│   │   └── config.ini
│   ├── result/               # 导出结果 (按QQ号分目录)
│   │   └── {QQ号}/
│   │       ├── {QQ号}_全部列表.xlsx
│   │       ├── {QQ号}_说说列表.xlsx
│   │       ├── {QQ号}_转发列表.xlsx
│   │       ├── {QQ号}_时间分析.xlsx
│   │       ├── {QQ号}_说说网页版.html
│   │       ├── 动态频率分析图表.png
│   │       ├── 01_每日发布数量时间线.png
│   │       ├── 02_每日发布数量分布直方图.png
│   │       ├── 03_24小时活跃度.png
│   │       ├── 04_星期分布.png
│   │       ├── 05_日历热力图.png
│   │       ├── 06_Top10排行.png
│   │       └── QQ空间动态频率分析报告.md
│   ├── temp/                 # 缓存目录
│   └── user/                 # 用户登录缓存
├── util/                     # 工具模块
│   ├── ConfigUtil.py
│   ├── GetAllMomentsUtil.py
│   ├── LoginUtil.py
│   ├── RequestUtil.py
│   └── ToolsUtil.py
├── main.py                   # 主程序 (爬取 + 分析)
├── frequency_analysis.py     # 频率分析模块 (可独立运行)
├── fetch_all_message.py      # 备用爬取脚本
├── requirements.txt
└── README.md
```

## 快速开始

### 1. 安装依赖

```bash
git clone <你的仓库地址>
cd GetQzonehistory

# 创建虚拟环境 (推荐)
python -m venv venv

# Windows
.\venv\Scripts\activate

# macOS / Linux
source venv/bin/activate

# 安装依赖
pip install -r requirements.txt
```

### 2. 运行爬取 (会自动执行频率分析)

```bash
python main.py
```

扫码登录后会自动爬取数据，爬取完成后自动生成频率分析报告。

### 3. 仅运行频率分析 (已有数据的情况)

```bash
python frequency_analysis.py
```

会列出已有的 QQ 号数据目录，选择即可生成分析报告。

## 局限性

| 局限性 | 说明 |
|--------|------|
| 互动记录依赖 | 历史消息列表只能获取有互动（评论、点赞等）记录的说说 |
| 仅自己可见 | 无法获取「仅自己可见」的说说 |
| 已删除内容 | 已删除的说说只能通过消息列表恢复（需有互动记录） |
| 时间范围 | 历史消息列表可能有时间范围限制 |

## 免责声明

本工具仅供学习和技术研究使用，不得用于任何商业或非法行为，否则后果自负。

## 致谢

基于 [ll0v0ll/GetQzonehistory](https://github.com/ll0v0ll/GetQzonehistory) 二次开发，感谢原作者 **bilibili @高数带我飞**。

## License

MIT
