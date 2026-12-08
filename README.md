# 智学网历史成绩抓取与双版本年度总结报告生成工具

一键抓取智学网高中（或多学年）全量历史考试成绩，通过**趋势图（2400×810 WebP）像素级曲线解析**将官方模糊的等级区间还原为高精度年段/班级估算排名，导出结构化 5-Sheet Excel 总表，并生成两份**纯单文件离线可交互**的 HTML 年度总结报告：

1. **暗夜星轨年鉴版**（`智学网高中三年年度总结报告.html`）：深度学业年鉴、分学年春秋回顾、985 天考试脉冲热力日历、知识点攻克史与 9:16 分享海报生成。
2. **Replay / Wrapped 活力版**（`智学网三年活力年度报告_Wrapped版.html`）：致敬 Apple Music Replay × Spotify Wrapped 的 12 屏沉浸式故事流 + 全景极简卡片墙 + 9:16 离线分享图。

> **不懂 Python 和 GitHub？** 强烈推荐直接使用专门为同学打造的 **[免安装一键可视化桌面版（Windows `.exe` / macOS `.app`）](https://github.com/SpeechlessFrog/zhixue-annual-report-easy/releases/latest)**：下载解压双击即可弹出图形界面，自动登录智学网并一键生成全部报告！
>
> **隐私保护提示**：本仓库不包含任何个人登录态（`auth.json`）、抓包文件（`*.har`、`captured_apis.json`）、原始接口缓存（`raw_export_data.json`）或个人成绩总表（`*.xlsx`）。在线演示 HTML 已使用 `--hide-school` 脱敏。

---

## 在线演示（Demo）

- **在线演示导航页**：https://speechlessfrog.github.io/zhixue-annual-report/
- **报告一 · 暗夜星轨年鉴版**：[点击在线体验](https://speechlessfrog.github.io/zhixue-annual-report/%E6%99%BA%E5%AD%A6%E7%BD%91%E9%AB%98%E4%B8%AD%E4%B8%89%E5%B9%B4%E5%B9%B4%E5%BA%A6%E6%80%BB%E7%BB%93%E6%8A%A5%E5%91%8A.html)（`智学网高中三年年度总结报告.html`）
- **报告二 · Replay / Wrapped 活力版**：[点击在线体验](https://speechlessfrog.github.io/zhixue-annual-report/%E6%99%BA%E5%AD%A6%E7%BD%91%E4%B8%89%E5%B9%B4%E6%B4%BB%E5%8A%9B%E5%B9%B4%E5%BA%A6%E6%8A%A5%E5%91%8A_Wrapped%E7%89%88.html)（`智学网三年活力年度报告_Wrapped版.html`）

### 报告效果预览

| 封面与星轨人格 | 三年全景与学科格局 | 分年春秋（高一与高二） |
| :---: | :---: | :---: |
| ![封面与星轨人格](动态组图/01_封面与星轨人格.png) | ![三年全景与学科格局](动态组图/02_三年全景与学科格局.png) | ![分年春秋](动态组图/03_分年春秋_高一与高二.png) |

| 高三破茧与真实位次战报 | 考试日历与节奏脉冲 | 知识点深度解剖 | 高光荣誉殿堂 |
| :---: | :---: | :---: | :---: |
| ![真实位次战报](动态组图/04_高三破茧与真实位次战报.png) | ![考试日历与节奏脉冲](动态组图/05_985天考试日历与节奏脉冲.png) | ![知识点深度解剖](动态组图/06_知识点深度解剖与攻克史.png) | ![高光荣誉殿堂](动态组图/07_高光荣誉殿堂与趣味彩蛋.png) |

---

## 核心特性

- **双渠道获取登录态**：
  - `sniff.py`：使用 Playwright 自动启动浏览器，手动登录智学网并查看 1~2 场考试后自动保存登录态 `auth.json`。
  - `parse_har.py`：若不方便自动化登录，也可直接在浏览器开发者工具（Network）导出 `.har` 抓包文件，离线提取 `auth.json`。
- **像素级精准位次反演**：
  - 针对智学网仅展示 `A1~E` / `A等~E等` 区间的问题，自动解码 2400×810 `trendImage` WebP 图片中的旗杆位置与趋势点坐标，还原约 `0.04%` 分辨率的年段/班级精确百分位与估算排名。
- **5-Sheet 完整 Excel 总表**：
  - 自动导出《智学网全部历史成绩总表.xlsx》，包含：`历次考试总览`、`单科成绩与年段排名明细`、`学年与学科统计汇总`、`薄弱知识点与丢分诊断`、`等级与排名换算说明`。
- **四级数据清洗与零硬编码驱动**：
  - 自动合并重复考试记录、过滤问卷/投票等非考试条目、区分日常小测（听写/小题练）与多科大考、统一换算等级体系，兼容任意高中三年或跨学年数据。
- **23 种多维加权年度人格称号体系（从 6 种全面升级，同班不撞车）**：
  - 综合大考/平时表现、后程跃升幅度、学科波动、单科领跑度、满分/差一分擦肩、赋分红利、知识点攻克与连考耐力等多维度动态打分匹配：
  - **爆发与心态类**：`星轨破局者`、`大考大心脏`、`长跑逆袭者`、`反差逆袭黑马`
  - **均衡与稳健类**：`六边形全能王`、`稳如定海针`、`理性星图师`、`人文微光行者`、`逐光成长家`
  - **九大学科单核王牌**：`数海破浪手`（数学）、`引力场主理人`（物理）、`元素炼金师`（化学）、`生命密码官`（生物）、`墨韵拾光者`（语文）、`双语漫游者`（英语）、`史海策论家`（历史）、`时代思辨官`（政治）、`山河绘卷师`（地理）
  - **趣味高光特征类**：`满分收割机`、`细节差一分星人`、`赋分锦鲤体质`、`难点粉碎机`、`高燃连考铁人`
- **纯单文件离线 HTML 报告**：
  - 所有样式、脚本、图表与数据均内联打包进单个 `.html` 文件，不依赖任何外部 CDN，双击即可本地打开或部署到静态托管平台。

---

## 环境要求与安装

建议使用 **Python 3.10+**。

```bash
# 1. 克隆仓库
git clone https://github.com/SpeechlessFrog/zhixue-annual-report.git
cd zhixue-annual-report

# 2. 安装 Python 依赖
pip install -r requirements.txt

# 3. 如果使用 sniff.py 自动打开浏览器登录抓包，需要安装 Chromium 内核
playwright install chromium
```

依赖库清单（见 `requirements.txt`）：`requests`、`openpyxl`、`numpy`、`pillow`、`playwright`。

---

## 快速上手（三步生成你的年度报告）

### 第一步：获取智学网登录态 `auth.json`（二选一）

**方式 A：运行 `sniff.py`（推荐）**

```bash
python sniff.py
```

1. 脚本会自动打开 Chromium 浏览器并进入 `https://www.zhixue.com/`。
2. 在浏览器中手动输入账号密码（含验证码）登录智学网，进入【成绩 / 报告】页面并点开 1~2 场考试详情。
3. 回到终端按**回车键**，脚本会在当前目录生成 `auth.json` 和 `captured_apis.json`。

**方式 B：浏览器手动导出 HAR 文件再用 `parse_har.py` 提取**

1. 在 Chrome / Edge 中打开 `F12` 开发者工具 -> `Network`（网络），勾选 `Preserve log`。
2. 登录智学网并点开成绩列表与任意考试详情后，右键网络请求列表选择 **Save all as HAR with content**，保存为 `www.zhixue.com.har` 放在项目根目录。
3. 运行解析脚本：

```bash
python parse_har.py
```

脚本会自动提取 `auth.json`（包含 Cookie 与认证头）。

---

### 第二步：一键抓取成绩并生成双版本报告

直接使用整合主脚本 `zhixue_annual_report.py`：

```bash
python zhixue_annual_report.py
```

运行完成后会在当前目录生成：
- `raw_export_data.json`（原始接口缓存，方便后续离线调整参数重新渲染）
- `智学网全部历史成绩总表.xlsx`（5 个 Sheet 的全量成绩明细与诊断表）
- `智学网高中三年年度总结报告.html`（暗夜星轨年鉴版）
- `智学网三年活力年度报告_Wrapped版.html`（Replay / Wrapped 活力版）

---

### 第三步：个性化定制与常用命令

```bash
# 1. 自定义封面昵称，并隐藏学校名称（隐私脱敏模式，适合分享或录屏）
python zhixue_annual_report.py --name "自定义昵称" --hide-school

# 2. 不重新联网，直接复用 raw_export_data.json 重新生成 Excel 与两份 HTML
python zhixue_annual_report.py --from-cache

# 3. 复用已有成绩缓存，仅并发刷新趋势图精准位次，再重新导出全部文件
python zhixue_annual_report.py --refresh-ranks

# 4. 跳过抓包与写 Excel，直接基于已有 Excel 生成两份 HTML 报告（最快，约 1~2 秒）
python zhixue_annual_report.py --skip-fetch --name "星轨行者" --hide-school

# 5. 全量抓取时跳过知识点与丢分诊断接口（提速模式）
python zhixue_annual_report.py --fast --workers 8
```

更多可选参数可通过 `python zhixue_annual_report.py --help` 查看：
- `-i / --excel`：指定输入或输出 Excel 路径
- `--report-output`：指定暗夜星轨版 HTML 输出路径
- `--wrapped-output`：指定 Wrapped 活力版 HTML 输出路径
- `--school`：手动指定学校名（默认从试卷标题中自动探测）
- `--dump-report-json` / `--dump-wrapped-json`：导出清洗与聚合后的分析 JSON

---

## 文件结构说明

| 文件名 | 作用说明 |
| :--- | :--- |
| `zhixue_annual_report.py` | **主入口（推荐）**：整合抓取成绩、精准位次解析、Excel 导出与双版本 HTML 报告生成 |
| `sniff.py` | Playwright 浏览器抓包与登录态保存工具，生成 `auth.json` |
| `parse_har.py` | 从浏览器导出的 `.har` 文件离线解析生成 `auth.json` |
| `export_scores.py` | 独立模块：仅抓取智学网成绩、像素级解析趋势图并生成 Excel |
| `generate_report.py` | 独立模块：仅读取 Excel 生成「暗夜星轨年鉴版」HTML |
| `generate_wrapped.py` | 独立模块：仅读取 Excel 生成「Replay / Wrapped 活力版」HTML |
| `index.html` | GitHub Pages 演示导航页 |
| `智学网高中三年年度总结报告.html` | 在线演示样例：暗夜星轨年鉴版（已脱敏） |
| `智学网三年活力年度报告_Wrapped版.html` | 在线演示样例：Wrapped 活力故事流版（已脱敏） |
| `动态组图/` | 报告核心页面高清展示组图（共 7 张） |
| `requirements.txt` | Python 第三方依赖列表 |

---

## 注意事项与免责声明

1. **切勿泄露个人凭证**：`auth.json`、`*.har`、`captured_apis.json`、`raw_export_data.json` 包含你的智学网登录 Cookie、Token 或账号信息，已配置在 `.gitignore` 中，请勿手动上传至公开仓库。
2. **仅限个人学习复盘**：本项目仅用于个人历史考试数据的整理与可视化分析，请勿高频并发恶意请求官方接口（默认请求间隔 `--delay 0.02`，并发 `--workers 8`）。
3. **接口变动兼容**：若智学网登录态过期导致抓取失败，重新运行 `python sniff.py` 刷新 `auth.json` 即可。
