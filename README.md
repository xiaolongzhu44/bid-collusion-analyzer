# 围串标风险智能分析系统（Bid Collusion Analyzer）

> **Windows 独立版直接下载（免安装 Python）**：
> - 直接下载 `.exe`：[围串标风险分析工具.exe (`BidCollusionAnalyzer-v1.0.0-win64.exe`, 27.84 MiB)](https://github.com/xiaolongzhu44/bid-collusion-analyzer/releases/download/v1.0.0/BidCollusionAnalyzer-v1.0.0-win64.exe)
> - 发布页：[GitHub Releases (v1.0.0)](https://github.com/xiaolongzhu44/bid-collusion-analyzer/releases/tag/v1.0.0)
> - SHA256：`A3AA456357BB2372A5554652EDE8587A9556DE4C6E80C2AC57080ACAD65D0CC4`

面向招投标审计与采购风控场景的供应商 Excel 报价围串标风险分析工具，支持多格式报价表自动解析、文件元数据取证、价格规律与异常错误识别、桌面可视化分析、Excel/HTML 报告导出及 Windows 独立 `.exe` 打包。

## 功能特性

- **三种报价表输入模式（支持自动识别）**：
  - **多文件单供应商**（`multi_file`）：多个 `.xlsx/.xlsm` 报价文件，每个文件对应一家供应商；支持文件夹递归扫描（自动跳过 `~$` 临时锁文件）。
  - **单文件多 Sheet**（`multi_sheet`）：单个工作簿内多个供应商工作表（自动跳过隐藏表与“填写说明/目录/封面”等说明页）。
  - **横向/纵向汇总对比表**（`summary_table`）：支持“供应商列”纵向汇总表与合并表头“横向报价对比表”。
- **深度表头与公式解析**：中英文表头模糊匹配、合并单元格解析、常见 Excel 公式（`+ - * /`、`SUM`、`AVERAGE`、`ROUND`）求值、`#DIV/0!` 等错误单元格捕获、硬编码合价识别。
- **桌面 GUI 交互（Tkinter / ttk）**：
  - Windows HiDPI 适配，支持一键生成 5 家模拟供应商测试样本（含正常竞争方、高度串通方与陪标方）。
  - 可配置检测阈值（比例容差、最小比例项数、时间戳窗口等），后台线程分析不阻塞界面。
  - 四大视图页签：风险总览、风险明细与证据（支持按等级/维度/关键词筛选）、报价对比矩阵、文件元数据取证。
- **双格式专业报告导出**：
  - **Excel 报告（`.xlsx`）**：包含 `总览摘要`、`风险明细与证据`、`供应商两两关联矩阵`、`报价对比明细`、`文件元数据取证` 5 个样式化工作表，含风险等级色标与冻结窗格。
  - **HTML 可视化报告（`.html`）**：独立单文件中文网页报告，内嵌样式、KPI 卡片、关联矩阵与可展开取证详情。

## 五大围串标检测维度

1. **文件与元数据取证**：SHA256 文件哈希完全一致、创建者（Author）/最后修改人（LastModifiedBy）/所属单位（Company）相同或交叉一致、创建/修改时间窗口异常接近（含批量导出防误报机制）、样式指纹一致。
2. **报价雷同与规律性比例**：分项报价完全雷同（加权非整数精确尾数）、全局及高占比子集固定乘数比例（如 `1.05x` 陪标调价）、固定差额规律、异常高皮尔逊线性同步（含多量级市场价格防误报过滤）。
3. **错误雷同与结构异常**：相同清单项“数量×单价≠合价”算术错误与一致差值模式、非制式异常备注/错别字雷同、相同漏报/零报价模式、共享公式错误单元格、关键合价行同步硬编码。
4. **围标与陪标行为模式**：护航陪标模式（持续微幅高于目标供应商 0.1%~8% 且极少低于对方）、轮流低价/分标段围标模式。
5. **综合风险评分与两两关联矩阵**：输出 0~100 综合风险分、供应商风险排名、`PairRiskSummary` 两两对比量化指标及中文审计建议摘要。

## 目录结构

```text
bid-collusion-analyzer/
├── main.py                     # 程序入口（支持 --self-test 无头自检及 PyInstaller 路径适配）
├── build_exe.py                # PyInstaller 独立 Windows .exe 打包脚本
├── requirements.txt            # 运行与打包依赖
├── README.md                   # 项目说明文档
├── .gitignore                  # Git 忽略规则
├── src/
│   ├── __init__.py
│   ├── models.py               # 核心数据模型（FileMetadata, QuoteItem, SupplierQuote, AnalysisReport 等）
│   ├── excel_reader.py         # 多模式 Excel 读取、公式求值与元数据取证模块
│   ├── demo_generator.py       # 测试用 5 家模拟供应商报价单生成器
│   ├── analyzer.py             # 五维度围串标分析引擎与评分模型
│   ├── exporter.py             # Styled Excel（5 Sheet）与独立 HTML 报告导出器
│   └── gui.py                  # Tkinter/ttk 桌面交互界面
└── tests/
    └── test_collusion_suite.py # 单元测试与端到端集成测试套件
```

## 环境安装与源码运行

建议使用 Python 3.11+：

```bash
pip install -r requirements.txt
```

启动桌面应用：

```bash
python main.py
```

运行内置无头自检（自动生成测试样本、执行分析并验证 Excel/HTML 导出）：

```bash
python main.py --self-test
```

## 运行单元测试

```bash
python -m unittest discover -s tests -v
```

测试覆盖 `excel_reader`（3 种输入模式、元数据提取、公式与异常表处理）、`demo_generator`、`analyzer`（元数据取证、时间戳、报价雷同、固定比例、算术错误与错别字、陪标/轮流低价、低误报竞争样本及边界情况）以及 `exporter`（`.xlsx` 5 Sheet 结构与 `.html` 报告及特殊字符转义）。

## EXE 打包方式

使用 `build_exe.py` 通过 PyInstaller 打包为单文件无控制台窗口的 Windows 可执行程序：

```bash
python build_exe.py
```

打包产物默认输出至：

```text
dist/围串标风险分析工具.exe
```

如需使用纯英文文件名，可执行：

```bash
python build_exe.py --ascii
```