# Batch HTS Compliance Audit
 
Version: v1.1

批量 HTSUS（美国协调关税表）合规审查工具。审计 Excel 文件中货运描述与申报 HTS 编码的合规性，基于 USITC 在线验证 + LLM 智能分类（GRI/USRI 归类框架）。

---

## 目录

- [功能概述](#功能概述)
- [快速开始](#快速开始)
  - [GUI 面板模式](#gui-面板模式)
  - [CLI 命令行模式](#cli-命令行模式)
- [输入/输出格式](#输入输出格式)
- [分类逻辑](#分类逻辑)
- [合并工具](#合并工具)
- [缓存系统](#缓存系统)
- [依赖安装](#依赖安装)
- [项目结构](#项目结构)

---

## 功能概述

该工具对货物申报数据进行 HTS 编码合规审查，判断申报的 HTS 编码及货物描述是否合规。审查基于**两层验证机制**：

1. **USITC 验证**：查询 hts.usitc.gov 确认 HTS 编码有效性及法律条文匹配
2. **LLM 分类**：基于 GRI（归类总规则）/ USRI（美国解释规则）框架对描述进行归类判断

输出合规/基本合规/不合规/Pending Review 四档判定，并提供合规描述修正建议。

---

## 快速开始

### GUI 面板模式（推荐）

`ash
# 带控制台窗口（调试用）
python skill/scripts/panel.py

# 无控制台窗口（生产用）
pythonw skill/scripts/panel.py
`

也可直接双击 run_audit.bat 或 run_audit.vbs 启动。

**GUI 功能**：
- 选择单个或多个 .xlsx 文件
- 扫描文件夹自动匹配 Commodity_MID_*.xlsx 文件（可自定义前缀）
- 复选框列表管理，支持全选/双击切换
- 顺序批量处理，实时查看处理日志

### CLI 命令行模式

`ash
# 基本用法
python skill/scripts/batch_audit.py <input.xlsx>

# 跳过 LLM 调用，仅 USITC 验证（不消耗 API 额度）
python skill/scripts/batch_audit.py <input.xlsx> --dry-run

# 自定义并发数（默认 8）
python skill/scripts/batch_audit.py <input.xlsx> --workers 4

# 自定义 LLM 模型（兼容 OpenAI API 格式）
python skill/scripts/batch_audit.py <input.xlsx> --model deepseek-chat --base-url https://api.deepseek.com/v1

# 指定 API Key
python skill/scripts/batch_audit.py <input.xlsx> --api-key sk-xxx

# 完整参数
python skill/scripts/batch_audit.py <input.xlsx> --workers 8 --timeout 30 --model deepseek-chat --base-url https://api.deepseek.com/v1 --api-key sk-xxx --dry-run --cache-dir /path/to/cache
`

**API Key 解析顺序**：
1. --api-key CLI 参数
2. Codex 配置 ~/.codex/config.toml（自动扫描 DeepSeek / OpenRouter / CodexPlusPlus 供应商）
3. OPENAI_API_KEY 环境变量

---

## 输入/输出格式

### 输入 Excel

读取第一个工作表（Sheet），必须包含以下列（列名不区分大小写，位置任意）：

| 列名 | 说明 |
|------|------|
| Hawb# | 运单号 |
| Part Description | 货物描述 |
| HTS Number | 8 位或 10 位 HTSUS 编码 |

### 输出 Excel

生成 <原文件名>_audited.xlsx，保留所有原始列并追加 4 列：

| 追加列 | 说明 |
|--------|------|
| Result | 完整结果块（原始描述 / HTS / 判定 / 推荐 HTS / 合规描述 / 理由） |
| Compliance Judgment | 合规判定（便于筛选排序） |
| Recommended HTS | 推荐 HTS 编码 |
| Compliant Description | 合规描述 |

若输出文件已被占用，自动以 _audited_N.xlsx 形式保存。

---

## 分类逻辑

### 审查流程

1. **解析输入** — 提取材质成分（纤维%）、构造（针织/梭织）、性别/年龄段、功能用途、尺寸等属性
2. **USITC 验证** — 查询 https://hts.usitc.gov/search 确认 HTS 编码有效性及法律条文是否匹配描述
3. **法律框架应用** — GRI 1（品目条文 + 类/章注释）-> GRI 2(b)/3（混合物/套装，基本特征）-> GRI 6（子目比较）-> USRI 1(b)/(c)/(d)
4. **领域启发式规则** — 结合行业特有问题做针对性判断
5. **判定产出** — 对比描述与验证后的 HTS，产生判定和推荐

### 判定等级

| 判定 | 条件 |
|------|------|
| Compliant（合规） | 描述足够具体；HTS 验证有效且与描述一致 |
| Basically Compliant（基本合规） | HTS 正确但描述存在细微不足。提供简洁的合规描述 |
| Non-Compliant（不合规） | HTS 错误或描述过于笼统无法归类。提供修正的 HTS 和合规描述 |
| Pending Review（待审核） | 网络故障等异常情况导致无法完成审查 |

### 强制错误检查

- 针织服装归类到第 62 章（梭织）-> 归类错误
- 鞋类缺少鞋面/外底材质 -> 描述错误
- for jewelry manufacturing 的 HTS 但描述中无此短语 -> 描述错误
- 仅有型号无产品名称 -> 描述错误
- 模糊材质术语（metal/base metal/synthetic/man-made）无具体说明 -> 描述错误
- 纤维 100% 但 HTS 为混纺编码 -> 描述错误
- 纤维细分：Wool->6110.11, Cotton->6110.20, MMF->6110.30, Other->6110.90

### 合规描述规则

- 使用具体材质（如 100% cotton 而非 textile）
- 标明构造：knitted 或 woven
- 服装类注明性别 + 服装类型
- 简洁完整（如 Men\'s 100% cotton knitted T-shirt）

---

## 合并工具

将多个 Commodity_MID_*.xlsx 文件合并为一个文件，按 (Part Description, HTS Number) 去重（保留首次出现），同时保留所有单元格格式。

`ash
# 合并当前目录下所有 Commodity_MID_*.xlsx
python merge_commodity.py

# 指定目录
python merge_commodity.py --dir /path/to/folder
`

**合并逻辑**：
- 读取所有匹配文件的 Sheet2
- 以 Part Description + HTS Number 为唯一键去重
- 保留首个文件的字段校验 sheet
- 输出到 Commodity_MID_merged.xlsx
- 自动跳过已有合并文件及含 test 的文件

---

## 缓存系统

- **缓存文件**：工作目录下的 .hts_cache.json
- **缓存键**：sha256(normalize(描述) ||| HTS 编码)
- **描述标准化**：去除 SAMPLE/NCV 标记、尺寸维度模式，不影响 LLM 接收原始描述
- **特点**：跨批次持久化、线程安全写入（原子 temp-file + os.replace）
- **缓存命中跟踪**：命中缓存的结果会在 rationale 中标注 (Cache match from: ...)

---

## 依赖安装

`ash
pip install openpyxl requests openai
`

| 依赖 | 用途 |
|------|------|
| openpyxl | Excel 读写 |
| requests | USITC HTTP 查询 |
| openai | LLM API 客户端（OpenAI 兼容接口） |

无需 requirements.txt，手动安装缺失包即可。

---

## 项目结构

`
X:\\Commodity_MID_\\
|-- CLAUDE.md                      # Claude AI 工作说明
|-- README.md                      # 本文件
|-- merge_commodity.py             # Excel 合并脚本
|-- fix_skill.py                   # Skill 文件编码修复工具
|-- run_audit.bat                  # 启动 GUI 批处理（带控制台）
|-- run_audit.vbs                  # 启动 GUI VBS（无窗口）
|-- .hts_cache.json                # 审计结果缓存
|-- Commodity_MID_202605161845_6240_GMT+08_00.xlsx  # 示例数据
|-- skill/
|   |-- SKILL.md                   # Codex 技能说明
|   |-- scripts/
|   |   |-- batch_audit.py         # 核心审计引擎（CLI）
|   |   |-- panel.py               # GUI 面板
|   |   |-- __pycache__/           # Python 字节码缓存
