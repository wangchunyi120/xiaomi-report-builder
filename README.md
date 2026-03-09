# 小米集团财报分析报告生成器

Xiaomi Group Financial Report Builder - 从季度/年度业绩公告文本中自动提取财务指标并生成结构化 Excel 报告。

## 主要功能

### 1. 文本解析与数据提取

- **解析财报公告文本**：从小米集团季度/年度业绩公告（TXT 格式）中提取关键财务指标
- **支持多种格式**：兼容「管理层讨论及分析」、收入、毛利等表格结构
- **正则匹配**：使用正则表达式精确匹配中文财报文本中的数值

### 2. 提取的财务指标

| 业务板块 | 指标 |
|---------|------|
| **智能手机** | 出货量、收入、ASP、毛利率、毛利 |
| **IoT 与生活消费** | 收入、毛利率、毛利 |
| **互联网服务** | 收入、毛利率、毛利 |
| **智能电动汽车** | 交付量、收入、ASP、毛利率、毛利 |
| **整体** | 总收入、毛利、研发开支、销售费用、行政开支、经营利润、净利润、经调整净利润等 |

### 3. 支持时段

- **季度**：2023Q1–2025Q3、2024Q4（2025Q4 待官方披露）
- **年度**：2023、2024 年完整数据；2025 年基于已披露 Q1–Q3 汇总

### 4. 报告生成

- **Excel 模板**：基于 `xiaomi.xlsx` 模板生成
- **输出**：`xiaomi_2023_2025_已有数据报告.xlsx`，包含：
  - 按季度/年度组织的汇总表
  - 原始提取数据表（便于核对）

### 5. 数据计算逻辑

- **汇总指标**：收入、出货量等按季度求和
- **平均值指标**：米家 MAU、小爱 MAU 取期末值
- **派生指标**：ASP = 收入/出货量，毛利 = 收入 × 毛利率

## 环境要求

- Python 3.10+
- openpyxl

## 安装

```bash
pip install -r requirements.txt
```

## 配置

通过环境变量配置路径（可选）：

| 变量 | 说明 | 默认 |
|------|------|------|
| `XIAOMI_TXT_DIR` | 公告文本目录 | `./txt` |
| `XIAOMI_TEMPLATE_PATH` | Excel 模板路径 | 当前目录下 `xiaomi.xlsx` |
| `XIAOMI_OUTPUT_PATH` | 输出文件路径 | 模板同目录下 `xiaomi_2023_2025_已有数据报告.xlsx` |

## 目录结构

```
xiaomi-report-builder/
├── build_xiaomi_report.py   # 主程序
├── requirements.txt
├── README.md
├── txt/                     # 公告文本（需自行准备）
│   ├── 2023Q1_announcement.txt
│   ├── 2023Q2_announcement.txt
│   └── ...
└── xiaomi.xlsx              # Excel 模板（需自行准备）
```

## 使用方法

```bash
python build_xiaomi_report.py
```

脚本会：
1. 读取 `txt/` 目录下的各季度公告文本
2. 解析并提取财务指标
3. 加载 `xiaomi.xlsx` 模板
4. 生成报告并保存为 `xiaomi_2023_2025_已有数据报告.xlsx`

## 数据来源

公告文本需从 [小米投资者关系](https://ir.mi.com/) 或港交所披露易获取的季度/年度业绩公告 PDF 中提取文本后保存为 TXT 文件。

## 上传到 GitHub

1. 在 [GitHub](https://github.com/new) 创建新仓库（如 `xiaomi-report-builder`）
2. 配置 Git 用户信息（若未配置）：
   ```bash
   git config --global user.email "your@email.com"
   git config --global user.name "Your Name"
   ```
3. 在项目目录执行：
   ```bash
   git add .
   git commit -m "Initial commit: 小米集团财报分析报告生成器"
   git branch -M main
   git remote add origin https://github.com/YOUR_USERNAME/xiaomi-report-builder.git
   git push -u origin main
   ```

## 许可证

MIT
