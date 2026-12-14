# excel-auto-toolkit

一款**配置驱动**的 Excel 自动化处理工具：多表合并 → 数据清洗 → 汇总统计 → 报表生成。
换数据只改 `config.yaml`，不用动代码。

## 技术栈

- Python 3.10+
- pandas 3.1.2 · openpyxl 3.1.5 · matplotlib 3.11.2 · PyYAML 6.0.2
- 测试：pytest 8.3.3

## 目录结构

```
excel-auto-toolkit/
├── main.py              # 命令行入口
├── config.yaml          # 所有规则集中配置
├── requirements.txt
├── requirements-dev.txt
├── LICENSE
├── .gitignore
├── core/
│   ├── __init__.py
│   ├── merge.py         # 多 xlsx 纵向合并，表头对齐
│   ├── clean.py         # 去重 / 空格 / 空值 / 日期归一
│   ├── aggregate.py     # 分组聚合（sum / mean / count …）
│   └── report.py        # 输出 report.xlsx + matplotlib 柱状图
├── scripts/
│   └── make_sample_data.py   # 生成示例销售数据
└── tests/
    ├── __init__.py
    ├── conftest.py
    └── test_toolkit.py       # pytest 测试矩阵
```

## 快速开始

```powershell
# 1) 安装依赖（国内镜像更快）
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple

# 2) 生成示例数据（data/ 销售_*.xlsx，3 个部门 × 6 个月）
python scripts/make_sample_data.py

# 3) 一键跑完整流程，输出 report.xlsx
python main.py

# 也可以用命令行覆盖配置
python main.py --input data --output out/my_report.xlsx --config custom.yaml
```

运行后会看到 4 步进度日志：

```
[12:34:56] [1/4] 正在合并…
[12:34:56]   合并完成，共 18 行、5 列
[12:34:56] [2/4] 正在清洗…
[12:34:57]   清洗完成，剩余 18 行
[12:34:57] [3/4] 正在汇总统计…
[12:34:57]   汇总完成，共 18 个分组
[12:34:57] [4/4] 正在生成报表…
[12:34:58]   报表已生成：D:\...\report.xlsx
```

## report.xlsx 里有什么

| Sheet | 内容 |
|---|---|
| 明细 | 清洗后的原始行数据 |
| 汇总 | 按部门 × 月份聚合的结果，附带一张**分组柱状图**（6 个月、每月 3 个部门并列的柱子，无重叠、中文正常显示） |

![月度销售分组柱状图](docs/images/monthly-sales-chart.png)

## 配置说明（config.yaml）

所有规则写在 `config.yaml` 里，换数据只改配置：

```yaml
input_dir: "data"               # 输入目录（相对路径以 config.yaml 所在目录为基准）
output_file: "report.xlsx"      # 输出文件

merge:
  first_sheet_only: true        # 只读第一个 sheet

clean:
  drop_duplicates: true         # 去重
  strip_whitespace: true        # 首尾空格清理
  fill_strategy: "unknown"      # 空值策略：zero / unknown / delete
  date_columns: []              # 需强制解析的日期列（留空则自动推断，但只对列名含"日期/时间"的列生效）
  date_format: "%Y-%m-%d"       # 日期统一格式
                                # 注意：YYYY-MM 月度格式会被原样保留，不会自动补 -01

aggregate:
  group_by: ["部门", "月份"]    # 分组字段
  metrics:                      # 聚合指标
    销售额合计: {column: "销售额", func: "sum"}   # func 支持 sum/mean/count/max/min

report:
  chart_title: "月度销售汇总"
  chart_x_field: "月份"         # 图表 X 轴（汇总表中的列名）
  chart_y_field: "销售额合计"   # 图表 Y 轴
  chart_group_field: "部门"     # 图例分组字段（必须是非数值列，不能是 x/y）
                                # 不配置时：除 x/y 外恰好有一个非数值列才自动推断
```

## 图表特性

- **显式分组字段**：`chart_group_field` 明确指定图例（例如"部门"）。系统不再猜测；多候选时抛中文 `RuntimeError`，避免把"销售额均值"之类的数值列误当图例。
- 先将汇总表透视成 **月份行 × 部门列** 矩阵，再用 numpy 偏移量画并列柱，**三部门同一月份的三根柱子并排，互不覆盖**。
- 时间顺序：x 轴 `sort_index()` 保证 YYYY-MM 自然排序。
- 中文渲染：启动时扫描系统已安装字体，优先选微软雅黑/黑体/宋体；`axes.unicode_minus=False` 防止负号变方框。
- 标签防重叠：柱子数多时自动减少柱顶数值标签显示比例，字号压到 7pt。

## 日期推断策略（避免误伤）

| 列名含"日期/时间"？ | 整列是 YYYY-MM？ | 行为 |
|---|---|---|
| ❌ 否（如"部门"、"负责人"、"编号"） | — | **跳过，不改** |
| ✅ 是 | ✅ 是 | 保留 YYYY-MM，不自动补 -01 |
| ✅ 是 | ❌ 否（如完整日期） | `pd.to_datetime` → `date_format` |
| 显式配置到 date_columns | ✅ 是 | 同上，月度保留 |
| 显式配置到 date_columns | ❌ 否 | 强制解析，失败时给中文 warning |

> 普通编号列不会被日期推断偷偷转成 datetime。

## 运行测试

```powershell
pip install -r requirements-dev.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
pytest -q
```

测试矩阵覆盖 9 类场景：

- [x] 表头一致合并
- [x] 表头不一致按列名对齐
- [x] 去重 + 三种空值策略（zero / unknown / delete）
- [x] 缺必要列时抛中文错误（`ValueError: 分组字段不存在于数据中`）
- [x] 月份保持 YYYY-MM，不被改成 YYYY-MM-01
- [x] 普通编号 / 部门 / 负责人列不被日期转换
- [x] 图表 pivot 维度为 6 月 × 3 部门（无三个系列共用同一组柱位置）
- [x] 端到端：示例数据 → 主流程 → 两个 sheet + 1 张图
- [x] 运行无 Glyph / missing-from-font 警告

## 工程约束

- 所有异常转**中文**提示，不暴露原始 traceback
- 路径统一使用 `pathlib.Path`
- 相对路径以 `config.yaml` 所在目录为基准
- 注释 / docstring 全中文
- matplotlib 字体在**模块加载早期**（首次 import pyplot 前）设置全局 `rcParams`
