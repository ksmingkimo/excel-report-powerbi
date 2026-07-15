# Power BI 数据建模完整指南

> 数据源:`C:\Users\Administrator\Excel-Report\data\` 目录下的 4 个 CSV 文件
> 数据快照日期:**2026-07-15**(所有"到期/相对日期"判断均以此为基准,数据为静态快照)

---

## 目录

1. [模型架构总览](#1-模型架构总览)
2. [Power Query (M) 导入代码](#2-power-query-m-导入代码)
3. [关系图与关系设置](#3-关系图与关系设置)
4. [各列 Power BI 数据类型设置](#4-各列-power-bi-数据类型设置)
5. [标记日期表](#5-标记日期表)
6. [排序列与显示设置](#6-排序列与显示设置)
7. [建模检查清单](#7-建模检查清单)

---

## 1. 模型架构总览

本模型为经典**星型模型(Star Schema)**:1 张事实表 + 3 张维度表。

```
                 ┌──────────────────┐
                 │    customers     │
                 │  客户维度 (9,791) │
                 │  键: 客戶代號     │
                 └────────┬─────────┘
                          │ 1
                          │
                          │ N
┌──────────────┐  N ┌─────┴────────────┐ N   ┌──────────────────┐
│    agents    ├────┤    contracts     ├─────┤     calendar     │
│ 代理商维度    │ 1  │  合约事实表       │  1  │  日期维度         │
│    (411)     │    │    (10,971)      │     │ (11,323 天,      │
│ 键: 代理商代號│    │                  │     │  2000–2030)      │
└──────────────┘    └──────────────────┘     │  键: 日期鍵       │
                                             └──────────────────┘
                    contracts → calendar 共 3 条关系:
                    ① 啓用日期_日期鍵   → 日期鍵  (活动关系,实线)
                    ② 合約到期日期_日期鍵 → 日期鍵  (非活动关系,虚线)
                    ③ 註冊到期日_日期鍵  → 日期鍵  (非活动关系,虚线,可选)
```

要点:

- **contracts** 是唯一事实表,所有度量值默认在其上计算;
- **customers / agents / calendar** 是维度表,只用来切片、筛选、分组;
- 度量值放在 contracts(或专门的"度量值表")中,切片器字段一律来自维度表;
- contracts 原始 CSV 共 42 列,其中 `啓用日期_raw`、`合約到期日期_raw`、`註冊到期日_raw` 3 列与对应日期列重复,在 Power Query 中直接删除,进入模型的为 39 列(含 6 个 `備註_` 解析列)。

---

## 2. Power Query (M) 导入代码

打开 **Power BI Desktop → 主页 → 获取数据 → 空白查询 → 高级编辑器**,分别粘贴以下代码。
建议先创建参数 `数据文件夹`,4 张表都引用它,以后换机器只改一处。

### 2.0 参数:数据文件夹

新建 **参数**(管理参数 → 新建),或直接新建空白查询命名为 `数据文件夹`:

```m
"C:\Users\Administrator\Excel-Report\data\"
meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
```

### 2.1 contracts(合约事实表,10,971 行 × 42 列 → 保留 39 列)

查询名:`contracts`

```m
let
    源 = Csv.Document(
        File.Contents(数据文件夹 & "contracts.csv"),
        [Delimiter = ",", Columns = 42, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    提升的标题 = Table.PromoteHeaders(源, [PromoteAllScalars = true]),
    更改的类型 = Table.TransformColumnTypes(提升的标题, {
        // ---- 文本描述列 ----
        {"客戶名稱", type text},
        {"連絡人", type text},
        {"電話", type text},
        {"購買產品", type text},
        {"序列號", type text},
        {"客戶代號", type text},
        {"代理商名稱", type text},
        {"代理商代號", type text},
        {"備註", type text},
        // ---- 日期列(ISO 格式 yyyy-MM-dd) ----
        {"啓用日期", type date},
        {"合約到期日期", type date},
        {"註冊到期日", type date},
        // ---- 数值列 ----
        {"合同金額_數字", Currency.Type},
        {"用戶數_數字", Int64.Type},
        {"啓用年份", Int64.Type},
        {"啓用月份", Int64.Type},
        {"到期年份", Int64.Type},
        {"到期月份", Int64.Type},
        {"合約期限_年", type number},
        {"ARPU_每用戶年", type number},
        // ---- 日期代理键(与 calendar[日期鍵] 关联) ----
        {"啓用日期_日期鍵", Int64.Type},
        {"合約到期日期_日期鍵", Int64.Type},
        {"註冊到期日_日期鍵", Int64.Type},
        // ---- 地理与分类列 ----
        {"省份", type text},
        {"城市", type text},
        {"合約到期狀態", type text},
        {"註冊類型", type text},
        // ---- 电话解析列 ----
        {"電話_類型", type text},
        {"電話_可聯繫", type text},
        {"可聯繫性", type text},
        // ---- 数据质量标志列(是/否) ----
        {"金額為零", type text},
        {"用戶數為零", type text},
        {"註冊小於合約", type text},
        // ---- 原始时间戳列(稍后删除) ----
        {"啓用日期_raw", type datetime},
        {"合約到期日期_raw", type datetime},
        {"註冊到期日_raw", type datetime},
        // ---- 備註字段解析列 ----
        {"備註_付款方式", type text},
        {"備註_是否租賃", type text},
        {"備註_是否贈送", type text},
        {"備註_是否升級", type text},
        {"備註_結算比例", type text},
        {"備註_關聯客戶", type text}
    }),
    删除重复的raw列 = Table.RemoveColumns(更改的类型,
        {"啓用日期_raw", "合約到期日期_raw", "註冊到期日_raw"}
    )
in
    删除重复的raw列
```

> 说明:
> - `Encoding = 65001` 处理 UTF-8(含 BOM)编码,保证繁体列名与中文内容不乱码;
> - 3 个 `_raw` 列是导出时的原始时间戳,与 `啓用日期`/`合約到期日期`/`註冊到期日` 完全重复,删除以精简模型;
> - `合約到期日期_日期鍵` / `註冊到期日_日期鍵` 存在空值(无到期日)和超出 2030 的键(如永久授权的 2099****),类型仍设为整数,匹配不上 calendar 时会归入关系的"空白行",属正常现象。

### 2.2 customers(客户维度表,9,791 行 × 18 列)

查询名:`customers`

```m
let
    源 = Csv.Document(
        File.Contents(数据文件夹 & "customers.csv"),
        [Delimiter = ",", Columns = 18, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    提升的标题 = Table.PromoteHeaders(源, [PromoteAllScalars = true]),
    更改的类型 = Table.TransformColumnTypes(提升的标题, {
        {"客戶代號", type text},
        {"客戶名稱", type text},
        {"省份", type text},
        {"城市", type text},
        {"記錄數", Int64.Type},
        {"產品種數", Int64.Type},
        {"購買產品列表", type text},
        {"代理商列表", type text},
        {"累計合同金額", Currency.Type},
        {"平均每記錄金額", Currency.Type},
        {"累計用戶數", Int64.Type},
        {"最早啓用日期", type date},
        {"最近啓用日期", type date},
        {"最晚合約到期", type date},
        {"最早啓用年份", Int64.Type},
        {"最近啓用年份", Int64.Type},
        {"續費次數", Int64.Type},
        {"客戶狀態", type text}
    }),
    删除重复项 = Table.Distinct(更改的类型, {"客戶代號"})
in
    删除重复项
```

> `Table.Distinct` 按 `客戶代號` 去重,是关系"一"端的保险步骤(维度键必须唯一,否则关系创建失败)。

### 2.3 agents(代理商维度表,411 行 × 2 列)

查询名:`agents`

```m
let
    源 = Csv.Document(
        File.Contents(数据文件夹 & "agents.csv"),
        [Delimiter = ",", Columns = 2, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    提升的标题 = Table.PromoteHeaders(源, [PromoteAllScalars = true]),
    更改的类型 = Table.TransformColumnTypes(提升的标题, {
        {"代理商代號", type text},
        {"代理商名稱", type text}
    }),
    删除重复项 = Table.Distinct(更改的类型, {"代理商代號"}),
    补空名称 = Table.ReplaceValue(删除重复项, null, "(未知代理商)",
        Replacer.ReplaceValue, {"代理商名稱"})
in
    补空名称
```

### 2.4 calendar(日期维度表,11,323 行 × 15 列,2000-01-01 至 2030-12-31)

查询名:`calendar`

```m
let
    源 = Csv.Document(
        File.Contents(数据文件夹 & "calendar.csv"),
        [Delimiter = ",", Columns = 15, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    提升的标题 = Table.PromoteHeaders(源, [PromoteAllScalars = true]),
    更改的类型 = Table.TransformColumnTypes(提升的标题, {
        {"日期", type date},
        {"日期鍵", Int64.Type},
        {"年", Int64.Type},
        {"季度", type text},
        {"季度序號", Int64.Type},
        {"月", Int64.Type},
        {"月名", type text},
        {"年月", type text},
        {"日", Int64.Type},
        {"周序號", Int64.Type},
        {"星期", Int64.Type},
        {"星期名", type text},
        {"是否周末", type text},
        {"月初", type date},
        {"年份月份序號", Int64.Type}
    })
in
    更改的类型
```

全部 4 个查询建好后,点击 **关闭并应用**,进入模型视图配置关系。

---

## 3. 关系图与关系设置

进入 **模型视图(Model View)**,按下表创建 5 条关系(拖拽字段或 管理关系 → 新建):

| # | 从表(N 端 / 多) | 从列 | 到表(1 端 / 一) | 到列 | 基数 | 交叉筛选 | 状态 |
|---|---|---|---|---|---|---|---|
| 1 | contracts | 客戶代號 | customers | 客戶代號 | 多对一 (N:1) | 单向(customers → contracts) | **活动** |
| 2 | contracts | 代理商代號 | agents | 代理商代號 | 多对一 (N:1) | 单向(agents → contracts) | **活动** |
| 3 | contracts | 啓用日期_日期鍵 | calendar | 日期鍵 | 多对一 (N:1) | 单向(calendar → contracts) | **活动** |
| 4 | contracts | 合約到期日期_日期鍵 | calendar | 日期鍵 | 多对一 (N:1) | 单向 | **非活动**(虚线) |
| 5 | contracts | 註冊到期日_日期鍵 | calendar | 日期鍵 | 多对一 (N:1) | 单向 | **非活动**(可选) |

设置要点:

1. **同一对表之间只能有一条活动关系。** contracts 与 calendar 之间以 `啓用日期_日期鍵` 为活动关系(默认时间轴 = 启用/签约口径);到期口径分析在度量值中用 `USERELATIONSHIP()` 临时激活关系 #4,例如:

   ```dax
   到期口径金额 =
   CALCULATE(
       SUM ( 'contracts'[合同金額_數字] ),
       USERELATIONSHIP ( 'contracts'[合約到期日期_日期鍵], 'calendar'[日期鍵] )
   )
   ```

2. **交叉筛选方向一律"单向"**(维度筛选事实),不要开双向,避免歧义路径与性能问题。
3. 关系 #1、#2 中,contracts 里存在空的 `代理商代號`(直销)和极少数在维度表中缺失的键,这些行会落入关系自动生成的"空白"成员,不影响其余数据,属预期行为。
4. 关系 #4、#5 中,`合約到期日期_日期鍵` / `註冊到期日_日期鍵` 有空值及超出日历范围(2000–2030)的键(永久授权常用 2099 年占位),同样落入空白成员;做到期时间轴分析时可在视觉筛选器排除空白。
5. customers 与 agents 之间**不建**直接关系(客户可对应多个代理商,`代理商列表` 仅为描述性文本列)。

---

## 4. 各列 Power BI 数据类型设置

Power Query 类型与模型数据类型对照如下,导入后请在 **表视图 → 列工具** 中逐列核对"数据类型 / 格式 / 汇总方式"。

### 4.1 contracts(39 列)

| 列名 | 数据类型 | 格式/汇总建议 |
|---|---|---|
| 客戶名稱 / 連絡人 / 電話 / 購買產品 / 序列號 | 文本 | 不汇总 |
| 客戶代號 / 代理商名稱 / 代理商代號 | 文本 | 不汇总(代号是键,务必为文本,防止前导零丢失) |
| 備註 | 文本 | 不汇总 |
| 啓用日期 / 合約到期日期 / 註冊到期日 | 日期 | 格式 yyyy-MM-dd |
| 合同金額_數字 | 定点小数(货币) | 求和;格式:货币,2 位小数 |
| 用戶數_數字 | 整数 | 求和 |
| 啓用年份 / 啓用月份 / 到期年份 / 到期月份 | 整数 | **不汇总**(是分类属性不是指标) |
| 合約期限_年 | 十进制数 | 平均值或不汇总 |
| ARPU_每用戶年 | 十进制数 | **不汇总**(用专门度量值聚合,避免误求和) |
| 啓用日期_日期鍵 / 合約到期日期_日期鍵 / 註冊到期日_日期鍵 | 整数 | 不汇总;建议在"列工具"中**隐藏**(仅作关系键) |
| 省份 / 城市 | 文本 | 数据类别可设为"省/市/自治区"、"城市"(地图用) |
| 合約到期狀態 | 文本 | 取值:永久授权 / 已过期 / 30天内到期 / 90天内到期 / 一年内到期 / 一年以上 / 无到期日 |
| 註冊類型 | 文本 | 不汇总 |
| 電話_類型 / 電話_可聯繫 / 可聯繫性 | 文本 | 可聯繫性取值:可联系 / 不可联系 |
| 金額為零 / 用戶數為零 | 文本(是/否) | 不汇总 |
| 註冊小於合約 | 文本(空串 或 "是(註冊日遠早於合約到期)",相差>30天才标记,共 160 条) | 不汇总 |
| 備註_付款方式 | 文本 | 不汇总 |
| 備註_是否租賃 / 備註_是否贈送 / 備註_是否升級 | 文本(是/否) | 不汇总 |
| 備註_結算比例 | 文本 | 不汇总(原文含比例描述,如需数值另行解析) |
| 備註_關聯客戶 | 文本 | 不汇总 |

### 4.2 customers(18 列)

| 列名 | 数据类型 | 格式/汇总建议 |
|---|---|---|
| 客戶代號 | 文本 | 关系键,不汇总 |
| 客戶名稱 / 省份 / 城市 / 購買產品列表 / 代理商列表 | 文本 | 不汇总 |
| 記錄數 / 產品種數 / 累計用戶數 / 續費次數 | 整数 | 默认不汇总(按客户粒度分析时用度量值) |
| 累計合同金額 / 平均每記錄金額 | 定点小数(货币) | 货币格式 |
| 最早啓用日期 / 最近啓用日期 / 最晚合約到期 | 日期 | yyyy-MM-dd |
| 最早啓用年份 / 最近啓用年份 | 整数 | 不汇总 |
| 客戶狀態 | 文本 | 取值:真正流失 / 仅永久授权(合约过期) / 仅活跃合约 / 活跃合约+永久授权 |

### 4.3 agents(2 列)

| 列名 | 数据类型 | 说明 |
|---|---|---|
| 代理商代號 | 文本 | 关系键 |
| 代理商名稱 | 文本 | 展示名(空值已在 M 中补为"(未知代理商)") |

### 4.4 calendar(15 列)

| 列名 | 数据类型 | 说明 |
|---|---|---|
| 日期 | 日期 | **日期表主键**,唯一、连续、无空值 |
| 日期鍵 | 整数 | 与事实表关联的代理键(yyyyMMdd),建议隐藏 |
| 年 / 月 / 日 / 周序號 / 星期 / 季度序號 / 年份月份序號 | 整数 | 序号列建议隐藏(仅作排序用) |
| 季度 / 月名 / 年月 / 星期名 / 是否周末 | 文本 | 展示列 |
| 月初 | 日期 | 月份分组辅助列 |

---

## 5. 标记日期表

"标记为日期表"是**模型属性**,在 Power BI Desktop 中通过界面完成(无原生 DAX 命令),外部工具可用脚本设置。三种方式任选其一:

### 5.1 界面操作(推荐)

1. 在 **数据窗格** 选中 `calendar` 表;
2. 菜单:**表工具 → 标记为日期表 → 标记为日期表**;
3. "日期列"选择 `calendar[日期]`;
4. Power BI 自动校验通过(唯一、连续、无空值、为日期类型)后点击确定。

标记后,Power BI 会停用该表的自动日期层次结构,所有时间智能函数(`TOTALYTD`、`SAMEPERIODLASTYEAR` 等)以 `calendar[日期]` 为准。

### 5.2 校验用 DAX 查询(在 DAX 查询视图中运行,确认满足标记条件)

```dax
// 校验:日期列应 无空值、无重复、日期连续
EVALUATE
ROW (
    "行数",       COUNTROWS ( 'calendar' ),
    "非重复日期数", DISTINCTCOUNT ( 'calendar'[日期] ),
    "空值数",     COUNTBLANK ( 'calendar'[日期] ),
    "是否连续",
        COUNTROWS ( 'calendar' )
            = DATEDIFF ( MIN ( 'calendar'[日期] ), MAX ( 'calendar'[日期] ), DAY ) + 1
)
// 期望结果: 行数 = 非重复日期数 = 11323, 空值数 = 0, 是否连续 = TRUE
```

### 5.3 外部工具脚本(Tabular Editor,等效于界面标记)

```csharp
// Tabular Editor C# 脚本
var t = Model.Tables["calendar"];
t.DataCategory = "Time";
t.Columns["日期"].IsKey = true;
```

---

## 6. 排序列与显示设置

在 **列工具 → 按列排序** 中设置,保证文本月份/星期按自然顺序排列:

| 表 | 显示列 | 按此列排序 |
|---|---|---|
| calendar | 月名 | 月 |
| calendar | 星期名 | 星期 |
| calendar | 年月 | 年份月份序號 |
| calendar | 季度 | 季度序號 |

其他建议:

- 隐藏所有关系键与序号列(`*_日期鍵`、`日期鍵`、`季度序號`、`年份月份序號`、`星期`、`周序號`);
- 新建一个空表 `_Measures`(建模 → 新表:`_Measures = ROW("占位", BLANK())`),把 `measures.dax` 中的所有度量值集中放入,隐藏占位列;
- `合同金額_數字`、`累計合同金額` 设为货币格式(¥,2 位小数),比率类度量值设为百分比格式。

---

## 7. 建模检查清单

- [ ] 4 张表全部导入,行数核对:contracts 10,971 / customers 9,791 / agents 411 / calendar 11,323;
- [ ] contracts 已删除 3 个 `_raw` 列,保留 39 列(含 6 个 `備註_` 解析列);
- [ ] 5 条关系建立完毕:3 条活动 + 2 条非活动(到期日期键、注册到期日期键);
- [ ] 全部关系为"多对一、单向筛选";
- [ ] calendar 已标记为日期表(日期列 = `日期`);
- [ ] 月名/星期名/年月/季度 排序列已设置;
- [ ] 键列与序号列已隐藏;
- [ ] 导入 `measures.dax` 中的度量值(逐个复制到"新建度量值",What-If 参数表用"新建表")。
