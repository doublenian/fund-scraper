# 基金数据抓取详细指南

## 完整执行流程

### 第一步：确认用户需求

在开始抓取前，向用户确认：

1. **数据条数**：需要多少条数据？（50/100/200）
2. **是否去重**：是否按基金简称去重？
3. **输出路径**：保存到哪里？

### 第二步：导航到目标网页

根据用户需求构建 URL：

```python
# 默认50条
url = "https://fund.eastmoney.com/data/fundranking.html#tall;c0;r;szzf;pn50;dasc;qsd20250131;qed20260131;qdii;zq;gg;gzbd;gzfs;bbzt;sfbb"

# 100条数据
url = "https://fund.eastmoney.com/data/fundranking.html#tall;c0;r;szzf;pn100;dasc;qsd20250131;qed20260131;qdii;zq;gg;gzbd;gzfs;bbzt;sfbb"

# 200条数据
url = "https://fund.eastmoney.com/data/fundranking.html#tall;c0;r;szzf;pn200;dasc;qsd20250131;qed20260131;qdii;zq;gg;gzbd;gzfs;bbzt;sfbb"
```

使用 Playwright MCP 工具的 `browser_navigate`。

### 第三步：提取表格数据

使用 `browser_run_code` 执行 JavaScript 提取数据：

```javascript
async (page) => {
  // 等待数据加载
  await page.waitForTimeout(5000);

  const data = await page.evaluate(() => {
    // 查找数据表格（通常是第5个表格，索引为4）
    const tables = document.querySelectorAll('table');
    const table = tables[4];

    // 提取表头
    const headers = Array.from(table.querySelectorAll('thead th'))
      .map(th => th.textContent?.trim());

    // 提取数据行
    const rows = table.querySelectorAll('tbody tr');
    const tableData = Array.from(rows).map(row => {
      return Array.from(row.querySelectorAll('td'))
        .map(cell => cell.textContent?.trim());
    });

    return {
      headers,
      data: tableData,
      rowCount: tableData.length
    };
  });

  return data;
}
```

### 第四步：关闭浏览器

```python
mcp__playwright__browser_close()
```

### 第五步：生成 Excel 文件（带去重）

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# 表头和原始数据
headers = ["比较", "序号", "基金代码", "基金简称", ...]
data = [...]

# ====== 去重处理 ======
seen = set()
deduped_data = []
for row in data:
    fund_name = row[3]  # 基金简称在第4列（索引3）
    if fund_name not in seen:
        seen.add(fund_name)
        deduped_data.append(row)

# 重新编号
for i, row in enumerate(deduped_data, 1):
    row[1] = str(i)  # 更新序号

# 创建工作簿
wb = Workbook()
ws = wb.active
ws.title = "基金排名"

# 写入表头
ws.append(headers)

# 写入数据
for row in deduped_data:
    ws.append(row)

# 设置样式
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")

for cell in ws[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

# 冻结首行
ws.freeze_panes = "A2"

# 保存
filename = "基金排名_去重.xlsx"
wb.save(filename)

# 输出统计
print(f"原始数据: {len(data)} 条")
print(f"去重后数据: {len(deduped_data)} 条")
print(f"去重数量: {len(data) - len(deduped_data)} 条")
```

## 去重功能详解

### 为什么需要去重？

同一基金通常有多个份额类别：
- **A类**：通常有申购费，适合长期持有
- **C类**：无申购费但有销售服务费，适合短期持有
- **其他类别**：E类、I类等

这些份额类别净值不同，但投资标的相同。

### 去重逻辑

```python
# 按基金简称去重
seen = set()
deduped_data = []

for row in data:
    fund_name = row[3]  # 基金简称列
    if fund_name not in seen:
        seen.add(fund_name)
        deduped_data.append(row)  # 保留第一次出现
```

### 去重效果示例

| 基金简称 | 基金代码 | 结果 |
|----------|----------|------|
| 前海开源金银A | 001302 | ✅ 保留 |
| 前海开源金银C | 002207 | ❌ 删除 |
| 永赢中证沪深A | 020411 | ✅ 保留 |
| 永赢中证沪深C | 020412 | ❌ 删除 |

**统计：**
- 原始：100 条
- 去重后：约 50 条
- 去重率：约 50%

## URL 参数详解

| 参数 | 说明 | 示例值 |
|------|------|--------|
| `pn` | 每页条数 | 50, 100, 200 |
| `dasc` | 降序排列 | 固定值 |
| `qsd` | 起始日期 | 20250131 |
| `qed` | 结束日期 | 20260131 |
| `tall` | 全部标签 | 固定值 |
| `c0` | 筛选条件 | 可变 |

### 自定义日期范围

```python
# 最近3个月
qsd = "20241101"  # 起始日期
qed = "20250201"  # 结束日期

url = f"https://fund.eastmoney.com/data/fundranking.html#tall;c0;r;szzf;pn100;dasc;qsd{qsd};qed{qed};qdii;zq;gg;gzbd;gzfs;bbzt;sfbb"
```

## 数据分析扩展

### 净值分析

```python
# 高净值基金（>3元）
high_nav = df[df['单位净值_数值'] > 3]

# 折价基金（<1元）
low_nav = df[df['单位净值_数值'] < 1]
```

### 收益率排行

```python
# 日涨幅 Top 10
day_sorted = df.sort_values('日增长率_数值', ascending=False).head(10)

# 近1年涨幅 Top 10
year_sorted = df.sort_values('近1年_数值', ascending=False).head(10)
```

### 主题基金统计

```python
# 黄金/有色金属基金
gold_funds = df[df['基金简称'].str.contains('黄金|有色|金银', na=False)]

# 沪深300/指数基金
index_funds = df[df['基金简称'].str.contains('沪深|指数|中证', na=False)]

# 统计各主题数量
theme_counts = {
    '黄金/有色金属': len(gold_funds),
    '沪深300/指数': len(index_funds),
}
```

## 常见问题

### Q1: 如何修改数据条数？

修改 URL 中的 `pn` 参数：
- `pn50` → 50条
- `pn100` → 100条
- `pn200` → 200条

### Q2: 去重后数据太少怎么办？

- 不使用去重功能，保留所有份额类别
- 或者增加 `pn` 参数获取更多原始数据

### Q3: 如何保存到指定路径？

```python
filename = "/path/to/output/基金排名.xlsx"
wb.save(filename)
```

### Q4: 表格索引变了怎么办？

使用 `browser_snapshot` 查看页面结构，调整 `tables[4]` 的索引值。
