# 更新日志

## 0.3.1 — 2027-01-01

### 调整（按指定顺序精简表格）

- 主表按指定顺序重排为 15 列：
  `年份、国家排名、威望、GDP、GDP增速、国外GDP、人口、人均GDP、生活水平、识字率、激进派比例、忠诚派比例、金融区+公司总部等级、建筑等级、国家`。
- 去掉 **合法性**、**恶名**、**陆军营数** 三列（不再记录与导出）；连同 0.3.0 去掉的国库黄金、已研究科技，
  现在共记录 12 项指标（GDP增速在导出 Excel 时按年份计算）。
- 导出行改为 12 个数值，顺序：`rank;pr;gdp;fgdp;pop;gdppc;sol;lit;rad;loy;fin;bld;国家名`。
  导出脚本仍兼容 0.3.0（15 个数值）与 0.2.x（14 个数值）的旧日志行。
- 「原始数据」表同步精简为 14 列（年份 + 12 项 + 国家），走势图仍为 5 张。
- 版本号 0.3.1。

## 0.3.0 — 2027-01-01

### 新增 / 调整（Excel 表格）

- 新增 3 项年度指标（每年多 3 个变量，共 15 项）：
  - **金融区+公司总部等级**：`bg_financial_districts` 与 `bg_company_headquarter` 两个建筑组的等级总和。
  - **国家排名**：世界综合排名（`global_country_ranking`，对 1–300 名逐档匹配后记录名次）。
  - **国外GDP**：本国在外国拥有的 GDP 总和（每年遍历各国，用 `gdp_owned_by` 累加）。
- 新增 **GDP增速** 列：由相邻两个记录年份的 GDP 计算（本年/上一年 - 1），Excel 按百分比显示。
- 移除 **国库黄金**、**已研究科技** 两列（记录与导出同步去掉）。
- Excel 显示优化：
  - GDP、人口、国外GDP 在主表按 K/M/B 缩写文本显示（1000 → 1K，1000K → 1M，1000M → 1B，最多两位小数）。
  - 新增第三个工作表「原始数据」（完整数值，K/M/B 缩写列的精确数字在这里），5 张走势图也改为读取它。
  - 主表列顺序：年份、GDP、GDP增速、人均GDP、人口、识字率、平均生活水平、合法性、威望、激进派比例、忠诚派比例、恶名、陆军营数、建筑等级、金融区+公司总部等级、国家排名、国外GDP、国家。
- 兼容旧数据：仍能读取 0.2.x 写入的 14 列旧格式 `V3S;` 行（新增 3 列留空）；旧存档第一次点「记录本年度统计数据」会补齐当年新指标。
- 版本号 0.3.0。

## 0.2.2 — 2027-01-01

### 改进

- `tools/export_stats.bat` 一键化：自动选择 `py -3` / `python`，读不到日志或没有记录时给出中文提示并停住；
  成功后**自动用 Excel/WPS 打开** mod 文件夹 `tools/` 下的 `v3_stats_export.xlsx`（不需要自己去找文件）。
- 导出事件文案更明确：直接说明「记录文档」就是 `文档\Paradox Interactive\Victoria 3\logs\debug.log`
  （文档在 D 盘时是 `D://Documents//Paradox Interactive\Victoria 3\logs\debug.log`），
  以及双击 mod 文件夹里的 `tools\export_stats.bat` 会自动生成并打开 Excel。
- 版本号 0.2.2。

## 0.2.1 — 2027-01-01

### 调整

- 把导出工具移进 mod 文件夹：`tools/` → `V3StatisticalYearbook/tools/`。现在把
  `V3StatisticalYearbook` 复制到 mod 目录后，导出脚本就在 mod 文件夹里，不再散落在外面；
  发布包解压后只有这一个 mod 文件夹（外加 README）。
- 事件提示同步改为「打开 mod 文件夹，双击里面的 `tools\export_stats.bat`」，
  导出结果 `v3_stats_export.xlsx` / `v3_stats_export.csv` 生成在 mod 文件夹的 `tools` 目录下。
- 版本号 0.2.1。

## 0.2 — 2027-01-01

### 新增

- 两个决议执行后都会弹出事件提示：
  - 「导出统计数据到日志」→ 弹窗说明数据写在 `文档\Paradox Interactive\Victoria 3\logs\debug.log`
    （每行以 `V3S;` 开头），以及如何用 `tools\export_stats.bat` 生成 `v3_stats_export.xlsx`。
  - 「记录本年度统计数据」→ 弹窗确认本年快照已保存（已有记录不覆盖）。
- 发布包 `V3StatisticalYearbook-0.2.zip` 现在同时附带 `tools/` 导出脚本和 README。

### 修复

- 决议 `ai_chance` 由 `base = 0` 改为 1.15 的 `value = 0`。旧写法在 1.15.3 报
  `Unexpected token: base`，导致两条决议整块解析失败、游戏内看不到决议（也连带让
  `v3s_export_stats` 变成未使用脚本效果，触发大量「变量已设置但从未使用」警告）。
- `tools/export_stats.py` 默认查找 `debug.log` 时改为读取 Windows 注册表里的真实「文档」
  路径（本机文档被重定向到 `D:\Documents`，旧逻辑只在 `C:\Users\<用户>\Documents`
  与 OneDrive 下找，自动定位会失败）。
- `metadata.json` 的 `supported_game_version` 由 `1.13.*` 更新为 `1.15.*`（当前游戏 1.15.3），
  README 同步更新。

## 0.1 — 2026-12-31

首个可用版本，定名 **V3 统计年鉴（V3 Statistical Yearbook）**。

### 新增

- 每年 1 月 1 日（`on_yearly_pulse_country`）自动为玩家国家记录 14 项指标：
  GDP、人均 GDP、人口、识字率、平均生活水平、合法性、威望、国库黄金、
  激进派比例、忠诚派比例、恶名、已研究科技数、陆军营数、建筑等级。
- 在国内决议面板新增两个决议：
  - **记录本年度统计数据**：手动补录当年数据（用于 1836 年开局未自动触发的存档），已有记录时不覆盖。
  - **导出统计数据到日志**：把 1836–1936 年的全部已有记录写进 `logs/debug.log`，每行一个年份，以 `V3S;` 为标记。
- 英文与简体中文本地化。
- 配套导出脚本 `tools/export_stats.py`（Windows 可双击 `export_stats.bat`）：
  自动定位 `debug.log`，生成含「年度数据」「走势图」两个工作表、5 张折线图的 Excel，并附带 CSV。
- `sample/` 内含模拟日志与示例输出，可先看效果。

### 说明

- 数据保存在国家变量的按年份槽位中，随存档保存，可随时重复导出，导出 1840 年即得到 1836–1840 年的记录。
- 沙箱内无游戏本体，尚未经过实机运行验证；首次使用请按 README 的验证步骤确认。
