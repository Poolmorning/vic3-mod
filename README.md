# V3 统计年鉴（V3 Statistical Yearbook）

> 当前版本 **v0.3.3** ｜ [下载发布包](https://github.com/Poolmorning/vic3-mod/releases/tag/v0.3.3) ｜ [更新日志](CHANGELOG.md)

一个维多利亚 3 mod：**每年 1 月 1 日自动记录玩家国家的 GDP、人口、识字率等 12 项指标**，
在游戏内点一次决议即可把 1836 年以来的全部年度数据写到日志，再用附带脚本一键生成 Excel。

> Victoria 3 的脚本没有直接写 `.xlsx` 的能力，所以链路是：
> mod 把数据存进国家变量 → 导出决议把每年的记录写入 `logs/debug.log` → 本地 Python 脚本解析成 Excel。
> 数据本身保存在存档里（变量），所以随时可以重新导出，且跨存档有效。

## 目录结构

```
vic3-mod/
├─ V3StatisticalYearbook/                     ← 整个文件夹复制到 mod 目录（工具也在里面）
│  ├─ .metadata/metadata.json
│  ├─ common/
│  │  ├─ on_actions/00_v3s_on_actions.txt          # 挂到每年 1 月 1 日的国家脉冲
│  │  ├─ scripted_effects/00_v3s_record_effects.txt # 记录逻辑（1836–1936 共 101 年）
│  │  ├─ scripted_effects/00_v3s_export_effects.txt # 导出逻辑（写 debug.log）
│  │  ├─ script_values/00_v3s_script_values.txt     # 人均 GDP 计算
│  │  └─ decisions/00_v3s_decisions.txt             # 两个决议（执行后触发提示事件）
│  ├─ events/00_v3s_events.txt                     # 提示事件：告诉玩家数据写到了哪里
│  ├─ localization/
│  │  ├─ english/00_v3s_l_english.yml
│  │  └─ simp_chinese/00_v3s_l_simp_chinese.yml
│  └─ tools/
│     ├─ export_stats.py               # debug.log → Excel / CSV
│     └─ export_stats.bat              # Windows 双击运行
├─ sample/                             # 用模拟数据跑出来的示例输出（看效果用，非真实游戏数据）
│  ├─ sample_output.xlsx
│  ├─ sample_output.csv
│  └─ fake_debug_log_excerpt.log
└─ README.md
```

## 安装

> 下载的发布包解压后只有一个 `V3StatisticalYearbook/` 文件夹（mod 本体和 Excel 导出工具都在里面）和本说明。

1. 把 `V3StatisticalYearbook` 文件夹复制到：
   `文档\Paradox Interactive\Victoria 3\mod\V3StatisticalYearbook`
2. 启动游戏启动器 → **播放集** → 添加 mod → 勾选 **V3 Statistical Yearbook** → 开始游戏（1836 开局即可）。
3. 如果启动器里看不到它：重启一次启动器。若提示版本不兼容，把
   `V3StatisticalYearbook/.metadata/metadata.json` 里的 `supported_game_version` 改成你的版本号
   （默认 `1.15.*`，对应 1.15.3；也可以写成 `*`）。

## 使用

### 1. 自动记录

每年 **1 月 1 日**，mod 自动为**玩家操控的国家**保存一份数据快照（只对玩家国家生效，AI 国家不记，不拖慢游戏）。
1836 年如果开局当天没有自动记录（部分版本开局不触发年度脉冲），手动点一次下面的决议即可。

### 2. 手动补录（可选）

游戏中按 **F12** 打开「日志」窗口 → **决议** 标签 → 点击 **「记录本年度统计数据」**。
本年已有记录时不会覆盖（所以不会破坏 1 月 1 日的自动快照）。点完会弹出一个事件窗口确认「本年度统计已记录」。

### 3. 导出到日志

同样的「决议」标签 → 点击 **「导出统计数据到日志」**。
mod 会把所有已记录年份（1836 年起）逐行写入：

```
文档\Paradox Interactive\Victoria 3\logs\debug.log
```

点完会**弹出一个事件窗口**，直接告诉你数据写到了哪个文件、下一步怎么生成 Excel。
（如果你的「文档」文件夹在别的盘，去那个盘的 `Documents\Paradox Interactive\Victoria 3\logs` 里找。）

每行以 `V3S;` 开头，例如：

```
V3S;1836;12345678;4.5;21000000;0.412;12.3;55;120;-150000;0.121;0.084;0.0;42;60;150;Prussia
```

### 4. 生成 Excel

双击 mod 文件夹里的 `tools\export_stats.bat`（完整路径：`文档\Paradox Interactive\Victoria 3\mod\V3StatisticalYearbook\tools\export_stats.bat`；也可以在 mod 文件夹里运行 `python tools\export_stats.py`）。
脚本会自动找到「文档」目录里的 `debug.log`（支持文档文件夹被重定向到 D 盘等情况），在 mod 文件夹的 `tools` 目录生成并在运行结束后自动打开 Excel：

- `v3_stats_export.xlsx`
  - 工作表「年度数据」：主表（17 列）；GDP / 人口 / 国外GDP / 健康赤字上限 / 健康赤字下限 按 K/M/B 缩写显示（1000 → 1K，1000K → 1M，1000M → 1B），GDP增速为百分比
  - 工作表「走势图」：GDP、人均GDP、人口、识字率、平均生活水平 5 张折线图
  - 工作表「原始数据」：同样内容的精确数值版（K/M/B 缩写列在这里是完整数字，图表也读取这张表）
- `v3_stats_export.csv` —— 纯文本备份（与「年度数据」同样的缩写显示），Excel 也能直接打开

其他用法：

```bash
python V3StatisticalYearbook/tools/export_stats.py --log "<文档>\Paradox Interactive\Victoria 3\logs\debug.log"
python V3StatisticalYearbook/tools/export_stats.py --out "D:\我的表格\普鲁士统计.xlsx"
python V3StatisticalYearbook/tools/export_stats.py --batch merge   # 旧行为：合并日志里所有批次（每年取最后一条）
python V3StatisticalYearbook/tools/export_stats.py --no-archive    # 不另存带时间戳的历史 Excel 副本
```

> 生成 xlsx 需要 `openpyxl`（`pip install openpyxl`）。没装的话脚本仍会输出 CSV，并提示安装。
>
> **多次读档 / 多次导出不会混档**：每次点「导出统计数据到日志」时，mod 会先往 `debug.log` 写一行批次标记
> `V3SB;<游戏内日期>`，再写这一批的 `V3S;` 数据行。脚本默认**只读取最后一次导出批次**（会打印用了哪个日期批次、忽略了多少旧批次），
> 所以先导出存档 A、再读档 B 导出，表格里只会是 B 的那一份，不会拿 B 的 1836–1838 拼 A 的 1839–1840。
> 旧版 mod 写出的没有批次标记的日志仍按“每年最后一条”兼容读取。
>
> **历史文件不会被覆盖**：每次成功生成 Excel，除更新最新的 `v3_stats_export.xlsx` 外，还会自动另存一份带时间戳的副本
> `v3_stats_export_YYYYMMDD-HHMMSS.xlsx`（CSV 只保留最新一份）。想清理历史副本时手动删掉带日期的 xlsx 即可。

## 记录的数据（共 12 项，Excel 共 17 列）

主表列顺序：`年份 | 国家排名 | 威望 | GDP | GDP增速 | 健康赤字上限 | 健康赤字下限 | 国外GDP | 人口 | 人均GDP | 生活水平 | 识字率 | 激进派比例 | 忠诚派比例 | 金融区+公司总部等级 | 建筑等级 | 国家`

| Excel 列 | 脚本取值 | 说明 |
|---|---|---|
| 国家排名 | `global_country_ranking` | 世界综合排名名次（1 最好；1–300 逐档匹配记录），表格里显示为 `#N` |
| 威望 | `prestige` | |
| GDP | `gdp` | 国家年度 GDP；主表显示为 K/M/B（如 `22.69M`），精确值在「原始数据」表 |
| GDP增速 | 由 GDP 计算 | 本年 GDP 相对上一个记录年份的增速（`本年/上一年 - 1`），百分比显示；第一条记录为空 |
| 健康赤字上限 | `GDP × 0.003` | 每周 GDP 的千分之 3（游戏里的 GDP 即周 GDP，不再除 52）；主表按 K/M/B 显示，如 `68.07K` |
| 健康赤字下限 | `GDP × 0.002` | 每周 GDP 的千分之 2；主表按 K/M/B 显示 |
| 国外GDP | 对每个外国 `gdp_owned_by(scope:本国)` 求和 | 本国在外国拥有的 GDP 总量（与游戏 GDP 所有权提示里的「在外国拥有的 GDP」同一口径）；显示为 K/M/B |
| 人口 | `total_population` | 总人口；显示为 K/M/B（如 `34.59M`） |
| 人均GDP | `gdp / total_population` | 脚本值 `v3s_gdppc_value` |
| 生活水平 | `average_sol` | 全国按人口加权的平均 SoL |
| 识字率 | `literacy_rate` | 0–1 小数，Excel 按百分比显示 |
| 激进派比例 | `radical_fraction` | 0–1，Excel 按百分比显示 |
| 忠诚派比例 | `loyalist_fraction` | 0–1，Excel 按百分比显示 |
| 金融区+公司总部等级 | `v3s_fin_levels_value` | `country_has_building_group_levels(bg_financial_districts)` + `country_has_building_group_levels(bg_company_headquarter)`，即本国金融区与公司总部的建筑等级总和 |
| 建筑等级 | `building_levels` | 非自给建筑的总等级 |

> 每条导出行的最后一列是当时的国家名（`[THIS.GetCountry.GetNameNoFormatting]`）。
>
> **关于 K/M/B 显示**：`1000 → 1K`、`1000K → 1M`、`1000M → 1B`（最多两位小数、去掉多余的 0）。
> 主表的 GDP / 人口 / 国外GDP / 健康赤字上限 / 健康赤字下限 是 K/M/B 缩写文本；要拿精确数字做计算或看图表，用第三个工作表「原始数据」（那里的数值仍是完整数字；健康赤字两列由 GDP 精确值乘 0.003 / 0.002 得出）。
>
> **关于旧格式**：0.3.0（15 个数值）与 0.2.x（14 个数值）的旧 `V3S;` 行仍能读取，旧列会自动迁移到新列，缺失的新列留空。旧存档首次点「记录本年度统计数据」会补齐当前年份的新指标。
>
> **已移除**：0.3.0 移除了「国库黄金」「已研究科技」；0.3.1 又移除了「合法性」「恶名」「陆军营数」。

## 怎么确认它工作正常

1. **进游戏看决议**：日志窗口（F12）→ 决议 → 应能看到「记录本年度统计数据」和「导出统计数据到日志」两条。
2. **立刻测试**：开局点「记录本年度统计数据」→ 应弹出事件「本年度统计已记录」；打开 `logs\debug.log` 搜索 `V3S;` → 应出现 1 行，以 `V3S;1836;` 开头。
3. **测试导出**：点「导出统计数据到日志」→ 应弹出事件「统计数据已导出到日志」（写明文件位置与后续步骤）；debug.log 里应多出同样 1 行；双击 mod 文件夹里的 `tools\export_stats.bat` 应生成只有 1836 一行的表格。
4. **等年份**：过到 1837 年 1 月 1 日后再导出，应有两行（1836、1837）；到 1840 年就是 1836–1840 五行。
5. **如果某列是 0 / 导出为空 / 决议不显示**：打开 `logs\error.log` 搜索 `v3s` 或 `V3S`，把相关行发我，我来改。

## 已知限制与注意事项

- 只记录**玩家操控的国家**；若中途换国家，之前的记录留在旧国家上，新国家从当年开始记。
- 时间范围 1836–1936（游戏结束年）。之后年份不会记录。
- 数据存在国家变量里：每年 12 个变量，100 年最多约 1200 个变量/国家，对存档体积和性能影响很小。
- `debug.log` 是游戏的调试日志，会同时包含其他内容；脚本只认 `V3SB;` 批次标记与 `V3S;` 数据行，互不影响。重启游戏后 `debug.log` 会被轮转为 `debug.1.log`，当前日志只保留本次运行的导出，重新进存档点一次导出即可。
- 同一次游戏运行里多次导出不同存档：默认只取**最后一次导出**；想合并对比用 `--batch merge`（同一年份后者覆盖前者，可能混档）。
- 读档重过 1 月 1 日时，该存档里那一年的自动快照会被新时间线覆盖（存档变量本身按“总是覆盖”策略；手动记录是“已有则不覆盖”）。
- 若你的 `debug.log` 里完全没有内容：用 `-debug_mode` 启动参数进一次游戏再试。
- 依赖游戏版本里的脚本名（`gdp`、`literacy_rate`、`total_population` 等）。若游戏大版本更新后某列恒为 0，多半是名字改了，对照 `error.log` 修一下 `00_v3s_record_effects.txt` 里那一行即可。

## 自定义

- **加一个指标**：在 `00_v3s_record_effects.txt` 的 `v3s_record_year` 里加一行
  `set_variable = { name = v3s_新代号_$YEAR$ value = 取值名 }`；
  在 `00_v3s_export_effects.txt` 每一年的行里相应位置加
  `[THIS.GetCountry.MakeScope.Var('v3s_新代号_1836').GetValue|0]`；
  再在 `V3StatisticalYearbook/tools/export_stats.py` 里补 `HEADERS` / `DECIMALS` / `NUMBER_FORMATS` 等。
  （改起来嫌麻烦的话也可以直接让我加。）
- **改成记录所有国家**：不推荐——每年每国 12 个变量会产生数万个变量，明显拖慢游戏且存档膨胀。
  如果你确实需要，可以改成"只记录玩家 + 列强"，跟我说需求即可。
