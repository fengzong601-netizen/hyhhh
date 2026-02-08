# Telegram 历史开奖自动化抓取与实时统计

该脚本使用 Playwright（sync_api）长期运行，首次抓取 Telegram Web 群组内指定机器人最近若干天的“历史开奖”数据并生成 Excel，随后进入实时监听模式，仅写入新增期号并保持最新在顶部。

## 安装依赖

```bash
pip install pandas openpyxl playwright matplotlib
```

安装浏览器驱动：

```bash
playwright install
```

## 运行方式

```bash
python tg_realtime_history_to_excel.py
```

运行时按提示输入：

- 群标识 GROUP_INPUT（群名或 t.me/xxxx 链接）
- 机器人关键词 BOT_NAME_KEYWORD（机器人显示名或 @bot）
- 初始化抓取天数 INIT_DAYS（默认 8）
- 初始化滚动次数 MAX_SCROLL_TIMES（默认 200）
- 实时监听间隔秒数 POLL_INTERVAL（默认 3 秒）
- 输出 Excel 文件名（默认 telegram_history_stats.xlsx）
- 备份目录 BACKUP_DIR（默认 backups/）
- 最新消息检查条数 LATEST_CHECK_COUNT（默认 40）

## 第一次扫码说明

第一次运行会打开 Telegram Web K 并提示扫码登录。扫码成功后会保存登录态到 `tg_state.json`，后续运行会自动复用该登录态，无需再次扫码；若登录态失效，会提示重新扫码并覆盖保存。

## 群名 / 群链接两种方式

- 群名：直接输入群名，例如 `XX开奖群`
- 群链接：输入 `https://t.me/xxxx` 或 `t.me/xxxx`，脚本会自动解析并通过搜索进入群组

## Excel 输出说明

Excel 文件包含以下 Sheet：

1. `raw_draws`：每期一行，包含日期、期号、数字、大小、单双、位置、组合、来源机器人、抓取时间。最新期号永远在表头下一行。
2. `stats`：总统计（总期数、大/小次数、单/双次数、前/中/后次数、0-9 数字次数、大单/大双/小单/小双次数）。
3. `by_date`：按日期统计（期数、大、小、单、双、前、中、后）。
4. `by_position`：按位置统计。
5. `by_combo`：按组合统计（大单/大双/小单/小双）。
6. `by_number`：按数字 0-9 统计。
7. `charts`：趋势图表（每日总期数趋势、每日大小趋势、每日单双趋势）。

脚本会在 `state.json` 中保存最新期号与更新时间，用于断点续跑。

## 如何长期运行

- Windows：可通过任务计划程序或 PowerShell 后台运行（例如 `Start-Process python -ArgumentList 'tg_realtime_history_to_excel.py'`）。
- Linux/macOS：可使用 `nohup python tg_realtime_history_to_excel.py &` 或 `screen/tmux` 保持长期运行。
