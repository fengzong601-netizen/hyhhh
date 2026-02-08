import json
import os
import re
import shutil
import time
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import List

import matplotlib.pyplot as plt
import pandas as pd
from openpyxl.drawing.image import Image as ExcelImage
from playwright.sync_api import sync_playwright


STATE_FILE = "state.json"
TG_STATE_FILE = "tg_state.json"
DEFAULT_INIT_DAYS = 8
DEFAULT_MAX_SCROLL_TIMES = 200
DEFAULT_POLL_INTERVAL = 3
DEFAULT_EXCEL_NAME = "telegram_history_stats.xlsx"
DEFAULT_BACKUP_DIR = "backups"
DEFAULT_LATEST_CHECK_COUNT = 40
HISTORY_KEYWORD = "历史开奖"
MESSAGE_REGEX = re.compile(r"(\d{11})期\s+(\d)\s+([大小])([单双])\s+([前中后])")
DEBUG_SCREENSHOT_DIR = "debug_screenshots"


@dataclass
class Config:
    group_input: str
    bot_keyword: str
    init_days: int
    max_scroll_times: int
    poll_interval: int
    excel_name: str
    backup_dir: str
    latest_check_count: int


def prompt_config() -> Config:
    group_input = input("请输入群标识 GROUP_INPUT (群名或 t.me 链接): ").strip()
    bot_keyword = input("请输入机器人关键词 BOT_NAME_KEYWORD: ").strip()
    init_days = input(f"初始化抓取天数 INIT_DAYS (默认 {DEFAULT_INIT_DAYS}): ").strip()
    max_scroll_times = input(
        f"初始化滚动次数 MAX_SCROLL_TIMES (默认 {DEFAULT_MAX_SCROLL_TIMES}): "
    ).strip()
    poll_interval = input(
        f"实时监听间隔秒数 POLL_INTERVAL (默认 {DEFAULT_POLL_INTERVAL}): "
    ).strip()
    excel_name = input(
        f"输出 Excel 文件名 (默认 {DEFAULT_EXCEL_NAME}): "
    ).strip()
    backup_dir = input(f"备份目录 BACKUP_DIR (默认 {DEFAULT_BACKUP_DIR}): ").strip()
    latest_check = input(
        f"最新消息检查条数 LATEST_CHECK_COUNT (默认 {DEFAULT_LATEST_CHECK_COUNT}): "
    ).strip()

    return Config(
        group_input=group_input,
        bot_keyword=bot_keyword,
        init_days=int(init_days) if init_days else DEFAULT_INIT_DAYS,
        max_scroll_times=int(max_scroll_times) if max_scroll_times else DEFAULT_MAX_SCROLL_TIMES,
        poll_interval=int(poll_interval) if poll_interval else DEFAULT_POLL_INTERVAL,
        excel_name=excel_name if excel_name else DEFAULT_EXCEL_NAME,
        backup_dir=backup_dir if backup_dir else DEFAULT_BACKUP_DIR,
        latest_check_count=int(latest_check) if latest_check else DEFAULT_LATEST_CHECK_COUNT,
    )


def log(message: str) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"[{now}] {message}")


def load_state() -> dict:
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r", encoding="utf-8") as handle:
            return json.load(handle)
    return {"last_issue": "0", "last_update_time": "", "group_input": "", "bot_keyword": ""}


def save_state(last_issue: str, group_input: str, bot_keyword: str) -> None:
    data = {
        "last_issue": last_issue,
        "last_update_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "group_input": group_input,
        "bot_keyword": bot_keyword,
    }
    with open(STATE_FILE, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)


def ensure_login(page, had_state_file: bool) -> bool:
    page.goto("https://web.telegram.org/k/", wait_until="domcontentloaded")
    log("等待 Telegram Web 加载...")
    for attempt in range(1, 121):
        if page.query_selector("input[placeholder='Search']"):
            log("检测到已登录界面。")
            return True
        if page.query_selector("canvas"):
            if had_state_file:
                log("检测到登录态失效，请重新扫码登录 (将覆盖 tg_state.json)。")
                had_state_file = False
            else:
                log("请扫码登录 Telegram Web (二维码可见)。")
        time.sleep(1)
        if attempt == 30 and had_state_file:
            try:
                os.remove(TG_STATE_FILE)
                had_state_file = False
                log("已清理旧的 tg_state.json，请重新扫码登录。")
            except OSError:
                pass
    log("等待登录超时，请确认是否完成扫码。")
    return False


def save_storage_state(context) -> None:
    context.storage_state(path=TG_STATE_FILE)
    log(f"登录态已保存到 {TG_STATE_FILE}")


def ensure_dir(path: str) -> None:
    Path(path).mkdir(parents=True, exist_ok=True)


def take_debug_screenshot(page, reason: str) -> None:
    ensure_dir(DEBUG_SCREENSHOT_DIR)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{DEBUG_SCREENSHOT_DIR}/debug_{reason}_{timestamp}.png"
    try:
        page.screenshot(path=filename, full_page=True)
        log(f"已保存调试截图: {filename}")
    except Exception as exc:
        log(f"截图失败: {exc}")


def get_message_container(page):
    selectors = [
        "div.message-list",
        "div#MiddleColumn div.message-list",
        "div.scrollable.scrollable-y",
        "div#MiddleColumn div.scrollable.scrollable-y",
    ]
    for selector in selectors:
        container = page.query_selector(selector)
        if container:
            return container
    return None


def collect_message_elements(page):
    selectors = [
        "div.message",
        "div.message-content",
        "div.message-container",
    ]
    for selector in selectors:
        elements = page.query_selector_all(selector)
        if elements:
            return elements
    return []


def debug_dom(page, reason: str = "dom") -> None:
    log("DOM 定位失败，输出调试信息：")
    log(f"page.url = {page.url}")
    elements = collect_message_elements(page)
    log(f"messages.count() = {len(elements)}")
    for item in elements[-3:]:
        try:
            log(f"message.inner_text = {item.inner_text()}")
        except Exception:
            log("message.inner_text 读取失败")
    log("备用选择器策略：")
    log("选择器1: div.message")
    log("选择器2: div.message-content")
    log("选择器3: div.message-container")
    take_debug_screenshot(page, reason)


def extract_group_keyword(group_input: str) -> str:
    if "t.me/" in group_input:
        clean = group_input.split("t.me/")[-1]
        clean = clean.strip().split("?")[0].split("/")[0]
        return clean
    if group_input.startswith("@"):
        return group_input[1:]
    return group_input


def open_group(page, group_input: str) -> None:
    keyword = extract_group_keyword(group_input)
    search_box = page.query_selector("input[placeholder='Search']")
    if not search_box:
        log("未找到搜索框，可能未登录或 DOM 变化。")
        debug_dom(page, reason="search_box")
        return
    search_box.click()
    search_box.fill(keyword)
    time.sleep(1.5)
    result = page.query_selector("div[role='listbox'] div.chatlist")
    if result:
        result.click()
        log(f"已进入群组: {group_input}")
    else:
        log("未找到群组搜索结果，请检查群名或群链接。")
        debug_dom(page, reason="group_not_found")


def extract_sender(message) -> str:
    selectors = [
        "span.message-title",
        "span.sender-name",
        "div.message-title",
        "span.from-name",
    ]
    for selector in selectors:
        element = message.query_selector(selector)
        if element:
            return element.inner_text().strip()
    return ""


def extract_text(message) -> str:
    selectors = [
        "div.text-content",
        "div.message-text",
        "div.text",
        "span.message-text",
    ]
    for selector in selectors:
        element = message.query_selector(selector)
        if element:
            return element.inner_text().strip()
    try:
        return message.inner_text().strip()
    except Exception:
        return ""


def parse_history_message(text: str, sender: str, bot_keyword: str):
    if HISTORY_KEYWORD not in text:
        return []
    if bot_keyword not in sender:
        return []
    results = []
    for match in MESSAGE_REGEX.finditer(text):
        issue, number, size, parity, position = match.groups()
        date_part = issue[:8]
        results.append(
            {
                "日期": date_part,
                "期号": issue,
                "数字": int(number),
                "大小": size,
                "单双": parity,
                "位置": position,
                "组合": f"{size}{parity}",
                "来源机器人": sender,
                "抓取时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        )
    return results


def scroll_history(page, max_scroll_times: int) -> None:
    container = get_message_container(page)
    if not container:
        log("未找到消息容器，无法滚动加载历史消息。")
        debug_dom(page, reason="scroll_container")
        return
    last_height = None
    for _ in range(max_scroll_times):
        container.evaluate("el => el.scrollTop = 0")
        time.sleep(0.8)
        height = container.evaluate("el => el.scrollTop")
        if last_height == height:
            break
        last_height = height


def collect_history_data(page, bot_keyword: str) -> List[dict]:
    messages = collect_message_elements(page)
    if not messages:
        debug_dom(page, reason="history_collect")
    results = []
    for message in messages:
        sender = extract_sender(message)
        text = extract_text(message)
        results.extend(parse_history_message(text, sender, bot_keyword))
    return results


def filter_recent_days(records: List[dict], init_days: int) -> List[dict]:
    if not records:
        return []
    today = datetime.now().date()
    cutoff = today - timedelta(days=init_days - 1)
    filtered = []
    for item in records:
        try:
            item_date = datetime.strptime(item["日期"], "%Y%m%d").date()
        except ValueError:
            continue
        if item_date >= cutoff:
            filtered.append(item)
    return filtered


def build_stats(df: pd.DataFrame) -> dict:
    stats = {}
    number_counts = df["数字"].value_counts().sort_index()
    combo_counts = df["组合"].value_counts()
    stats_payload = {
        "总期数": len(df),
        "大次数": (df["大小"] == "大").sum(),
        "小次数": (df["大小"] == "小").sum(),
        "单次数": (df["单双"] == "单").sum(),
        "双次数": (df["单双"] == "双").sum(),
        "前次数": (df["位置"] == "前").sum(),
        "中次数": (df["位置"] == "中").sum(),
        "后次数": (df["位置"] == "后").sum(),
    }
    for number in range(10):
        stats_payload[f"数字{number}次数"] = int(number_counts.get(number, 0))
    for combo in ["大单", "大双", "小单", "小双"]:
        stats_payload[f"{combo}次数"] = int(combo_counts.get(combo, 0))

    stats_df = pd.DataFrame([stats_payload])

    number_df = number_counts.rename("次数").reset_index().rename(columns={"index": "数字"})
    combo_df = combo_counts.rename("次数").reset_index().rename(columns={"index": "组合"})
    position_df = (
        df["位置"].value_counts().rename("次数").reset_index().rename(columns={"index": "位置"})
    )
    by_date = (
        df.groupby("日期")
        .agg(
            期数=("期号", "count"),
            大=("大小", lambda x: (x == "大").sum()),
            小=("大小", lambda x: (x == "小").sum()),
            单=("单双", lambda x: (x == "单").sum()),
            双=("单双", lambda x: (x == "双").sum()),
            前=("位置", lambda x: (x == "前").sum()),
            中=("位置", lambda x: (x == "中").sum()),
            后=("位置", lambda x: (x == "后").sum()),
        )
        .reset_index()
        .sort_values("日期", ascending=False)
    )
    stats["stats"] = stats_df
    stats["by_date"] = by_date
    stats["by_position"] = position_df
    stats["by_combo"] = combo_df
    stats["by_number"] = number_df
    return stats


def backup_excel(excel_name: str, backup_dir: str) -> None:
    if not os.path.exists(excel_name):
        return
    ensure_dir(backup_dir)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"telegram_history_stats_backup_{timestamp}.xlsx"
    backup_path = os.path.join(backup_dir, backup_name)
    shutil.copy2(excel_name, backup_path)
    log(f"已备份 Excel 到 {backup_path}")


def build_charts(df: pd.DataFrame, output_dir: str) -> list:
    ensure_dir(output_dir)
    stats = build_stats(df)
    by_date = stats["by_date"].sort_values("日期")
    chart_paths = []

    plt.figure(figsize=(8, 4))
    plt.plot(by_date["日期"], by_date["期数"], marker="o")
    plt.title("每日总期数趋势")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    total_path = os.path.join(output_dir, "trend_total.png")
    plt.savefig(total_path)
    plt.close()
    chart_paths.append((total_path, "A1"))

    plt.figure(figsize=(8, 4))
    plt.plot(by_date["日期"], by_date["大"], marker="o", label="大")
    plt.plot(by_date["日期"], by_date["小"], marker="o", label="小")
    plt.title("每日大小趋势")
    plt.legend()
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    size_path = os.path.join(output_dir, "trend_size.png")
    plt.savefig(size_path)
    plt.close()
    chart_paths.append((size_path, "A20"))

    plt.figure(figsize=(8, 4))
    plt.plot(by_date["日期"], by_date["单"], marker="o", label="单")
    plt.plot(by_date["日期"], by_date["双"], marker="o", label="双")
    plt.title("每日单双趋势")
    plt.legend()
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    parity_path = os.path.join(output_dir, "trend_parity.png")
    plt.savefig(parity_path)
    plt.close()
    chart_paths.append((parity_path, "A39"))

    return chart_paths


def write_excel(excel_name: str, df: pd.DataFrame, backup_dir: str) -> None:
    backup_excel(excel_name, backup_dir)
    stats = build_stats(df)
    with pd.ExcelWriter(excel_name, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="raw_draws", index=False)
        stats["stats"].to_excel(writer, sheet_name="stats", index=False)
        stats["by_date"].to_excel(writer, sheet_name="by_date", index=False)
        stats["by_position"].to_excel(writer, sheet_name="by_position", index=False)
        stats["by_combo"].to_excel(writer, sheet_name="by_combo", index=False)
        stats["by_number"].to_excel(writer, sheet_name="by_number", index=False)
        charts_sheet = writer.book.create_sheet("charts")
        chart_dir = os.path.join(backup_dir, "charts")
        for image_path, anchor in build_charts(df, chart_dir):
            image = ExcelImage(image_path)
            charts_sheet.add_image(image, anchor)


def merge_records(existing: pd.DataFrame, new_records: List[dict]) -> pd.DataFrame:
    if new_records:
        new_df = pd.DataFrame(new_records)
    else:
        new_df = pd.DataFrame(columns=existing.columns)
    combined = pd.concat([new_df, existing], ignore_index=True)
    combined = combined.drop_duplicates(subset=["期号"], keep="first")
    combined = combined.sort_values("期号", ascending=False)
    combined = combined.reset_index(drop=True)
    return combined


def load_existing_excel(excel_name: str) -> pd.DataFrame:
    if os.path.exists(excel_name):
        return pd.read_excel(excel_name, sheet_name="raw_draws")
    return pd.DataFrame(
        columns=["日期", "期号", "数字", "大小", "单双", "位置", "组合", "来源机器人", "抓取时间"]
    )


def latest_issue(df: pd.DataFrame) -> str:
    if df.empty:
        return "0"
    return str(df["期号"].astype(str).max())


def parse_latest_messages(page, bot_keyword: str, max_messages: int) -> List[dict]:
    messages = collect_message_elements(page)
    if not messages:
        debug_dom(page, reason="latest_collect")
    results = []
    for message in messages[-max_messages:]:
        sender = extract_sender(message)
        text = extract_text(message)
        results.extend(parse_history_message(text, sender, bot_keyword))
    return results


def reconcile_state(config: Config) -> str:
    state = load_state()
    excel_df = load_existing_excel(config.excel_name)
    if not excel_df.empty:
        excel_last = latest_issue(excel_df)
        if excel_last != state.get("last_issue"):
            log(f"state.json 与 Excel 不一致，以 Excel 为准: {excel_last}")
        save_state(excel_last, config.group_input, config.bot_keyword)
        return excel_last
    if state.get("last_issue"):
        return state["last_issue"]
    return "0"


def run() -> None:
    config = prompt_config()
    last_issue = reconcile_state(config)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=False)
        had_state = os.path.exists(TG_STATE_FILE)
        context = (
            browser.new_context(storage_state=TG_STATE_FILE)
            if had_state
            else browser.new_context()
        )
        page = context.new_page()

        logged_in = ensure_login(page, had_state)
        if logged_in:
            save_storage_state(context)

        open_group(page, config.group_input)
        time.sleep(2)

        if not os.path.exists(config.excel_name):
            log("开始初始化抓取历史消息...")
            scroll_history(page, config.max_scroll_times)
            records = collect_history_data(page, config.bot_keyword)
            records = filter_recent_days(records, config.init_days)
            if records:
                df = pd.DataFrame(records)
                df = df.drop_duplicates(subset=["期号"], keep="first")
                df = df.sort_values("期号", ascending=False).reset_index(drop=True)
                write_excel(config.excel_name, df, config.backup_dir)
                last_issue = latest_issue(df)
                save_state(last_issue, config.group_input, config.bot_keyword)
                log(f"初始化抓到 {len(df)} 期，last_issue = {last_issue}")
            else:
                log("初始化未抓到任何有效期号。")

        log("进入实时监听模式...")
        while True:
            try:
                latest_records = parse_latest_messages(
                    page, config.bot_keyword, config.latest_check_count
                )
                if latest_records:
                    latest_records = sorted(
                        latest_records, key=lambda x: x["期号"], reverse=True
                    )
                new_records = [
                    item for item in latest_records if int(item["期号"]) > int(last_issue)
                ]
                if new_records:
                    existing = load_existing_excel(config.excel_name)
                    combined = merge_records(existing, new_records)
                    write_excel(config.excel_name, combined, config.backup_dir)
                    last_issue = latest_issue(combined)
                    save_state(last_issue, config.group_input, config.bot_keyword)
                    log(f"实时新增 {len(new_records)} 期，last_issue = {last_issue}")
                    log("Excel 写入成功。")
                else:
                    log("实时模式：暂无新增期号。")
            except Exception as exc:
                log(f"实时监听异常：{exc}，尝试刷新并恢复...")
                take_debug_screenshot(page, reason="realtime_error")
                page.reload(wait_until="domcontentloaded")
                time.sleep(3)
                open_group(page, config.group_input)
            time.sleep(config.poll_interval)


if __name__ == "__main__":
    run()
