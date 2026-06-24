"""
Discord 频道消息慢速爬取脚本（通用版）

使用方法：
  1. 填入你的 TOKEN、CHANNEL_ID、OUTPUT_FILE
  2. 修改 AFTER_DATE 和 BEFORE_DATE 为你需要的时间范围
  3. 运行：python discord_scraper_通用版.py
  4. 等待完成，结果保存为 JSON 文件

注意事项：
  - 每次请求间隔 2~4 秒，避免触发 Discord 风控
  - 遇到限速会自动等待重试
  - 不要同时跑多个实例
  - 爬完后建议改一次 Discord 密码刷新 token
"""

import urllib.request
import json
import time
import random
import sys
from datetime import datetime

sys.stdout.reconfigure(line_buffering=True)

# ============ 请修改以下配置 ============
TOKEN = "在这里粘贴你的Discord Token"
CHANNEL_ID = "在这里粘贴频道ID"
OUTPUT_FILE = "输出文件名.json"
AFTER_DATE = datetime(2025, 12, 1)
BEFORE_DATE = datetime(2026, 2, 28, 23, 59, 59)
# =======================================

BASE_URL = f"https://discord.com/api/v9/channels/{CHANNEL_ID}/messages"
HEADERS = {
    "Authorization": TOKEN,
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "application/json",
}

all_messages = []
before_id = None
batch = 0

print(f"开始爬取频道 {CHANNEL_ID}...")
print(f"日期范围: {AFTER_DATE.date()} ~ {BEFORE_DATE.date()}")
print(f"每次请求间隔 2~4 秒，请耐心等待...\n")

while True:
    url = f"{BASE_URL}?limit=100"
    if before_id:
        url += f"&before={before_id}"

    req = urllib.request.Request(url, headers=HEADERS)
    try:
        with urllib.request.urlopen(req) as resp:
            messages = json.loads(resp.read())
    except urllib.error.HTTPError as e:
        if e.code == 429:
            try:
                retry_after = json.loads(e.read()).get("retry_after", 5)
            except:
                retry_after = 5
            print(f"  被限速，等待 {retry_after} 秒...")
            time.sleep(retry_after + 1)
            continue
        else:
            print(f"HTTP 错误 {e.code}，停止")
            break
    except Exception as e:
        print(f"请求失败: {e}，停止")
        break

    if not messages:
        print("没有更多消息了")
        break

    batch += 1
    oldest_msg = messages[-1]
    before_id = oldest_msg["id"]
    oldest_time = datetime.fromisoformat(oldest_msg["timestamp"].replace("+00:00", ""))

    filtered = []
    stop = False
    for msg in messages:
        msg_time = datetime.fromisoformat(msg["timestamp"].replace("+00:00", ""))
        if msg_time < AFTER_DATE:
            stop = True
            break
        if msg_time <= BEFORE_DATE:
            filtered.append({
                "id": msg["id"],
                "author": {
                    "id": msg["author"]["id"],
                    "name": msg["author"].get("username", ""),
                    "nickname": msg["author"].get("global_name", ""),
                },
                "timestamp": msg["timestamp"],
                "content": msg["content"],
                "attachments": len(msg.get("attachments", [])),
                "reactions": len(msg.get("reactions", [])),
            })

    all_messages.extend(filtered)
    print(f"  第 {batch} 批 | 获取 {len(filtered)} 条 | 累计 {len(all_messages)} 条 | 最早: {oldest_time.strftime('%Y-%m-%d %H:%M')}")

    if stop:
        print("已到达起始日期，停止")
        break

    delay = random.uniform(2.0, 4.0)
    time.sleep(delay)

print(f"\n共获取 {len(all_messages)} 条消息")

all_messages.sort(key=lambda x: x["timestamp"])

output = {
    "channel_id": CHANNEL_ID,
    "message_count": len(all_messages),
    "date_range": f"{AFTER_DATE.date()} ~ {BEFORE_DATE.date()}",
    "messages": all_messages,
}

with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    json.dump(output, f, ensure_ascii=False, indent=2)

print(f"已保存到: {OUTPUT_FILE}")
