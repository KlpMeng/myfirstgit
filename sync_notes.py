import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime

from openpyxl import Workbook, load_workbook

ROOT = os.path.dirname(os.path.abspath(__file__))
BASE_URL = "https://www.yixiaoer.cn/api"
COLUMNS = [
    "账号名称",
    "笔记标题",
    "发布时间",
    "曝光",
    "浏览数",
    "封面点击率",
    "点赞",
    "评论",
    "收藏",
    "分享",
    "涨粉数",
    "粉丝数",
    "搜索",
    "统计时间",
]
# GET /contents/overviews（作品数据列表）。指标在 contentData，对应上报接口 contentStatisticsData。
# 账号名称 ← accountName（账号昵称）
# 笔记标题 ← title（作品标题）
# 发布时间 ← date（发布时间，示例 2024-12-20 12:23:01）
# 点赞 ← great（点赞）
# 评论 ← comment（评论）
# 收藏 ← collect（收藏）
# 分享 ← share（分享）
# 涨粉数 ← addFans（涨粉数）
# 曝光：上报字段 reCommand，说明是「推荐、展现」，文档没有「曝光」。只有 headData.name 或键名正好是「曝光」才写入。
# 浏览数：上报字段 read（阅读量）、play（播放量），文档没有「浏览数」。只有 headData.name 或键名正好是「浏览数」才写入。
# 封面点击率：上报示例没有该字段。finishPlay 是完播率，不写入本列。只有 headData.name 或键名正好是「封面点击率」才写入。
# 粉丝数：作品对象没有该字段。账号概览 overviewData 是动态对象，公开文档没有粉丝字段名。只有 headData.name 或键名正好是「粉丝数」才写入。
# 搜索：上报字段没有「搜索」。只有 headData.name 或键名正好是「搜索」才写入。
# 统计时间：每次同步写本地时间。updatedAt 是接口里的更新时间，不写入本列。
STATIC_CONTENT_KEYS = {
    "笔记标题": "title",
    "发布时间": "date",
    "点赞": "great",
    "评论": "comment",
    "收藏": "collect",
    "分享": "share",
    "涨粉数": "addFans",
}


def configured(value):
    if not isinstance(value, str):
        return False
    text = value.strip()
    return bool(text) and not text.startswith("请填写")


def load_config():
    path = os.path.join(ROOT, "config.json")
    if not os.path.isfile(path):
        raise SystemExit("缺少 config.json")
    with open(path, encoding="utf-8") as f:
        cfg = json.load(f)
    if not configured(cfg.get("authorization", "")) and not configured(cfg.get("cookie", "")):
        raise SystemExit("config.json 的 authorization 和 cookie 仍是占位符")
    return cfg


def parse_body(raw):
    if isinstance(raw, str):
        text = raw.strip()
        if text[:1] in "[{":
            try:
                return json.loads(text)
            except json.JSONDecodeError:
                return raw
    return raw


def filled(value):
    return value is not None and value != "" and not isinstance(value, (dict, list))


def lookup(obj, key):
    if not isinstance(obj, dict) or key is None:
        return None
    if key in obj:
        return obj[key]
    cur = obj
    for part in str(key).split("."):
        if not isinstance(cur, dict) or part not in cur:
            return None
        cur = cur[part]
    return cur


def head_map(head_data):
    found = {}
    if not isinstance(head_data, list):
        return found
    for item in head_data:
        if isinstance(item, dict) and item.get("name") and item.get("key"):
            found[str(item["name"])] = item["key"]
    return found


def content_notes(item):
    raw = parse_body(item.get("contentData")) if isinstance(item, dict) else None
    if isinstance(raw, list):
        return [note for note in raw if isinstance(note, dict)]
    if isinstance(raw, dict):
        return [raw]
    return [{}]


def pick(item, content, heads, column):
    if column == "账号名称":
        value = item.get("accountName") if isinstance(item, dict) else None
        return value if filled(value) else ""
    key = STATIC_CONTENT_KEYS.get(column)
    if key:
        value = lookup(content, key)
        if not filled(value):
            value = lookup(item, key)
        if filled(value):
            return value
    mapped = heads.get(column)
    if mapped:
        value = lookup(content, mapped)
        if not filled(value):
            value = lookup(item, mapped)
        if filled(value):
            return value
    value = lookup(content, column)
    return value if filled(value) else ""


def note_row(item, content, heads, synced_at):
    row = [pick(item, content, heads, column) for column in COLUMNS[:-1]]
    row.append(synced_at)
    return row


def norm_time(value):
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if value is None:
        return ""
    return str(value).strip()


def row_key(row):
    return (str(row[0]).strip(), str(row[1]).strip(), norm_time(row[2]))


def fetch_page(cfg, page):
    base = str(cfg.get("base_url") or BASE_URL).rstrip("/")
    query = urllib.parse.urlencode(
        {
            "platform": cfg.get("platform") or "小红书",
            "type": "all",
            "page": page,
            "size": int(cfg.get("page_size") or 50),
        }
    )
    req = urllib.request.Request(base + "/contents/overviews?" + query)
    req.add_header("Accept", "application/json")
    if configured(cfg.get("authorization", "")):
        req.add_header("Authorization", cfg["authorization"].strip())
    if configured(cfg.get("cookie", "")):
        req.add_header("Cookie", cfg["cookie"].strip())
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            body = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:300]
        raise RuntimeError(f"HTTP {exc.code} {detail}") from exc
    if not isinstance(body, dict):
        raise RuntimeError("响应不是对象")
    status = body.get("statusCode")
    if status not in (None, 200):
        raise RuntimeError(str(body.get("message") or status))
    data = body.get("data")
    if isinstance(data, dict) and isinstance(data.get("data"), list):
        return data["data"], head_map(data.get("headData")), data.get("totalPage") or 1
    if isinstance(data, list):
        return data, {}, 1
    raise RuntimeError("响应缺少 data.data")


def fetch_notes(cfg, synced_at):
    page = 1
    rows = []
    while page <= 500:
        items, heads, total_page = fetch_page(cfg, page)
        for item in items:
            if not isinstance(item, dict):
                continue
            notes = content_notes(item)
            if not notes:
                notes = [{}]
            for content in notes:
                rows.append(note_row(item, content, heads, synced_at))
        if page >= int(total_page or 1) or not items:
            break
        page += 1
    return rows


def load_rows(path):
    if not os.path.isfile(path):
        return []
    wb = load_workbook(path)
    ws = wb.active
    values = list(ws.iter_rows(values_only=True))
    if not values:
        return []
    header = ["" if cell is None else str(cell) for cell in values[0]]
    if header != COLUMNS:
        raise RuntimeError("xlsx 表头与约定不一致")
    rows = []
    for raw in values[1:]:
        if raw is None or all(cell is None or cell == "" for cell in raw):
            continue
        row = []
        for index in range(len(COLUMNS)):
            cell = raw[index] if index < len(raw) else None
            row.append("" if cell is None else cell)
        rows.append(row)
    return rows


def merge_rows(existing, incoming):
    ordered = []
    index = {}
    for row in existing:
        key = row_key(row)
        if key in index:
            ordered[index[key]] = row
            continue
        index[key] = len(ordered)
        ordered.append(row)
    for row in incoming:
        key = row_key(row)
        if key in index:
            ordered[index[key]] = row
        else:
            index[key] = len(ordered)
            ordered.append(row)
    return ordered


def write_rows(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "笔记数据"
    ws.append(COLUMNS)
    for row in rows:
        ws.append(list(row))
    tmp = path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, path)


def output_path(cfg):
    name = cfg.get("output") or "xiaohongshu_notes.xlsx"
    if os.path.isabs(name):
        return name
    return os.path.join(ROOT, name)


def sync_once(cfg):
    synced_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    path = output_path(cfg)
    merged = merge_rows(load_rows(path), fetch_notes(cfg, synced_at))
    write_rows(path, merged)
    print(f"{synced_at} {len(merged)} {path}", flush=True)


def main():
    cfg = load_config()
    interval = int(cfg.get("interval_minutes") or 10) * 60
    while True:
        try:
            sync_once(cfg)
        except Exception as exc:
            print(str(exc), file=sys.stderr, flush=True)
        time.sleep(interval)


if __name__ == "__main__":
    main()
