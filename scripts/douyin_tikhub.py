# -*- coding: utf-8 -*-
"""
douyin_tikhub.py —— 调用 TikHub 抖音视频搜索 API（V2），翻页抓取后存成 Excel。

用法（在 PowerShell 里）：
    $py = "C:\\Users\\30707\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe"
    & $py .\\.dsh-tools\\douyin_tikhub.py                       # 运行后按提示输入关键词
    & $py .\\.dsh-tools\\douyin_tikhub.py -k "抗炎饮食"          # 直接给关键词
    & $py .\\.dsh-tools\\douyin_tikhub.py -k "抗炎饮食" --max-pages 3   # 只翻 3 页（省额度）

API Key 的读取顺序（前面的优先）：
    1. 命令行参数 --api-key
    2. 环境变量 TIKHUB_API_KEY
    3. 脚本同目录下的 tikhub_key.txt（一行，只放 key 本身）
    注意：tikhub_key.txt 是明文，不要发给别人、不要传到 GitHub。

重试策略（白名单）：
    - 重试：网络异常（超时、连接重置）、HTTP 5xx
    - 不重试：HTTP 4xx（401 鉴权失败、422 参数错），这类重试必然还是失败
    - 次数：首次 1 次 + 重试 3 次，每次间隔 2 秒

产出：
    douyin_anti_inflammatory.xlsx（可用 -o 改路径）
"""

import argparse
import json
import os
import sys
import time
from datetime import datetime

import pandas as pd
import requests
from tenacity import (
    retry,
    retry_if_exception,
    stop_after_attempt,
    wait_fixed,
)

# ---------------------------------------------------------------------------
# 接口配置
# ---------------------------------------------------------------------------

API_URL = "https://api.tikhub.io/api/v1/douyin/search/fetch_video_search_v2"

# 失败后重试 3 次、每次间隔 2 秒（也就是最多尝试 1 + 3 = 4 次）
RETRY_TIMES = 3
RETRY_WAIT_SECONDS = 2
REQUEST_TIMEOUT = 30

# 只重试「重试有可能成功」的错误：
#   - 网络异常（超时、连接被重置等，requests.exceptions.RequestException）
#   - HTTP 5xx（服务器端临时故障）
# 4xx 是参数或鉴权问题，重试一定还是同样的结果，直接失败退出，不浪费时间和额度。
# 默认不重试任何 4xx。如果以后被限流（429）想重试，把下面改成 {429} 即可。
RETRYABLE_4XX_STATUS = set()

HERE = os.path.dirname(os.path.abspath(__file__))
KEY_FILE = os.path.join(HERE, "tikhub_key.txt")

# Excel 列顺序：前 8 列是需求里指定的字段，后 2 列是为了能追溯回原视频
COLUMNS = [
    "文案",
    "作者昵称",
    "点赞数",
    "评论数",
    "转发数",
    "收藏数",
    "时长(秒)",
    "发布时间",
    "视频ID",
    "视频链接",
]

# pandas 3.x 默认会对 object 列做严格判断，这里显式指定写 Excel 的引擎
EXCEL_ENGINE = "openpyxl"


class HttpStatusError(Exception):
    """HTTP 4xx/5xx。retryable 标记这次失败值不值得重试。"""

    def __init__(self, status_code, body, retryable=False):
        self.status_code = status_code
        self.body = body
        self.retryable = retryable
        super().__init__("HTTP %s：%s" % (status_code, body))


def _should_retry(exception):
    """tenacity 的判定函数：网络异常和 5xx 才重试，4xx 一律不重试。"""
    if isinstance(exception, requests.exceptions.RequestException):
        return True
    if isinstance(exception, HttpStatusError):
        return exception.retryable
    return False


# ---------------------------------------------------------------------------
# 网络：一次请求 + tenacity 重试
# ---------------------------------------------------------------------------


def _log_retry(retry_state):
    """每次重试前打一行日志，方便看清楚是第几次尝试、为什么失败。"""
    exc = retry_state.outcome.exception()
    print(
        "  [重试] 第 %d 次请求失败：%s: %s"
        % (retry_state.attempt_number, type(exc).__name__, str(exc)[:200])
    )
    print("  [重试] %d 秒后重试……" % RETRY_WAIT_SECONDS)


@retry(
    # 首次 1 次 + 重试 3 次
    stop=stop_after_attempt(RETRY_TIMES + 1),
    wait=wait_fixed(RETRY_WAIT_SECONDS),
    # 白名单模式：只重试网络异常和 5xx，4xx 立刻抛出
    retry=retry_if_exception(_should_retry),
    before_sleep=_log_retry,
    reraise=True,
)
def _post_once(session, body):
    """发一次 POST。失败时抛异常，交给 tenacity 决定要不要重试。"""
    t0 = time.time()
    resp = session.post(API_URL, json=body, timeout=REQUEST_TIMEOUT)
    cost = time.time() - t0
    print(
        "  HTTP %s | 耗时 %.2fs | 响应 %d 字节"
        % (resp.status_code, cost, len(resp.content or b""))
    )
    if resp.status_code >= 400:
        # 5xx 或白名单里的 4xx（比如 429 限流）才标成可重试；
        # 401 / 422 / 400 这类参数或鉴权错误，重试必然还是失败，直接不重试。
        retryable = resp.status_code >= 500 or resp.status_code in RETRYABLE_4XX_STATUS
        raise HttpStatusError(resp.status_code, (resp.text or "")[:300], retryable=retryable)
    return resp.json()


# ---------------------------------------------------------------------------
# 解析返回结构
# ---------------------------------------------------------------------------


def parse_search_page(raw):
    """
    从 TikHub 的返回里挑出视频条目，并读出翻页信息。

    实测（2026-11）这个接口的返回结构是「抖音原始结构套了一层 TikHub 外壳」：
        {
          "code": 200,
          "data": {
            "business_data": [            # 卡片列表，一条视频一张卡
               {"data": {"aweme_info": {...}, "aweme_list": null, ...}},
               ...
            ],
            "business_config": {
               "has_more": 1,
               "next_page": {"cursor": 8, "search_id": "..."}
            }
          }
        }
    旧版/简化接口可能会直接给 data.aweme_list，这里两种都兼容。

    返回一个 dict：items / has_more / cursor / search_id / backtrace。
    其中 search_id 和 backtrace 下一页面必须原样带回去，否则接口报 400。
    """
    node = raw
    if isinstance(node, dict) and isinstance(node.get("data"), dict):
        node = node["data"]

    result = {"items": [], "has_more": None, "cursor": None, "search_id": "", "backtrace": ""}

    # 情况 A：顶层或 data 下直接有 aweme_list
    if isinstance(node, dict) and isinstance(node.get("aweme_list"), list):
        result["items"] = [x for x in node["aweme_list"] if isinstance(x, dict)]
        result["has_more"] = node.get("has_more")
        result["cursor"] = node.get("cursor")
        return result

    if not isinstance(node, dict):
        return result

    items = result["items"]

    # 情况 B：business_data 卡片列表
    cards = node.get("business_data")
    if isinstance(cards, list):
        for card in cards:
            if not isinstance(card, dict):
                continue
            inner = card.get("data")
            if not isinstance(inner, dict):
                continue
            al = inner.get("aweme_list")
            if isinstance(al, list):
                items.extend([x for x in al if isinstance(x, dict)])
            ai = inner.get("aweme_info")
            if isinstance(ai, dict):
                items.append(ai)
            # 有些卡片会把视频塞在子卡片里
            subs = inner.get("sub_card_list")
            if isinstance(subs, list):
                for sub in subs:
                    if isinstance(sub, dict) and isinstance(sub.get("aweme_info"), dict):
                        items.append(sub["aweme_info"])

    cfg = node.get("business_config") or {}
    next_page = cfg.get("next_page") or {}
    log = node.get("log") or {}

    result["has_more"] = cfg.get("has_more")
    result["cursor"] = next_page.get("cursor")
    result["search_id"] = next_page.get("search_id") or log.get("search_id") or ""
    result["backtrace"] = cfg.get("backtrace") or ""
    return result


def to_int(value):
    try:
        if value is None or value == "":
            return None
        return int(value)
    except (TypeError, ValueError):
        return None


def parse_item(item):
    """把一条 aweme 拉平成一行。字段缺失时留 None，不编造。"""
    author = item.get("author") or {}
    stats = item.get("statistics") or {}
    video = item.get("video") or {}

    # 时长：接口给的是毫秒
    duration_ms = video.get("duration")
    duration_s = None
    if isinstance(duration_ms, (int, float)) and duration_ms > 0:
        duration_s = round(duration_ms / 1000.0, 1)

    # 发布时间戳（秒）→ 本地时间
    create_time = item.get("create_time")
    publish_dt = None
    if isinstance(create_time, (int, float)) and create_time > 0:
        publish_dt = datetime.fromtimestamp(create_time)

    aweme_id = item.get("aweme_id") or ""
    # 优先用规范链接；接口自带的 share_url 里塞了 did / share_sign 等追踪参数，
    # 又长又可能失效，不适合放进表格。
    share_url = "https://www.douyin.com/video/%s" % aweme_id if aweme_id else ""

    return {
        "文案": item.get("desc") or "",
        "作者昵称": author.get("nickname") or "",
        "点赞数": to_int(stats.get("digg_count")),
        "评论数": to_int(stats.get("comment_count")),
        "转发数": to_int(stats.get("share_count")),
        "收藏数": to_int(stats.get("collect_count")),
        "时长(秒)": duration_s,
        "发布时间": publish_dt,
        "视频ID": aweme_id,
        "视频链接": share_url,
    }


def truthy(value):
    """has_more 在不同版本里可能是 true/false、1/0 或 "true"/"false"。"""
    if isinstance(value, str):
        return value.strip().lower() in ("true", "1", "yes")
    return bool(value)


# ---------------------------------------------------------------------------
# 读 API Key
# ---------------------------------------------------------------------------


def resolve_api_key(cli_key):
    if cli_key:
        return cli_key.strip()
    env_key = os.environ.get("TIKHUB_API_KEY", "").strip()
    if env_key:
        return env_key
    if os.path.exists(KEY_FILE):
        with open(KEY_FILE, "r", encoding="utf-8") as f:
            key = f.read().strip()
            if key:
                return key
    return ""


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------


def ask_keyword(argv_keyword):
    if argv_keyword and argv_keyword.strip():
        return argv_keyword.strip()
    while True:
        kw = input("请输入要搜索的关键词（例如 抗炎饮食）：").strip()
        if kw:
            return kw
        print("关键词不能为空，请重新输入。")


def crawl(keyword, api_key, max_pages, sort_type, publish_time, page_delay, save_raw, out_path):
    session = requests.Session()
    session.headers.update(
        {
            "Authorization": "Bearer %s" % api_key,
            "Content-Type": "application/json",
        }
    )

    rows = []
    seen_ids = set()
    dup_count = 0
    cursor = 0
    page_no = 0
    ok = True
    raw_dump = [] if save_raw else None
    search_id = ""
    backtrace = ""

    while True:
        page_no += 1
        if max_pages and page_no > max_pages:
            print("\n[停止] 已到达 --max-pages 上限（%d 页）" % max_pages)
            break

        body = {
            "keyword": keyword,
            "cursor": cursor,
            # 注意：这两个参数接口要求传「字符串」，传整数会被判 422。
            # 网上很多示例写的是 0，那是错的，实测会报 Input should be a valid string。
            "sort_type": str(sort_type),
            "publish_time": str(publish_time),
        }
        # 从第 2 页起，必须带上一页返回的 search_id 和 backtrace，否则接口回 400
        if search_id:
            body["search_id"] = search_id
        if backtrace:
            body["backtrace"] = backtrace
        print("\n=== 第 %d 页 | 请求 cursor=%s ===" % (page_no, cursor))

        try:
            raw = _post_once(session, body)
        except HttpStatusError as e:
            if e.status_code < 500:
                # 401 / 422 / 400 这类错误重试必然还是失败，按“直接退出”处理
                print("\n[错误] HTTP %d：参数或鉴权问题，重试也不会成功，已直接停止（不重试）。" % e.status_code)
                print("      接口返回：" + e.body[:300])
            else:
                print("\n[错误] 服务器一直返回 5xx，重试 %d 次后放弃。" % RETRY_TIMES)
            print("      已抓到的 %d 条会照常保存。" % len(rows))
            ok = False
            break
        except requests.exceptions.RequestException as e:
            print("\n[错误] 网络异常，重试 %d 次后放弃：%s: %s" % (RETRY_TIMES, type(e).__name__, str(e)[:200]))
            print("      已抓到的 %d 条会照常保存。" % len(rows))
            ok = False
            break

        if save_raw:
            raw_dump.append(raw)

        # 业务层错误（比如 key 无效、额度用完）
        if isinstance(raw, dict) and raw.get("code") not in (None, 200):
            print("  [错误] 接口返回 code=%s：%s" % (raw.get("code"), str(raw.get("message"))[:200]))
            ok = False
            break

        page_data = parse_search_page(raw)
        items = page_data["items"]
        has_more = page_data["has_more"]
        next_cursor = page_data["cursor"]
        if page_data["search_id"]:
            search_id = page_data["search_id"]
        if page_data["backtrace"]:
            backtrace = page_data["backtrace"]
        if not items and not has_more:
            print("  [提示] 这一页既没有视频条目，has_more 也为假：关键词可能没结果。")
            print("  原始响应前 200 字：" + json.dumps(raw, ensure_ascii=False)[:200])

        new_this_page = 0
        for item in items:
            parsed = parse_item(item)
            vid = parsed["视频ID"]
            if vid and vid in seen_ids:
                dup_count += 1
                continue
            if vid:
                seen_ids.add(vid)
            rows.append(parsed)
            new_this_page += 1

        print("  本页返回 %d 条 | 新增 %d 条 | 累计 %d 条" % (len(items), new_this_page, len(rows)))
        print("  has_more=%r | 下一页 cursor=%r" % (has_more, next_cursor))

        if not truthy(has_more):
            print("\n[完成] has_more 为假，翻页结束")
            break

        # 防御：接口没给新 cursor 或 cursor 不前进，避免无限重复请求同一页
        if next_cursor is None or next_cursor == cursor:
            print("\n[停止] cursor 没有前进（%r → %r），避免死循环" % (cursor, next_cursor))
            break

        cursor = next_cursor
        if page_delay > 0:
            time.sleep(page_delay)

    if dup_count:
        print("\n[提示] 跨页重复（同一视频出现多次）已去重 %d 条" % dup_count)

    if save_raw and raw_dump:
        raw_path = os.path.splitext(out_path)[0] + ".raw.json"
        with open(raw_path, "w", encoding="utf-8") as f:
            json.dump(raw_dump, f, ensure_ascii=False, indent=2)
        print("[输出] 原始响应已存：%s" % raw_path)

    return rows, ok


def save_excel(rows, out_path):
    df = pd.DataFrame(rows, columns=COLUMNS)
    if not df.empty:
        df = df.sort_values("发布时间", ascending=False, na_position="last").reset_index(drop=True)

    df.to_excel(out_path, index=False, engine=EXCEL_ENGINE)

    # 调列宽，让 Excel 打开就能看
    try:
        from openpyxl import load_workbook

        wb = load_workbook(out_path)
        ws = wb.active
        widths = {"A": 60, "B": 20, "C": 10, "D": 10, "E": 10, "F": 10, "G": 10, "H": 20, "I": 22, "J": 46}
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(out_path)
    except Exception as e:  # 调宽度失败不影响数据
        print("[提示] 列宽调整失败（数据已写入）：%s" % e)

    return df


def main():
    # 控制台编码兜底：避免在 GBK 终端里打中文报 UnicodeEncodeError
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass

    parser = argparse.ArgumentParser(description="TikHub 抖音视频搜索（V2）→ Excel")
    parser.add_argument("-k", "--keyword", help="搜索关键词；不填则运行时提示输入")
    parser.add_argument("-o", "--out", default="douyin_anti_inflammatory.xlsx", help="输出 Excel 路径")
    parser.add_argument("--max-pages", type=int, default=0, help="最多翻几页；0 表示不限制（默认 0）")
    parser.add_argument("--sort-type", type=int, default=0, help="0 综合 1 最多点赞 2 最新（默认 0）")
    parser.add_argument("--publish-time", type=int, default=0, help="0 不限 1 一天内 7 一周内 180 半年内（默认 0）")
    parser.add_argument("--delay", type=float, default=1.0, help="每页之间的间隔秒数（默认 1.0）")
    parser.add_argument("--save-raw", action="store_true", help="把接口原始响应另存为 .raw.json，便于排查")
    parser.add_argument("--api-key", help="API Key；不填则读环境变量或 tikhub_key.txt")
    args = parser.parse_args()

    api_key = resolve_api_key(args.api_key)
    if not api_key:
        print("[错误] 没有找到 API Key。")
        print("      三种办法任选一个：--api-key 参数 / 环境变量 TIKHUB_API_KEY / 在脚本同目录建 tikhub_key.txt")
        return 2

    print("API: %s" % API_URL)
    print("API Key: %s……%s（长度 %d）" % (api_key[:6], api_key[-4:], len(api_key)))

    keyword = ask_keyword(args.keyword)
    print("关键词：%s" % keyword)

    rows, ok = crawl(
        keyword=keyword,
        api_key=api_key,
        max_pages=args.max_pages,
        sort_type=args.sort_type,
        publish_time=args.publish_time,
        page_delay=args.delay,
        save_raw=args.save_raw,
        out_path=os.path.abspath(args.out),
    )

    if not rows:
        print("\n[结果] 没有抓到任何数据，不生成 Excel。")
        return 1

    out_path = os.path.abspath(args.out)
    df = save_excel(rows, out_path)

    print("\n" + "=" * 60)
    print("共获取 %d 条视频" % len(df))
    print("保存路径：%s" % out_path)
    if not df.empty:
        print("时间范围：%s ~ %s" % (df["发布时间"].min(), df["发布时间"].max()))
        print("点赞数合计：%s（中位数 %s）" % (int(df["点赞数"].fillna(0).sum()), df["点赞数"].median()))
    if not ok:
        print("注意：抓取过程中断过，上面存的是中断前拿到的数据。")
    print("=" * 60)

    # 中断过就返回非 0，方便你在批处理里发现这次没跑完
    return 0 if ok else 3


if __name__ == "__main__":
    sys.exit(main())
