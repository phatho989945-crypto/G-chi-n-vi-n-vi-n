"""Bot theo dõi bài đăng Facebook & video TikTok của đối thủ -> gửi Telegram + file Excel.

Chạy:  python bot.py daily   |   python bot.py weekly
Biến môi trường: TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID, APIFY_TOKEN,
                 (tuỳ chọn) GEMINI_API_KEY hoặc ANTHROPIC_API_KEY để có phần tóm tắt AI
"""
import datetime as dt
import os
import sys

import requests
import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MODE = sys.argv[1] if len(sys.argv) > 1 else "daily"
VN_TZ = dt.timezone(dt.timedelta(hours=7))
NOW = dt.datetime.now(VN_TZ)

with open("config.yaml", encoding="utf-8") as f:
    CFG = yaml.safe_load(f) or {}

AP = CFG.get("apify", {}) or {}

# Ngày chạy báo cáo ngày, ví dụ [1, 3, 5] = Thứ Hai, Tư, Sáu (1 = Thứ Hai ... 7 = Chủ nhật). Bỏ trống = chạy mỗi ngày.
REPORT_DAYS = sorted({int(d) for d in (CFG.get("report_days") or []) if 1 <= int(d) <= 7})


def days_since_prev_report(today, days):
    """Từ lần báo cáo trước đến hôm nay cách bao nhiêu ngày (để bài giữa hai lần không bị sót)."""
    for k in range(1, 8):
        if (today - k - 1) % 7 + 1 in days:
            return k
    return 7


if MODE == "daily" and REPORT_DAYS:
    LOOKBACK_DAYS = days_since_prev_report(NOW.isoweekday(), REPORT_DAYS)
else:
    LOOKBACK_DAYS = (AP.get("lookback_days") or {}).get(MODE, 1 if MODE == "daily" else 7)
CUTOFF = NOW - dt.timedelta(days=LOOKBACK_DAYS)
PERIOD = "24 giờ qua" if LOOKBACK_DAYS == 1 else f"{LOOKBACK_DAYS} ngày qua"


# ------------------------------------------------------------------ tiện ích
def short(s, n=200):
    s = " ".join(str(s).split())
    return s if len(s) <= n else s[: n - 1] + "…"


def to_int(v):
    try:
        return int(float(str(v).replace(",", "")))
    except (TypeError, ValueError):
        return None


def first(item, *keys):
    for k in keys:
        v = item.get(k)
        if v not in (None, ""):
            return v
    return None


def parse_dt(v):
    """Đọc ngày đăng từ chuỗi ISO hoặc timestamp (giây / mili giây). Không đọc được -> None."""
    if v in (None, ""):
        return None
    try:
        if isinstance(v, (int, float)) or str(v).replace(".", "", 1).isdigit():
            n = float(v)
            if n > 1e11:
                n /= 1000
            return dt.datetime.fromtimestamp(n, dt.timezone.utc).astimezone(VN_TZ)
        d = dt.datetime.fromisoformat(str(v).replace("Z", "+00:00"))
        if d.tzinfo is None:
            d = d.replace(tzinfo=dt.timezone.utc)
        return d.astimezone(VN_TZ)
    except (ValueError, OSError, OverflowError):
        return None


def is_new(d):
    """Bài trong kỳ báo cáo. Không rõ ngày thì coi là mới để khỏi bỏ sót."""
    return d is None or d >= CUTOFF


def apify_run(actor, payload):
    r = requests.post(
        f"https://api.apify.com/v2/acts/{actor.replace('/', '~')}/run-sync-get-dataset-items",
        headers={"Authorization": f"Bearer {os.environ['APIFY_TOKEN']}"},
        params={"timeout": 240},
        json=payload,
        timeout=280,
    )
    if not r.ok:
        raise RuntimeError(f"{r.status_code} {r.text[:200]}")
    data = r.json()
    return data if isinstance(data, list) else []


# ------------------------------------------------------------------ Facebook
def collect_facebook(errors):
    rows = []
    pages = []
    for p in CFG.get("facebook_pages", []) or []:
        if str(p.get("url", "")).startswith("http"):
            pages.append(p)
        else:
            errors.append(f"Facebook - {p.get('name', '?')}: chưa điền link trang trong config.yaml")
    actor = AP.get("facebook_actor", "apify/facebook-posts-scraper")
    limit = AP.get("facebook_posts_per_page", 5)
    for p in pages:
        name = p.get("name") or p["url"]
        try:
            items = apify_run(actor, {"startUrls": [{"url": p["url"]}], "resultsLimit": limit})
        except Exception as ex:  # noqa: BLE001
            print("Facebook lỗi:", name, ex)
            errors.append(f"Facebook - {name}: không lấy được dữ liệu ({short(ex, 120)})")
            continue
        if not items:
            errors.append(f"Facebook - {name}: không có bài đăng nào trả về")
        for it in items:
            d = parse_dt(first(it, "time", "timestamp", "date", "createdTime"))
            rows.append(
                {
                    "ten": name,
                    "ngay": d,
                    "noidung": first(it, "text", "message") or "(bài không có chữ)",
                    "like": to_int(first(it, "likes", "reactionsCount", "reactions")),
                    "cmt": to_int(first(it, "comments", "commentsCount")),
                    "share": to_int(first(it, "shares", "sharesCount")),
                    "link": first(it, "url", "postUrl", "topLevelUrl") or "",
                    "moi": is_new(d),
                }
            )
    return rows


# ------------------------------------------------------------------ TikTok
def collect_tiktok(errors):
    rows = []
    profiles = [str(p).lstrip("@") for p in CFG.get("tiktok_profiles", []) or [] if p]
    if not profiles or MODE not in AP.get("tiktok_run_on", ["daily", "weekly"]):
        return rows
    actor = AP.get("tiktok_actor", "clockworks/tiktok-scraper")
    per = AP.get("tiktok_videos_per_profile", 5)
    payload = {
        "profiles": profiles,
        "resultsPerPage": per,
        "shouldDownloadVideos": False,
        "shouldDownloadCovers": False,
    }
    try:
        items = apify_run(actor, payload)
    except Exception as ex:  # noqa: BLE001
        print("TikTok lỗi:", ex)
        errors.append(f"TikTok: không lấy được dữ liệu ({short(ex, 120)})")
        return rows
    if not items:
        errors.append("TikTok: không có video nào trả về")
    for it in items:
        d = parse_dt(first(it, "createTimeISO", "createTime"))
        author = (it.get("authorMeta") or {}).get("name") or ""
        rows.append(
            {
                "ten": "@" + author if author else "(không rõ)",
                "ngay": d,
                "noidung": first(it, "text") or "(không có mô tả)",
                "xem": to_int(it.get("playCount")),
                "like": to_int(it.get("diggCount")),
                "cmt": to_int(it.get("commentCount")),
                "share": to_int(it.get("shareCount")),
                "link": first(it, "webVideoUrl") or "",
                "moi": is_new(d),
            }
        )
    return rows


# ------------------------------------------------------------------ Báo cáo chữ
def _n(v):
    return "?" if v is None else f"{v:,}"


def _day(d):
    return d.strftime("%d/%m %H:%M") if d else "không rõ ngày"


def build_text(fb, tt, errors):
    period = PERIOD
    parts = []

    new_fb = sorted([r for r in fb if r["moi"]], key=lambda r: r["ngay"] or NOW, reverse=True)
    lines = [f"BÀI ĐĂNG FACEBOOK ĐỐI THỦ ({period}): {len(new_fb)} bài mới"]
    for r in new_fb[:15]:
        lines.append(
            f"- [{r['ten']}] {_day(r['ngay'])}: {short(r['noidung'])} | 👍{_n(r['like'])} 💬{_n(r['cmt'])} ↪{_n(r['share'])} {r['link']}"
        )
    parts.append("\n".join(lines))

    if tt or CFG.get("tiktok_profiles"):
        new_tt = sorted([r for r in tt if r["moi"]], key=lambda r: r["xem"] or 0, reverse=True)
        lines = [f"VIDEO TIKTOK ĐỐI THỦ ({period}): {len(new_tt)} video mới"]
        for r in new_tt[:15]:
            lines.append(
                f"- [{r['ten']}] {_day(r['ngay'])}: {short(r['noidung'])} | ▶{_n(r['xem'])} ❤{_n(r['like'])} 💬{_n(r['cmt'])} {r['link']}"
            )
        parts.append("\n".join(lines))

    if errors:
        parts.append("LƯU Ý:\n" + "\n".join("- " + e for e in errors))
    return "\n\n".join(parts)


# ------------------------------------------------------------------ Excel
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
NEW_FILL = PatternFill("solid", fgColor="FFF2CC")


def _sheet(wb, title, headers, widths, data):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in data:
        ws.append(row)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    link_col = headers.index("Link") + 1
    for r in range(2, ws.max_row + 1):
        for c in ws[r]:
            c.alignment = Alignment(vertical="top", wrap_text=True)
        cell = ws.cell(r, link_col)
        if cell.value:
            cell.hyperlink = str(cell.value)
            cell.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def _fmt_day(d):
    return d.replace(tzinfo=None) if d else None


def build_excel(fb, tt, path):
    wb = Workbook()
    wb.remove(wb.active)

    # Tổng quan theo đối thủ
    ws = wb.create_sheet("Tổng quan")
    ws.append([f"Báo cáo {'ngày' if MODE == 'daily' else 'tuần'} - tạo lúc {NOW:%d/%m/%Y %H:%M}"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([f"Chỉ gồm bài đăng trong {PERIOD}."])
    ws.append([])
    ws.append(["Nguồn", "Đối thủ / Tài khoản", "Số bài mới", "Tổng like", "Tổng bình luận"])
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for nguon, rows in (("Facebook", fb), ("TikTok", tt)):
        for ten in sorted({r["ten"] for r in rows}):
            mine = [r for r in rows if r["ten"] == ten]
            ws.append([nguon, ten, len(mine), sum(r["like"] or 0 for r in mine), sum(r["cmt"] or 0 for r in mine)])
    for i, w in enumerate([14, 30, 12, 14, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    fb_sorted = sorted(fb, key=lambda r: r["ngay"] or NOW, reverse=True)
    _sheet(
        wb,
        "Facebook",
        ["Đối thủ", "Ngày đăng", "Nội dung", "Like", "Bình luận", "Chia sẻ", "Link"],
        [22, 17, 70, 10, 11, 10, 40],
        [[r["ten"], _fmt_day(r["ngay"]), r["noidung"], r["like"], r["cmt"], r["share"], r["link"]] for r in fb_sorted],
    )
    tt_sorted = sorted(tt, key=lambda r: r["ngay"] or NOW, reverse=True)
    _sheet(
        wb,
        "TikTok",
        ["Tài khoản", "Ngày đăng", "Mô tả", "Lượt xem", "Like", "Bình luận", "Chia sẻ", "Link"],
        [22, 17, 60, 12, 10, 11, 10, 40],
        [[r["ten"], _fmt_day(r["ngay"]), r["noidung"], r["xem"], r["like"], r["cmt"], r["share"], r["link"]] for r in tt_sorted],
    )
    for name in ("Facebook", "TikTok"):
        col_fmt = {"Facebook": "B", "TikTok": "B"}[name]
        for c in wb[name][col_fmt][1:]:
            c.number_format = "dd/mm/yyyy hh:mm"
    wb.save(path)


# ------------------------------------------------------------------ Tóm tắt AI (tuỳ chọn)
def build_prompt(text):
    period = "hôm nay" if MODE == "daily" else "tuần qua"
    return (
        f"Bạn là chuyên gia marketing ngành '{CFG.get('industry', '')}'. Dưới đây là bài đăng Facebook "
        f"và video TikTok của đối thủ {period}. Viết tóm tắt tiếng Việt ngắn gọn: 1) Đối thủ đang đẩy "
        f"chương trình/sản phẩm gì, 2) Bài nào tương tác cao và vì sao, 3) 3 gợi ý hành động cho Marketing. "
        f"Chỉ dựa trên dữ liệu, không bịa. Nếu không có bài mới thì nói rõ.\n\n{text}"
    )


def summarize(text):
    gkey = os.getenv("GEMINI_API_KEY")
    if gkey:
        model = os.getenv("GEMINI_MODEL") or CFG.get("gemini_model", "gemini-2.5-flash")
        try:
            r = requests.post(
                f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
                headers={"x-goog-api-key": gkey, "content-type": "application/json"},
                json={"contents": [{"parts": [{"text": build_prompt(text)}]}]},
                timeout=120,
            )
            if r.ok:
                parts = r.json()["candidates"][0]["content"]["parts"]
                out = "".join(p.get("text", "") for p in parts)
                if out:
                    return out
            else:
                print("Gemini lỗi:", r.status_code, r.text[:300])
        except Exception as ex:  # noqa: BLE001
            print("Gemini lỗi:", ex)
    akey = os.getenv("ANTHROPIC_API_KEY")
    if akey:
        try:
            r = requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={"x-api-key": akey, "anthropic-version": "2023-06-01", "content-type": "application/json"},
                json={"model": "claude-sonnet-5-5", "max_tokens": 1500, "messages": [{"role": "user", "content": build_prompt(text)}]},
                timeout=120,
            )
            r.raise_for_status()
            return r.json()["content"][0]["text"]
        except Exception as ex:  # noqa: BLE001
            print("Claude lỗi:", ex)
    return None


# ------------------------------------------------------------------ Telegram
def tg(method, **kw):
    token = os.environ["TELEGRAM_BOT_TOKEN"]
    r = requests.post(f"https://api.telegram.org/bot{token}/{method}", timeout=120, **kw)
    if not r.ok:
        print("TELEGRAM LỖI:", r.status_code, r.text)
        sys.exit(1)


def send_text(text):
    chat_id = os.environ["TELEGRAM_CHAT_ID"]
    for i in range(0, len(text), 3800):
        tg("sendMessage", json={"chat_id": chat_id, "text": text[i : i + 3800], "disable_web_page_preview": True})


def send_file(path, caption):
    chat_id = os.environ["TELEGRAM_CHAT_ID"]
    with open(path, "rb") as f:
        tg("sendDocument", data={"chat_id": chat_id, "caption": caption}, files={"document": (os.path.basename(path), f)})


# ------------------------------------------------------------------ Chạy
if __name__ == "__main__":
    manual = os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch"  # bấm Run workflow thì luôn chạy
    if MODE == "daily" and REPORT_DAYS and NOW.isoweekday() not in REPORT_DAYS and not manual:
        print(f"Hôm nay (thứ {NOW.isoweekday() + 1 if NOW.isoweekday() < 7 else 'CN'}) không nằm trong report_days, bỏ qua.")
        sys.exit(0)

    label = "tuần" if MODE == "weekly" else "ngày"

    if not os.getenv("APIFY_TOKEN"):
        send_text(f"⚠️ Báo cáo {label} {NOW:%d/%m/%Y}: thiếu secret APIFY_TOKEN nên chưa lấy được dữ liệu.")
        sys.exit(1)

    errors = []
    # Chỉ giữ bài mới trong kỳ báo cáo (bot vẫn phải lấy vài bài gần nhất về để biết bài nào mới)
    fb = [r for r in collect_facebook(errors) if r["moi"]]
    tt = [r for r in collect_tiktok(errors) if r["moi"]]

    # Chỉ gửi file Excel. Tin nhắn chỉ xuất hiện khi không có bài mới hoặc có nguồn bị lỗi.
    if fb or tt:
        path = f"bao-cao-doi-thu-{NOW:%Y-%m-%d}.xlsx"
        build_excel(fb, tt, path)
        caption = f"📎 Báo cáo {label} {NOW:%d/%m/%Y} ({PERIOD}): {len(fb)} bài Facebook, {len(tt)} video TikTok"
        if errors:
            caption += f"\n⚠️ {len(errors)} nguồn lỗi, xem tin nhắn kế tiếp"
        send_file(path, caption)
    else:
        send_text(f"Báo cáo {label} {NOW:%d/%m/%Y}: đối thủ không có bài mới ({PERIOD}).")
    if errors:
        send_text("⚠️ LƯU Ý:\n" + "\n".join("- " + e for e in errors))
    print("Đã gửi.")
