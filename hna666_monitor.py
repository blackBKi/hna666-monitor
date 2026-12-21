# -*- coding: utf-8 -*-
"""
海航666（海航PLUS会员权益卡）放票监控脚本

功能：
  1. 定时搜索微博上的最新放票消息（“海航666 放票”“海航PLUS会员 放票”等关键词）
  2. 同时监控海南航空官网“信息通知”栏目（官方公告）
  3. 发现新的放票相关消息时：Windows 桌面通知 + 提示音 +（可选）微信/手机推送
  4. 状态去重：同一消息只提醒一次；首次运行只记录不打扰

用法：
  python hna666_monitor.py            # 持续监控（默认：17:00-24:00 每5分钟查一次，其余每20分钟）
  python hna666_monitor.py --once     # 只检查一次，适合配合 Windows 计划任务
  python hna666_monitor.py --test     # 发送一条测试通知，确认桌面提醒正常
  python hna666_monitor.py --reset    # 清空已读状态（下次运行会重新只看新增）

可选的手机推送（填在 config.json 里，任意填一个即可）：
  pushplus_token  —— PushPlus(推送加) token，微信关注公众号即可免费获取
  serverchan_key  —— Server酱³ / Turbo 的 SendKey
  bark_url        —— Bark App 的地址，如 https://api.day.app/你的key
  webhook_url     —— 企业微信/钉钉/飞书机器人 webhook（发 JSON {"title","content","url"}）
"""

import argparse
import email.utils
import html as html_lib
import json
import os
import random
import re
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.sax.saxutils
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    import winsound
except ImportError:  # 非 Windows 平台
    winsound = None

BASE_DIR = Path(__file__).resolve().parent
STATE_FILE = BASE_DIR / "state.json"
LOG_FILE = BASE_DIR / "monitor.log"
CONFIG_FILE = BASE_DIR / "config.json"

TZ_CN = timezone(timedelta(hours=8))

DEFAULT_CONFIG = {
    # 常规检查间隔（秒）
    "interval_seconds": 1200,
    # 晚间放票高发时段（17:00-24:00）加快检查
    "fast_interval_seconds": 300,
    "fast_hours": [17, 24],
    # 只看最近多少天内的帖子/公告（旧帖不提醒）
    "max_age_days": 14,
    # 微博搜索词
    "weibo_queries": [
        "海航666 放票",
        "海航PLUS会员 放票",
        "海航随心飞 放票",
        "海航 放票",
        "海航PLUS 放票",
        "海航666",
    ],
    # 谷歌新闻搜索词（全网新闻补充源）
    "news_queries": [
        "海航 放票",
        "海航666 放票",
        "海航PLUS会员 放票",
        "海航随心飞 放票",
    ],
    # 官网信息通知栏目最多翻几页
    "official_max_pages": 2,
    "notification": {
        "windows_toast": True,
        "sound": True,
        "pushplus_token": "",
        "serverchan_key": "",
        "bark_url": "",
        "webhook_url": "",
        "ntfy_topic": "",
        "ntfy_server": "https://ntfy.sh",
    },
}

SUBJECT_WORDS = ["海航", "PLUS", "666", "随心飞", "权益卡"]
ACTION_WORDS = ["放票", "开放预订", "开售", "补放", "放票通知", "加放"]
TARGET_WORDS = ["1月16", "1月17", "16日", "16-21", "16日-21", "第二批", "补放", "1月21"]

DESKTOP_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
MOBILE_UA = (
    "Mozilla/5.0 (iPhone; CPU iPhone OS 16_0 like Mac OS X) AppleWebKit/605.1.15 "
    "(KHTML, like Gecko) Mobile/15E148"
)


def setup_console():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def log(msg):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}"
    try:
        print(line, flush=True)
    except Exception:
        pass
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def load_config():
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if CONFIG_FILE.exists():
        try:
            user_cfg = json.loads(CONFIG_FILE.read_text(encoding="utf-8-sig"))
            for k, v in user_cfg.items():
                if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                    cfg[k].update(v)
                else:
                    cfg[k] = v
        except Exception as e:
            log(f"config.json 读取失败，使用默认配置：{e}")
    else:
        try:
            CONFIG_FILE.write_text(
                json.dumps(DEFAULT_CONFIG, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except Exception:
            pass
    # 支持环境变量覆盖通知配置（GitHub Actions Secrets / 云函数环境变量用）
    env_map = {
        "pushplus_token": "PUSHPLUS_TOKEN",
        "serverchan_key": "SERVERCHAN_KEY",
        "bark_url": "BARK_URL",
        "webhook_url": "WEBHOOK_URL",
        "ntfy_topic": "NTFY_TOPIC",
    }
    n = cfg.get("notification", {})
    for key, env_name in env_map.items():
        val = os.environ.get(env_name)
        if val:
            n[key] = val.strip()
    return cfg


def load_state():
    if STATE_FILE.exists():
        try:
            data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                data.setdefault("seen_keys", [])
                return data
        except Exception:
            pass
    return {"seen_keys": []}


def save_state(seen_keys):
    seen_keys = list(dict.fromkeys(seen_keys))[-800:]
    STATE_FILE.write_text(
        json.dumps(
            {"seen_keys": seen_keys, "last_check": datetime.now(TZ_CN).isoformat(timespec="seconds")},
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )


# ----------------------------------------------------------------------------
# 文本处理
# ----------------------------------------------------------------------------
def clean_text(s):
    s = re.sub(r"<br\s*/?>", " ", s or "")
    s = re.sub(r"<[^>]+>", "", s)
    s = html_lib.unescape(s)
    s = s.replace("\u200b", "").replace("\ufeff", "").replace("\u200d", "")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def is_release_related(text):
    up = text.upper()
    return any(w in up for w in SUBJECT_WORDS) and any(w in up for w in ACTION_WORDS)


def has_target_hint(text):
    return any(w in text for w in TARGET_WORDS)


def parse_weibo_time(s):
    # 形如 "Tue Dec 15 14:08:20 +0800 2026"
    months = {
        "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
        "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12,
    }
    try:
        parts = s.split()
        month = months[parts[1][:3]]
        day = int(parts[2])
        hh, mm, ss = map(int, parts[3].split(":"))
        tzs = parts[4]
        sign = 1 if tzs[0] == "+" else -1
        tz = timezone(sign * timedelta(hours=int(tzs[1:3]), minutes=int(tzs[3:5])))
        return datetime(int(parts[5]), month, day, hh, mm, ss, tzinfo=tz)
    except Exception:
        return None


# ----------------------------------------------------------------------------
# 微博搜索（游客 cookie）
# ----------------------------------------------------------------------------
class WeiboGuest:
    def __init__(self):
        self.cookie = None

    def _refresh_cookie(self):
        fp = json.dumps(
            {"os": "1", "browser": "Chrome88", "fonts": "undefined",
             "screenInfo": "1920*1080*24", "plugins": ""}
        )
        data = urllib.parse.urlencode({"cb": "gen_callback", "fp": fp}).encode()
        req = urllib.request.Request(
            "https://passport.weibo.com/visitor/genvisitor", data=data,
            headers={"User-Agent": MOBILE_UA},
        )
        txt = urllib.request.urlopen(req, timeout=15).read().decode("utf-8", "ignore")
        m = re.search(r'"tid":"([^"]+)"', txt)
        if not m:
            raise RuntimeError("获取微博游客 tid 失败")
        tid = m.group(1)
        u2 = (
            "https://passport.weibo.com/visitor/visitor?a=incarnate&t="
            + urllib.parse.quote(tid)
            + "&w=2&c=095&gc=&cb=cross_domain&from=weibo&_rand="
            + str(time.time())
        )
        txt2 = urllib.request.urlopen(
            urllib.request.Request(u2, headers={"User-Agent": MOBILE_UA}), timeout=15
        ).read().decode("utf-8", "ignore")
        m1 = re.search(r'"sub":"([^"]+)"', txt2)
        m2 = re.search(r'"subp":"([^"]+)"', txt2)
        if not m1:
            raise RuntimeError("获取微博游客 cookie 失败")
        self.cookie = f"SUB={m1.group(1)}; SUBP={m2.group(1) if m2 else ''}"

    def search(self, query):
        if not self.cookie:
            self._refresh_cookie()
        url = "https://weibo.com/ajax/statuses/search?q=" + urllib.parse.quote(query) + "&page=1"
        headers = {
            "User-Agent": DESKTOP_UA,
            "Referer": "https://weibo.com/",
            "Accept": "application/json",
            "Cookie": self.cookie,
        }
        for attempt in (1, 2):
            try:
                raw = urllib.request.urlopen(
                    urllib.request.Request(url, headers=headers), timeout=15
                ).read().decode("utf-8", "ignore")
                data = json.loads(raw)
                if "statuses" not in data:
                    raise RuntimeError(f"微博返回异常: {str(data)[:80]}")
                return data.get("statuses") or []
            except Exception:
                if attempt == 1:
                    self._refresh_cookie()
                    headers["Cookie"] = self.cookie
                else:
                    raise


def fetch_weibo_items(weibo, cfg, now):
    items = []
    for q in cfg["weibo_queries"]:
        try:
            statuses = weibo.search(q)
        except Exception as e:
            log(f"微博搜索「{q}」失败：{e}")
            time.sleep(1)
            continue
        for s in statuses[:20]:
            mid = str(s.get("idstr") or s.get("id") or "")
            if not mid:
                continue
            text = clean_text(s.get("text", ""))
            if not is_release_related(text):
                continue
            created = parse_weibo_time(s.get("created_at", ""))
            if created is not None and (now - created) > timedelta(days=cfg["max_age_days"]):
                continue
            user = (s.get("user") or {}).get("screen_name") or "微博用户"
            mblogid = s.get("mblogid") or ""
            link = f"https://m.weibo.cn/detail/{mid}"
            items.append({
                "key": f"weibo:{mid}",
                "source": "微博",
                "author": user,
                "time": created.astimezone(TZ_CN).strftime("%m-%d %H:%M") if created else "时间未知",
                "text": text,
                "link": link,
                "timestamp": created.timestamp() if created else 0,
                "priority": has_target_hint(text),
                "query": q,
            })
        time.sleep(random.uniform(1.0, 1.8))
    # 同一帖子可能被多个关键词命中，按 key 去重，保留最新
    uniq = {}
    for it in items:
        uniq.setdefault(it["key"], it)
    return list(uniq.values())


# ----------------------------------------------------------------------------
# 海南航空官网“信息通知”列表
# ----------------------------------------------------------------------------
def fetch_official_items(cfg, now):
    items = []
    years = [now.year, now.year + 1] if now.month == 12 else [now.year]
    for year in years:
        base = f"https://www.hnair.com/guanyuhaihang/hhdt/hhgg/xxtz/xxtz{year}/"
        for page in range(cfg.get("official_max_pages", 2)):
            url = base if page == 0 else base + f"index_{page}.html"
            try:
                req = urllib.request.Request(url, headers={"User-Agent": DESKTOP_UA})
                raw = urllib.request.urlopen(req, timeout=15).read().decode("utf-8", "ignore")
            except Exception:
                break
            found_any = False
            for href, inner in re.findall(r'<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', raw, re.S):
                title = clean_text(inner)
                if len(title) < 8 or "了解详情" in title:
                    continue
                if not any(w.lower() in title.lower() for w in ["PLUS", "会员权益卡", "开放预订", "199元"]):
                    continue
                if not is_release_related(title):
                    continue
                full = urllib.parse.urljoin(url, href)
                m = re.search(r"/t(\d{8})_", full)
                if m:
                    try:
                        dt = datetime.strptime(m.group(1), "%Y%m%d").replace(tzinfo=TZ_CN)
                    except Exception:
                        dt = None
                else:
                    dt = None
                if dt and (now - dt) > timedelta(days=cfg["max_age_days"]):
                    continue
                found_any = True
                items.append({
                    "key": f"official:{full}",
                    "source": "官网",
                    "author": "海南航空官网",
                    "time": dt.strftime("%m-%d") if dt else "",
                    "text": title,
                    "link": full,
                    "timestamp": dt.timestamp() if dt else 0,
                    "priority": has_target_hint(title),
                    "query": "官网信息通知",
                })
            if not found_any:
                break
    return items


# ----------------------------------------------------------------------------
# 谷歌新闻 RSS（全网新闻补充源）
# ----------------------------------------------------------------------------
def fetch_google_news_items(cfg, now):
    items = []
    for q in cfg.get("news_queries", []):
        url = (
            "https://news.google.com/rss/search?q="
            + urllib.parse.quote(q)
            + "&hl=zh-CN&gl=CN&ceid=CN:zh-Hans"
        )
        try:
            req = urllib.request.Request(url, headers={"User-Agent": DESKTOP_UA})
            raw = urllib.request.urlopen(req, timeout=15).read().decode("utf-8", "ignore")
        except Exception:
            time.sleep(0.8)
            continue
        for block in re.findall(r"<item>(.*?)</item>", raw, re.S):
            tm = re.search(r"<title>(.*?)</title>", block, re.S)
            lm = re.search(r"<link>(.*?)</link>", block, re.S)
            dm = re.search(r"<pubDate>(.*?)</pubDate>", block, re.S)
            if not (tm and lm):
                continue
            title = clean_text(html_lib.unescape(tm.group(1)))
            link = lm.group(1).strip()
            if not is_release_related(title):
                continue
            dt = None
            if dm:
                try:
                    dt = email.utils.parsedate_to_datetime(dm.group(1).strip()).astimezone(TZ_CN)
                except Exception:
                    dt = None
            if dt and (now - dt) > timedelta(days=cfg["max_age_days"]):
                continue
            items.append({
                "key": f"news:{link}",
                "source": "新闻",
                "author": "Google新闻",
                "time": dt.strftime("%m-%d %H:%M") if dt else "",
                "text": title,
                "link": link,
                "timestamp": dt.timestamp() if dt else 0,
                "priority": has_target_hint(title),
                "query": q,
            })
        time.sleep(0.6)
    return items


# ----------------------------------------------------------------------------
# 通知
# ----------------------------------------------------------------------------
def send_windows_toast(title, body):
    if os.name != "nt":
        return False
    title = xml.sax.saxutils.escape(title[:80])
    body = xml.sax.saxutils.escape(body[:220])
    ps = (
        "$ErrorActionPreference='Stop'\n"
        "[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null\n"
        "[Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime] | Out-Null\n"
        "$xmlText = @\"\n"
        f"<toast><visual><binding template=\"ToastText02\"><text id=\"1\">{title}</text><text id=\"2\">{body}</text></binding></visual></toast>\n"
        "\"@\n"
        "$xml = New-Object Windows.Data.Xml.Dom.XmlDocument\n"
        "$xml.LoadXml($xmlText)\n"
        "$toast = [Windows.UI.Notifications.ToastNotification]::new($xml)\n"
        "$appId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\\WindowsPowerShell\\v1.0\\powershell.exe'\n"
        "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId).Show($toast)\n"
    )
    tmp = None
    try:
        fd, tmp = tempfile.mkstemp(suffix=".ps1", prefix="hna_toast_")
        os.close(fd)
        with open(tmp, "w", encoding="utf-8-sig") as f:
            f.write(ps)
        subprocess.run(
            ["powershell.exe", "-NoProfile", "-WindowStyle", "Hidden",
             "-ExecutionPolicy", "Bypass", "-File", tmp],
            capture_output=True, timeout=25,
        )
        return True
    except Exception as e:
        log(f"Windows 通知发送失败：{e}")
        return False
    finally:
        if tmp:
            try:
                os.remove(tmp)
            except Exception:
                pass


def play_sound():
    if winsound is None:
        return
    try:
        for freq, dur in ((880, 180), (1175, 180), (880, 260)):
            winsound.Beep(freq, dur)
    except Exception:
        pass


def post_json(url, payload, timeout=12):
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        url, data=data, headers={"Content-Type": "application/json", "User-Agent": DESKTOP_UA}
    )
    return urllib.request.urlopen(req, timeout=timeout).read().decode("utf-8", "ignore")


def send_phone_notifications(cfg, title, content, link=""):
    n = cfg.get("notification", {})
    if n.get("pushplus_token"):
        try:
            r = post_json("https://www.pushplus.plus/send", {
                "token": n["pushplus_token"], "title": title,
                "content": content + (f'<br><a href="{link}">查看原文</a>' if link else ""),
                "template": "html",
            })
            log(f"PushPlus 推送结果：{r[:120]}")
        except Exception as e:
            log(f"PushPlus 推送失败：{e}")
    if n.get("serverchan_key"):
        try:
            url = f"https://sctapi.ftqq.com/{n['serverchan_key']}.send"
            data = urllib.parse.urlencode({
                "title": title[:32], "desp": content + (f"\n\n[查看原文]({link})" if link else ""),
            }).encode()
            req = urllib.request.Request(url, data=data, headers={"User-Agent": DESKTOP_UA})
            r = urllib.request.urlopen(req, timeout=12).read().decode("utf-8", "ignore")
            log(f"Server酱 推送结果：{r[:120]}")
        except Exception as e:
            log(f"Server酱 推送失败：{e}")
    if n.get("bark_url"):
        try:
            base = n["bark_url"].rstrip("/")
            url = f"{base}/{urllib.parse.quote(title[:80])}/{urllib.parse.quote(content[:300])}?url={urllib.parse.quote(link)}"
            r = urllib.request.urlopen(
                urllib.request.Request(url, headers={"User-Agent": DESKTOP_UA}), timeout=12
            ).read().decode("utf-8", "ignore")
            log(f"Bark 推送结果：{r[:120]}")
        except Exception as e:
            log(f"Bark 推送失败：{e}")
    if n.get("webhook_url"):
        try:
            r = post_json(n["webhook_url"], {"msgtype": "text", "title": title, "content": content, "url": link})
            log(f"Webhook 推送结果：{r[:120]}")
        except Exception as e:
            log(f"Webhook 推送失败：{e}")
    if n.get("ntfy_topic"):
        try:
            server = (n.get("ntfy_server") or "https://ntfy.sh").rstrip("/")
            payload = {
                "topic": n["ntfy_topic"],
                "title": title,
                "message": content[:1800],
                "priority": 4,
                "tags": ["rotating_light"],
            }
            if link:
                payload["click"] = link
            r = post_json(server, payload)
            log(f"ntfy 推送结果：{r[:120]}")
        except Exception as e:
            log(f"ntfy 推送失败：{e}")


def notify_new_items(cfg, items):
    n = cfg.get("notification", {})
    top = items[0]
    urgent = any(it["priority"] for it in items)
    head = "🎯 海航666放票(1/16-21)" if urgent else "🚨 海航666放票"
    snippet = re.sub(r"\s+", " ", top["text"]).strip()
    if len(snippet) > 58:
        snippet = snippet[:58] + "…"
    # 免费版微信模板只显示标题，所以把关键信息放进标题（限100字内）
    title = f"{head}：{snippet}"[:100]
    body = f"{top['author']}（{top['time']}）：{top['text']}"
    if len(items) > 1:
        body += f"（共{len(items)}条新消息）"
    if n.get("windows_toast", True):
        send_windows_toast(title, body)
    if n.get("sound", True):
        play_sound()
    full = "\n".join(
        f"[{it['source']}] {it['author']} {it['time']}\n{it['text']}\n{it['link']}" for it in items
    )
    send_phone_notifications(cfg, title, full, top["link"])


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def collect(cfg, weibo, now):
    items = []
    items.extend(fetch_weibo_items(weibo, cfg, now))
    items.extend(fetch_official_items(cfg, now))
    items.extend(fetch_google_news_items(cfg, now))
    items.sort(key=lambda x: x.get("timestamp") or 0, reverse=True)
    return items


def check_once(cfg, weibo, state, first_run=False):
    now = datetime.now(TZ_CN)
    items = collect(cfg, weibo, now)
    seen = set(state.get("seen_keys", []))
    new_items = [it for it in items if it["key"] not in seen]
    if first_run:
        for it in items:
            seen.add(it["key"])
        state["seen_keys"] = list(seen)
        save_state(state["seen_keys"])
        log(f"首次运行：已记录 {len(items)} 条现有结果作为基线，之后出现新消息才会提醒。")
        if items:
            it = items[0]
            log(f"当前最新相关消息：[{it['source']}] {it['time']} {it['author']}：{it['text'][:100]}")
            log(f"链接：{it['link']}")
        return 0
    if new_items:
        log(f"发现 {len(new_items)} 条新的放票相关消息：")
        for it in new_items:
            log(f"  [{it['source']}] {it['time']} {it['author']}：{it['text'][:160]}\n    {it['link']}")
            seen.add(it["key"])
        state["seen_keys"] = list(seen)
        save_state(state["seen_keys"])
        notify_new_items(cfg, new_items)
    else:
        log(f"检查完成，无新增（本次抓取到 {len(items)} 条相关结果）。")
    return len(new_items)


def main():
    setup_console()
    parser = argparse.ArgumentParser(description="海航666放票监控")
    parser.add_argument("--once", action="store_true", help="只检查一次")
    parser.add_argument("--test", action="store_true", help="发送测试通知")
    parser.add_argument("--reset", action="store_true", help="清空已读状态")
    args = parser.parse_args()

    cfg = load_config()
    if args.test:
        stamp = datetime.now().strftime("%H:%M:%S")
        send_windows_toast("🚨 海航666放票监控", "测试成功：发现放票消息时，你会收到这样的桌面提醒")
        play_sound()
        # 标题/内容带上时间戳，避免触发 PushPlus“相同内容 1 小时 3 条”限制
        send_phone_notifications(
            cfg,
            f"海航666放票监控测试 {stamp}",
            f"测试消息（{datetime.now():%Y-%m-%d %H:%M:%S}）：脚本通知通道正常",
            "https://www.hnair.com/",
        )
        log("测试通知已发送（如未看到桌面弹窗，请检查系统通知/专注设置）。")
        return
    if args.reset:
        if STATE_FILE.exists():
            STATE_FILE.unlink()
        log("已清空已读状态。")
        return

    first_run = not STATE_FILE.exists()
    state = load_state()
    weibo = WeiboGuest()

    if args.once:
        check_once(cfg, weibo, state, first_run=first_run)
        return

    log("海航666放票监控已启动（Ctrl+C 退出）。")
    if first_run:
        check_once(cfg, weibo, state, first_run=True)
    while True:
        try:
            check_once(cfg, weibo, state, first_run=False)
        except Exception as e:
            log(f"本轮检查出错：{e}")
        now = datetime.now()
        fast_start, fast_end = cfg.get("fast_hours", [17, 24])
        if fast_start <= now.hour < fast_end:
            wait = cfg.get("fast_interval_seconds", 300)
        else:
            wait = cfg.get("interval_seconds", 1200)
        wait = int(wait * random.uniform(0.9, 1.1))
        log(f"{wait} 秒后再次检查。")
        time.sleep(wait)


if __name__ == "__main__":
    main()
