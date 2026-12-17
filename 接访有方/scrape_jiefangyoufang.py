# -*- coding: utf-8 -*-
"""
微信公众号合集「接访有方」抓取 / 脱敏 / 加元信息脚本

功能：
1. 抓取合集页全部文章清单及每篇文章正文（自动分页，增量抓取）
2. 正文脱敏：具体人名 -> 「姓某」（如 王小明 -> 王某），生成脱敏复核报告
3. 输出 Markdown，并加 YAML front matter（名称/发布日期/来源/关键词等）
4. 每次运行与本地抓取记录比对：已抓取且无变化的跳过，仅抓新增或更新

输出文件（均在本脚本所在文件夹）：
  *.md                文章正文（含 YAML front matter）
  抓取记录.json       增量比对依据
  抓取日志.txt        运行日志（追加）
  脱敏记录.csv        人名替换明细，供人工复核（Excel 可直接打开）
  images/             正文图片（可关闭）

用法：双击「双击抓取.bat」，或命令行：python scrape_jiefangyoufang.py [--force]
"""

from __future__ import annotations

import csv
import hashlib
import html
import json
import os
import re
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import parse_qs, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup, NavigableString, Tag

# Windows 控制台 UTF-8 输出
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# ========================= 配置区 =========================
BIZ = "MzY4ODQxNjI2MA=="
ALBUM_ID = "4673466020236591106"
ALBUM_TITLE = "接访有方"
ACCOUNT_NAME = "原公众号名"
# 公众号名称脱敏：抓取内容（含 YAML 元信息）中的来源名称统一改写
ACCOUNT_REWRITE_SOURCE = "原公众号名"
ACCOUNT_REWRITE_TARGET = "嘉律"

BASE_DIR = Path(__file__).resolve().parent
RECORD_FILE = BASE_DIR / "抓取记录.json"
LOG_FILE = BASE_DIR / "抓取日志.txt"
REPORT_FILE = BASE_DIR / "脱敏记录.csv"
IMAGE_DIR = BASE_DIR / "images"

DOWNLOAD_IMAGES = True          # 是否把正文图片下载到本地 images/ 子目录
REQUEST_INTERVAL = 1.0          # 每次请求间隔秒数，防风控
MAX_RETRY = 3                   # 单篇失败重试次数
FORCE = "--force" in sys.argv   # 强制重抓全部

UA = ("Mozilla/5.0 (iPhone; CPU iPhone OS 16_6 like Mac OS X) "
      "AppleWebKit/605.1.15 (KHTML, like Gecko) Mobile/15E148 "
      "MicroMessenger/8.0.40(0x18002828) NetType/WIFI Language/zh_CN")

ALBUM_URL = (f"https://mp.weixin.qq.com/mp/appmsgalbum?__biz={BIZ}"
             f"&action=getalbum&album_id={ALBUM_ID}&scene=126")

# 律师可在此手工补充需精确替换的人名（最可靠，优先级最高）
FORCE_NAMES: dict[str, str] = {
    # "张三丰": "张某",
}

# 脱敏白名单：这些词形似姓名但不替换，可自行补充（地名、机构、术语等）
NAME_WHITELIST: set[str] = {
    "张家界", "王府井", "李家庄", "王家村", "孔子学院", "孟子", "老子", "庄子",
    "司马迁", "诸葛亮", "欧阳修", "王安石", "苏东坡", "唐三藏", "孙悟空",
    "习近平", "李克强", "周恩来", "毛泽东", "邓小平", "江泽民", "胡锦涛",
}

# 领域关键词词典（用于 YAML keywords）
DOMAIN_KEYWORDS = [
    "信访", "信访工作条例", "诉访分离", "分类处理", "登记受理", "办理程序", "复查复核",
    "三级终结", "信访事项", "信访人", "接访", "越级走访", "非正常上访", "缠访闹访",
    "息访息诉", "矛盾化解", "行政复议", "行政诉讼", "听证", "送达", "告知", "办理时限",
    "办结", "延期", "督办", "通报", "问责", "尽职免责", "证据", "调查取证", "台账",
    "销号", "政策标准", "历史遗留", "改制职工", "劳动争议", "仲裁", "征地拆迁",
    "房产证", "开发商", "法定职责", "不作为", "立案", "受案范围", "裁判", "判例",
    "法院", "一把手", "录音录像", "集体访", "群体性", "应急预案", "责任边界",
    "风险防范", "信访救助", "帮扶救助", "依法终结", "导入法定途径", "处理意见",
]

# 姓名识别：复姓 + 常见单姓（按长度降序，保证复姓优先）
COMPOUND_SURNAMES = [
    "欧阳", "上官", "司马", "诸葛", "东方", "独孤", "南宫", "万俟", "闻人", "夏侯",
    "尉迟", "公羊", "赫连", "澹台", "皇甫", "宗政", "濮阳", "公冶", "太叔", "申屠",
    "公孙", "慕容", "仲孙", "轩辕", "令狐", "宇文", "长孙", "司徒", "鲜于", "闾丘",
]
SINGLE_SURNAMES = list(
    "王李张刘陈杨黄赵周吴徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋"
    "蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段"
    "雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤温别庄晏柴瞿阎充慕连茹习宦艾鱼容"
)
SURNAMES = sorted(set(COMPOUND_SURNAMES + SINGLE_SURNAMES), key=len, reverse=True)
SURNAME_RE = "(?:" + "|".join(re.escape(x) for x in SURNAMES) + ")"

# 署名类前缀：单独命中即可认定人名（最可靠）
STRONG_PREFIX = ["作者", "撰稿", "编写", "姓名", "名叫", "名为"]
# 身份称谓前缀 + 言语动词后缀：须同时命中，避免误伤「信访人陈述事实」等普通表述
IDENTITY_PREFIX = [
    "信访人", "来访人", "反映人", "投诉人", "举报人", "申请人", "当事人", "原告",
    "被告", "证人", "代理人", "村民", "居民", "职工", "工人", "群众", "老人",
    "男子", "女子", "学生", "老师", "医生", "负责人", "经办人", "工作人员",
]
# 紧邻的人称称谓后缀：单独命中即可认定人名
STRONG_SUFFIX = [
    "先生", "女士", "同志", "律师", "法官", "检察官", "警官", "民警", "警察",
    "书记", "市长", "县长", "区长", "局长", "科长", "处长", "主任", "镇长", "乡长",
]
# 言语动词后缀：需与身份称谓前缀同时命中
SPEECH_SUFFIX = [
    "表示", "称", "说", "反映", "提出", "要求", "介绍", "告诉", "回忆", "提供",
    "签字", "确认", "出具", "来到", "找到", "前往", "写道", "坦言",
]
# 常见非称谓前缀末字：命中则不按人名处理（挡掉「主张/听/去向/对方/严格」等）
NON_PREFIX_TAIL_CHARS = set(
    "主听去向对去严连特阶为在是有与及并而则其该本从到按据依经由让把被给是不未已将"
    "要可会应须需常多少更最太都也又再还只但且或即如若虽然因故所以之等"
)
# 形似「姓+名」但明显不是人名的常用词
NON_NAME_WORDS = {
    "范畴", "范围", "程序", "陈述", "温州", "方向", "严密", "历史", "严格", "白纸",
    "责任", "对方", "当事", "有关", "信访", "事项", "受理", "办理", "告知", "期限",
    "地点", "事实", "情况", "问题", "结果", "时间", "内容", "制度", "政策", "标准",
    "权利", "义务", "行为", "决定", "意见", "建议", "要求", "证明", "材料", "证据",
    "调查", "复核", "复查", "登记", "分类", "处理", "终结", "救济", "途径", "渠道",
    "部门", "地方", "基层", "机关", "单位", "工作", "法律", "法规", "条例", "规定",
    "办法", "通知", "报告", "申请", "答复", "投诉", "举报", "诉求", "纠纷", "过程", "经办", "充分说",
    "方式", "方法", "规定", "规范", "制度", "机制", "原则", "条件", "标准",
}
# 名字中不应出现的虚词/结构性汉字
NAME_FORBIDDEN_CHARS = set(
    "的了和与及在是有为以对从到把被给让也都就而且但则其之所等中上下内外前后"
    "个些种类项条款第问题点方式法性化"
)
# 姓名后紧接的常见动词首字：若被贪婪吞入，应保留该字，只脱敏姓名部分
LEADING_VERB_CHARS = set("反表称说要提介告回签确出来找前写坦请认决回应将禁格述权众须字这次授范遗阶段执遵经办民人")

# ========================= 工具函数 =========================
def log(msg: str) -> None:
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    print(line, flush=True)
    try:
        with LOG_FILE.open("a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def session_with_headers() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9"})
    return s


def polite_get(sess: requests.Session, url: str, *, referer: str | None = None,
               timeout: int = 30, binary: bool = False):
    last_err = None
    for attempt in range(1, MAX_RETRY + 1):
        try:
            headers = {"Referer": referer or "https://mp.weixin.qq.com/"}
            r = sess.get(url, headers=headers, timeout=timeout)
            r.raise_for_status()
            if attempt > 1:
                time.sleep(REQUEST_INTERVAL)
            return r.content if binary else r.text
        except Exception as e:
            last_err = e
            time.sleep(REQUEST_INTERVAL * attempt)
    raise RuntimeError(f"请求失败（重试 {MAX_RETRY} 次）: {url} | {last_err}")


def balanced_slice(text: str, start: int, open_ch: str, close_ch: str) -> str:
    """从 start 处的开括号开始，返回配对闭括号为止的片段。"""
    depth = 0
    for i in range(start, len(text)):
        c = text[i]
        if c == open_ch:
            depth += 1
        elif c == close_ch:
            depth -= 1
            if depth == 0:
                return text[start:i + 1]
    return text[start:]


def normalize_url(raw: str) -> tuple[str, str]:
    u = html.unescape(raw).replace("http://", "https://")
    parts = urlsplit(u)
    qs = parse_qs(parts.query, keep_blank_values=True)
    mid = (qs.get("mid") or qs.get("msgid") or [""])[0]
    idx = (qs.get("idx") or qs.get("itemidx") or ["1"])[0]
    sn = (qs.get("sn") or [""])[0]
    clean = urlunsplit((parts.scheme, parts.netloc, parts.path, parts.query, ""))
    art_id = f"{mid}_{idx}" if mid else (sn or hashlib.md5(clean.encode()).hexdigest()[:16])
    return clean, art_id


def load_record() -> dict:
    if RECORD_FILE.exists():
        try:
            data = json.loads(RECORD_FILE.read_text(encoding="utf-8"))
            data.setdefault("articles", {})
            return data
        except Exception as e:
            log(f"警告：抓取记录读取失败，将重建（{e}）")
    return {"version": 1, "album_id": ALBUM_ID, "articles": {}}


def save_record(record: dict) -> None:
    record["last_run"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    tmp = RECORD_FILE.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(RECORD_FILE)


def safe_filename(name: str, maxlen: int = 70) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", name)
    name = re.sub(r"\s+", " ", name).strip().strip(".")
    return name[:maxlen]


def ts_to_date(ts: str | int | None) -> str:
    try:
        return datetime.fromtimestamp(int(ts), tz=timezone(timedelta(hours=8))).strftime("%Y-%m-%d")
    except Exception:
        return "未提供"


# ========================= 1. 抓取专辑清单 =========================
def fetch_album_articles(sess: requests.Session) -> list[dict]:
    page = polite_get(sess, ALBUM_URL, referer="https://mp.weixin.qq.com/")
    start = page.find("window.cgiData")
    if start < 0:
        raise RuntimeError("专辑页未找到 window.cgiData，页面结构可能已变更")
    seg = page[start:start + 60000]
    stop = seg.find("window.isPaySubscribe")
    if stop > 0:
        seg = seg[:stop]
    idx = seg.find("articleList:")
    if idx < 0:
        raise RuntimeError("专辑页未找到 articleList")
    arr_start = seg.find("[", idx)
    arr = balanced_slice(seg, arr_start, "[", "]")

    first: list[dict] = []
    for m in re.finditer(r"\{", arr):
        obj = balanced_slice(arr, m.start(), "{", "}")
        def grab(key: str) -> str:
            mm = re.search(key + r":\s*'([^']*)'", obj)
            return html.unescape(mm.group(1)) if mm else ""
        title, raw_url = grab("title"), grab("url")
        if not title or not raw_url:
            continue
        clean, _ = normalize_url(raw_url)
        first.append({
            "title": title,
            "create_time": grab("create_time"),
            "url": clean,
            "msgid": grab("msgid"),
            "itemidx": grab("itemidx") or "1",
        })
    if not first:
        raise RuntimeError("未能解析出首批文章清单")

    articles: list[dict] = []
    seen: set[str] = set()
    for a in first:
        _, aid = normalize_url(a["url"])
        if aid not in seen:
            seen.add(aid)
            articles.append(a)

    cursor = first[-1]
    for page_no in range(2, 51):
        params = {
            "action": "getalbum", "__biz": BIZ, "album_id": ALBUM_ID,
            "count": 10, "f": "json",
            "begin_msgid": cursor["msgid"], "begin_itemidx": cursor["itemidx"],
        }
        url = "https://mp.weixin.qq.com/mp/appmsgalbum?" + requests.compat.urlencode(params)
        raw = polite_get(sess, url, referer=ALBUM_URL)
        data = json.loads(raw)
        if str(data.get("base_resp", {}).get("ret")) not in ("0",):
            raise RuntimeError(f"分页接口返回异常：{data.get('base_resp')}")
        resp = data.get("getalbum_resp", {})
        lst = resp.get("article_list", [])
        if isinstance(lst, dict):
            lst = [lst]
        log(f"  清单第 {page_no} 页：{len(lst)} 篇，continue={resp.get('continue_flag')}")
        if not lst:
            break
        for a in lst:
            raw_url = html.unescape(str(a.get("url", "")))
            clean, aid = normalize_url(raw_url)
            if aid in seen:
                continue
            seen.add(aid)
            articles.append({
                "title": html.unescape(str(a.get("title", ""))),
                "create_time": str(a.get("create_time", "")),
                "url": clean,
                "msgid": str(a.get("msgid", "")),
                "itemidx": str(a.get("itemidx", "1")),
            })
        cursor = {
            "msgid": str(lst[-1].get("msgid", "")),
            "itemidx": str(lst[-1].get("itemidx", "1")),
        }
        if str(resp.get("continue_flag")) != "1":
            break
    return articles


# ========================= 2. 抓取并解析正文 =========================
def fetch_article(sess: requests.Session, article: dict) -> dict:
    body = None
    for attempt in range(1, 4):
        raw = polite_get(sess, article["url"], referer=ALBUM_URL, timeout=40)
        soup = BeautifulSoup(raw, "html.parser")
        body = soup.select_one("#js_content")
        if body is not None:
            break
        log(f"    正文未加载，{attempt} 秒后重试…")
        time.sleep(attempt * 2)

    title_el = soup.select_one("#activity-name") or soup.select_one('meta[property="og:title"]')
    if title_el:
        title = (title_el.get("content") if title_el.name == "meta"
                 else title_el.get_text(strip=True)).strip()
    else:
        title = article["title"]

    account_el = soup.select_one("#js_name")
    account = account_el.get_text(strip=True) if account_el else ACCOUNT_NAME
    account = account.replace(ACCOUNT_REWRITE_SOURCE, ACCOUNT_REWRITE_TARGET)

    m = re.search(r'var\s+ct\s*=\s*"?(\d+)"?', raw)
    ct = m.group(1) if m else article.get("create_time")
    pub_date = ts_to_date(ct)

    if body is None:
        raise RuntimeError("正文容器 #js_content 未找到（重试后仍失败，可能触发风控或文章已删除）")

    return {
        "title": title or article["title"],
        "account": account,
        "date": pub_date,
        "url": article["url"],
        "msgid": article.get("msgid", ""),
        "itemidx": article.get("itemidx", ""),
        "body": body,
    }


def download_image(url: str, aid: str, counter: int, sess: requests.Session) -> str:
    if not DOWNLOAD_IMAGES:
        return url
    try:
        key = hashlib.md5(url.encode("utf-8")).hexdigest()[:12]
        fmt = parse_qs(urlsplit(url).query).get("wx_fmt", [""])[0].lower()
        ext = "." + fmt if fmt in ("png", "gif", "jpeg", "jpg", "webp") else ".jpg"
        path = IMAGE_DIR / f"{key}{ext}"
        if path.exists() and path.stat().st_size > 1000:
            return "images/" + path.name
        data = polite_get(sess, url, referer="https://mp.weixin.qq.com/", timeout=20, binary=True)
        if len(data) > 1000 and len(data) < 12 * 1024 * 1024:
            path.write_bytes(data)
            return "images/" + path.name
    except Exception as e:
        log(f"    图片下载失败，保留原始链接：{url[:80]} ({e})")
    return url


def node_to_markdown(node, sess: requests.Session, aid: str, img_counter: list) -> str:
    BLOCK = {"p", "div", "section", "h1", "h2", "h3", "h4", "h5", "h6",
             "blockquote", "ul", "ol", "li", "table", "tr", "figure"}

    def walk(el) -> str:
        out: list[str] = []
        for child in el.children:
            if isinstance(child, NavigableString):
                txt = str(child).replace("\u200b", "").replace("\xa0", " ")
                out.append(txt)
                continue
            if not isinstance(child, Tag):
                continue
            name = child.name.lower()
            if name in ("script", "style", "noscript", "iframe"):
                continue
            if name == "img":
                src = child.get("data-src") or child.get("src") or ""
                if src.startswith("//"):
                    src = "https:" + src
                if src:
                    img_counter[0] += 1
                    local = download_image(src, aid, img_counter[0], sess)
                    alt = child.get("alt") or "图片"
                    out.append(f"\n\n![{alt}]({local})\n\n")
                continue
            if name == "br":
                out.append("\n")
                continue
            inner = walk(child)
            if name in ("strong", "b"):
                s = inner.strip()
                out.append(f"**{s}**" if s else "")
            elif name in ("em", "i"):
                s = inner.strip()
                out.append(f"*{s}*" if s else "")
            elif name == "a":
                href = child.get("href", "")
                text = inner.strip() or href
                out.append(f"[{text}]({href})" if href else text)
            elif name in ("h1", "h2", "h3", "h4", "h5", "h6"):
                level = min(int(name[1]) + 1, 6)
                out.append("\n\n" + "#" * level + " " + inner.strip() + "\n\n")
            elif name == "li":
                out.append("\n- " + inner.strip())
            elif name in BLOCK:
                out.append("\n\n" + inner.strip() + "\n\n")
            else:
                out.append(inner)
        return "".join(out)

    text = walk(node)
    text = text.replace("\r", "")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


# ========================= 3. 脱敏处理 =========================
def is_name_like(word: str, given: str) -> bool:
    """候选词是否明显不是人名（保守：宁可漏脱敏，不可误伤正文）。"""
    if word in NAME_WHITELIST or word in NON_NAME_WORDS or "某" in word:
        return False
    if any(c in NAME_FORBIDDEN_CHARS for c in given):
        return False
    return not given.endswith(("们", "家", "的", "了", "等", "人", "员", "长"))


def desensitize(text: str, title: str, run_time: str) -> tuple[str, list[list[str]]]:
    """人名 -> 姓某；返回（脱敏后文本, 替换明细）。"""
    changes: list[list[str]] = []

    def record(original: str, replaced: str, context: str) -> str:
        changes.append([run_time, title, original, replaced, context.replace("\n", " ")[:120]])
        return replaced

    # 0) 公众号名称脱敏：原公众号名 -> 嘉律（正文部分；YAML 出口再兜底）
    if ACCOUNT_REWRITE_SOURCE in text:
        hits = text.count(ACCOUNT_REWRITE_SOURCE)
        text = text.replace(ACCOUNT_REWRITE_SOURCE, ACCOUNT_REWRITE_TARGET)
        for _ in range(hits):
            record(ACCOUNT_REWRITE_SOURCE, ACCOUNT_REWRITE_TARGET, "公众号名称全局替换")

    # 0b) 优先：律师手工指定的精确人名
    for original, replaced in FORCE_NAMES.items():
        if original in text:
            n = text.count(original)
            text = text.replace(original, replaced)
            for _ in range(n):
                record(original, replaced, "手工指定")

    # 1) 「姓王，名叫伟」类显式表述
    explicit = re.compile(
        r"姓\s*(" + SURNAME_RE + r")[\s，,、]*(?:名[叫为]?\s*)?([\u4e00-\u9fa5]{1,2})"
    )
    def repl_explicit(m):
        original = m.group(0)
        if any(c in NAME_FORBIDDEN_CHARS for c in m.group(2)):
            return original
        replaced = m.group(1) + "某"
        return record(original, replaced, original)
    text = explicit.sub(repl_explicit, text)

    # 2) 上下文佐证的人名：姓+1~2字，前后出现身份称谓或言语动词
    candidate = re.compile(r"(" + SURNAME_RE + r")([\u4e00-\u9fa5]{1,2})")
    occupied: list[tuple[int, int]] = []

    def repl_candidate(m):
        s, e = m.span()
        if any(s < oe and e > os for os, oe in occupied):
            return m.group(0)
        word = m.group(0)
        surname, given = m.group(1), m.group(2)
        if not is_name_like(word, given):
            return word
        left = text[max(0, s - 14):s]
        right = text[e:e + 14]
        # 姓名可能贪婪吞入动词首字，需将其归还右文后再判定上下文
        tail = given[1] if len(given) == 2 and given[1] in LEADING_VERB_CHARS else ""
        lt = left.rstrip(' ：:，,、；;* "“”「」')
        rt = (tail + right).lstrip(' ：:，,、；;* "“”「」')
        sign_hit = any(lt.endswith(p) for p in STRONG_PREFIX)
        person_hit = any(rt.startswith(w) for w in STRONG_SUFFIX)
        identity_hit = any(lt.endswith(p) for p in IDENTITY_PREFIX)
        speech_hit = any(rt.startswith(w) for w in SPEECH_SUFFIX)
        bad_left = bool(lt) and lt[-1] in NON_PREFIX_TAIL_CHARS
        hit = sign_hit or (person_hit and not bad_left) or (identity_hit and speech_hit and not bad_left)
        if hit:
            occupied.append((s, e))
            replaced = surname + "某" + tail
            return record(word, replaced, left + "【" + word + "】" + right)
        return word

    text = candidate.sub(repl_candidate, text)
    return text, changes


# ========================= 4. 关键词与 YAML =========================
def extract_keywords(title: str, body_text: str) -> list[str]:
    kw: list[str] = []
    for w in DOMAIN_KEYWORDS:
        if w in body_text or w in title:
            kw.append((body_text.count(w) + title.count(w) * 3, w))
    kw.sort(reverse=True)
    result = [w for _, w in kw[:8]]

    topic = re.split(r"[｜|：:]", title)[-1].strip()
    topic = re.sub(r"[“”\"'？?！!，,。、；;]", "", topic)
    if 3 <= len(topic) <= 28 and topic not in result:
        result.insert(0, topic)

    m = re.search(r"第\s*(\d+)\s*期", title)
    if m and "第" + m.group(1) + "期" not in result:
        result.append("第" + m.group(1) + "期")
    return result[:10] or [ALBUM_TITLE, "信访"]


def yaml_quote(s: str) -> str:
    return json.dumps(str(s), ensure_ascii=False)


def build_markdown(meta: dict, content: str, keywords: list[str], aid: str) -> str:
    issue_m = re.search(r"第\s*(\d+)\s*期", meta["title"])
    issue = int(issue_m.group(1)) if issue_m else ""
    lines = [
        "---",
        f"name: {yaml_quote(meta['title'])}",
        f"title: {yaml_quote(meta['title'])}",
        f"date: {meta['date']}",
        f"source: {yaml_quote('微信公众号「' + ALBUM_TITLE + '」（' + meta['account'] + '）')}",
        f"author: {yaml_quote(meta['account'])}",
        f"album: {yaml_quote(ALBUM_TITLE)}",
        f"url: {yaml_quote(meta['url'])}",
        f"msgid: {yaml_quote(meta['msgid'])}",
        f"issue: {issue}",
        "keywords: [" + ", ".join(yaml_quote(k) for k in keywords) + "]",
        f"tags: [{yaml_quote('信访')}, {yaml_quote('接访实务')}, {yaml_quote('脱敏')}]",
        "desensitized: true",
        f"scraped_at: {yaml_quote(datetime.now().strftime('%Y-%m-%d %H:%M:%S'))}",
        f"doc_id: {yaml_quote(aid)}",
        "---",
        "",
        f"# {meta['title']}",
        "",
        f"> 来源：微信公众号「{ALBUM_TITLE}」（{meta['account']}）｜发布日期：{meta['date']}",
        f"> 原文：{meta['url']}",
        "> 本文人名已作脱敏处理，详见「脱敏记录.csv」，对外使用前请律师复核。",
        "",
        content,
        "",
    ]
    # 兜底：YAML 元信息（source / author）中的公众号名称同步脱敏
    return "\n".join(lines).replace(ACCOUNT_REWRITE_SOURCE, ACCOUNT_REWRITE_TARGET)


# ========================= 主流程 =========================
def main() -> None:
    IMAGE_DIR.mkdir(exist_ok=True)
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log("=" * 60)
    log(f"开始运行（{'强制重抓' if FORCE else '增量模式'}）")

    report_is_new = not REPORT_FILE.exists()
    sess = session_with_headers()

    log("正在读取专辑清单…")
    articles = fetch_album_articles(sess)
    log(f"专辑共 {len(articles)} 篇")

    record = load_record()
    entries: dict[str, dict] = record["articles"]

    stats = {"new": 0, "updated": 0, "skipped": 0, "failed": 0}
    all_changes: list[list[str]] = []

    for seq_no, art in enumerate(articles, 1):
        _, aid = normalize_url(art["url"])
        old = entries.get(aid)
        date = ts_to_date(art.get("create_time"))

        if old and old.get("status") == "ok":
            f = BASE_DIR / old.get("file", "")
            title_changed = old.get("title") != art["title"]
            file_missing = not f.exists()
            if not FORCE and not title_changed and not file_missing:
                stats["skipped"] += 1
                continue
            action = "更新" if title_changed else ("补抓" if file_missing else "重抓")
        else:
            action = "新增"

        log(f"[{action}] {seq_no:02d}. {art['title']}")
        try:
            meta = fetch_article(sess, art)
            img_counter = [0]
            content_md = node_to_markdown(meta["body"], sess, aid, img_counter)
            if len(content_md) < 80:
                raise RuntimeError("正文内容过短，疑似解析失败")
            clean_text = re.sub(r"\s+", "", content_md)
            content_md, changes = desensitize(content_md, meta["title"], run_time)
            all_changes.extend(changes)
            keywords = extract_keywords(meta["title"], clean_text)

            filename = f"{seq_no:02d}_{date}_{safe_filename(meta['title'])}.md"
            out_path = BASE_DIR / filename
            out_path.write_text(build_markdown(meta, content_md, keywords, aid), encoding="utf-8")

            entries[aid] = {
                "title": meta["title"], "date": date, "url": meta["url"],
                "file": filename, "seq": seq_no, "status": "ok",
                "scraped_at": run_time, "error": None, "images": img_counter[0],
            }
            stats["new" if action == "新增" else "updated"] += 1
            log(f"    已保存：{filename}（正文 {len(content_md)} 字，图片 {img_counter[0]} 张，"
                f"脱敏 {len(changes)} 处）")
            save_record(record)
        except Exception as e:
            stats["failed"] += 1
            entries[aid] = {
                "title": art["title"], "date": date, "url": art["url"],
                "status": "failed", "scraped_at": run_time, "error": str(e),
            }
            log(f"    失败：{e}")
            save_record(record)
        time.sleep(REQUEST_INTERVAL)

    # 写脱敏复核报告
    try:
        with REPORT_FILE.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            if report_is_new:
                w.writerow(["运行时间", "文章标题", "原文", "替换为", "上下文片段"])
            w.writerows(all_changes)
    except Exception as e:
        log(f"警告：脱敏记录写入失败（{e}）")

    save_record(record)
    log(f"完成：新增 {stats['new']} 篇，更新/补抓 {stats['updated']} 篇，"
        f"跳过 {stats['skipped']} 篇，失败 {stats['failed']} 篇；"
        f"本次脱敏 {len(all_changes)} 处")
    log("=" * 60)


if __name__ == "__main__":
    main()
