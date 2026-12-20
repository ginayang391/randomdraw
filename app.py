# -*- coding: utf-8 -*-
"""
多獎項抽獎系統 (High-Capacity Multi-Prize Lottery System)
========================================================
支援 2,000 筆以上名單的高容量抽獎系統，使用 Streamlit 打造。
名單來源：
  1. 直接貼上名單（Excel / Google Sheets 複製貼上）
  2. 匯入 Instagram 留言者（上傳匯出的留言檔，並依 tag 人數、關鍵字等條件篩選）

啟動方式：
    pip install -r requirements.txt
    streamlit run app.py
"""

import csv
import io
import json
import re
import secrets
import time
import zlib
import datetime as dt

import pandas as pd
import streamlit as st

# ------------------------------------------------------------------
# 基本設定
# ------------------------------------------------------------------
st.set_page_config(page_title="多獎項抽獎系統", page_icon="🎉", layout="wide")

RNG = secrets.SystemRandom()  # 使用密碼學等級亂數，確保公平性
TAIPEI = dt.timezone(dt.timedelta(hours=8))  # 台灣沒有夏令時間，固定 UTC+8
EPOCH = dt.datetime(1970, 1, 1, tzinfo=dt.timezone.utc)

csv.field_size_limit(10_000_000)  # 留言內容可能很長

# 新版 Streamlit 以 width="stretch" 取代已棄用的 use_container_width（舊版只認後者），兩種都支援
_STV = tuple(int(n) for n in re.findall(r"\d+", getattr(st, "__version__", "0"))[:2])
STRETCH = {"width": "stretch"} if _STV >= (1, 50) else {"use_container_width": True}


# ==================================================================
# A. Instagram 留言解析與篩選（純函式，不依賴 Streamlit）
# ==================================================================
IG_USER_RE = re.compile(r"^[A-Za-z0-9._]{1,30}$")
IG_URL_RE = re.compile(r"instagram\.com/(?:_u/)?([A-Za-z0-9._]{1,30})", re.I)
IG_RESERVED_PATHS = {"p", "reel", "reels", "tv", "explore", "stories", "accounts", "direct"}
# @mention：前面不能是英數/底線/點/@（避免把 email 當成 tag）
MENTION_RE = re.compile(r"(?<![A-Za-z0-9._@])@([A-Za-z0-9._]{1,30})")

# 欄位名稱別名（比對前會轉小寫並移除符號，例如 created_at -> createdat）
USER_ALIASES = [
    "username", "ownerusername", "commenterusername", "authorusername", "userusername",
    "fromusername", "igusername", "instagramusername", "profileurl", "profilelink",
    "ownerprofileurl", "profilename", "handle", "account", "user",
    "帳號", "ig帳號", "使用者名稱", "用戶名稱", "用戶名", "留言者帳號", "留言者",
    "author", "owner", "name",
]
TEXT_ALIASES = [
    "text", "commenttext", "comment", "message", "content", "body",
    "留言內容", "留言", "評論", "內容", "訊息",
]
TIME_ALIASES = [
    "timestamp", "createdat", "createdtime", "createdattime", "commentdate", "commenttime",
    "datetime", "date", "time", "postedat", "publishedat",
    "留言時間", "時間", "日期", "發布時間",
]


def _key(s) -> str:
    """欄位名稱正規化：小寫、只留英數與中文。"""
    return re.sub(r"[^0-9a-z一-鿿]", "", str(s).lower())


def norm_username(value) -> str:
    """把各種寫法（@name、個人檔案網址、大小寫）統一成 IG 帳號；無法辨識回傳空字串。"""
    s = str(value if value is not None else "").strip()
    if not s:
        return ""
    m = IG_URL_RE.search(s)
    if m:
        if m.group(1).lower() in IG_RESERVED_PATHS:
            return ""
        s = m.group(1)
    s = s.lstrip("@").strip().rstrip("/").lower()
    return s if IG_USER_RE.match(s) else ""


def parse_user_list(text: str) -> set:
    """解析『排除帳號』之類的輸入（逗號、空白、換行分隔，可帶 @ 或網址）。"""
    tokens = re.split(r"[\s,，、;；]+", text or "")
    return {u for u in (norm_username(t) for t in tokens) if u}


def parse_keywords(text: str) -> list:
    """解析關鍵字（逗號或換行分隔，不分大小寫）。"""
    parts = re.split(r"[,\n，、;；]+", text or "")
    return [p.strip().lower() for p in parts if p.strip()]


def extract_mentions(text: str) -> list:
    """留言中不重複的 @帳號（小寫）。"""
    seen, out = set(), []
    for m in MENTION_RE.findall(text or ""):
        u = m.rstrip(".").lower()  # IG 帳號不會以句點結尾
        if u and u not in seen:
            seen.add(u)
            out.append(u)
    return out


_TZ_SUFFIX_RE = re.compile(r"([+-]\d{2})(\d{2})$")


def parse_time(value, naive_tz=TAIPEI):
    """各種時間寫法（ISO、斜線日期、epoch 秒/毫秒、Excel 時間）→ 台灣時間 datetime；失敗回傳 None。"""
    if value is None:
        return None
    if isinstance(value, pd.Timestamp):
        d = None if pd.isna(value) else value.to_pydatetime()
    elif isinstance(value, dt.datetime):
        d = value
    else:
        s = str(value).strip()
        if not s or s.lower() in {"nan", "nat", "none", "null"}:
            return None
        d = None
        if re.fullmatch(r"\d{9,13}(?:\.\d+)?", s):
            x = float(s)
            if x > 1e11:  # 毫秒
                x /= 1000.0
            d = dt.datetime.fromtimestamp(x, tz=dt.timezone.utc)
        else:
            t = s
            if t[-1:] in ("Z", "z"):
                t = t[:-1] + "+00:00"
            t = _TZ_SUFFIX_RE.sub(r"\1:\2", t)  # +0800 -> +08:00
            if re.match(r"^\d{4}/\d{1,2}/\d{1,2}", t):
                t = t.replace("/", "-")
            try:
                d = dt.datetime.fromisoformat(t)
            except ValueError:
                try:
                    ts = pd.to_datetime(s, errors="coerce")
                except Exception:
                    ts = pd.NaT
                d = None if pd.isna(ts) else ts.to_pydatetime()
    if d is None:
        return None
    if d.tzinfo is None:
        d = d.replace(tzinfo=naive_tz)
    return d.astimezone(TAIPEI)


# ---------------- 讀檔 ----------------
def _decode(data: bytes) -> str:
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return data.decode("utf-16")
    for enc in ("utf-8-sig", "cp950", "gb18030"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _rows_to_df(rows) -> pd.DataFrame:
    """二維列表（第一列為標題）→ DataFrame；補齊欄位、處理重複/空白標題。"""
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        raise ValueError("檔案內容是空的")
    header = [str(h).strip() for h in rows[0]]
    width = max(len(r) for r in rows)
    header += [""] * (width - len(header))
    seen, names = {}, []
    for i, h in enumerate(header):
        h = h or f"欄位{i + 1}"
        n = seen.get(h, 0)
        seen[h] = n + 1
        names.append(h if n == 0 else f"{h}_{n + 1}")
    body = [list(r) + [""] * (width - len(r)) for r in rows[1:]]
    return pd.DataFrame(body, columns=names)


def _read_csv_text(text: str) -> pd.DataFrame:
    first = next((ln for ln in text.splitlines() if ln.strip()), "")
    counts = {d: first.count(d) for d in (",", "\t", ";")}
    delim = max(counts, key=counts.get) if any(counts.values()) else ","
    return _rows_to_df(list(csv.reader(io.StringIO(text), delimiter=delim)))


def _find_records(obj, depth=0):
    """在 JSON 中找出『留言清單』（list of dict）。"""
    if isinstance(obj, list):
        if obj and all(isinstance(x, dict) for x in obj):
            return obj
        if obj and all(isinstance(x, str) for x in obj):
            return [{"username": x} for x in obj]
        return []
    if isinstance(obj, dict) and depth < 4:
        for k in ("data", "comments", "items", "results", "edges", "nodes"):
            if k in obj:
                r = _find_records(obj[k], depth + 1)
                if r:
                    return r
        for v in obj.values():
            if isinstance(v, (list, dict)):
                r = _find_records(v, depth + 1)
                if r:
                    return r
    return []


def _flatten(d: dict, prefix: str = "") -> dict:
    """巢狀 dict 展平成 'owner.username' 形式；list（例如 replies）略過，只算主留言。"""
    out = {}
    for k, v in d.items():
        key = f"{prefix}{k}"
        if isinstance(v, dict):
            out.update(_flatten(v, key + "."))
        elif isinstance(v, list):
            continue
        else:
            out[key] = "" if v is None else str(v)
    return out


def _read_json(text: str) -> pd.DataFrame:
    try:
        obj = json.loads(text)
    except json.JSONDecodeError:  # JSON Lines：一行一筆
        obj = [json.loads(ln) for ln in text.splitlines() if ln.strip()]
    records = _find_records(obj)
    if not records:
        raise ValueError("JSON 內找不到留言清單")
    flat = []
    for r in records:
        f = _flatten(r)
        flat.append({(k[5:] if k.startswith("node.") else k): v for k, v in f.items()})
    return pd.DataFrame(flat).fillna("")


# ---------------- 貼上的文字 ----------------
_LINE_RE = re.compile(r"^\s*@?([A-Za-z0-9._]{1,30})(?:\s*[:：|｜]\s*|\s+[-–—]\s+|\s+)(.*)$")
_BARE_RE = re.compile(r"^\s*@?([A-Za-z0-9._]{1,30})\s*$")


def parse_ig_text(text: str):
    """解析貼上的留言文字，回傳 (DataFrame, 無法辨識而略過的行)。

    支援：
      * 從 Excel / Google Sheets 貼上的表格（Tab 分隔；有標題列會自動辨識，沒有則依序視為 帳號/留言/時間）
      * 每行『帳號 留言』、『@帳號: 留言』、『帳號 - 留言』，或只有帳號
    """
    lines = [ln for ln in (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n") if ln.strip()]
    if any("\t" in ln for ln in lines):
        table = [ln.split("\t") for ln in lines]
        if any(_key(c) in USER_ALIASES for c in table[0]):
            return _rows_to_df(table), []
        width = max(len(r) for r in table)
        names = (["username", "text", "time"] + [f"欄位{i}" for i in range(4, width + 1)])[:width]
        body = [r + [""] * (width - len(r)) for r in table]
        return pd.DataFrame(body, columns=names), []

    rows, skipped = [], []
    for ln in lines:
        m = _LINE_RE.match(ln)
        if m:
            rows.append([m.group(1), m.group(2).strip()])
            continue
        m = _BARE_RE.match(ln)
        if m:
            rows.append([m.group(1), ""])
        else:
            skipped.append(ln)
    return pd.DataFrame(rows, columns=["username", "text"]), skipped


def load_ig_file(name: str, data: bytes):
    """讀取上傳的留言檔，回傳 (DataFrame, 略過的行)。支援 csv / xlsx / json / txt。"""
    ext = name.lower().rsplit(".", 1)[-1] if "." in name else ""
    if ext in ("xlsx", "xlsm"):
        df = pd.read_excel(io.BytesIO(data), dtype=str).fillna("")
        df.columns = [str(c).strip() for c in df.columns]
        return df.astype(str), []
    if ext == "xls":
        raise ValueError("不支援舊版 .xls，請另存成 .xlsx 或 .csv 再上傳")
    text = _decode(data)
    if ext == "json" or text.lstrip()[:1] in ("[", "{"):
        return _read_json(text), []
    if ext == "txt":
        return parse_ig_text(text)
    return _read_csv_text(text), []


# ---------------- 欄位偵測、轉列、篩選 ----------------
def _username_rate(series, limit: int = 500) -> float:
    vals = [str(v).strip() for v in series.head(limit) if str(v).strip()]
    if not vals:
        return 0.0
    ok = sum(1 for v in vals if not v.isdigit() and norm_username(v))
    return ok / len(vals)


def detect_columns(df: pd.DataFrame) -> dict:
    """自動辨識 帳號 / 留言 / 時間 欄位（找不到則為 None，可由使用者手動指定）。"""
    cols = list(df.columns)
    keys = {c: _key(c) for c in cols}

    def by_alias(aliases):
        for a in aliases:
            for c in cols:
                if keys[c] == a:
                    yield c

    user, best, best_rate = None, None, 0.0
    for c in by_alias(USER_ALIASES):
        r = _username_rate(df[c])
        if r >= 0.6:
            user = c
            break
        if r > best_rate:
            best, best_rate = c, r
    if user is None:
        user = best
    if user is None:  # 沒有名稱吻合的欄位：挑內容最像帳號的欄位
        scored = [(_username_rate(df[c]), c) for c in cols]
        scored = [(r, c) for r, c in scored if r >= 0.6]
        if scored:
            user = max(scored, key=lambda x: x[0])[1]

    text = next((c for c in by_alias(TEXT_ALIASES) if c != user), None)
    time_col = next((c for c in by_alias(TIME_ALIASES) if c not in (user, text)), None)
    return {"user": user, "text": text, "time": time_col}


def rows_from_df(df, user_col, text_col=None, time_col=None, naive_tz=TAIPEI) -> list:
    """DataFrame → 留言列（dict list）：帳號已正規化、時間已轉台灣時間、@mention 已抽出。"""
    users = df[user_col].tolist()
    texts = df[text_col].tolist() if text_col else [""] * len(df)
    times = df[time_col].tolist() if time_col else [None] * len(df)
    rows = []
    for i, (u, t, tm) in enumerate(zip(users, texts, times)):
        t = "" if t is None else str(t)
        rows.append(
            {
                "idx": i,
                "username": norm_username(u),
                "text": t,
                "time": parse_time(tm, naive_tz) if time_col else None,
                "mentions": extract_mentions(t),
            }
        )
    return rows


def filter_comments(
    rows,
    *,
    exclude_users=frozenset(),
    min_mentions: int = 0,
    ignore_mentions=frozenset(),
    keywords=(),
    keyword_all: bool = False,
    start=None,
    end=None,
    per_user_cap: int = 1,
):
    """依條件篩選留言，回傳 (符合條件的留言列, 篩選漏斗[(步驟, 剩餘數量), ...])。"""
    funnel = [("原始留言", len(rows))]
    cur = [r for r in rows if r["username"]]
    funnel.append(("帳號格式有效", len(cur)))

    if exclude_users:
        cur = [r for r in cur if r["username"] not in exclude_users]
        funnel.append(("排除指定帳號後", len(cur)))

    if start or end:
        cur = [
            r for r in cur
            if r["time"] and (start is None or r["time"] >= start) and (end is None or r["time"] <= end)
        ]
        funnel.append(("留言時間在範圍內（無法判讀時間者視為不符）", len(cur)))

    kws = [k.lower() for k in keywords if k]
    if kws:
        check = all if keyword_all else any
        cur = [r for r in cur if check(k in r["text"].lower() for k in kws)]
        funnel.append(("留言全部包含關鍵字" if keyword_all else "留言包含任一關鍵字", len(cur)))

    ignore = set(ignore_mentions)
    cur = [
        dict(r, tag_count=len([m for m in r["mentions"] if m != r["username"] and m not in ignore]))
        for r in cur
    ]
    if min_mentions > 0:
        cur = [r for r in cur if r["tag_count"] >= min_mentions]
        funnel.append((f"至少 tag {min_mentions} 位好友", len(cur)))

    if any(r["time"] for r in cur):  # 有時間就依留言先後排序（同帳號取最早的幾則）
        cur = sorted(cur, key=lambda r: (r["time"] is None, r["time"] or EPOCH))

    if per_user_cap and per_user_cap > 0:
        count, kept = {}, []
        for r in cur:
            c = count.get(r["username"], 0)
            if c < per_user_cap:
                count[r["username"]] = c + 1
                kept.append(r)
        cur = kept
        funnel.append(
            ("每個帳號只計 1 次" if per_user_cap == 1 else f"每個帳號最多計 {per_user_cap} 次", len(cur))
        )
    return cur, funnel


def fmt_time(t) -> str:
    return t.strftime("%Y-%m-%d %H:%M") if t else ""


# ==================================================================
# B. 名單、抽獎邏輯（使用 st.session_state）
# ==================================================================
def init_state():
    defaults = {
        "raw_text": "",
        "dedupe": True,
        "master_list": [],       # [{'id': int, 'name': str, 'note': str}, ...] 已套用的完整名單（每筆＝一張抽獎券）
        "pool_ids": set(),       # 目前仍在抽獎池中的抽獎券 id
        "prizes": [],            # [{'id': str, 'name': str, 'count': int}, ...]
        "next_prize_id": 1,
        "results": {},           # {prize_id: [{'name','note','seq','time'}, ...]}
        "current_prize_idx": 0,
        "allow_repeat_win": False,
        "list_applied": False,
        "list_kind": "text",     # 'text'＝貼上名單；'ig'＝Instagram 留言者
        "confirm_reset": False,
        "draw_seq_counter": 0,
        "celebrate": False,
        "flash": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


_MD_SPECIAL = re.compile(r"([\\`*_\[\]<>~|$#])")


def md_escape(s) -> str:
    """避免名單中的符號（底線、星號、$ 等）被 Markdown 誤判成格式。"""
    return _MD_SPECIAL.sub(r"\\\1", str(s))


def display_name(name: str) -> str:
    return f"@{name}" if st.session_state.get("list_kind") == "ig" else name


def winner_md(name: str) -> str:
    if st.session_state.get("list_kind") == "ig":  # 帳號已通過格式驗證，可安全放進網址
        return f"[@{md_escape(name)}](https://www.instagram.com/{name}/)"
    return f"**{md_escape(name)}**"


def parse_entries(text: str):
    """解析貼上的文字：支援換行與 Tab（Excel/Google Sheets 複製貼上格式）。"""
    if not text:
        return []
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    entries = []
    for line in lines:
        if line.strip() == "":
            continue
        # 若有 Tab 分隔的多欄，合併為單一顯示字串（保留可辨識資訊）
        cells = [c.strip() for c in line.split("\t") if c.strip() != ""]
        if not cells:
            continue
        entries.append(" ".join(cells))
    return entries


def build_master_list(items, dedupe: bool):
    """items: [{'name': str, 'note': str}, ...] → 帶唯一 id 的抽獎券清單。
    dedupe=True 時同名只保留第一筆；False 時同名者每筆各是一張抽獎券（多次機會）。
    """
    if dedupe:
        seen, uniq = set(), []
        for it in items:
            if it["name"] not in seen:
                seen.add(it["name"])
                uniq.append(it)
        items = uniq
    return [{"id": i, "name": it["name"], "note": it.get("note", "")} for i, it in enumerate(items)]


def apply_master_list(items, kind: str, dedupe: bool):
    """套用名單並重置所有開獎狀態。"""
    st.session_state.master_list = build_master_list(items, dedupe)
    st.session_state.pool_ids = {t["id"] for t in st.session_state.master_list}
    st.session_state.results = {}
    st.session_state.current_prize_idx = 0
    st.session_state.draw_seq_counter = 0
    st.session_state.list_applied = True
    st.session_state.list_kind = kind
    n = len(st.session_state.master_list)
    people = len({t["name"] for t in st.session_state.master_list})
    st.session_state.flash = f"已套用名單：共 {n} 筆抽獎名額（{people} 位不重複）。"


def pool_tickets():
    """目前仍在抽獎池中的抽獎券。"""
    ids = st.session_state.pool_ids
    return [t for t in st.session_state.master_list if t["id"] in ids]


def remove_names_from_pool(names):
    """把某些人的所有抽獎券移出抽獎池（同一人即使有多張券，中獎後也整個移除）。"""
    names = set(names)
    gone = {t["id"] for t in st.session_state.master_list if t["name"] in names}
    st.session_state.pool_ids = st.session_state.pool_ids - gone


def _won_names(prize_id):
    return {r["name"] for r in st.session_state.results.get(prize_id, [])}


def available_people(prize_id=None) -> int:
    """目前可被抽中的『人數』（以帳號/名稱計，不是抽獎券數）；指定獎項時，已中該獎項者不計。"""
    exclude = _won_names(prize_id) if prize_id else set()
    return len({t["name"] for t in pool_tickets() if t["name"] not in exclude})


def _make_winner(t):
    st.session_state.draw_seq_counter += 1
    return {
        "name": t["name"],
        "note": t.get("note", ""),
        "seq": st.session_state.draw_seq_counter,
        "time": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def draw_winners(prize_id: str, n: int):
    """從抽獎池抽出 n 位得主（同一人不會重複中同一獎項），並依規則更新抽獎池。

    作法：把所有抽獎券洗牌後，依序取『第一次出現』的人 —— 等同於依抽獎券數量加權、
    不放回的逐位抽取。
    """
    cands = [t for t in pool_tickets() if t["name"] not in _won_names(prize_id)]
    people = len({t["name"] for t in cands})
    if people < n:
        st.error(f"剩餘池人數（{people}）不足以抽出 {n} 位得主！")
        return []

    RNG.shuffle(cands)
    chosen, seen = [], set()
    for t in cands:
        if t["name"] in seen:
            continue
        seen.add(t["name"])
        chosen.append(t)
        if len(chosen) == n:
            break

    winners = [_make_winner(t) for t in chosen]
    if not st.session_state.allow_repeat_win:  # 關閉「重複中獎」：中獎者的所有抽獎券移出池
        remove_names_from_pool(seen)
    st.session_state.results.setdefault(prize_id, []).extend(winners)
    return winners


def redraw_single(prize_id: str, index: int) -> bool:
    """單筆補抽：只替換指定位置的得主，不影響其他已開出的得獎者。
    原得主視為缺席/不符資格，會從抽獎池移除（不會再被抽到）。"""
    old = st.session_state.results[prize_id][index]
    won = _won_names(prize_id)
    cands = [t for t in pool_tickets() if t["name"] not in won]
    if not cands:
        st.error("抽獎池已無剩餘人選，無法補抽！")
        return False

    remove_names_from_pool({old["name"]})
    chosen = RNG.choice(cands)
    new = _make_winner(chosen)
    if not st.session_state.allow_repeat_win:
        remove_names_from_pool({chosen["name"]})
    st.session_state.results[prize_id][index] = new
    st.session_state.flash = (
        f"已將「{display_name(old['name'])}」替換為「{display_name(new['name'])}」"
    )
    return True


def animate_draw(placeholder, prize_name: str, n: int, duration: float = 1.5):
    """1~2 秒的名單快速輪播滾動動畫。"""
    pool = pool_tickets()
    if not pool:
        return
    start = time.time()
    shown = min(n, len(pool), 12)
    while time.time() - start < duration:
        sample = RNG.sample(pool, shown)
        names = "、".join(md_escape(display_name(s["name"])) for s in sample)
        if n > shown:
            names += " …"
        placeholder.markdown(f"### 🎰 正在抽出「{md_escape(prize_name)}」...\n\n**{names}**")
        time.sleep(0.08)
    placeholder.empty()


def csv_safe(v) -> str:
    """避免 Excel 把以 = + - @ 開頭的儲存格當成公式執行（CSV injection）。"""
    s = "" if v is None else str(v)
    return "'" + s if s[:1] in ("=", "+", "-", "@", "\t", "\r") else s


def export_csv_bytes():
    ig = st.session_state.get("list_kind") == "ig"
    prize_name_map = {p["id"]: p["name"] for p in st.session_state.prizes}
    rows = []
    for prize_id, winners in st.session_state.results.items():
        prize_name = prize_name_map.get(prize_id, prize_id)
        for w in winners:
            row = {
                "獎項名稱": csv_safe(prize_name),
                "中獎項目/姓名": csv_safe(w["name"]),
                "抽出時間/序號": f"{w['time']} (第{w['seq']}順位)",
            }
            if ig:
                row["留言內容"] = csv_safe(w.get("note", ""))
                row["Instagram 連結"] = f"https://www.instagram.com/{w['name']}/"
            rows.append(row)
    columns = ["獎項名稱", "中獎項目/姓名", "抽出時間/序號"]
    if ig:
        columns += ["留言內容", "Instagram 連結"]
    df = pd.DataFrame(rows, columns=columns)
    buf = io.StringIO()
    df.to_csv(buf, index=False)
    return buf.getvalue().encode("utf-8-sig")  # UTF-8-SIG 避免 Excel 開啟亂碼


def full_reset():
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    init_state()


# ==== UI_START ====
# ==================================================================
# C. 使用者介面
# ==================================================================
init_state()

IG_HELP_MD = """
**本程式不會登入 Instagram，也不會自己去抓留言。** Instagram 沒有提供一般使用者下載留言的功能，
自行抓取也可能不符合平台規範，請先用下列方式取得留言資料，再匯入這裡：

1. **第三方留言匯出工具**（例如 ExportComments、各種 Apify 留言爬蟲等）：貼上貼文網址後匯出 CSV / Excel / JSON，
   檔案通常含「帳號、留言內容、時間」。這些是第三方服務，可能收費、也有各自的使用條款，請自行評估。
2. **你自己的商業 / 創作者帳號貼文**：可用 Instagram API（Graph API）的留言端點取得 JSON（含 `username`、`text`、`timestamp`），存成檔案上傳。
3. **手動整理**：在 Excel / Google Sheets 整理成「帳號 / 留言 / 時間」三欄，選「貼上留言文字」直接貼上。

**欄位會自動辨識**（`username`、`ownerUsername`、`text`、`timestamp`、`created_at`、`帳號`、`留言`…），辨識錯誤時可以手動改選。
留言檔裡的「回覆」若是巢狀在 JSON 裡會被略過，只計算主留言。
"""


@st.cache_data(show_spinner="讀取留言檔中…")
def cached_load_ig_file(name: str, data: bytes):
    return load_ig_file(name, data)


def render_ig_tab():
    st.caption("匯入留言者名單，依條件篩選後成為抽獎名單。每位留言者以「Instagram 帳號」為單位（不分大小寫）。")
    with st.expander("📖 怎麼取得留言資料？（請先看）"):
        st.markdown(IG_HELP_MD)

    src = st.radio(
        "資料來源",
        ["上傳留言檔（CSV / Excel / JSON）", "貼上留言文字"],
        horizontal=True,
        key="ig_src",
    )
    df, skipped = None, []
    if src.startswith("上傳"):
        up = st.file_uploader("上傳匯出的留言檔", type=["csv", "xlsx", "json", "txt"], key="ig_file")
        if up is not None:
            try:
                df, skipped = cached_load_ig_file(up.name, up.getvalue())
            except Exception as e:  # noqa: BLE001 - 顯示給使用者看
                st.error(f"讀取失敗：{e}")
                return
    else:
        txt = st.text_area(
            "貼上留言（每行：帳號 留言內容；或直接從 Excel / Google Sheets 貼上含欄位的表格）",
            height=200,
            key="ig_text",
            placeholder="demo_user_01 好想要！@friend_a @friend_b\ndemo_user_02: 我要參加 #抽獎\n...",
        )
        if txt.strip():
            df, skipped = parse_ig_text(txt)

    if df is None or len(df) == 0:
        st.info("請先上傳留言檔或貼上留言文字。")
        return
    if skipped:
        st.warning(f"有 {len(skipped)} 行無法辨識帳號，已略過。")
        with st.expander("查看被略過的行"):
            st.code("\n".join(skipped[:30]))

    # ---- 欄位對應 ----
    cols = list(df.columns)
    det = detect_columns(df)
    sig = zlib.crc32("|".join(cols).encode("utf-8"))  # 換檔案時重設下拉選單
    NONE = "（無）"
    c1, c2, c3 = st.columns(3)
    user_col = c1.selectbox(
        "帳號欄位", cols,
        index=cols.index(det["user"]) if det["user"] in cols else 0,
        key=f"ig_ucol_{sig}",
    )
    text_opts = [NONE] + cols
    text_col = c2.selectbox(
        "留言內容欄位", text_opts,
        index=text_opts.index(det["text"]) if det["text"] in cols else 0,
        key=f"ig_tcol_{sig}",
    )
    time_col = c3.selectbox(
        "留言時間欄位", text_opts,
        index=text_opts.index(det["time"]) if det["time"] in cols else 0,
        key=f"ig_mcol_{sig}",
    )
    text_col = None if text_col == NONE else text_col
    time_col = None if time_col == NONE else time_col
    if det["user"] is None:
        st.warning("沒能自動辨識帳號欄位，請手動選擇。")

    naive_tz = TAIPEI
    if time_col:
        tz_choice = st.selectbox(
            "時間欄位沒有標示時區時，視為",
            ["台灣時間 (UTC+8)", "UTC"],
            key=f"ig_tz_{sig}",
        )
        naive_tz = TAIPEI if tz_choice.startswith("台灣") else dt.timezone.utc

    rows = rows_from_df(df, user_col, text_col, time_col, naive_tz)

    # ---- 篩選條件 ----
    st.markdown("##### 篩選條件")
    f1, f2 = st.columns(2)
    exclude_txt = f1.text_area(
        "排除帳號（官方帳號、小編、合作夥伴…，逗號或換行分隔）", key="ig_exclude", height=90
    )
    kw_txt = f2.text_area(
        "留言必須包含的關鍵字（逗號或換行分隔，留空＝不限制）",
        key="ig_kw", height=90, disabled=text_col is None,
    )
    g1, g2, g3 = st.columns(3)
    min_m = g1.number_input(
        "至少要 tag 幾位好友", min_value=0, max_value=50, value=0, step=1,
        key="ig_minm", disabled=text_col is None,
        help="計算留言中不重複的 @帳號；自己 tag 自己不算。",
    )
    kw_mode = g2.radio("關鍵字規則", ["包含任一個", "必須全部包含"], key="ig_kwmode", disabled=text_col is None)
    cap = g3.number_input(
        "每個帳號最多計幾次名額", min_value=1, max_value=100, value=1, step=1, key="ig_cap",
        help="1＝每人只有 1 次機會（同帳號去重）；2 以上＝每人最多 N 次機會（依留言先後取前 N 則有效留言）。",
    )
    ignore_txt = st.text_input(
        "tag 不計入的帳號（例如活動官方帳號；逗號分隔，可留空）", key="ig_ignore", disabled=text_col is None
    )

    start = end = None
    times = [r["time"] for r in rows if r["time"]]
    use_time = st.checkbox("限制留言時間範圍（台灣時間）", key=f"ig_usetime_{sig}", disabled=not times)
    if use_time:
        tmin, tmax = min(times), max(times)
        t1, t2, t3, t4 = st.columns(4)
        s_date = t1.date_input("開始日期", value=tmin.date(), key=f"ig_sd_{sig}")
        s_time = t2.time_input("開始時間", value=dt.time(0, 0), key=f"ig_st_{sig}")
        e_date = t3.date_input("結束日期", value=tmax.date(), key=f"ig_ed_{sig}")
        e_time = t4.time_input("結束時間（含該分鐘）", value=dt.time(23, 59), key=f"ig_et_{sig}")
        start = dt.datetime.combine(s_date, s_time, tzinfo=TAIPEI)
        end = dt.datetime.combine(e_date, e_time, tzinfo=TAIPEI) + dt.timedelta(seconds=59)

    kept, funnel = filter_comments(
        rows,
        exclude_users=parse_user_list(exclude_txt),
        min_mentions=int(min_m),
        ignore_mentions=parse_user_list(ignore_txt),
        keywords=parse_keywords(kw_txt),
        keyword_all=kw_mode.startswith("必須"),
        start=start,
        end=end,
        per_user_cap=int(cap),
    )

    # ---- 結果 ----
    people = len({r["username"] for r in kept})
    m1, m2, m3 = st.columns(3)
    m1.metric("原始留言數", len(rows))
    m2.metric("不重複帳號數", people)
    m3.metric("最終抽獎名額數", len(kept))
    with st.expander("篩選過程（每個條件過濾後剩下多少）", expanded=False):
        st.dataframe(
            pd.DataFrame(funnel, columns=["步驟", "剩餘留言數"]),
            hide_index=True,
        )

    if kept:
        show = kept[:300]
        preview = pd.DataFrame(
            {
                "帳號": ["@" + r["username"] for r in show],
                "留言": [r["text"] for r in show],
                "留言時間": [fmt_time(r["time"]) for r in show],
                "tag 人數": [r["tag_count"] for r in show],
            }
        )
        st.dataframe(preview, hide_index=True)
        if len(kept) > len(show):
            st.caption(f"僅顯示前 {len(show)} 筆，共 {len(kept)} 筆。")

        full = pd.DataFrame(
            {
                "帳號": [r["username"] for r in kept],
                "留言": [csv_safe(r["text"]) for r in kept],
                "留言時間": [fmt_time(r["time"]) for r in kept],
                "tag 人數": [r["tag_count"] for r in kept],
            }
        )
        buf = io.StringIO()
        full.to_csv(buf, index=False)
        st.download_button(
            "⬇️ 下載符合資格的名單 CSV（可公開給參加者核對）",
            data=buf.getvalue().encode("utf-8-sig"),
            file_name=f"符合資格名單_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            mime="text/csv",
            key="ig_dl",
        )
    else:
        st.warning("目前沒有任何留言符合條件。")

    if any(st.session_state.results.values()):
        st.caption("⚠️ 目前已有開獎紀錄，套用新名單會清除所有開獎結果。")
    if st.button("✅ 套用為抽獎名單", type="primary", disabled=not kept, key="ig_apply"):
        items = [{"name": r["username"], "note": r["text"]} for r in kept]
        apply_master_list(items, kind="ig", dedupe=False)  # 每帳號名額已在篩選時處理
        st.rerun()


# ------------------------------------------------------------------
# 版面：標題與側邊欄 - 全域設定
# ------------------------------------------------------------------
st.title("🎉 高容量多獎項抽獎系統")
st.caption("支援 2,000 筆以上名單 · 可匯入 Instagram 留言者 · 使用 `secrets` 模組確保公平隨機")

if st.session_state.get("flash"):
    st.success(st.session_state.flash)
    st.session_state.flash = ""

with st.sidebar:
    st.header("⚙️ 全域設定")

    st.session_state.dedupe = st.toggle(
        "名單去重（開啟＝同名只保留 1 筆）",
        value=st.session_state.dedupe,
        help="僅適用於「貼上名單」。關閉時，同名者會被視為擁有多次抽獎機會（每筆各自成為一張抽獎券）。"
             "Instagram 匯入請改用匯入頁的「每個帳號最多計幾次名額」。",
    )

    st.session_state.allow_repeat_win = st.toggle(
        "允許一人重複中獎（跨獎項）",
        value=st.session_state.allow_repeat_win,
        help="關閉（預設）：一旦中獎即從抽獎池移除（該人所有抽獎券一併移除），後續獎項不可再抽中同一人。",
    )

    st.divider()
    st.header("🔄 重置")
    if not st.session_state.confirm_reset:
        if st.button("清空所有資料並重置", **STRETCH):
            st.session_state.confirm_reset = True
            st.rerun()
    else:
        st.warning("確定要清空名單、獎項與所有開獎結果嗎？此動作無法復原！")
        c1, c2 = st.columns(2)
        with c1:
            if st.button("✅ 確認重置", type="primary", **STRETCH):
                full_reset()
                st.rerun()
        with c2:
            if st.button("取消", **STRETCH):
                st.session_state.confirm_reset = False
                st.rerun()


# ------------------------------------------------------------------
# 區塊 1：名單輸入與解析
# ------------------------------------------------------------------
st.header("1️⃣ 名單輸入與解析")

tab_paste, tab_ig = st.tabs(["📋 貼上名單", "📷 Instagram 留言匯入"])

with tab_paste:
    col_input, col_stat = st.columns([3, 1])

    with col_input:
        st.session_state.raw_text = st.text_area(
            "貼上名單（可直接從 Google Sheets / Excel 複製貼上，支援換行與 Tab）",
            value=st.session_state.raw_text,
            height=220,
            placeholder="王小明\n李小華\tA部門\n陳大同\n...",
        )

    preview_entries = parse_entries(st.session_state.raw_text)
    preview_items = [{"name": n, "note": ""} for n in preview_entries]
    preview_after_dedupe = build_master_list(preview_items, st.session_state.dedupe)

    with col_stat:
        st.metric("目前解析出的原始筆數", len(preview_entries))
        st.metric("套用去重設定後的有效筆數", len(preview_after_dedupe))
        if any(st.session_state.results.values()):
            st.caption("⚠️ 已有開獎紀錄，套用新名單會清除所有開獎結果。")
        if st.button("✅ 套用名單", type="primary", **STRETCH):
            apply_master_list(preview_items, kind="text", dedupe=st.session_state.dedupe)
            st.rerun()

with tab_ig:
    render_ig_tab()

if st.session_state.list_applied:
    kind_label = "Instagram 留言者" if st.session_state.list_kind == "ig" else "貼上名單"
    n_tickets = len(st.session_state.master_list)
    n_people = len({t["name"] for t in st.session_state.master_list})
    st.info(
        f"✅ 已套用名單（{kind_label}）：共 **{n_tickets}** 筆抽獎名額（{n_people} 位不重複）· "
        f"目前池中剩餘 **{available_people()}** 位"
    )
else:
    st.warning("尚未套用名單，請先貼上名單或匯入 Instagram 留言，並點擊「套用」。")


# ------------------------------------------------------------------
# 區塊 2：獎項清單與排序設定
# ------------------------------------------------------------------
st.header("2️⃣ 獎項清單與排序設定")

with st.form("add_prize_form", clear_on_submit=True):
    c1, c2, c3 = st.columns([3, 1, 1])
    with c1:
        new_prize_name = st.text_input("獎項名稱", placeholder="例如：頭獎 - iPhone")
    with c2:
        new_prize_count = st.number_input("抽出名額", min_value=1, value=1, step=1)
    with c3:
        st.write("")
        st.write("")
        submitted = st.form_submit_button("➕ 新增獎項", **STRETCH)
    if submitted:
        if new_prize_name.strip() == "":
            st.error("獎項名稱不可為空。")
        else:
            pid = f"prize_{st.session_state.next_prize_id}"
            st.session_state.next_prize_id += 1
            st.session_state.prizes.append(
                {"id": pid, "name": new_prize_name.strip(), "count": int(new_prize_count)}
            )
            st.rerun()

if st.session_state.prizes:
    st.subheader("快捷排序")
    qc1, qc2, qc3 = st.columns(3)
    with qc1:
        if st.button("由大到小開獎（頭獎 → 普獎，名額少者優先）"):
            st.session_state.prizes.sort(key=lambda p: p["count"])
            st.rerun()
    with qc2:
        if st.button("由小到大開獎（普獎 → 頭獎，名額多者優先）"):
            st.session_state.prizes.sort(key=lambda p: -p["count"])
            st.rerun()
    with qc3:
        st.caption("或使用下方 ↑↓ 按鈕手動調整開獎順序")

    st.subheader("獎項清單（依開獎順序）")
    for idx, prize in enumerate(st.session_state.prizes):
        drawn_count = len(st.session_state.results.get(prize["id"], []))
        status = "✅ 已開獎" if drawn_count >= prize["count"] else (
            f"🔶 部分開出（{drawn_count}/{prize['count']}）" if drawn_count > 0 else "⬜ 未開獎"
        )
        cols = st.columns([0.5, 3, 1.5, 1.5, 1, 1, 1])
        cols[0].markdown(f"**{idx + 1}**")
        new_name = cols[1].text_input(
            "獎項名稱", value=prize["name"], key=f"name_{prize['id']}", label_visibility="collapsed"
        )
        new_count = cols[2].number_input(
            "名額", min_value=1, value=prize["count"], step=1,
            key=f"count_{prize['id']}", label_visibility="collapsed",
        )
        cols[3].markdown(status)
        if new_name != prize["name"]:
            prize["name"] = new_name
        if new_count != prize["count"]:
            prize["count"] = int(new_count)

        if cols[4].button("↑", key=f"up_{prize['id']}", disabled=(idx == 0)):
            st.session_state.prizes[idx - 1], st.session_state.prizes[idx] = (
                st.session_state.prizes[idx],
                st.session_state.prizes[idx - 1],
            )
            st.rerun()
        if cols[5].button("↓", key=f"down_{prize['id']}", disabled=(idx == len(st.session_state.prizes) - 1)):
            st.session_state.prizes[idx + 1], st.session_state.prizes[idx] = (
                st.session_state.prizes[idx],
                st.session_state.prizes[idx + 1],
            )
            st.rerun()
        if cols[6].button("🗑️", key=f"del_{prize['id']}"):
            st.session_state.prizes.pop(idx)
            st.session_state.results.pop(prize["id"], None)
            st.rerun()
else:
    st.info("尚未新增任何獎項，請使用上方表單新增。")


# ------------------------------------------------------------------
# 區塊 3：開獎流程控制
# ------------------------------------------------------------------
st.header("3️⃣ 開獎流程控制")

if not st.session_state.list_applied:
    st.warning("請先完成「1️⃣ 名單輸入與解析」並套用名單。")
elif not st.session_state.prizes:
    st.warning("請先新增至少一個獎項。")
else:
    if st.session_state.pop("celebrate", False):
        st.balloons()

    remaining = available_people()
    st.markdown(f"**目前抽獎池剩餘人數：{remaining}**")

    mode = st.radio(
        "選擇開獎模式",
        ["單獎循序開獎模式", "一次全抽模式（批次開獎）"],
        horizontal=True,
    )

    if mode == "單獎循序開獎模式":
        prize_names = [
            f"{i + 1}. {p['name']}（{len(st.session_state.results.get(p['id'], []))}/{p['count']}）"
            for i, p in enumerate(st.session_state.prizes)
        ]
        sel_idx = st.selectbox(
            "選擇要開獎的獎項（預設依序，也可自由切換）",
            options=list(range(len(st.session_state.prizes))),
            format_func=lambda i: prize_names[i],
            index=min(st.session_state.current_prize_idx, len(st.session_state.prizes) - 1),
        )
        st.session_state.current_prize_idx = sel_idx
        target_prize = st.session_state.prizes[sel_idx]
        already_drawn = len(st.session_state.results.get(target_prize["id"], []))
        remaining_needed = target_prize["count"] - already_drawn

        if remaining_needed <= 0:
            st.success(f"「{target_prize['name']}」已完成開獎。")
        else:
            st.write(f"「**{target_prize['name']}**」尚需抽出 **{remaining_needed}** 位得主。")
            if st.button(f"🎲 抽【{target_prize['name']}】", type="primary"):
                avail = available_people(target_prize["id"])
                if avail < remaining_needed:
                    st.error(f"剩餘池人數（{avail}）不足以抽出 {remaining_needed} 位得主！")
                else:
                    placeholder = st.empty()
                    animate_draw(placeholder, target_prize["name"], remaining_needed)
                    winners = draw_winners(target_prize["id"], remaining_needed)
                    if winners:
                        st.session_state.celebrate = True
                        # 自動進到下一個未開獎的獎項
                        for i, p in enumerate(st.session_state.prizes):
                            if len(st.session_state.results.get(p["id"], [])) < p["count"]:
                                st.session_state.current_prize_idx = i
                                break
                    st.rerun()

    else:  # 一次全抽模式
        st.write("將依照排定的獎項順序與名額，一次抽出所有尚未開獎的得主。")
        if st.button("🎯 一鍵全抽", type="primary"):
            needs = [
                (p, p["count"] - len(st.session_state.results.get(p["id"], [])))
                for p in st.session_state.prizes
            ]
            needs = [(p, n) for p, n in needs if n > 0]
            if not needs:
                st.info("所有獎項都已開獎。")
            else:
                total_needed = sum(n for _, n in needs)
                if not st.session_state.allow_repeat_win and total_needed > remaining:
                    st.error(
                        f"所需總名額（{total_needed}）超過剩餘池人數（{remaining}），"
                        "請檢查獎項名額，或開啟「允許一人重複中獎」。"
                    )
                elif st.session_state.allow_repeat_win and any(
                    available_people(p["id"]) < n for p, n in needs
                ):
                    st.error("有獎項的名額超過可抽人數，請檢查獎項名額。")
                else:
                    placeholder = st.empty()
                    for p, n in needs:
                        animate_draw(placeholder, p["name"], n, duration=0.8)
                        draw_winners(p["id"], n)
                    placeholder.empty()
                    st.session_state.celebrate = True
                    st.session_state.flash = "已完成所有獎項的批次開獎！"
                    st.rerun()

    st.divider()

    # ---------------- 得獎結果展示 + 單筆補抽 ----------------
    st.subheader("🏆 開獎結果")
    any_result = False
    for prize in st.session_state.prizes:
        winners = st.session_state.results.get(prize["id"], [])
        if not winners:
            continue
        any_result = True
        with st.expander(f"🏅 {prize['name']}（{len(winners)}/{prize['count']}）", expanded=True):
            for i, w in enumerate(winners):
                wc1, wc2, wc3, wc4 = st.columns([2, 3, 1.5, 1])
                wc1.markdown(winner_md(w["name"]))
                info = f"第 {w['seq']} 順位"
                note = (w.get("note") or "").replace("\n", " ").strip()
                if note:
                    info += f" · 「{md_escape(note[:40])}{'…' if len(note) > 40 else ''}」"
                wc2.caption(info)
                wc3.caption(w["time"])
                if wc4.button("🔁 補抽", key=f"redraw_{prize['id']}_{i}"):
                    redraw_single(prize["id"], i)
                    st.rerun()
    if any_result:
        st.caption("🔁 補抽：原得主視為缺席／不符資格並移出抽獎池，只替換該位得主，不影響其他得獎者。")
    else:
        st.caption("尚無開獎紀錄。")


# ------------------------------------------------------------------
# 區塊 4：匯出結果
# ------------------------------------------------------------------
st.header("4️⃣ 匯出結果")

if st.session_state.results and any(len(v) > 0 for v in st.session_state.results.values()):
    csv_bytes = export_csv_bytes()
    st.download_button(
        "⬇️ 下載得獎名單 CSV（UTF-8-SIG）",
        data=csv_bytes,
        file_name=f"抽獎結果_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv",
        type="primary",
    )
else:
    st.caption("尚無開獎結果可供匯出。")
