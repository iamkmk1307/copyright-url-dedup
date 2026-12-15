import os
import re
import sys
import json
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from urllib.parse import urlparse, urlsplit, parse_qsl, urlencode
import pandas as pd


APP_TITLE = "저작권 URL 중복검사기 v2.0 (기준DB 슬림 누적 포함)"

# =========================================================
# 1. SNS / 메신저 / 공유 플랫폼 도메인 설정 (경로 포함 전체 URL 비교)
# =========================================================
PATH_BASED_DOMAINS = {
    # 메신저 / 커뮤니티 / 텔레그램
    "t.me",
    "telegram.me",
    "telegram.dog",
    "telegra.ph",
    "discord.gg",
    "discord.com",
    "discordapp.com",
    "open.kakao.com",
    "pf.kakao.com",
    "line.me",
    "band.us",

    # 주요 SNS / 동영상 플랫폼
    "x.com",
    "twitter.com",
    "twimg.com",
    "instagram.com",
    "instagr.am",
    "facebook.com",
    "fb.com",
    "fb.me",
    "threads.net",
    "threads.com",
    "tiktok.com",
    "youtube.com",
    "youtu.be",
    "tumblr.com",
    "reddit.com",
    "vk.com",
    "weibo.com",
    "pinterest.com",
    "pinterest.co.kr",
    "pinterest.co.uk",
    "pin.it",
    "twitch.tv",
    "dailymotion.com",
    "vimeo.com",

    # 링크 모음 / 문서·블로그·공유 플랫폼
    "linktr.ee",
    "linktree.com",
    "link.inpock.co.kr",
    "litt.ly",
    "bio.link",
    "beacons.ai",
    "allmylinks.com",
    "medium.com",
    "wattpad.com",
    "write.as",
    "share.google",
    "cafe.naver.com",
    "blog.naver.com",
    "cafe.daum.net",
    "sites.google.com",
    "drive.google.com",
    "docs.google.com",
    "pastebin.com",
    "github.com",

    # 단축 URL
    "bit.ly",
    "tinyurl.com",
    "goo.gl",
    "is.gd",
    "rb.gy",
    "shorturl.at",
    "han.gl",
    "me2.do",
    "vo.la",
    "url.kr",
}

SNS_HOST_ALIASES = {
    "twitter.com": "x.com",
    "mobile.twitter.com": "x.com",
    "mobile.x.com": "x.com",
    "m.facebook.com": "facebook.com",
    "mobile.facebook.com": "facebook.com",
    "m.youtube.com": "youtube.com",
    "m.instagram.com": "instagram.com",
    "telegram.me": "t.me",
    "telegram.dog": "t.me",
}

TRACKING_QUERY_PARAMS = {
    "fbclid", "gclid", "yclid", "dclid", "msclkid",
    "mc_cid", "mc_eid", "igsh", "igshid", "img_index",
    "si", "feature", "pp", "app", "s", "t",
    "ref", "ref_src", "ref_url",
    "is_from_webapp", "sender_device", "sender_web_id",
    "mibextid", "rdid", "share_url", "hl", "locale", "lang",
}

# 일반 사이트에서 통도메인 차단과 동일하게 취급할 단순 첫 화면 경로
LANDING_PATHS = {
    "", "m", "home", "home.php", "home.html", "home.htm",
    "main", "main.php", "main.html", "main.htm",
    "index", "index.php", "index.html", "index.htm",
    "ko", "kr", "en",
}

DOMAIN_RE = re.compile(
    r"^(?:https?://)?(?:www\.)?[a-z0-9-]+(?:\.[a-z0-9-]+)+(?:[:/?#].*)?$",
    re.IGNORECASE,
)
NUMERIC_ID_RE = re.compile(r"^\d{5,12}(?:\.0)?$")
RIGHTSHOLDER_KW_RE = re.compile(r"0?3\s*권리자", re.IGNORECASE)
LINK06_KW_RE = re.compile(r"0?6\s*링크", re.IGNORECASE)


# =========================================================
# 2. 설정 파일 관리
# =========================================================
def get_config_file():
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, "settings_url_dedup.json")


CONFIG_FILE = get_config_file()


def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_config(config):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


# =========================================================
# 3. URL / 날짜 / 열 파싱 유틸
# =========================================================
def normalize_col_name(col):
    return str(col).replace(" ", "").replace("\n", "").replace("\r", "").lower()


def clean_id(val):
    if pd.isna(val):
        return ""
    val_str = str(val).strip()
    if val_str.endswith(".0"):
        val_str = val_str[:-2]
    return val_str


def parse_date(value):
    if pd.isna(value):
        return pd.NaT
    if isinstance(value, pd.Timestamp):
        return value
    text = str(value).strip()
    match = re.search(r"(\d{4}[-./]\d{1,2}[-./]\d{1,2})", text)
    if match:
        date_text = match.group(1).replace(".", "-").replace("/", "-")
        return pd.to_datetime(date_text, errors="coerce")
    return pd.to_datetime(value, errors="coerce")


def format_date_str(value):
    dt = parse_date(value)
    if pd.isna(dt):
        return ""
    return dt.strftime("%Y-%m-%d")


def extract_domain(url):
    if pd.isna(url):
        return ""
    text = str(url).strip()
    if not text:
        return ""
    if not re.match(r"(?i)^https?://", text):
        text = "http://" + text
    try:
        parsed = urlparse(text)
        netloc = parsed.netloc.lower().strip()
        if netloc.startswith("www."):
            netloc = netloc[4:]
        return netloc.split(":")[0]
    except Exception:
        return ""


def is_path_based_domain(domain):
    if not domain:
        return False
    domain = domain.lower().strip(".")
    if domain.startswith("pinterest.") or ".pinterest." in domain:
        return True
    for base in PATH_BASED_DOMAINS:
        if domain == base or domain.endswith("." + base):
            return True
    return False


def normalize_full_url(url):
    """
    SNS·메신저·공유 플랫폼 비교용 전체 URL 정규화
    - 프로토콜, www., 포트, 끝 슬래시 제거
    - twitter.com -> x.com, telegram.me -> t.me 등 별칭 통일
    - t.me/s/채널 -> t.me/채널 (텔레그램은 대소문자 통일)
    - 추적 쿼리 파라미터(utm_*, fbclid, igsh, si 등) 제거
    """
    if pd.isna(url):
        return ""
    text = str(url).strip()
    if not text:
        return ""
    if not re.match(r"(?i)^https?://", text):
        text = "http://" + text
    try:
        parts = urlsplit(text)
    except Exception:
        return text

    host = (parts.netloc or "").lower().strip()
    if host.startswith("www."):
        host = host[4:]
    host = host.split(":")[0]
    host = SNS_HOST_ALIASES.get(host, host)
    if not host:
        return ""

    path = parts.path or ""
    if host == "t.me":
        if re.match(r"(?i)^/s/[^/]+", path):
            path = "/" + path[3:]
        path = path.lower()
    path = re.sub(r"/+$", "", path)

    clean_query = ""
    if parts.query:
        kept_params = []
        for key, val in parse_qsl(parts.query, keep_blank_values=True):
            key_lower = key.lower()
            if key_lower.startswith("utm_") or key_lower in TRACKING_QUERY_PARAMS:
                continue
            kept_params.append((key, val))
        if kept_params:
            clean_query = urlencode(kept_params, doseq=True)

    normalized = host + path
    if clean_query:
        normalized += "?" + clean_query
    if parts.fragment:
        normalized += "#" + parts.fragment
    return normalized


def get_dedup_key(url):
    """SNS·플랫폼 -> (전체 URL, 'url'), 일반 사이트 -> (도메인, 'domain')"""
    domain = extract_domain(url)
    if not domain:
        return "", ""
    if is_path_based_domain(domain):
        return normalize_full_url(url), "url"
    return domain, "domain"


def is_detail_subpath_url(url):
    """일반 사이트에 세부 게시물 경로(/bbs, ?id 등)가 붙었는지 판별"""
    domain = extract_domain(url)
    if not domain or is_path_based_domain(domain):
        return False
    text = str(url).strip()
    if not re.match(r"(?i)^https?://", text):
        text = "http://" + text
    try:
        parts = urlsplit(text)
    except Exception:
        return False
    path = (parts.path or "").strip("/").lower()
    query = (parts.query or "").strip()
    if query:
        return True
    if path and path not in LANDING_PATHS:
        return True
    return False


def detect_header_row(preview):
    exact_url_names = {"url", "접속url", "대상url", "현재url", "사이트주소", "웹주소", "링크", "도메인"}
    for r_idx in range(len(preview)):
        row_vals = [normalize_col_name(v) for v in preview.iloc[r_idx].tolist() if pd.notna(v)]
        if any(v in exact_url_names for v in row_vals):
            return r_idx, True
        if any("url" in v and "한글" not in v and len(v) <= 15 for v in row_vals):
            return r_idx, True
    return 0, False


def is_url_like(val):
    if pd.isna(val):
        return False
    s = str(val).strip()
    if not s or " " in s or len(s) < 4:
        return False
    if s.startswith(("http://", "https://")):
        return True
    if DOMAIN_RE.match(s):
        host = s.split("/")[0].split(":")[0]
        tld = host.rsplit(".", 1)[-1]
        return tld.isalpha() and 2 <= len(tld) <= 12
    return False


def is_id_like(val):
    if pd.isna(val):
        return False
    return bool(NUMERIC_ID_RE.match(str(val).strip()))


def infer_columns_by_content(df):
    """헤더가 없는 사무처 내보내기 파일에서 셀 패턴으로 URL/접수번호 열 자동 추론"""
    sample = df.head(100)
    total_rows = max(len(sample), 1)

    best_url_col, best_url_score = None, 0.0
    for col in df.columns:
        vals = sample[col].dropna()
        if len(vals) == 0:
            continue
        url_hits = sum(1 for v in vals if is_url_like(v))
        ratio = url_hits / len(vals)
        coverage = url_hits / total_rows
        score = ratio * 0.7 + coverage * 0.3
        if url_hits >= max(1, min(3, len(vals))) and ratio >= 0.6 and score > best_url_score:
            best_url_score = score
            best_url_col = col

    best_id_col, best_id_score = None, 0.0
    for idx, col in enumerate(df.columns):
        if col == best_url_col:
            continue
        vals = sample[col].dropna()
        if len(vals) == 0:
            continue
        id_hits = sum(1 for v in vals if is_id_like(v))
        ratio = id_hits / len(vals)
        coverage = id_hits / total_rows
        pos_bonus = 0.15 if idx == 0 else (0.05 if idx < 5 else 0.0)
        score = ratio * 0.4 + coverage * 0.6 + pos_bonus
        if id_hits >= 1 and ratio >= 0.8 and score > best_id_score:
            best_id_score = score
            best_id_col = col

    return best_url_col, best_id_col


def read_excel_auto(path, preferred_sheet=None):
    ext = os.path.splitext(path)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    xl = pd.ExcelFile(path, engine=engine)

    target_sheet = xl.sheet_names[0]
    header_row = 0
    found = False

    if preferred_sheet and preferred_sheet in xl.sheet_names:
        target_sheet = preferred_sheet
        preview = xl.parse(target_sheet, header=None, nrows=15)
        header_row, found = detect_header_row(preview)
    else:
        for s_name in xl.sheet_names:
            preview = xl.parse(s_name, header=None, nrows=15)
            h_idx, ok = detect_header_row(preview)
            if ok:
                target_sheet = s_name
                header_row = h_idx
                found = True
                break
        if not found:
            preview = xl.parse(target_sheet, header=None, nrows=15)

    if not found:
        df = xl.parse(target_sheet, header=None)
        return df, target_sheet, 0, False

    df = xl.parse(target_sheet, header=header_row)

    # 안건취합 등 2~3행 병합 헤더 보정
    if header_row + 1 < len(preview):
        next_row = preview.iloc[header_row + 1]
        unnamed_count = sum(1 for c in df.columns if str(c).startswith("Unnamed:"))
        next_strs = [normalize_col_name(v) for v in next_row.tolist() if pd.notna(v)]
        sub_keywords = ("시정여부", "조치사항", "접수번호", "등록번호", "url", "사이트명")
        if unnamed_count > 0 and any(any(k in s for k in sub_keywords) for s in next_strs):
            new_cols = []
            for idx, col in enumerate(df.columns):
                if str(col).startswith("Unnamed:") and idx < len(next_row) and pd.notna(next_row.iloc[idx]):
                    new_cols.append(str(next_row.iloc[idx]).strip())
                else:
                    new_cols.append(str(col).strip())
            df.columns = new_cols
            df = df.iloc[1:].reset_index(drop=True)

    return df, target_sheet, header_row + 1, True


def find_url_col(df):
    exact_targets = ["url", "접속url", "대상url", "현재url", "사이트주소", "웹주소", "링크", "도메인"]
    for t in exact_targets:
        for col in df.columns:
            if normalize_col_name(col) == t:
                return col
    for t in ["url", "주소", "링크", "도메인"]:
        for col in df.columns:
            cleaned = normalize_col_name(col)
            if "한글" in cleaned:
                continue
            if t in cleaned:
                return col
    return None


def find_id_col(df):
    candidates = []
    for kw in ["접수번호", "등록번호", "기존접수번호", "관리번호", "심의번호", "번호", "id"]:
        for col in df.columns:
            if kw in normalize_col_name(col) and col not in candidates:
                candidates.append(col)
    for col in candidates:
        if df[col].dropna().astype(str).str.strip().ne("").any():
            return col
    return candidates[0] if candidates else None


def find_col_by_keywords(df, keywords):
    for kw in keywords:
        for col in df.columns:
            if kw in normalize_col_name(col):
                return col
    return None


# =========================================================
# 4. 기준 DB 슬림화 및 누적 관리 로직
# =========================================================
def extract_filtered_db_rows(
    src_path,
    exclude_03=True,
    exclude_subpath=True,
    exclude_06=False,
):
    df, _, _, has_hdr = read_excel_auto(src_path, preferred_sheet="차단목록")
    if not has_hdr:
        raise ValueError(
            f"헤더(접수번호, URL 등)가 없는 파일은 기준 DB로 누적할 수 없습니다.\n"
            f"파일: {os.path.basename(src_path)}"
        )

    url_col = find_url_col(df)
    id_col = find_id_col(df)
    date_col = find_col_by_keywords(df, ["결정일", "결정일자", "의결일자", "회의일자"])
    kw_col = find_col_by_keywords(df, ["키워드"])
    res_col = find_col_by_keywords(df, ["심의결과", "조치사항"])

    if url_col is None:
        raise ValueError(f"URL 열을 찾을 수 없습니다: {os.path.basename(src_path)}")

    stats = {
        "total": len(df),
        "kept": 0,
        "excluded_non_block": 0,
        "excluded_03": 0,
        "excluded_06": 0,
        "excluded_subpath": 0,
        "excluded_empty_url": 0,
        "subpath_samples": [],
    }

    records = []
    for _, row in df.iterrows():
        url_val = str(row[url_col]).strip() if pd.notna(row[url_col]) else ""
        if not url_val:
            stats["excluded_empty_url"] += 1
            continue

        # 1) 심의결과/조치사항 필터 (열이 존재할 때만 접속차단 건만 통과)
        if res_col is not None:
            res_val = str(row[res_col]).strip() if pd.notna(row[res_col]) else ""
            if res_val and "접속차단" not in res_val:
                stats["excluded_non_block"] += 1
                continue

        kw_val = str(row[kw_col]).strip() if (kw_col is not None and pd.notna(row[kw_col])) else ""

        # 2) 03권리자 자동 제외
        if exclude_03 and kw_val and RIGHTSHOLDER_KW_RE.search(kw_val):
            stats["excluded_03"] += 1
            continue

        # 3) 06링크 제외 (선택 옵션)
        if exclude_06 and kw_val and LINK06_KW_RE.search(kw_val):
            stats["excluded_06"] += 1
            continue

        # 4) 일반 사이트 세부 URL 2차 안전장치 (플랫폼 및 단순 랜딩 경로 제외)
        if exclude_subpath and is_detail_subpath_url(url_val):
            stats["excluded_subpath"] += 1
            if len(stats["subpath_samples"]) < 15:
                stats["subpath_samples"].append(f"{url_val} ({kw_val or '키워드없음'})")
            continue

        rid = clean_id(row[id_col]) if id_col is not None else ""
        date_str = format_date_str(row[date_col]) if date_col is not None else ""

        records.append({
            "접수번호": rid,
            "URL": url_val,
            "결정일": date_str,
            "키워드": kw_val,
        })

    stats["kept"] = len(records)
    return pd.DataFrame(records, columns=["접수번호", "URL", "결정일", "키워드"]), stats


def merge_and_save_slim_db(
    target_db_path,
    source_paths,
    exclude_03=True,
    exclude_subpath=True,
    exclude_06=False,
    include_existing=True,
):
    frames = []
    existing_count = 0

    if include_existing and os.path.exists(target_db_path):
        df_existing, _ = extract_filtered_db_rows(
            target_db_path,
            exclude_03=exclude_03,
            exclude_subpath=exclude_subpath,
            exclude_06=exclude_06,
        )
        existing_count = len(df_existing)
        frames.append(df_existing)

    agg_stats = {
        "input_total": 0,
        "input_kept": 0,
        "excluded_non_block": 0,
        "excluded_03": 0,
        "excluded_06": 0,
        "excluded_subpath": 0,
        "excluded_empty_url": 0,
        "subpath_samples": [],
    }

    for sp in source_paths:
        df_new, st = extract_filtered_db_rows(
            sp,
            exclude_03=exclude_03,
            exclude_subpath=exclude_subpath,
            exclude_06=exclude_06,
        )
        frames.append(df_new)
        agg_stats["input_total"] += st["total"]
        agg_stats["input_kept"] += st["kept"]
        agg_stats["excluded_non_block"] += st["excluded_non_block"]
        agg_stats["excluded_03"] += st["excluded_03"]
        agg_stats["excluded_06"] += st["excluded_06"]
        agg_stats["excluded_subpath"] += st["excluded_subpath"]
        agg_stats["excluded_empty_url"] += st["excluded_empty_url"]
        for sample in st["subpath_samples"]:
            if len(agg_stats["subpath_samples"]) < 15:
                agg_stats["subpath_samples"].append(sample)

    if frames:
        combined = pd.concat(frames, ignore_index=True)
    else:
        combined = pd.DataFrame(columns=["접수번호", "URL", "결정일", "키워드"])

    before_dedup = len(combined)

    combined["_dt"] = pd.to_datetime(combined["결정일"], errors="coerce")
    combined["_has_kw"] = combined["키워드"].astype(str).str.strip().ne("").astype(int)
    combined["_row_key"] = combined.apply(
        lambda r: f"ID:{r['접수번호']}"
        if str(r["접수번호"]).strip()
        else f"URL:{r['URL']}|{r['결정일']}",
        axis=1,
    )
    combined = combined.sort_values(
        by=["_dt", "_has_kw"],
        ascending=[False, False],
        na_position="last",
    )
    combined = combined.drop_duplicates(subset=["_row_key"], keep="first")
    combined = combined[["접수번호", "URL", "결정일", "키워드"]].reset_index(drop=True)

    dedup_removed = before_dedup - len(combined)

    backup_path = ""
    if os.path.exists(target_db_path):
        base, ext = os.path.splitext(target_db_path)
        backup_path = f"{base}_직전백업{ext}"
        try:
            shutil.copy2(target_db_path, backup_path)
        except Exception:
            backup_path = ""

    try:
        with pd.ExcelWriter(target_db_path, engine="openpyxl") as writer:
            combined.to_excel(writer, index=False, sheet_name="차단목록")
            ws = writer.sheets["차단목록"]
            ws.column_dimensions["A"].width = 16
            ws.column_dimensions["B"].width = 45
            ws.column_dimensions["C"].width = 14
            ws.column_dimensions["D"].width = 28
    except PermissionError:
        raise PermissionError(
            "기준 DB 파일을 저장할 수 없습니다.\n"
            "엑셀에서 기준 DB 파일이 열려 있다면 닫은 뒤 다시 시도해주세요.\n\n"
            f"경로: {target_db_path}"
        )

    file_size_mb = os.path.getsize(target_db_path) / (1024 * 1024)
    agg_stats["existing_count"] = existing_count
    agg_stats["final_count"] = len(combined)
    agg_stats["net_added"] = len(combined) - existing_count
    agg_stats["dedup_removed"] = dedup_removed
    agg_stats["backup_path"] = backup_path
    agg_stats["file_size_mb"] = file_size_mb
    return agg_stats


# =========================================================
# 5. URL 중복검사 메인 로직
# =========================================================
def run_dedup_process(daily_path, block_path):
    df_block, block_sheet, _, block_has_hdr = read_excel_auto(
        block_path, preferred_sheet="차단목록"
    )
    df_daily, daily_sheet, _, daily_has_hdr = read_excel_auto(daily_path)

    if block_has_hdr:
        block_url_col = find_url_col(df_block)
        block_id_col = find_id_col(df_block)
        block_date_col = find_col_by_keywords(df_block, ["결정일", "결정일자", "의결일자", "회의일자"])
    else:
        block_url_col, block_id_col = infer_columns_by_content(df_block)
        block_date_col = None

    if daily_has_hdr:
        daily_url_col = find_url_col(df_daily)
        daily_id_col = find_id_col(df_daily)
    else:
        daily_url_col, daily_id_col = infer_columns_by_content(df_daily)

    if block_url_col is None:
        raise ValueError(
            f"[기준 DB 파일]에서 URL 열을 찾을 수 없습니다.\n"
            f"- 시트: {block_sheet} (헤더 {'있음' if block_has_hdr else '없음'})"
        )
    if daily_url_col is None:
        raise ValueError(
            f"[검사할 일일 파일]에서 URL 열을 찾을 수 없습니다.\n"
            f"- 시트: {daily_sheet} (헤더 {'있음' if daily_has_hdr else '없음'})"
        )
    if daily_id_col is None:
        raise ValueError(
            f"[검사할 일일 파일]에서 접수번호(또는 등록번호) 열을 찾을 수 없습니다.\n"
            f"- 시트: {daily_sheet}"
        )

    block_pairs = df_block[block_url_col].apply(get_dedup_key)
    df_block["_dedup_key"] = [k for k, _ in block_pairs]
    df_block["_dedup_mode"] = [m for _, m in block_pairs]

    df_block_valid = df_block[df_block["_dedup_key"] != ""].copy()

    if block_date_col is not None:
        df_block_valid["_sort_dt"] = df_block_valid[block_date_col].apply(parse_date)
        df_block_valid = df_block_valid.sort_values(
            by="_sort_dt", ascending=False, na_position="last"
        )

    mapping_dict = {}
    for _, row in df_block_valid.iterrows():
        lookup_key = (row["_dedup_mode"], row["_dedup_key"])
        if lookup_key in mapping_dict:
            continue

        bid = clean_id(row[block_id_col]) if block_id_col is not None else ""
        bid = bid if bid else "번호없음"
        b_url = str(row[block_url_col]).strip() if pd.notna(row[block_url_col]) else "URL없음"

        if block_date_col is not None and pd.notna(row.get("_sort_dt")):
            b_date = row["_sort_dt"].strftime("%Y-%m-%d")
            mapping_dict[lookup_key] = f"[{b_date} / 접수번호 {bid} / {b_url}]"
        else:
            mapping_dict[lookup_key] = f"[{b_url} / 접수번호 {bid}]"

    dup_ids = []
    excel_data = []

    for _, row in df_daily.iterrows():
        d_url = str(row[daily_url_col]).strip() if pd.notna(row[daily_url_col]) else ""
        key, mode = get_dedup_key(d_url)
        lookup_key = (mode, key)
        if key and lookup_key in mapping_dict:
            val_str = clean_id(row[daily_id_col])
            if val_str:
                dup_ids.append(val_str)
            excel_data.append({
                "중복된 번호": val_str if val_str else "(번호없음)",
                "일일파일 URL": d_url,
                "비교방식": "플랫폼 전체URL" if mode == "url" else "도메인",
                "기준파일 중복정보": mapping_dict[lookup_key],
            })

    dup_ids = list(dict.fromkeys(dup_ids))

    df_out = pd.DataFrame(
        excel_data,
        columns=["중복된 번호", "일일파일 URL", "비교방식", "기준파일 중복정보"],
    )

    dir_name = os.path.dirname(os.path.abspath(daily_path))
    base_name = os.path.splitext(os.path.basename(daily_path))[0]
    out_path = os.path.join(dir_name, f"{base_name}_중복검사완료.xlsx")

    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df_out.to_excel(writer, index=False, sheet_name="중복결과")
            ws = writer.sheets["중복결과"]
            ws.column_dimensions["A"].width = 18
            ws.column_dimensions["B"].width = 42
            ws.column_dimensions["C"].width = 16
            ws.column_dimensions["D"].width = 65
    except PermissionError:
        raise PermissionError(
            "결과 파일을 저장할 수 없습니다.\n"
            "엑셀에서 열려 있는 결과 파일을 닫은 뒤 다시 실행해주세요.\n\n"
            f"경로: {out_path}"
        )

    return out_path, dup_ids, len(df_block_valid), len(df_daily)


# =========================================================
# 6. GUI
# =========================================================
class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("600x710")
        self.root.resizable(False, False)

        self.config = load_config()
        self.block_path = self.config.get("block_path", "")
        if self.block_path and not os.path.exists(self.block_path):
            self.block_path = ""
        self.daily_path = ""
        self.last_result_str = ""

        # --- [섹션 1] 기준 DB 선택 및 슬림 누적 관리 ---
        db_frame = tk.LabelFrame(
            root,
            text=" [1] 기준 DB 파일 (슬림 통합관리: 접수번호·URL·결정일·키워드) ",
            font=("맑은 고딕", 9, "bold"),
            padx=12,
            pady=8,
        )
        db_frame.pack(fill="x", padx=18, pady=(12, 8))

        self.lbl_block = tk.Label(
            db_frame,
            text=os.path.basename(self.block_path) if self.block_path else "기준 DB 파일을 선택하거나 새로 만드세요...",
            fg="blue" if self.block_path else "gray",
            anchor="w",
        )
        self.lbl_block.pack(fill="x", pady=(0, 6))

        btn_row = tk.Frame(db_frame)
        btn_row.pack(fill="x", pady=(0, 6))
        tk.Button(btn_row, text="기준 DB 선택", width=14, command=self.select_block).pack(side="left", padx=(0, 6))
        tk.Button(
            btn_row,
            text="심의결과 누적 추가 (+)",
            bg="#28A745",
            fg="white",
            font=("맑은 고딕", 9, "bold"),
            command=self.append_to_db,
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            btn_row,
            text="새 슬림 DB 처음 만들기",
            command=self.create_new_slim_db,
        ).pack(side="left")

        opt_frame = tk.Frame(db_frame)
        opt_frame.pack(fill="x", pady=(2, 0))
        self.var_ex_03 = tk.BooleanVar(value=True)
        self.var_ex_sub = tk.BooleanVar(value=True)
        self.var_ex_06 = tk.BooleanVar(value=False)

        tk.Checkbutton(
            opt_frame, text="03권리자 자동 제외", variable=self.var_ex_03
        ).pack(side="left", padx=(0, 10))
        tk.Checkbutton(
            opt_frame, text="일반 사이트 세부URL 제외(안전장치)", variable=self.var_ex_sub
        ).pack(side="left", padx=(0, 10))
        tk.Checkbutton(
            opt_frame, text="06링크 제외", variable=self.var_ex_06
        ).pack(side="left")

        # --- [섹션 2] 일일 검사 파일 선택 ---
        daily_frame = tk.LabelFrame(
            root,
            text=" [2] 검사할 일일 파일 (사무처 내보내기 / 모니터처리대기 / 안건취합) ",
            font=("맑은 고딕", 9, "bold"),
            padx=12,
            pady=8,
        )
        daily_frame.pack(fill="x", padx=18, pady=(4, 10))

        self.lbl_daily = tk.Label(
            daily_frame, text="검사할 엑셀 파일을 선택하세요...", fg="gray", anchor="w"
        )
        self.lbl_daily.pack(fill="x", pady=(0, 6))
        tk.Button(daily_frame, text="검사할 파일 선택", width=16, command=self.select_daily).pack(anchor="w")

        # --- 실행 버튼 ---
        tk.Button(
            root,
            text="중복 검사 시작하기",
            bg="#0078D7",
            fg="white",
            font=("맑은 고딕", 11, "bold"),
            height=2,
            command=self.process,
        ).pack(fill="x", padx=18, pady=(0, 6))

        tk.Label(
            root,
            text="※ SNS·메신저(t.me, telegra.ph, x.com, instagram, share.google 등): 경로 포함 전체 URL 비교 / 일반 사이트: 도메인 비교",
            fg="#555555",
            font=("맑은 고딕", 8),
            anchor="w",
        ).pack(fill="x", padx=20, pady=(0, 8))

        # --- 결과 영역 ---
        header_frame = tk.Frame(root)
        header_frame.pack(fill="x", padx=18, pady=(2, 2))
        tk.Label(
            header_frame,
            text="[실행 결과 / 중복 접수(등록)번호 (쉼표 구분)]",
            font=("맑은 고딕", 9, "bold"),
        ).pack(side="left")
        tk.Button(
            header_frame,
            text="중복 번호 전체 복사",
            command=self.copy_result,
        ).pack(side="right")

        self.result_text = scrolledtext.ScrolledText(
            root, height=13, width=72, font=("맑은 고딕", 10)
        )
        self.result_text.pack(padx=18, pady=(0, 14))
        self.result_text.insert(
            tk.END,
            "1) 최초 1회: [새 슬림 DB 처음 만들기]로 기존 차단/링크 파일을 1MB 통합 DB로 변환하세요.\n"
            "2) 매 소위 후: 전체 심의내역을 [심의결과 누적 추가 (+)]로 넣으면 접속차단만 남기고\n"
            "   03권리자·세부URL·중복 접수번호를 자동 제외한 뒤 직전백업과 함께 누적됩니다.\n"
            "3) 일상 검사: 검사할 파일(헤더 없는 사무처 내보내기 포함)을 선택해 검사하세요.",
        )

    def _set_block_path(self, path):
        self.block_path = path
        self.lbl_block.config(text=os.path.basename(path), fg="blue")
        self.config["block_path"] = path
        save_config(self.config)

    def select_block(self):
        file = filedialog.askopenfilename(
            title="기준 DB 파일 선택",
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
        )
        if file:
            self._set_block_path(file)

    def select_daily(self):
        file = filedialog.askopenfilename(
            title="검사할 일일 파일 선택",
            filetypes=[("Excel Files", "*.xlsx *.xls *.xlsm")],
        )
        if file:
            self.daily_path = file
            self.lbl_daily.config(text=os.path.basename(file), fg="black")

    def _show_db_report(self, title, target_path, st):
        lines = [
            f"=== {title} 완료 ===",
            f"저장 위치: {target_path}",
            f"파일 용량: {st['file_size_mb']:.2f} MB",
            "",
            f"- 기존 기준 DB: {st['existing_count']:,}건",
            f"- 입력 파일 전체: {st['input_total']:,}건",
            f"  · 비차단(삭제·이용해지 등) 제외: {st['excluded_non_block']:,}건",
            f"  · 03권리자 제외: {st['excluded_03']:,}건",
            f"  · 06링크 제외: {st['excluded_06']:,}건",
            f"  · 일반 사이트 세부URL 제외: {st['excluded_subpath']:,}건",
            f"  · 접수번호 중복 정리: {st['dedup_removed']:,}건",
            f"- 최종 기준 DB 총 건수: {st['final_count']:,}건 (순증 {st['net_added']:+,}건)",
        ]
        if st["backup_path"]:
            lines.append(f"- 직전 백업본: {os.path.basename(st['backup_path'])}")
        if st["subpath_samples"]:
            lines.append("\n[세부URL 2차 안전장치로 제외된 예시 (최대 15건)]")
            for s in st["subpath_samples"]:
                lines.append(f"  · {s}")

        self.result_text.delete(1.0, tk.END)
        self.result_text.insert(tk.END, "\n".join(lines))

    def create_new_slim_db(self):
        src_files = filedialog.askopenfilenames(
            title="통합할 기존 차단/링크 엑셀 파일 선택 (여러 개 선택 가능)",
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
        )
        if not src_files:
            return

        initial_dir = os.path.dirname(src_files[0])
        target_path = filedialog.asksaveasfilename(
            title="새 슬림 기준 DB 저장 위치",
            initialdir=initial_dir,
            initialfile="저작권_차단기준DB.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if not target_path:
            return

        try:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, "슬림 기준 DB를 생성 중입니다. 잠시만 기다려주세요...")
            self.root.update()

            st = merge_and_save_slim_db(
                target_db_path=target_path,
                source_paths=list(src_files),
                exclude_03=self.var_ex_03.get(),
                exclude_subpath=self.var_ex_sub.get(),
                exclude_06=self.var_ex_06.get(),
                include_existing=False,
            )
            self._set_block_path(target_path)
            self._show_db_report("새 슬림 기준 DB 생성", target_path, st)
            messagebox.showinfo(
                "생성 완료",
                f"슬림 기준 DB가 생성되어 자동 지정되었습니다.\n\n"
                f"- 최종 건수: {st['final_count']:,}건 ({st['file_size_mb']:.2f} MB)\n"
                f"- 03권리자 제외: {st['excluded_03']:,}건 / 세부URL 제외: {st['excluded_subpath']:,}건\n"
                f"- 중복 접수번호 정리: {st['dedup_removed']:,}건",
            )
        except Exception as e:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"오류 발생:\n{str(e)}")
            messagebox.showerror("오류 발생", f"DB 생성 중 오류가 발생했습니다:\n{str(e)}")

    def append_to_db(self):
        if not self.block_path or not os.path.exists(self.block_path):
            messagebox.showwarning(
                "안내",
                "먼저 기준 DB 파일을 선택하거나 [새 슬림 DB 처음 만들기]로 DB를 만들어주세요.",
            )
            return

        if not self.block_path.lower().endswith(".xlsx"):
            messagebox.showwarning(
                "안내",
                "기존 파일이 .xlsm 또는 .xls 형식입니다.\n"
                "먼저 [새 슬림 DB 처음 만들기]로 .xlsx 슬림 기준 DB를 만든 뒤 누적 추가 기능을 사용해주세요.",
            )
            return

        src_files = filedialog.askopenfilenames(
            title="누적 추가할 심의완료 내보내기 파일 선택 (여러 개 선택 가능)",
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
        )
        if not src_files:
            return

        try:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, "심의결과를 필터링하여 기준 DB에 누적 중입니다...")
            self.root.update()

            st = merge_and_save_slim_db(
                target_db_path=self.block_path,
                source_paths=list(src_files),
                exclude_03=self.var_ex_03.get(),
                exclude_subpath=self.var_ex_sub.get(),
                exclude_06=self.var_ex_06.get(),
                include_existing=True,
            )
            self._show_db_report("심의결과 기준 DB 누적", self.block_path, st)
            messagebox.showinfo(
                "누적 완료",
                f"기준 DB 업데이트가 완료되었습니다.\n\n"
                f"- 순증: {st['net_added']:+,}건 → 최종 {st['final_count']:,}건 ({st['file_size_mb']:.2f} MB)\n"
                f"- 비차단 제외: {st['excluded_non_block']:,}건 / 03권리자 제외: {st['excluded_03']:,}건\n"
                f"- 세부URL 제외: {st['excluded_subpath']:,}건 / 중복 정리: {st['dedup_removed']:,}건",
            )
        except Exception as e:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"오류 발생:\n{str(e)}")
            messagebox.showerror("오류 발생", f"누적 작업 중 오류가 발생했습니다:\n{str(e)}")

    def copy_result(self):
        if not self.last_result_str:
            messagebox.showinfo("안내", "복사할 중복 번호가 없습니다.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.last_result_str)
        messagebox.showinfo("복사 완료", "중복 번호가 클립보드에 복사되었습니다.")

    def process(self):
        if not self.block_path or not self.daily_path:
            messagebox.showwarning("경고", "기준 DB 파일과 검사할 파일을 모두 선택해주세요.")
            return

        self.last_result_str = ""
        try:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, "중복 검사 중입니다. 잠시만 기다려주세요...")
            self.root.update()

            out_file, dup_ids, block_cnt, daily_cnt = run_dedup_process(
                self.daily_path, self.block_path
            )

            self.result_text.delete(1.0, tk.END)
            if dup_ids:
                result_str = ",".join(dup_ids)
                self.last_result_str = result_str
                self.result_text.insert(tk.END, result_str)
                messagebox.showinfo(
                    "완료",
                    f"기준 {block_cnt:,}건 대비 검사 {daily_cnt:,}건 중\n"
                    f"총 {len(dup_ids)}건의 중복이 발견되었습니다.\n\n"
                    f"- [중복 번호 전체 복사]로 시스템에 바로 검색하세요.\n"
                    f"- 상세 비교 파일: {os.path.basename(out_file)}",
                )
            else:
                self.result_text.insert(tk.END, "중복된 번호가 없습니다.")
                messagebox.showinfo(
                    "완료",
                    f"기준 {block_cnt:,}건 대비 검사 {daily_cnt:,}건 검사 결과,\n중복건이 없습니다.",
                )
        except Exception as e:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"오류 발생:\n{str(e)}")
            messagebox.showerror("오류 발생", f"작업 중 오류가 발생했습니다:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
