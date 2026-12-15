import os
import re
import sys
import json
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from urllib.parse import urlparse
import pandas as pd


APP_TITLE = "저작권 URL 중복검사기 v1.5 (단독 실행판)"

DOMAIN_RE = re.compile(
    r"^(?:https?://)?(?:www\.)?[a-z0-9-]+(?:\.[a-z0-9-]+)+(?:[:/?#].*)?$",
    re.IGNORECASE,
)
NUMERIC_ID_RE = re.compile(r"^\d{5,12}(?:\.0)?$")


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


def normalize_col_name(col):
    return str(col).replace(" ", "").replace("\n", "").replace("\r", "").lower()


def extract_domain(url):
    """http://, www., 하위 경로를 제거하고 순수 최상위 도메인만 추출"""
    if pd.isna(url):
        return ""
    url = str(url).strip()
    if not url:
        return ""
    if not url.startswith(("http://", "https://")):
        url = "http://" + url
    try:
        parsed = urlparse(url)
        netloc = parsed.netloc.lower()
        if netloc.startswith("www."):
            netloc = netloc[4:]
        return netloc.split(":")[0]
    except Exception:
        return ""


def clean_id(val):
    if pd.isna(val):
        return ""
    val_str = str(val).strip()
    if val_str.endswith(".0"):
        val_str = val_str[:-2]
    return val_str


def detect_header_row(preview):
    """상위 15행 안에서 URL 열 이름이 들어있는 헤더 행을 자동 탐색"""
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
    """헤더 행이 없는 파일에서 셀 값 패턴으로 URL 열과 접수(등록)번호 열을 자동 추론"""
    sample = df.head(100)
    total_rows = max(len(sample), 1)

    best_url_col = None
    best_url_score = 0.0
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

    best_id_col = None
    best_id_score = 0.0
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
    """시트와 헤더 유무를 자동 판별해 읽기 (헤더 없는 파일은 1행부터 전부 데이터로 읽음)"""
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

    # 안건취합처럼 2~3행이 병합된 2줄 헤더 보정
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
    partial_targets = ["url", "주소", "링크", "도메인"]
    for t in partial_targets:
        for col in df.columns:
            cleaned = normalize_col_name(col)
            if "한글" in cleaned:
                continue
            if t in cleaned:
                return col
    return None


def find_id_col(df):
    candidates = []
    priority_keywords = ["접수번호", "등록번호", "기존접수번호", "관리번호", "심의번호", "번호", "id"]
    for kw in priority_keywords:
        for col in df.columns:
            cleaned = normalize_col_name(col)
            if kw in cleaned and col not in candidates:
                candidates.append(col)

    for col in candidates:
        if df[col].dropna().astype(str).str.strip().ne("").any():
            return col
    return candidates[0] if candidates else None


def find_date_col(df):
    for kw in ["결정일", "결정일자", "의결일자", "회의일자"]:
        for col in df.columns:
            if kw in normalize_col_name(col):
                return col
    return None


def run_process(daily_path, block_path):
    df_block, block_sheet, block_hrow, block_has_hdr = read_excel_auto(
        block_path, preferred_sheet="차단목록"
    )
    df_daily, daily_sheet, daily_hrow, daily_has_hdr = read_excel_auto(daily_path)

    if block_has_hdr:
        block_url_col = find_url_col(df_block)
        block_id_col = find_id_col(df_block)
        block_date_col = find_date_col(df_block)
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
            f"[기준 파일]에서 URL 열을 찾을 수 없습니다.\n"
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

    df_block["검사용_도메인"] = df_block[block_url_col].apply(extract_domain)
    df_daily["검사용_도메인"] = df_daily[daily_url_col].apply(extract_domain)

    df_block_valid = df_block[df_block["검사용_도메인"] != ""].copy()

    if block_date_col is not None:
        df_block_valid["_정렬결정일"] = pd.to_datetime(
            df_block_valid[block_date_col], errors="coerce"
        )
        df_block_valid = df_block_valid.sort_values(by="_정렬결정일", ascending=False)

    mapping_dict = {}
    for _, row in df_block_valid.iterrows():
        dom = row["검사용_도메인"]
        if dom in mapping_dict:
            continue

        bid = clean_id(row[block_id_col]) if block_id_col is not None else ""
        bid = bid if bid else "번호없음"
        b_url = str(row[block_url_col]).strip() if pd.notna(row[block_url_col]) else "URL없음"

        if block_date_col is not None and pd.notna(row.get("_정렬결정일")):
            b_date = row["_정렬결정일"].strftime("%Y-%m-%d")
            mapping_dict[dom] = f"[{b_date} / 접수번호 {bid} / {b_url}]"
        else:
            mapping_dict[dom] = f"[{b_url} / 접수번호 {bid}]"

    dup_ids = []
    excel_data = []

    for _, row in df_daily.iterrows():
        dom = row["검사용_도메인"]
        if dom and dom in mapping_dict:
            val_str = clean_id(row[daily_id_col])
            d_url = str(row[daily_url_col]).strip() if pd.notna(row[daily_url_col]) else ""
            if val_str:
                dup_ids.append(val_str)
            excel_data.append({
                "중복된 번호": val_str if val_str else "(번호없음)",
                "일일파일 URL": d_url,
                "기준파일 중복정보": mapping_dict[dom],
            })

    df_out = pd.DataFrame(excel_data, columns=["중복된 번호", "일일파일 URL", "기준파일 중복정보"])

    dir_name = os.path.dirname(os.path.abspath(daily_path))
    base_name = os.path.splitext(os.path.basename(daily_path))[0]
    out_path = os.path.join(dir_name, f"{base_name}_중복검사완료.xlsx")

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, index=False, sheet_name="중복결과")
        ws = writer.sheets["중복결과"]
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 40
        ws.column_dimensions["C"].width = 65

    return out_path, dup_ids, len(df_block_valid), len(df_daily)


class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("540x540")
        self.root.resizable(False, False)

        self.config = load_config()
        self.block_path = self.config.get("block_path", "")
        if self.block_path and not os.path.exists(self.block_path):
            self.block_path = ""
        self.daily_path = ""
        self.last_result_str = ""

        # [1] 기준 파일
        tk.Label(
            root,
            text="[1] 기준 파일: 02대체(접속차단)전체 또는 중복검사(저작권).xlsm",
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", padx=20, pady=(15, 2))
        self.lbl_block = tk.Label(
            root,
            text=os.path.basename(self.block_path) if self.block_path else "파일을 선택하세요...",
            fg="blue" if self.block_path else "gray",
            anchor="w",
        )
        self.lbl_block.pack(fill="x", padx=20)
        tk.Button(root, text="기준 파일 선택", command=self.select_block).pack(
            anchor="w", padx=20, pady=(2, 10)
        )

        # [2] 일일 파일
        tk.Label(
            root,
            text="[2] 검사할 파일: 사무처 내보내기 / 모니터처리대기 / 안건취합 (.xlsx / .xls)",
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", padx=20, pady=(5, 2))
        self.lbl_daily = tk.Label(root, text="파일을 선택하세요...", fg="gray", anchor="w")
        self.lbl_daily.pack(fill="x", padx=20)
        tk.Button(root, text="검사할 파일 선택", command=self.select_daily).pack(
            anchor="w", padx=20, pady=(2, 15)
        )

        # 실행 버튼
        tk.Button(
            root,
            text="중복 검사 시작하기",
            bg="#0078D7",
            fg="white",
            font=("맑은 고딕", 11, "bold"),
            height=2,
            command=self.process,
        ).pack(fill="x", padx=20)

        # 결과 영역
        header_frame = tk.Frame(root)
        header_frame.pack(fill="x", padx=20, pady=(15, 2))
        tk.Label(
            header_frame,
            text="[중복된 접수(등록)번호 결과 (쉼표 구분)]",
            font=("맑은 고딕", 9, "bold"),
        ).pack(side="left")
        tk.Button(
            header_frame,
            text="번호 전체 복사",
            command=self.copy_result,
        ).pack(side="right")

        self.result_text = scrolledtext.ScrolledText(
            root, height=7, width=64, font=("맑은 고딕", 10)
        )
        self.result_text.pack(padx=20, pady=(0, 12))
        self.result_text.insert(
            tk.END,
            "기준 파일은 한 번 선택하면 자동 기억됩니다.\n"
            "헤더(1행 제목)가 없는 사무처 내보내기 파일도 자동 인식합니다.\n"
            "검사할 파일을 고르고 [중복 검사 시작하기]를 누르세요.",
        )

    def select_block(self):
        file = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")]
        )
        if file:
            self.block_path = file
            self.lbl_block.config(text=os.path.basename(file), fg="blue")
            self.config["block_path"] = file
            save_config(self.config)

    def select_daily(self):
        file = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls *.xlsm")]
        )
        if file:
            self.daily_path = file
            self.lbl_daily.config(text=os.path.basename(file), fg="black")

    def copy_result(self):
        if not self.last_result_str:
            messagebox.showinfo("안내", "복사할 중복 번호가 없습니다.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.last_result_str)
        messagebox.showinfo("복사 완료", "중복 번호가 클립보드에 복사되었습니다.")

    def process(self):
        if not self.block_path or not self.daily_path:
            messagebox.showwarning("경고", "기준 파일과 검사할 파일을 모두 선택해주세요.")
            return

        self.last_result_str = ""
        try:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, "검사 중입니다. 잠시만 기다려주세요...")
            self.root.update()

            out_file, dup_ids, block_cnt, daily_cnt = run_process(self.daily_path, self.block_path)

            self.result_text.delete(1.0, tk.END)
            if dup_ids:
                result_str = ",".join(dup_ids)
                self.last_result_str = result_str
                self.result_text.insert(tk.END, result_str)
                messagebox.showinfo(
                    "완료",
                    f"기준 {block_cnt:,}건 대비 검사 {daily_cnt:,}건 중\n"
                    f"총 {len(dup_ids)}건의 중복이 발견되었습니다.\n\n"
                    f"- [번호 전체 복사]로 시스템에 바로 검색하세요.\n"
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
            self.result_text.insert(tk.END, f"오류 발생: {str(e)}")
            messagebox.showerror("오류 발생", f"작업 중 오류가 발생했습니다:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
