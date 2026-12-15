import os
import sys
import json
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from urllib.parse import urlparse
import pandas as pd


APP_TITLE = "저작권 URL 중복검사기 v1.3 (단독 실행판)"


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


def read_excel_file(path, sheet_name=0):
    ext = os.path.splitext(path)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    return pd.read_excel(path, sheet_name=sheet_name, engine=engine)


def read_block_file(block_path):
    """'차단목록' 시트를 우선 읽고, 시트가 1개뿐인 분리 파일이면 첫 번째 시트를 읽음"""
    ext = os.path.splitext(block_path)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    xl = pd.ExcelFile(block_path, engine=engine)

    if "차단목록" in xl.sheet_names:
        return xl.parse("차단목록")
    if len(xl.sheet_names) == 1:
        return xl.parse(xl.sheet_names[0])

    raise ValueError(
        "기준 파일에서 '차단목록' 시트를 찾을 수 없습니다.\n"
        f"현재 시트 목록: {', '.join(xl.sheet_names)}"
    )


def find_col(df, keywords):
    for col in df.columns:
        cleaned = str(col).replace(" ", "").lower()
        if any(k.lower() in cleaned for k in keywords):
            return col
    return None


def run_process(daily_path, block_path):
    df_daily = read_excel_file(daily_path)
    df_block = read_block_file(block_path)

    daily_url_col = find_col(df_daily, ["URL", "주소", "링크"])
    daily_id_col = find_col(df_daily, ["접수번호", "관리번호", "번호", "ID"])
    block_url_col = find_col(df_block, ["URL", "주소", "링크"])
    block_id_col = find_col(df_block, ["접수번호", "기존접수번호", "관리번호", "번호"])

    if not daily_url_col or not block_url_col:
        raise ValueError("URL 열을 찾을 수 없습니다. 엑셀의 1행 열 이름을 확인해주세요.")
    if not daily_id_col:
        raise ValueError("사무처 내보내기 파일에서 접수번호 열을 찾을 수 없습니다.")

    df_daily["검사용_도메인"] = df_daily[daily_url_col].apply(extract_domain)
    df_block["검사용_도메인"] = df_block[block_url_col].apply(extract_domain)

    df_block_valid = df_block[df_block["검사용_도메인"] != ""].copy()

    # 기준 파일 매핑: 도메인 -> [기준 URL / 접수번호 xxx]
    mapping_dict = {}
    for _, row in df_block_valid.iterrows():
        dom = row["검사용_도메인"]
        bid = clean_id(row[block_id_col]) if block_id_col else ""
        bid = bid if bid else "접수번호없음"
        b_url = str(row[block_url_col]).strip() if pd.notna(row[block_url_col]) else "URL없음"

        if dom not in mapping_dict:
            mapping_dict[dom] = f"[{b_url} / 접수번호 {bid}]"

    dup_ids = []
    excel_data = []

    for _, row in df_daily.iterrows():
        dom = row["검사용_도메인"]
        if dom and dom in mapping_dict:
            val_str = clean_id(row[daily_id_col])
            if val_str:
                dup_ids.append(val_str)
                excel_data.append({
                    "중복된 접수번호": val_str,
                    "기준파일 중복정보": mapping_dict[dom],
                })

    df_out = pd.DataFrame(excel_data, columns=["중복된 접수번호", "기준파일 중복정보"])

    dir_name = os.path.dirname(os.path.abspath(daily_path))
    base_name = os.path.splitext(os.path.basename(daily_path))[0]
    out_path = os.path.join(dir_name, f"{base_name}_중복검사완료.xlsx")

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, index=False, sheet_name="중복결과")
        ws = writer.sheets["중복결과"]
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 70

    return out_path, dup_ids


class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("520x520")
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
            text="[1] 기준 파일: 중복검사(저작권).xlsm (차단목록 시트)",
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", padx=20, pady=(15, 2))
        self.lbl_block = tk.Label(
            root,
            text=os.path.basename(self.block_path) if self.block_path else "파일을 선택하세요...",
            fg="blue" if self.block_path else "gray",
            anchor="w",
        )
        self.lbl_block.pack(fill="x", padx=20)
        tk.Button(root, text="차단목록 파일 선택", command=self.select_block).pack(
            anchor="w", padx=20, pady=(2, 10)
        )

        # [2] 일일 파일
        tk.Label(
            root,
            text="[2] 일일 파일: 사무처 내보내기 파일 (.xlsx / .xls)",
            font=("맑은 고딕", 9, "bold"),
        ).pack(anchor="w", padx=20, pady=(5, 2))
        self.lbl_daily = tk.Label(root, text="파일을 선택하세요...", fg="gray", anchor="w")
        self.lbl_daily.pack(fill="x", padx=20)
        tk.Button(root, text="사무처 파일 선택", command=self.select_daily).pack(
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
            text="[중복된 접수번호 결과 (쉼표 구분)]",
            font=("맑은 고딕", 9, "bold"),
        ).pack(side="left")
        tk.Button(
            header_frame,
            text="접수번호 전체 복사",
            command=self.copy_result,
        ).pack(side="right")

        self.result_text = scrolledtext.ScrolledText(
            root, height=6, width=62, font=("맑은 고딕", 10)
        )
        self.result_text.pack(padx=20, pady=(0, 12))
        self.result_text.insert(
            tk.END,
            "기준 파일은 한 번 등록하면 기억합니다.\n"
            "사무처 파일을 선택하고 [중복 검사 시작하기]를 누르세요.\n"
            "완료 시 접수번호 목록 표시 및 상세 엑셀(_중복검사완료.xlsx)이 생성됩니다.",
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
            messagebox.showinfo("안내", "복사할 중복 접수번호가 없습니다.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.last_result_str)
        messagebox.showinfo("복사 완료", "중복 접수번호가 클립보드에 복사되었습니다.")

    def process(self):
        if not self.block_path or not self.daily_path:
            messagebox.showwarning("경고", "기준 파일과 사무처 파일을 모두 선택해주세요.")
            return

        self.last_result_str = ""
        try:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, "검사 중입니다. 잠시만 기다려주세요...")
            self.root.update()

            out_file, dup_ids = run_process(self.daily_path, self.block_path)

            self.result_text.delete(1.0, tk.END)
            if dup_ids:
                result_str = ",".join(dup_ids)
                self.last_result_str = result_str
                self.result_text.insert(tk.END, result_str)
                messagebox.showinfo(
                    "완료",
                    f"총 {len(dup_ids)}건의 중복이 발견되었습니다.\n\n"
                    f"- [접수번호 전체 복사]로 시스템에 바로 검색하세요.\n"
                    f"- 상세 비교 파일: {os.path.basename(out_file)}",
                )
            else:
                self.result_text.insert(tk.END, "중복된 접수번호가 없습니다.")
                messagebox.showinfo("완료", "검사 결과, 중복건이 없습니다.")
        except Exception as e:
            self.result_text.delete(1.0, tk.END)
            self.result_text.insert(tk.END, f"오류 발생: {str(e)}")
            messagebox.showerror("오류 발생", f"작업 중 오류가 발생했습니다:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
