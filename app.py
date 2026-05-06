"""
申告帳票 PDF 並び替え＆リネーム＋財務サマリーCSV出力ツール（GUI版）
"""

import csv
import os
import re
import shutil
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:
    import tkinter as _tk
    _r = _tk.Tk(); _r.withdraw()
    messagebox.showerror("起動エラー", "pypdf が見つかりません。\npip install pypdf を実行してください。")
    sys.exit(1)


# ============================================================
# Box Drive 自動検出
# ============================================================
_BOX_SUBPATH = Path("Box") / "河村会計所内自動化" / "法人税申告帳票リネーム並び替え"


def find_base_dir() -> Path | None:
    """Box DriveのBASE_DIRをPC環境から自動検出する"""
    # 1. Windowsレジストリ
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Box\Box") as key:
                box_root, _ = winreg.QueryValueEx(key, "SyncRootFolder")
                candidate = Path(box_root) / "河村会計所内自動化" / "法人税申告帳票リネーム並び替え"
                if candidate.exists():
                    return candidate
        except Exception:
            pass

    # 2. よくあるデフォルトパス
    home = Path.home()
    for folder_name in ("Box", "Box Drive", "Box Sync"):
        candidate = home / folder_name / "河村会計所内自動化" / "法人税申告帳票リネーム並び替え"
        if candidate.exists():
            return candidate

    return None


# ============================================================
# 処理ロジック（organize_pypdf_v2.py より移植）
# ============================================================

LEGAL_ENTITY_MAP = [
    ("特定非営利活動法人", "(NPO)"),
    ("NPO法人",           "(NPO)"),
    ("医療法人社団",       "(医社)"),
    ("医療法人財団",       "(医財)"),
    ("医療法人",           "(医)"),
    ("一般社団法人",       "(一社)"),
    ("公益社団法人",       "(公社)"),
    ("一般財団法人",       "(一財)"),
    ("公益財団法人",       "(公財)"),
    ("社会福祉法人",       "(福)"),
    ("学校法人",           "(学)"),
    ("宗教法人",           "(宗)"),
    ("合同会社",           "(同)"),
    ("合資会社",           "㈾"),
    ("合名会社",           "㈴"),
    ("有限会社",           "㈲"),
    ("株式会社",           "㈱"),
]

CATEGORY_ORDER = [
    "shohi_tsuchi", "hojin_tsuchi", "kanryo_tsuchi",
    "nofuzei_ichiran", "dofuken_naiyaku", "shichoson_naiyaku", "sonota",
]

CATEGORY_LABEL = {
    "shohi_tsuchi":      "消費税受信通知",
    "hojin_tsuchi":      "法人税受信通知",
    "kanryo_tsuchi":     "申告受付完了通知",
    "nofuzei_ichiran":   "納付税額一覧表",
    "dofuken_naiyaku":   "道府県民税・事業税内訳明細書",
    "shichoson_naiyaku": "市町村民税内訳明細書",
    "sonota":            "その他",
}

CSV_HEADERS = [
    "法人名", "利用者識別番号", "事業年度", "売上高", "税引前利益",
    "税引前利益＋減価償却費", "税引前利益＋減価償却費＋役員報酬",
    "借入金合計（短期＋長期）", "支払利息", "支払利息利率（⑨÷⑧）",
]


def abbreviate_legal_entity(name: str) -> str:
    for full, abbr in LEGAL_ENTITY_MAP:
        if full in name:
            return name.replace(full, abbr).strip()
    return name.strip()


def classify_page(text: str) -> str:
    if "受信通知" in text:
        if "消費税申告書" in text or "元の申告・申請書の受付番号" in text:
            return "shohi_tsuchi"
        if "法人税" in text and "消費税" not in text[:600]:
            return "hojin_tsuchi"
    if "申告受付完了通知" in text:
        return "kanryo_tsuchi"
    head = text[:500]
    if "納付税額一覧表" in head:
        return "nofuzei_ichiran"
    if "道府県民税・事業税・" in head and "内訳明細書" in head:
        return "dofuken_naiyaku"
    if "市町村民税の内訳明細書" in head:
        return "shichoson_naiyaku"
    return "sonota"


def get_page_text(page) -> str:
    try:
        return page.extract_text() or ""
    except Exception:
        return ""


def reiwa_to_seireki(reiwa_year: int) -> int:
    return 2018 + reiwa_year


def extract_metadata(reader: PdfReader) -> dict:
    company = ""
    tax_types = set()
    fy_year = 0
    fy_month = 0

    for page in reader.pages:
        text = get_page_text(page)
        if not company and "受信通知" in text:
            m = re.search(r"氏名又は名称\s*\n?\s*(.+)", text)
            if m:
                candidate = m.group(1).strip()
                if len(candidate) > 1 and not re.match(r"^\d", candidate):
                    company = candidate
        if not company:
            m = re.search(r"法人名[：:]\s*(.+)", text)
            if m:
                candidate = m.group(1).strip()
                if len(candidate) > 1 and not candidate.startswith(("：", "（自）", "（")):
                    company = candidate
        if "消費税申告書" in text or ("消費税" in text and "受信通知" in text):
            tax_types.add("消費税")
        if "法人税及び地方法人税" in text or (
                "法人税" in text and "受信通知" in text and "消費税" not in text[:600]):
            tax_types.add("法人税")
        if not fy_year:
            m = re.search(r"至\s*令和\s*(\d{1,2})\s*年\s*(\d{1,2})\s*月", text)
            if m:
                fy_year = reiwa_to_seireki(int(m.group(1)))
                fy_month = int(m.group(2))

    return {
        "company": company,
        "tax_types": sorted(tax_types, key=lambda x: ["法人税", "消費税"].index(x)
                            if x in ["法人税", "消費税"] else 99),
        "fy_year": fy_year,
        "fy_month": fy_month,
    }


def build_filename(meta: dict) -> str:
    company = abbreviate_legal_entity(meta["company"]) if meta["company"] else "不明"
    tax_str = "・".join(meta["tax_types"]) if meta["tax_types"] else "不明"
    fy = f"FY{meta['fy_year']}{meta['fy_month']:02d}" if meta["fy_year"] else "FYYYYMM"
    return f"{fy}_{company}_{tax_str}_申告帳票一式.pdf"


def _to_int(s: str) -> int:
    try:
        return int(s.replace(",", "").replace("，", "").strip())
    except Exception:
        return 0


def _normalize_vertical(text: str) -> str:
    lines = text.split('\n')
    merged = []
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if len(stripped) == 1 and ('぀' <= stripped <= 'ヿ' or '一' <= stripped <= '鿿'):
            chars = stripped
            i += 1
            while i < len(lines):
                nxt = lines[i].strip()
                if len(nxt) == 1 and ('぀' <= nxt <= 'ヿ' or '一' <= nxt <= '鿿'):
                    chars += nxt
                    i += 1
                else:
                    break
            merged.append(chars)
        else:
            merged.append(lines[i])
            i += 1
    return '\n'.join(merged)


def _find_amount(text: str, label: str) -> int:
    normalized = _normalize_vertical(text)
    m = re.search(re.escape(label) + r"[\s\n]*(\d[\d,，]+)", normalized)
    return max(0, _to_int(m.group(1))) if m else 0


def extract_user_id(reader: PdfReader) -> str:
    for page in reader.pages:
        text = get_page_text(page)
        if "利用者識別番号" not in text:
            continue
        m = re.search(
            r"利用者識別番号[\s\n]*(\d{16})[\s\n]*(氏名又は名称|氏名（名称）|氏名\(名称\))",
            text
        )
        if m:
            return m.group(1)
    return ""


def extract_financials(reader: PdfReader) -> dict:
    result = {
        "利用者識別番号": extract_user_id(reader),
        "売上高": 0, "税引前利益": 0, "減価償却費": 0,
        "役員報酬": 0, "短期借入金": 0, "長期借入金": 0, "支払利息": 0,
    }
    for page in reader.pages:
        text = get_page_text(page)
        if "HOG010" in text or ("損益計算書" in text and "税引前当期純利益" in text):
            for label in ["完成工事高", "売上高", "売上(収入)高", "完成工事収益"]:
                v = _find_amount(text, label)
                if v:
                    result["売上高"] += v
                    break
            for label in ["賃貸収入", "兼業収入"]:
                v = _find_amount(text, label)
                if v:
                    result["売上高"] += v
            for key, label in [("税引前利益", "税引前当期純利益"),
                                ("役員報酬", "役員報酬"),
                                ("支払利息", "支払利息")]:
                v = _find_amount(text, label)
                if v:
                    result[key] = v
        if "HOF010" in text or ("貸借対照表" in text and "負債合計" in text):
            for key, label in [("短期借入金", "短期借入金"), ("長期借入金", "長期借入金")]:
                v = _find_amount(text, label)
                if v:
                    result[key] = v
    return result


def build_csv_row(meta: dict, financials: dict) -> dict:
    company_abbr = abbreviate_legal_entity(meta["company"]) if meta["company"] else "不明"
    fy = f"FY{meta['fy_year']}{meta['fy_month']:02d}" if meta["fy_year"] else "FYYYYMM"
    loans = financials["短期借入金"] + financials["長期借入金"]
    interest = financials["支払利息"]
    dep = financials["減価償却費"]
    ebt = financials["税引前利益"]
    exec_comp = financials["役員報酬"]
    rate_str = f"{interest / loans * 100:.2f}%" if loans > 0 else "－"
    return {
        "法人名": company_abbr,
        "利用者識別番号": financials["利用者識別番号"],
        "事業年度": fy,
        "売上高": financials["売上高"],
        "税引前利益": ebt,
        "税引前利益＋減価償却費": ebt + dep,
        "税引前利益＋減価償却費＋役員報酬": ebt + dep + exec_comp,
        "借入金合計（短期＋長期）": loans,
        "支払利息": interest,
        "支払利息利率（⑨÷⑧）": rate_str,
    }


def process_pdf(pdf_path: Path, dir_output: Path, dir_orig: Path, dry_run: bool) -> dict:
    reader = PdfReader(str(pdf_path))
    pages_text = [get_page_text(p) for p in reader.pages]

    categories = {k: [] for k in CATEGORY_ORDER}
    for i, text in enumerate(pages_text):
        categories[classify_page(text)].append(i)

    new_order = []
    for cat in CATEGORY_ORDER:
        new_order.extend(categories[cat])

    meta = extract_metadata(reader)
    financials = extract_financials(reader)
    new_name = build_filename(meta)
    out_path = dir_output / new_name

    result = {
        "original": pdf_path.name,
        "new_name": new_name,
        "summary": {cat: [p + 1 for p in pages]
                    for cat, pages in categories.items() if pages},
        "meta": meta,
        "financials": financials,
        "csv_row": build_csv_row(meta, financials),
        "skipped": False,
        "skip_reason": "",
    }

    if not dry_run:
        if out_path.exists():
            result["skipped"] = True
            result["skip_reason"] = f"同名ファイルが既に存在します: {new_name}"
            return result
        writer = PdfWriter()
        for idx in new_order:
            writer.add_page(reader.pages[idx])
        with open(str(out_path), "wb") as f:
            writer.write(f)
        shutil.move(str(pdf_path), str(dir_orig / pdf_path.name))

    return result


def write_csv(csv_dir: Path, rows: list) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d%H%M")
    csv_path = csv_dir / f"{timestamp}_申告帳票_財務サマリー.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_HEADERS)
        writer.writeheader()
        writer.writerows(rows)
    return csv_path


# ============================================================
# GUI
# ============================================================

class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("申告帳票PDF整理ツール")
        self.root.geometry("860x680")
        self.root.resizable(True, True)

        self.base_dir: Path | None = None
        self.pdf_files: list[Path] = []
        self.dry_run = tk.BooleanVar(value=False)

        self._setup_ui()
        self._auto_detect()

    # ------------------------------------------------------------------ UI構築
    def _setup_ui(self):
        pad = {"padx": 10, "pady": 4}

        # ── フォルダパス表示エリア ──
        frame_dirs = tk.LabelFrame(self.root, text="フォルダ設定", **pad)
        frame_dirs.pack(fill=tk.X, **pad)

        labels = [
            ("並替前 (01)", "dir_input"),
            ("元データ (02)", "dir_orig"),
            ("製本データ (03)", "dir_output"),
            ("財務CSV (04)", "dir_csv"),
        ]
        self._dir_vars: dict[str, tk.StringVar] = {}
        for row_i, (lbl, key) in enumerate(labels):
            tk.Label(frame_dirs, text=lbl, width=14, anchor="w").grid(
                row=row_i, column=0, sticky="w", padx=(4, 0), pady=2)
            var = tk.StringVar()
            self._dir_vars[key] = var
            tk.Entry(frame_dirs, textvariable=var, state="readonly", width=70).grid(
                row=row_i, column=1, sticky="ew", padx=4, pady=2)
        frame_dirs.columnconfigure(1, weight=1)

        # ベースフォルダ選択・再検出ボタン
        frame_btn_top = tk.Frame(self.root)
        frame_btn_top.pack(fill=tk.X, padx=10, pady=(0, 4))
        tk.Button(frame_btn_top, text="ベースフォルダを手動指定",
                  command=self._select_base_dir).pack(side=tk.LEFT)
        tk.Button(frame_btn_top, text="Box Driveを再検出",
                  command=self._auto_detect).pack(side=tk.LEFT, padx=(6, 0))
        tk.Label(frame_btn_top, text=f"自動検出対象: ~\\{_BOX_SUBPATH}",
                 fg="#888", font=("", 8)).pack(side=tk.LEFT, padx=(12, 0))

        # ── PDFファイル一覧 ──
        frame_list = tk.LabelFrame(self.root, text="01_並替前格納フォルダ内のPDF", **pad)
        frame_list.pack(fill=tk.BOTH, expand=False, **pad)

        self.listbox = tk.Listbox(frame_list, height=7, selectmode=tk.BROWSE)
        sb = tk.Scrollbar(frame_list, orient=tk.VERTICAL, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        # ── 実行エリア ──
        frame_run = tk.Frame(self.root, pady=4, padx=10)
        frame_run.pack(fill=tk.X)

        self.run_btn = tk.Button(
            frame_run, text="実行", width=14, bg="#4CAF50", fg="white",
            font=("", 11, "bold"), command=self._start)
        self.run_btn.pack(side=tk.LEFT)

        self.dry_cb = tk.Checkbutton(
            frame_run, text="ドライラン（実際には変更しない）",
            variable=self.dry_run, command=self._on_dry_toggle)
        self.dry_cb.pack(side=tk.LEFT, padx=(10, 0))

        self.progress = ttk.Progressbar(frame_run, mode="determinate", length=300)
        self.progress.pack(side=tk.LEFT, padx=14)

        self.status_lbl = tk.Label(frame_run, text="待機中", fg="gray")
        self.status_lbl.pack(side=tk.LEFT)

        # ── ログ ──
        frame_log = tk.LabelFrame(self.root, text="処理ログ", **pad)
        frame_log.pack(fill=tk.BOTH, expand=True, **pad)

        self.log = scrolledtext.ScrolledText(frame_log, state=tk.DISABLED, wrap=tk.WORD)
        self.log.pack(fill=tk.BOTH, expand=True)
        self.log.tag_config("ok",     foreground="#2e7d32")
        self.log.tag_config("err",    foreground="#c62828")
        self.log.tag_config("info",   foreground="#1565c0")
        self.log.tag_config("dryrun", foreground="#e65100")
        self.log.tag_config("skip",   foreground="#6a1e8a")

    # ------------------------------------------------------------------ 検出・選択
    def _auto_detect(self):
        base = find_base_dir()
        if base:
            self._set_base_dir(base)
            self._write_log(f"Box Driveを自動検出しました: {base}", "info")
        else:
            self._write_log(
                "Box Driveフォルダが見つかりませんでした。「ベースフォルダを手動指定」で設定してください。",
                "err")

    def _select_base_dir(self):
        initial = str(self.base_dir) if self.base_dir else os.path.expanduser("~")
        path = filedialog.askdirectory(
            title="「法人税申告帳票リネーム並び替え」フォルダを選択してください",
            initialdir=initial)
        if path:
            self._set_base_dir(Path(path))

    def _set_base_dir(self, base: Path):
        self.base_dir = base
        self._dir_vars["dir_input"].set(str(base / "01_並替前格納フォルダ"))
        self._dir_vars["dir_orig"].set(str(base / "02_並替済データ"))
        self._dir_vars["dir_output"].set(str(base / "03_並替完了後製本データ"))
        self._dir_vars["dir_csv"].set(str(base / "04_申告帳票_財務サマリー"))
        self._load_pdf_list()

    def _load_pdf_list(self):
        self.listbox.delete(0, tk.END)
        if not self.base_dir:
            return
        input_dir = self.base_dir / "01_並替前格納フォルダ"
        if not input_dir.exists():
            self._write_log(f"01_並替前格納フォルダが存在しません: {input_dir}", "err")
            self.pdf_files = []
            return
        self.pdf_files = sorted(input_dir.glob("*.pdf"))
        if self.pdf_files:
            for p in self.pdf_files:
                self.listbox.insert(tk.END, p.name)
            self._write_log(f"{len(self.pdf_files)} 件のPDFが見つかりました。", "info")
        else:
            self._write_log("PDFファイルが見つかりませんでした。", "err")

    # ------------------------------------------------------------------ 実行
    def _on_dry_toggle(self):
        if self.dry_run.get():
            self.run_btn.config(text="ドライラン実行", bg="#FF9800")
        else:
            self.run_btn.config(text="実行", bg="#4CAF50")

    def _start(self):
        if not self.base_dir:
            messagebox.showwarning("警告", "ベースフォルダを設定してください。")
            return
        if not self.pdf_files:
            messagebox.showwarning("警告", "01_並替前格納フォルダにPDFファイルがありません。")
            return

        is_dry = self.dry_run.get()
        self.run_btn.config(state=tk.DISABLED)
        self.progress.config(value=0, maximum=len(self.pdf_files))
        self.status_lbl.config(text="処理中...", fg="orange")
        self._write_log("=" * 55)
        if is_dry:
            self._write_log("★ ドライランモード: ファイルは変更されません ★", "dryrun")
        self._write_log("処理を開始します...", "info")

        thread = threading.Thread(target=self._worker, args=(is_dry,), daemon=True)
        thread.start()

    def _worker(self, dry_run: bool):
        base = self.base_dir
        dir_input  = base / "01_並替前格納フォルダ"
        dir_orig   = base / "02_並替済データ"
        dir_output = base / "03_並替完了後製本データ"
        dir_csv    = base / "04_申告帳票_財務サマリー"

        if not dry_run:
            for d in [dir_orig, dir_output, dir_csv]:
                d.mkdir(parents=True, exist_ok=True)

        csv_rows = []
        success = error = skip = 0

        for i, pdf_path in enumerate(self.pdf_files, 1):
            self.root.after(0, self._write_log, f"\n[{i}/{len(self.pdf_files)}] {pdf_path.name}")
            try:
                result = process_pdf(pdf_path, dir_output, dir_orig, dry_run)

                if result["skipped"]:
                    self.root.after(0, self._write_log,
                                    f"  ⚠ スキップ: {result['skip_reason']}", "skip")
                    skip += 1
                else:
                    meta = result["meta"]
                    fin  = result["financials"]
                    company_disp = (f"{meta['company']} → {abbreviate_legal_entity(meta['company'])}"
                                    if meta["company"] else "（取得不可）")
                    tax_disp = "・".join(meta["tax_types"]) if meta["tax_types"] else "不明"
                    fy_disp  = (f"{meta['fy_year']}年{meta['fy_month']}月"
                                if meta["fy_year"] else "不明")
                    uid_disp = fin["利用者識別番号"] or "（未取得）"

                    lines = [
                        f"  法人名  : {company_disp}",
                        f"  税目    : {tax_disp}",
                        f"  決算月  : {fy_disp}",
                        f"  識別番号: {uid_disp}",
                    ]
                    for cat in CATEGORY_ORDER:
                        pages = result["summary"].get(cat, [])
                        if pages:
                            lbl = CATEGORY_LABEL[cat]
                            rng = (f"p.{pages[0]}〜{pages[-1]}"
                                   if len(pages) > 1 else f"p.{pages[0]}")
                            lines.append(f"  {lbl}: {rng}")

                    tag = "dryrun" if dry_run else "ok"
                    action = "[DRY] 保存予定" if dry_run else "保存済み"
                    lines.append(f"  → {result['new_name']}  ({action})")
                    self.root.after(0, self._write_log, "\n".join(lines), tag)

                    csv_rows.append(result["csv_row"])
                    success += 1

            except Exception as e:
                self.root.after(0, self._write_log, f"  エラー: {e}", "err")
                error += 1

            self.root.after(0, lambda v=i: self.progress.config(value=v))

        # CSV出力
        csv_path_str = ""
        if csv_rows and not dry_run:
            try:
                csv_path = write_csv(dir_csv, csv_rows)
                csv_path_str = str(csv_path)
            except Exception as e:
                self.root.after(0, self._write_log, f"CSV出力エラー: {e}", "err")
        elif csv_rows and dry_run:
            self.root.after(0, self._write_log,
                            "\n▼ 財務サマリープレビュー（ドライラン）", "dryrun")
            for row in csv_rows:
                self.root.after(0, self._write_log,
                                f"  {row['法人名']} / {row['事業年度']} / "
                                f"売上高: {row['売上高']:,}円", "dryrun")

        self.root.after(0, self._finish, success, error, skip, dry_run, csv_path_str)

    def _finish(self, success: int, error: int, skip: int,
                dry_run: bool, csv_path_str: str):
        self._write_log("\n" + "=" * 55)
        mode = "（ドライラン）" if dry_run else ""
        self._write_log(
            f"完了{mode}: 成功 {success} 件 / スキップ {skip} 件 / エラー {error} 件", "info")
        if csv_path_str:
            self._write_log(f"財務サマリーCSV: {csv_path_str}", "info")

        self.status_lbl.config(
            text=f"完了 (成功:{success} / スキップ:{skip} / エラー:{error})",
            fg="green")
        self.run_btn.config(state=tk.NORMAL)

        if not dry_run:
            self._load_pdf_list()

        msg = f"処理が完了しました。\n\n成功: {success} 件\nスキップ: {skip} 件\nエラー: {error} 件"
        if csv_path_str:
            msg += f"\n\n財務サマリーCSVを保存しました:\n{csv_path_str}"
        if dry_run:
            msg += "\n\n（ドライランのため実際のファイル変更はありません）"
        messagebox.showinfo("完了", msg)

    # ------------------------------------------------------------------ ログ
    def _write_log(self, message: str, tag: str = ""):
        self.log.config(state=tk.NORMAL)
        self.log.insert(tk.END, message + "\n", tag)
        self.log.see(tk.END)
        self.log.config(state=tk.DISABLED)


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
