"""
PDF一括リネームツール
Claude APIを使ってPDFの内容を解析し、法人名・税目を抽出してリネームします。
"""

import os
import re
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import anthropic
import pdfplumber

# Box Drive内のターゲットサブフォルダ（BOXルートからの相対パス）
BOX_TARGET_SUBPATH = os.path.join("河村会計所内自動化", "法人税申告帳票リネーム並び替え")


def find_box_target_folder() -> str:
    """
    Box DriveのルートパスをPC環境から自動検出し、ターゲットフォルダのパスを返す。
    見つからない場合は空文字を返す。
    """
    box_root = _find_box_root()
    if not box_root:
        return ""
    target = os.path.join(box_root, BOX_TARGET_SUBPATH)
    return target if os.path.isdir(target) else box_root


def _find_box_root() -> str:
    """Box DriveのルートフォルダパスをOSから検出して返す。見つからなければ空文字。"""
    # 1. Windowsレジストリから取得を試みる
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Box\Box") as key:
                path, _ = winreg.QueryValueEx(key, "SyncRootFolder")
                if path and os.path.isdir(path):
                    return path
        except Exception:
            pass

    # 2. よくあるデフォルトパスを試す
    home = os.path.expanduser("~")
    for candidate in ("Box", "Box Drive", "Box Sync"):
        path = os.path.join(home, candidate)
        if os.path.isdir(path):
            return path

    return ""


def extract_text_from_pdf(pdf_path: str) -> str:
    """PDFからテキストを抽出する"""
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text.strip()


def analyze_pdf_with_claude(client: anthropic.Anthropic, pdf_text: str) -> tuple[str, str]:
    """Claude APIを使ってPDFから法人名と税目を抽出する"""
    prompt = f"""以下は税務申告関連のPDFから抽出したテキストです。
このテキストから「法人名」と「税目」を抽出してください。

テキスト:
{pdf_text[:3000]}

以下のJSON形式で回答してください（余計な説明は不要です）:
{{
  "法人名": "抽出した法人名",
  "税目": "抽出した税目"
}}

法人名が見つからない場合は "不明" と記載してください。
税目が見つからない場合は "不明" と記載してください。
税目の例: 法人税、消費税、法人住民税、法人事業税、源泉所得税 など"""

    message = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=256,
        messages=[{"role": "user", "content": prompt}],
    )

    response_text = message.content[0].text.strip()

    corp_name_match = re.search(r'"法人名"\s*:\s*"([^"]+)"', response_text)
    tax_type_match = re.search(r'"税目"\s*:\s*"([^"]+)"', response_text)

    corp_name = corp_name_match.group(1) if corp_name_match else "不明"
    tax_type = tax_type_match.group(1) if tax_type_match else "不明"

    return corp_name, tax_type


def sanitize_filename(name: str) -> str:
    """ファイル名に使えない文字を除去する"""
    invalid_chars = r'\/:*?"<>|'
    for ch in invalid_chars:
        name = name.replace(ch, "")
    return name.strip()


def build_new_filename(corp_name: str, tax_type: str) -> str:
    """新しいファイル名を生成する"""
    safe_corp = sanitize_filename(corp_name)
    safe_tax = sanitize_filename(tax_type)
    return f"{safe_corp}_{safe_tax}_申告のお知らせ.pdf"


class PDFRenameApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("PDF一括リネームツール")
        self.root.geometry("800x640")
        self.root.resizable(True, True)

        self.folder_path = tk.StringVar()
        self.dry_run = tk.BooleanVar(value=False)
        self.pdf_files: list[str] = []
        self._setup_ui()
        self._auto_detect_folder()

    def _auto_detect_folder(self):
        """起動時にBox DriveのターゲットフォルダをPC環境から自動検出してセットする"""
        target = find_box_target_folder()
        if target:
            self.folder_path.set(target)
            self._load_pdf_list(target)
            detected_subpath = os.path.relpath(target, os.path.expanduser("~"))
            self._log(f"Box Driveフォルダを自動検出しました: ~\\{detected_subpath}", "info")
        else:
            self._log(
                "Box Driveフォルダが見つかりませんでした。「フォルダ選択」で手動指定してください。",
                "error",
            )

    def _setup_ui(self):
        # フォルダ選択エリア
        frame_top = tk.Frame(self.root, pady=8, padx=10)
        frame_top.pack(fill=tk.X)

        tk.Label(frame_top, text="対象フォルダ:").pack(side=tk.LEFT)
        tk.Entry(frame_top, textvariable=self.folder_path, width=52).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_top, text="フォルダ選択", command=self._select_folder).pack(side=tk.LEFT)
        tk.Button(frame_top, text="再検出", command=self._redetect_folder).pack(side=tk.LEFT, padx=(4, 0))

        # Box Drive案内ラベル
        box_subpath_label = os.path.join("Box", BOX_TARGET_SUBPATH)
        frame_hint = tk.Frame(self.root, padx=10)
        frame_hint.pack(fill=tk.X)
        tk.Label(
            frame_hint,
            text=f"自動検出対象: ~\\{box_subpath_label}",
            fg="#666666",
            font=("", 8),
        ).pack(side=tk.LEFT)

        # PDFファイル一覧
        frame_list = tk.LabelFrame(self.root, text="PDFファイル一覧", padx=8, pady=6)
        frame_list.pack(fill=tk.BOTH, expand=False, padx=10, pady=(6, 5))

        self.listbox = tk.Listbox(frame_list, height=8, selectmode=tk.BROWSE)
        scrollbar_list = tk.Scrollbar(frame_list, orient=tk.VERTICAL, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scrollbar_list.set)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_list.pack(side=tk.RIGHT, fill=tk.Y)

        # 実行ボタン・ドライランチェック・プログレスバー
        frame_btn = tk.Frame(self.root, pady=5, padx=10)
        frame_btn.pack(fill=tk.X)

        self.run_button = tk.Button(
            frame_btn, text="実行", width=12, bg="#4CAF50", fg="white",
            font=("", 11, "bold"), command=self._start_rename
        )
        self.run_button.pack(side=tk.LEFT)

        dry_run_cb = tk.Checkbutton(
            frame_btn,
            text="ドライラン（実際にはリネームしない）",
            variable=self.dry_run,
            command=self._on_dry_run_toggle,
        )
        dry_run_cb.pack(side=tk.LEFT, padx=(10, 0))

        self.progress = ttk.Progressbar(frame_btn, mode="determinate", length=260)
        self.progress.pack(side=tk.LEFT, padx=15)

        self.status_label = tk.Label(frame_btn, text="待機中", fg="gray")
        self.status_label.pack(side=tk.LEFT)

        # ログエリア
        frame_log = tk.LabelFrame(self.root, text="処理ログ", padx=8, pady=6)
        frame_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        self.log_area = scrolledtext.ScrolledText(frame_log, state=tk.DISABLED, wrap=tk.WORD)
        self.log_area.pack(fill=tk.BOTH, expand=True)
        self.log_area.tag_config("success", foreground="green")
        self.log_area.tag_config("error", foreground="red")
        self.log_area.tag_config("info", foreground="blue")
        self.log_area.tag_config("dryrun", foreground="#b8860b")

    def _on_dry_run_toggle(self):
        if self.dry_run.get():
            self.run_button.config(text="ドライラン実行", bg="#FF9800")
        else:
            self.run_button.config(text="実行", bg="#4CAF50")

    def _redetect_folder(self):
        """Box Driveパスを再検出してフォルダを更新する"""
        target = find_box_target_folder()
        if target:
            self.folder_path.set(target)
            self._load_pdf_list(target)
            self._log(f"再検出しました: {target}", "info")
        else:
            messagebox.showwarning(
                "検出失敗",
                "Box Driveフォルダが見つかりませんでした。\n"
                "「フォルダ選択」で手動指定してください。"
            )

    def _select_folder(self):
        initial = self.folder_path.get() or os.path.expanduser("~")
        path = filedialog.askdirectory(
            title="PDFが入ったフォルダを選択してください",
            initialdir=initial,
        )
        if not path:
            return
        self.folder_path.set(path)
        self._load_pdf_list(path)

    def _load_pdf_list(self, folder: str):
        self.listbox.delete(0, tk.END)
        self.pdf_files = [
            f for f in os.listdir(folder)
            if f.lower().endswith(".pdf")
        ]
        if self.pdf_files:
            for f in self.pdf_files:
                self.listbox.insert(tk.END, f)
            self._log(f"{len(self.pdf_files)} 件のPDFファイルが見つかりました。", "info")
        else:
            self._log("PDFファイルが見つかりませんでした。", "error")

    def _log(self, message: str, tag: str = ""):
        self.log_area.config(state=tk.NORMAL)
        self.log_area.insert(tk.END, message + "\n", tag)
        self.log_area.see(tk.END)
        self.log_area.config(state=tk.DISABLED)

    def _set_ui_running(self, running: bool):
        state = tk.DISABLED if running else tk.NORMAL
        self.run_button.config(state=state)

    def _start_rename(self):
        folder = self.folder_path.get()
        if not folder:
            messagebox.showwarning("警告", "フォルダを選択してください。")
            return
        if not self.pdf_files:
            messagebox.showwarning("警告", "処理対象のPDFファイルがありません。")
            return

        api_key = os.environ.get("ANTHROPIC_API_KEY", "")
        if not api_key:
            messagebox.showerror(
                "APIキーエラー",
                "環境変数 ANTHROPIC_API_KEY が設定されていません。\n"
                "README.txt を参照してAPIキーを設定してください。"
            )
            return

        is_dry = self.dry_run.get()
        self._set_ui_running(True)
        self.progress["value"] = 0
        self.progress["maximum"] = len(self.pdf_files)
        mode_label = "【ドライラン】" if is_dry else ""
        self.status_label.config(text=f"{mode_label}処理中...", fg="orange")
        self._log("=" * 50, "")
        if is_dry:
            self._log("★ ドライランモード: ファイルは実際にはリネームされません ★", "dryrun")
        self._log("処理を開始します...", "info")

        thread = threading.Thread(
            target=self._rename_worker, args=(folder, api_key, is_dry), daemon=True
        )
        thread.start()

    def _rename_worker(self, folder: str, api_key: str, dry_run: bool):
        client = anthropic.Anthropic(api_key=api_key)
        success_count = 0
        error_count = 0

        for i, filename in enumerate(self.pdf_files, 1):
            pdf_path = os.path.join(folder, filename)
            self.root.after(0, self._log, f"[{i}/{len(self.pdf_files)}] 処理中: {filename}", "")

            try:
                pdf_text = extract_text_from_pdf(pdf_path)
                if not pdf_text:
                    raise ValueError("テキストを抽出できませんでした（スキャンPDFの可能性があります）")

                corp_name, tax_type = analyze_pdf_with_claude(client, pdf_text)

                new_filename = build_new_filename(corp_name, tax_type)
                new_path = os.path.join(folder, new_filename)

                if new_path != pdf_path and os.path.exists(new_path):
                    base = new_filename[:-4]
                    counter = 2
                    while os.path.exists(os.path.join(folder, f"{base}_{counter}.pdf")):
                        counter += 1
                    new_filename = f"{base}_{counter}.pdf"
                    new_path = os.path.join(folder, new_filename)

                if dry_run:
                    self.root.after(
                        0, self._log,
                        f"  [DRY] {filename}\n      → {new_filename}", "dryrun"
                    )
                else:
                    os.rename(pdf_path, new_path)
                    self.root.after(
                        0, self._log,
                        f"  OK: {filename}\n      → {new_filename}", "success"
                    )
                success_count += 1

            except Exception as e:
                self.root.after(
                    0, self._log,
                    f"  ERROR: {filename}\n         {e}", "error"
                )
                error_count += 1

            self.root.after(0, self._update_progress, i)

        self.root.after(0, self._finish, success_count, error_count, dry_run)

    def _update_progress(self, value: int):
        self.progress["value"] = value

    def _finish(self, success: int, error: int, dry_run: bool):
        self._log("=" * 50, "")
        mode = "（ドライラン）" if dry_run else ""
        self._log(f"完了{mode}: 成功 {success} 件 / エラー {error} 件", "info")
        self.status_label.config(text=f"完了 (成功:{success} / エラー:{error})", fg="green")
        self._set_ui_running(False)

        if not dry_run:
            folder = self.folder_path.get()
            if folder:
                self._load_pdf_list(folder)

        mode_msg = "（ドライランのため実際のリネームはありません）\n" if dry_run else ""
        messagebox.showinfo(
            "完了",
            f"処理が完了しました。{mode_msg}\n成功: {success} 件\nエラー: {error} 件"
        )


def main():
    root = tk.Tk()
    app = PDFRenameApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
