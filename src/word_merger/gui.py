from __future__ import annotations

import os
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from word_merger.pipeline import run as pipeline_run
from word_merger.scanner import scan


class WordMergerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Word 합본 도구")
        self.geometry("520x360")
        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.engine_var = tk.StringVar(value="auto")
        self.status_var = tk.StringVar(value="준비")
        self._build_widgets()

    def _build_widgets(self) -> None:
        pad = {"padx": 8, "pady": 4}

        ttk.Label(self, text="입력 폴더:").grid(row=0, column=0, sticky="e", **pad)
        ttk.Entry(self, textvariable=self.folder_var, width=50).grid(row=0, column=1, **pad)
        ttk.Button(self, text="찾아보기", command=self.on_browse_folder).grid(row=0, column=2, **pad)

        ttk.Label(self, text="출력 파일:").grid(row=1, column=0, sticky="e", **pad)
        ttk.Entry(self, textvariable=self.output_var, width=50).grid(row=1, column=1, **pad)
        ttk.Button(self, text="찾아보기", command=self.on_browse_output).grid(row=1, column=2, **pad)

        ttk.Label(self, text="엔진:").grid(row=2, column=0, sticky="e", **pad)
        engines = ttk.Frame(self)
        engines.grid(row=2, column=1, sticky="w", **pad)
        for value, label in [("auto", "자동"), ("word", "Word COM"), ("docxcompose", "docxcompose")]:
            ttk.Radiobutton(engines, text=label, value=value, variable=self.engine_var).pack(side="left", padx=4)

        self.preview = tk.Text(self, height=8, width=60, state="disabled")
        self.preview.grid(row=3, column=0, columnspan=3, **pad)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.grid(row=4, column=0, columnspan=3, sticky="ew", **pad)

        ttk.Label(self, textvariable=self.status_var).grid(row=5, column=0, columnspan=2, sticky="w", **pad)
        ttk.Button(self, text="합치기 실행", command=self.on_execute).grid(row=5, column=2, sticky="e", **pad)

    def on_browse_folder(self) -> None:
        folder = filedialog.askdirectory(title="입력 폴더 선택")
        if not folder:
            return
        self.folder_var.set(folder)
        self._set_default_output(Path(folder))
        self._refresh_preview()

    def on_browse_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="출력 파일 선택",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
        )
        if path:
            self.output_var.set(path)
            self._refresh_preview()

    def _set_default_output(self, folder: Path) -> None:
        if not self.output_var.get():
            stamp = datetime.now().strftime("%Y%m%d_%H%M")
            self.output_var.set(str(folder / f"합본_{stamp}.docx"))

    def _refresh_preview(self) -> None:
        folder = self.folder_var.get()
        out = self.output_var.get()
        if not folder:
            return
        result = scan(Path(folder), Path(out) if out else Path(folder) / "out.docx")
        lines = [f"{i + 1:>2}. {p.name}" for i, p in enumerate(result.docx_files[:10])]
        if len(result.docx_files) > 10:
            lines.append(f"... 외 {len(result.docx_files) - 10}개")
        if result.skipped_doc_files:
            lines.append("")
            lines.append("[건너뜀 .doc 파일]")
            for p in result.skipped_doc_files:
                lines.append(f"  - {p.name}")
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", "\n".join(lines))
        self.preview.configure(state="disabled")

    def on_execute(self) -> None:
        folder = self.folder_var.get().strip()
        output = self.output_var.get().strip()
        if not folder or not output:
            messagebox.showerror("입력 필요", "입력 폴더와 출력 파일을 모두 지정하세요.")
            return
        self.status_var.set("실행 중...")
        self.progress.configure(value=0)
        thread = threading.Thread(
            target=self._run_pipeline,
            args=(Path(folder), Path(output), self.engine_var.get()),
            daemon=True,
        )
        thread.start()

    def _run_pipeline(self, folder: Path, output: Path, engine: str) -> None:
        def progress(current: int, total: int) -> None:
            pct = int(current / total * 100)
            self.after(0, lambda: self.progress.configure(value=pct))

        try:
            result = pipeline_run(folder, output, engine=engine, progress_cb=progress)  # type: ignore[arg-type]
        except Exception as e:
            self.after(0, lambda: self._on_done_error(str(e)))
            return
        self.after(0, lambda: self._on_done(result))

    def _on_done(self, result) -> None:
        self.progress.configure(value=100 if result.success else 0)
        if result.success:
            warnings = "\n".join(result.warnings) or "경고 없음"
            self.status_var.set("완료")
            if messagebox.askyesno(
                "성공",
                f"합본 완료:\n{result.output_path}\n\n경고:\n{warnings}\n\n폴더 열기?",
            ):
                self._open_folder(result.output_path.parent)
        else:
            self.status_var.set("실패")
            messagebox.showerror("실패", result.error or "알 수 없는 오류")

    def _on_done_error(self, msg: str) -> None:
        self.status_var.set("오류")
        messagebox.showerror("오류", msg)

    @staticmethod
    def _open_folder(folder: Path) -> None:
        if os.name == "nt":
            os.startfile(str(folder))  # type: ignore[attr-defined]
        elif os.uname().sysname == "Darwin":
            import subprocess
            subprocess.Popen(["open", str(folder)])
        else:
            import subprocess
            subprocess.Popen(["xdg-open", str(folder)])


def main() -> None:
    WordMergerApp().mainloop()
