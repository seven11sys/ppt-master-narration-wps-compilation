#!/usr/bin/env python3
"""Desktop file-picker UI for the WPS narration converter."""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import zipfile
from pathlib import Path
from tkinter import (
    BOTH,
    DISABLED,
    END,
    LEFT,
    NORMAL,
    RIGHT,
    X,
    Menu,
    StringVar,
    Text,
    Tk,
    Toplevel,
)
from tkinter import filedialog, messagebox
from tkinter import ttk

from convert_wps_narration import CompatibilityError, convert


APP_NAME = "PPT 旁白 WPS 兼容工具"
APP_VERSION = "0.1.0"


def _resource_path(name: str) -> Path:
    bundle_root = getattr(sys, "_MEIPASS", None)
    if bundle_root:
        return Path(bundle_root) / name
    return Path(__file__).resolve().parents[1] / name


def _default_output(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}-wps.pptx")


class NarrationApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.geometry("680x430")
        self.root.minsize(600, 390)

        self.input_path = StringVar()
        self.output_path = StringVar()
        self.status_text = StringVar(value="请选择需要转换的 PPTX 文件。")
        self.last_output: Path | None = None

        self._configure_style()
        self._build_menu()
        self._build_content()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("Hint.TLabel", foreground="#555555")
        style.configure("Status.TLabel", foreground="#1f4f7a")
        style.configure("Primary.TButton", padding=(18, 9))

    def _build_menu(self) -> None:
        menu = Menu(self.root)
        help_menu = Menu(menu, tearoff=False)
        help_menu.add_command(label="第三方许可声明", command=self._show_notices)
        help_menu.add_command(label="关于", command=self._show_about)
        menu.add_cascade(label="帮助", menu=help_menu)
        self.root.config(menu=menu)

    def _build_content(self) -> None:
        outer = ttk.Frame(self.root, padding=28)
        outer.pack(fill=BOTH, expand=True)

        ttk.Label(outer, text="PPT 旁白 WPS 兼容工具", style="Title.TLabel").pack(
            anchor="w"
        )
        ttk.Label(
            outer,
            text="修复带旁白音频的 PPTX 在 WPS 演示中不能随页面自动播放的问题。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(7, 24))

        ttk.Label(outer, text="输入 PPTX").pack(anchor="w")
        input_row = ttk.Frame(outer)
        input_row.pack(fill=X, pady=(6, 16))
        self.input_entry = ttk.Entry(input_row, textvariable=self.input_path)
        self.input_entry.pack(side=LEFT, fill=X, expand=True)
        ttk.Button(input_row, text="选择文件…", command=self._choose_input).pack(
            side=RIGHT, padx=(10, 0)
        )

        ttk.Label(outer, text="输出 PPTX").pack(anchor="w")
        output_row = ttk.Frame(outer)
        output_row.pack(fill=X, pady=(6, 18))
        self.output_entry = ttk.Entry(output_row, textvariable=self.output_path)
        self.output_entry.pack(side=LEFT, fill=X, expand=True)
        ttk.Button(output_row, text="另存为…", command=self._choose_output).pack(
            side=RIGHT, padx=(10, 0)
        )

        ttk.Label(
            outer,
            text="原文件不会被修改。默认在同一目录生成“原文件名-wps.pptx”。",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(0, 22))

        actions = ttk.Frame(outer)
        actions.pack(fill=X)
        self.convert_button = ttk.Button(
            actions,
            text="开始转换",
            command=self._start_conversion,
            style="Primary.TButton",
        )
        self.convert_button.pack(side=LEFT)
        self.open_button = ttk.Button(
            actions,
            text="打开输出目录",
            command=self._open_output_folder,
            state=DISABLED,
        )
        self.open_button.pack(side=LEFT, padx=(12, 0))

        ttk.Separator(outer).pack(fill=X, pady=(24, 15))
        ttk.Label(
            outer,
            textvariable=self.status_text,
            style="Status.TLabel",
            wraplength=610,
            justify=LEFT,
        ).pack(anchor="w")

    def _choose_input(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择需要适配 WPS 的 PPTX",
            filetypes=[("PowerPoint 演示文稿", "*.pptx"), ("所有文件", "*.*")],
        )
        if not selected:
            return
        input_path = Path(selected)
        self.input_path.set(str(input_path))
        self.output_path.set(str(_default_output(input_path)))
        self.status_text.set("文件已选择，点击“开始转换”。")

    def _choose_output(self) -> None:
        current_input = self.input_path.get().strip()
        initial = (
            _default_output(Path(current_input))
            if current_input
            else Path("presentation-wps.pptx")
        )
        selected = filedialog.asksaveasfilename(
            parent=self.root,
            title="保存 WPS 兼容版本",
            defaultextension=".pptx",
            initialdir=str(initial.parent) if initial.parent != Path(".") else None,
            initialfile=initial.name,
            filetypes=[("PowerPoint 演示文稿", "*.pptx")],
        )
        if selected:
            self.output_path.set(selected)

    def _start_conversion(self) -> None:
        raw_input = self.input_path.get().strip()
        if not raw_input:
            messagebox.showwarning("请选择文件", "请先选择一个 PPTX 文件。", parent=self.root)
            return

        input_path = Path(raw_input)
        raw_output = self.output_path.get().strip()
        output_path = Path(raw_output) if raw_output else _default_output(input_path)
        self.output_path.set(str(output_path))

        overwrite = False
        if output_path.exists():
            overwrite = messagebox.askyesno(
                "输出文件已存在",
                f"文件已存在：\n{output_path}\n\n是否替换它？",
                parent=self.root,
            )
            if not overwrite:
                self.status_text.set("已取消；现有输出文件未被修改。")
                return

        self.convert_button.config(state=DISABLED)
        self.open_button.config(state=DISABLED)
        self.status_text.set("正在检查并转换，请稍候…")
        self.root.update_idletasks()

        worker = threading.Thread(
            target=self._convert_worker,
            args=(input_path, output_path, overwrite),
            daemon=True,
        )
        worker.start()

    def _convert_worker(
        self, input_path: Path, output_path: Path, overwrite: bool
    ) -> None:
        try:
            report = convert(input_path, output_path, overwrite=overwrite)
        except (CompatibilityError, OSError, zipfile.BadZipFile) as exc:
            message = str(exc)
            self.root.after(0, lambda: self._finish_error(message))
            return
        self.root.after(0, lambda: self._finish_success(output_path, report))

    def _finish_success(self, output_path: Path, report: object) -> None:
        self.convert_button.config(state=NORMAL)
        self.open_button.config(state=NORMAL)
        self.last_output = output_path.resolve()
        patched = getattr(report, "patched_slides", 0)
        compatible = getattr(report, "already_compatible_slides", 0)
        skipped = getattr(report, "skipped_slides", 0)
        summary = (
            f"转换成功：{patched} 页已处理，{compatible} 页原本已兼容，"
            f"{skipped} 页无旁白并跳过。\n输出：{self.last_output}"
        )
        self.status_text.set(summary)
        messagebox.showinfo("转换完成", summary, parent=self.root)

    def _finish_error(self, message: str) -> None:
        self.convert_button.config(state=NORMAL)
        self.status_text.set(f"转换失败：{message}")
        messagebox.showerror("转换失败", message, parent=self.root)

    def _open_output_folder(self) -> None:
        if self.last_output is None:
            return
        folder = self.last_output.parent
        try:
            if sys.platform == "win32":
                os.startfile(str(folder))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except OSError as exc:
            messagebox.showerror("无法打开目录", str(exc), parent=self.root)

    def _show_notices(self) -> None:
        notice_path = _resource_path("THIRD_PARTY_NOTICES.md")
        try:
            content = notice_path.read_text(encoding="utf-8")
        except OSError as exc:
            content = f"无法读取许可声明：{exc}"

        text, _dialog = self._new_text_dialog("第三方许可声明")
        text.insert(END, content)
        text.config(state=DISABLED)

    def _new_text_dialog(self, title: str) -> tuple[Text, Toplevel]:
        dialog = Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("720x520")
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill=BOTH, expand=True)
        text = Text(frame, wrap="word", padx=10, pady=10)
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=RIGHT, fill="y")
        text.pack(side=LEFT, fill=BOTH, expand=True)
        return text, dialog

    def _show_about(self) -> None:
        messagebox.showinfo(
            "关于",
            f"{APP_NAME}\n版本 {APP_VERSION}\n\n"
            "离线修复 PPTX 旁白在 WPS 中的自动播放。\n"
            "不会上传文件，也不会修改原文件。",
            parent=self.root,
        )


def main() -> int:
    if "--self-test" in sys.argv:
        root = Tk()
        root.withdraw()
        NarrationApp(root)
        root.update_idletasks()
        root.destroy()
        return 0
    root = Tk()
    NarrationApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
