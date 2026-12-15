"""批量提取 WPS 演示 .pptx 文件中的嵌入原图（仅 png/jpg）。

术语见 GLOSSARY.md：PPT 文件、嵌入原图、图片文件夹、输出根目录。
"""

from __future__ import annotations

import queue
import threading
import tkinter as tk
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg"}
MEDIA_PREFIX = "ppt/media/"


@dataclass
class ExtractResult:
    """单个 PPT 文件的提取结果。level 取值：ok / empty / error。"""

    pptx_path: Path
    level: str
    message: str
    folder: Path | None = None
    image_count: int = 0


def read_media_images(pptx_path: Path) -> list[tuple[str, bytes]]:
    """从 .pptx 包里读出 ppt/media 下所有 png/jpg 图片，返回 [(文件名, 字节内容)]。"""
    images: list[tuple[str, bytes]] = []
    with zipfile.ZipFile(pptx_path) as archive:
        for info in archive.infolist():
            if info.is_dir():
                continue
            name = info.filename.replace("\\", "/")
            if not name.startswith(MEDIA_PREFIX):
                continue
            filename = name.rsplit("/", 1)[-1]
            if Path(filename).suffix.lower() not in IMAGE_EXTENSIONS:
                continue
            images.append((filename, archive.read(info)))
    return images


def create_unique_image_folder(output_root: Path, pptx_path: Path) -> Path:
    """在输出根目录下为 PPT 新建同名图片文件夹；已存在则依次用 名称(2)、名称(3)…"""
    stem = pptx_path.stem
    candidate = output_root / stem
    index = 2
    while True:
        try:
            candidate.mkdir(exist_ok=False)
            return candidate
        except FileExistsError:
            candidate = output_root / f"{stem}({index})"
            index += 1


def extract_pptx(pptx_path: Path, output_root: Path) -> ExtractResult:
    """提取单个 PPT 文件的嵌入原图。失败只返回结果，不抛异常。"""
    if pptx_path.suffix.lower() != ".pptx":
        return ExtractResult(pptx_path, "error", "仅支持 .pptx 文件，已跳过")
    try:
        images = read_media_images(pptx_path)
    except (zipfile.BadZipFile, RuntimeError):
        return ExtractResult(pptx_path, "error", "无法打开，文件可能已损坏或设置了密码，已跳过")
    except (OSError, zlib.error) as exc:
        return ExtractResult(pptx_path, "error", f"读取失败：{exc}")
    if not images:
        return ExtractResult(pptx_path, "empty", "未找到 png/jpg 图片，未生成文件夹")
    try:
        folder = create_unique_image_folder(output_root, pptx_path)
        for filename, data in images:
            (folder / filename).write_bytes(data)
    except OSError as exc:
        return ExtractResult(pptx_path, "error", f"写入失败：{exc}")
    return ExtractResult(
        pptx_path,
        "ok",
        f"导出 {len(images)} 张图片",
        folder=folder,
        image_count=len(images),
    )


class ExtractorApp:
    """主窗口：多选 PPT 文件 → 选输出根目录 → 开始提取。"""

    LOG_STYLES = {
        "ok": "#1a7f37",
        "empty": "#8a6d1a",
        "error": "#c62828",
        "info": "#1f2329",
    }

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.files: list[Path] = []
        self.output_root: Path | None = None
        self.queue: queue.Queue = queue.Queue()
        self.running = False

        root.title("PPT 图片提取工具")
        root.geometry("780x600")
        root.minsize(640, 480)
        root.option_add("*Font", ("Microsoft YaHei UI", 10))

        self._build_ui()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=16)
        container.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            container,
            text="PPT 图片提取工具",
            font=("Microsoft YaHei UI", 15, "bold"),
        ).pack(anchor=tk.W)
        ttk.Label(
            container,
            text="从 WPS 演示的 .pptx 文件里批量取出嵌入的 png/jpg 原图，每个 PPT 生成一个同名图片文件夹。",
            foreground="#646a73",
        ).pack(anchor=tk.W, pady=(2, 12))

        files_frame = ttk.LabelFrame(container, text="1. 选择 PPT 文件（可多选）", padding=10)
        files_frame.pack(fill=tk.X)

        row = ttk.Frame(files_frame)
        row.pack(fill=tk.X)
        ttk.Button(row, text="选择 PPT 文件…", command=self._choose_files).pack(side=tk.LEFT)
        self.files_label = ttk.Label(row, text="还未选择文件", foreground="#646a73")
        self.files_label.pack(side=tk.LEFT, padx=(12, 0))

        self.files_list = tk.Listbox(files_frame, height=5, activestyle="none")
        self.files_list.pack(fill=tk.X, pady=(8, 0))

        output_frame = ttk.LabelFrame(container, text="2. 选择输出根目录", padding=10)
        output_frame.pack(fill=tk.X, pady=(12, 0))

        out_row = ttk.Frame(output_frame)
        out_row.pack(fill=tk.X)
        ttk.Button(out_row, text="选择输出目录…", command=self._choose_output_root).pack(side=tk.LEFT)
        self.output_label = ttk.Label(
            out_row, text="还未选择目录", foreground="#646a73", wraplength=560, justify=tk.LEFT
        )
        self.output_label.pack(side=tk.LEFT, padx=(12, 0), fill=tk.X, expand=True)

        action_frame = ttk.Frame(container)
        action_frame.pack(fill=tk.X, pady=(14, 8))
        self.start_button = ttk.Button(action_frame, text="开始提取", command=self._start)
        self.start_button.pack(side=tk.LEFT)
        self.progress = ttk.Progressbar(action_frame, mode="determinate")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(12, 0))

        log_frame = ttk.LabelFrame(container, text="提取结果", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            log_frame,
            height=10,
            wrap=tk.WORD,
            state=tk.DISABLED,
            relief=tk.FLAT,
            background="#f7f8fa",
            padx=8,
            pady=6,
        )
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        for level, color in self.LOG_STYLES.items():
            self.log_text.tag_configure(level, foreground=color)

        self.status_label = ttk.Label(container, text="请先选择 PPT 文件和输出目录。", foreground="#646a73")
        self.status_label.pack(anchor=tk.W, pady=(8, 0))
        self._refresh_ready_state()

    def _choose_files(self) -> None:
        if self.running:
            return
        selected = filedialog.askopenfilenames(
            title="选择 PPT 文件（可多选）",
            filetypes=[("PPT 文件", "*.pptx"), ("所有文件", "*.*")],
        )
        if not selected:
            return
        self.files = [Path(item) for item in selected]
        self.files_list.delete(0, tk.END)
        for path in self.files:
            self.files_list.insert(tk.END, path.name)
        self.files_label.configure(text=f"已选择 {len(self.files)} 个文件", foreground="#1f2329")
        self._refresh_ready_state()

    def _choose_output_root(self) -> None:
        if self.running:
            return
        selected = filedialog.askdirectory(title="选择输出根目录")
        if not selected:
            return
        self.output_root = Path(selected)
        self.output_label.configure(text=str(self.output_root), foreground="#1f2329")
        self._refresh_ready_state()

    def _refresh_ready_state(self) -> None:
        ready = bool(self.files) and self.output_root is not None and not self.running
        if ready:
            self.start_button.state(["!disabled"])
        else:
            self.start_button.state(["disabled"])

    def _start(self) -> None:
        if self.running:
            return
        if not self.files:
            messagebox.showwarning("提示", "请先选择 PPT 文件。")
            return
        if self.output_root is None:
            messagebox.showwarning("提示", "请先选择输出根目录。")
            return

        files = list(self.files)
        output_root = self.output_root
        self.running = True
        self._refresh_ready_state()
        self._clear_log()
        self.progress.configure(maximum=len(files), value=0)
        self.status_label.configure(text=f"正在提取 0/{len(files)} …", foreground="#1f2329")

        worker = threading.Thread(
            target=self._worker, args=(files, output_root), daemon=True
        )
        worker.start()
        self.root.after(80, self._poll_queue)

    def _worker(self, files: list[Path], output_root: Path) -> None:
        try:
            output_root.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self.queue.put(("fatal", f"无法创建输出目录：{exc}"))
            return
        for index, pptx_path in enumerate(files, 1):
            result = extract_pptx(pptx_path, output_root)
            self.queue.put(("result", index, result))
        self.queue.put(("done",))

    def _poll_queue(self) -> None:
        try:
            while True:
                item = self.queue.get_nowait()
                kind = item[0]
                if kind == "result":
                    _, index, result = item
                    self._append_result(result)
                    self.progress.configure(value=index)
                    self.status_label.configure(
                        text=f"正在提取 {index}/{self.progress['maximum']} …"
                    )
                elif kind == "fatal":
                    _, message = item
                    self._append_log(message, "error")
                elif kind == "done":
                    self._finish()
                    return
        except queue.Empty:
            pass
        self.root.after(80, self._poll_queue)

    def _finish(self) -> None:
        self.running = False
        self._refresh_ready_state()
        self.status_label.configure(text=f"全部完成，共处理 {len(self.files)} 个文件。", foreground="#1a7f37")

    def _append_result(self, result: ExtractResult) -> None:
        if result.level == "ok":
            line = f"[成功] {result.pptx_path.name}：{result.message} → {result.folder}"
        elif result.level == "empty":
            line = f"[无图片] {result.pptx_path.name}：{result.message}"
        else:
            line = f"[失败] {result.pptx_path.name}：{result.message}"
        self._append_log(line, result.level)

    def _append_log(self, line: str, style: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, line + "\n", style)
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _clear_log(self) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)


def main() -> None:
    root = tk.Tk()
    ExtractorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
