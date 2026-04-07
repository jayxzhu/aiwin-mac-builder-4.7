from pathlib import Path
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import fitz  # PyMuPDF
import openpyxl

APP_TITLE = "AIWIN 合格证批量生成工具（macOS）"
FONT_SIZE = 7
DEFAULT_OUTPUT_DIR = Path.home() / "Desktop" / "target"
TEXT_X = 295  # 与“品牌：AIWIN”一行中的文字左侧对齐
FIELD_RECTS = {
    "name": fitz.Rect(TEXT_X, 211, 420, 223),      # 产品名称
    "model": fitz.Rect(TEXT_X, 229, 420, 241),     # 产品型号
    "standard": fitz.Rect(TEXT_X, 247, 420, 259),  # 执行标准
    "date": fitz.Rect(TEXT_X, 265, 420, 277),      # 生产日期
}
FONT_CANDIDATES = [
    "/System/Library/Fonts/PingFang.ttc",
    "/Library/Fonts/SourceHanSansSC-Regular.otf",
    "/Library/Fonts/SourceHanSansCN-Regular.otf",
    "/Library/Fonts/SourceHanSans-Regular.otf",
    "/Library/Fonts/NotoSansCJKsc-Regular.otf",
    "/Library/Fonts/NotoSansCJK-Regular.ttc",
]


def normalize_value(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def detect_font_file():
    for font_path in FONT_CANDIDATES:
        p = Path(font_path)
        if p.exists():
            return p
    return None


def get_next_serial(target_dir: Path) -> int:
    nums = []
    for file in target_dir.glob("*.pdf"):
        if file.stem.isdigit():
            nums.append(int(file.stem))
    return (max(nums) + 1) if nums else 1


def draw_text(page, font_name, rect, text):
    if not text:
        return
    page.insert_textbox(
        rect,
        text,
        fontname=font_name,
        fontsize=FONT_SIZE,
        color=(0, 0, 0),
        align=fitz.TEXT_ALIGN_LEFT,
        lineheight=1.0,
        overlay=True,
    )


def fill_one_pdf(template_path: Path, output_path: Path, font_path: Path, a, b, c, d):
    doc = fitz.open(str(template_path))
    page = doc[0]
    font_name = "SourceHanSansCustom"
    page.insert_font(fontname=font_name, fontfile=str(font_path))

    draw_text(page, font_name, FIELD_RECTS["name"], normalize_value(a))
    draw_text(page, font_name, FIELD_RECTS["model"], normalize_value(b))
    draw_text(page, font_name, FIELD_RECTS["standard"], normalize_value(c))
    draw_text(page, font_name, FIELD_RECTS["date"], normalize_value(d))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path), garbage=4, deflate=True)
    doc.close()


class CertificateApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("780x430")
        self.root.resizable(False, False)

        self.template_var = tk.StringVar()
        self.excel_var = tk.StringVar()
        self.output_var = tk.StringVar(value=str(DEFAULT_OUTPUT_DIR))
        self.font_var = tk.StringVar()

        auto_font = detect_font_file()
        if auto_font:
            self.font_var.set(str(auto_font))

        self._build_ui()

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=18)
        frame.pack(fill="both", expand=True)

        title = ttk.Label(frame, text=APP_TITLE, font=("Helvetica", 16, "bold"))
        title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 12))

        desc = (
            "功能说明：从 Excel 第2行开始读取 A/B/C/D 列，分别填入产品名称、产品型号、执行标准、生产日期。\n"
            "默认字体：思源黑体（未安装时可手动选择字体文件）；字号：7；默认输出目录：桌面 target 文件夹。"
        )
        ttk.Label(frame, text=desc, justify="left").grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 16))

        self._add_file_row(frame, 2, "PDF 模板文件", self.template_var, self.choose_template)
        self._add_file_row(frame, 3, "Excel 数据文件", self.excel_var, self.choose_excel)
        self._add_file_row(frame, 4, "输出文件夹", self.output_var, self.choose_output_dir)
        self._add_file_row(frame, 5, "思源黑体文件", self.font_var, self.choose_font)

        ttk.Label(frame, text="提示：如果你的 Mac 未安装思源黑体，可手动选择字体文件；否则可直接使用系统自动识别结果。", foreground="#666666").grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(4, 12)
        )

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=7, column=0, columnspan=3, sticky="w", pady=(10, 12))

        ttk.Button(btn_frame, text="开始生成", command=self.generate).pack(side="left", padx=(0, 10))
        ttk.Button(btn_frame, text="退出程序", command=self.root.destroy).pack(side="left")

        ttk.Label(frame, text="运行日志：").grid(row=8, column=0, sticky="w")
        self.log_text = tk.Text(frame, width=92, height=11, font=("Menlo", 10))
        self.log_text.grid(row=9, column=0, columnspan=3, sticky="nsew", pady=(6, 0))

        frame.columnconfigure(1, weight=1)

    def _add_file_row(self, parent, row, label, variable, command):
        ttk.Label(parent, text=label, width=12).grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=variable, width=74).grid(row=row, column=1, sticky="ew", padx=8)
        ttk.Button(parent, text="选择...", command=command, width=10).grid(row=row, column=2, sticky="e")

    def log(self, message):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def choose_template(self):
        file_path = filedialog.askopenfilename(
            title="请选择 PDF 模板文件",
            filetypes=[("PDF 文件", "*.pdf")],
        )
        if file_path:
            self.template_var.set(file_path)

    def choose_excel(self):
        file_path = filedialog.askopenfilename(
            title="请选择 Excel 数据文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if file_path:
            self.excel_var.set(file_path)

    def choose_output_dir(self):
        folder = filedialog.askdirectory(title="请选择输出文件夹")
        if folder:
            self.output_var.set(folder)

    def choose_font(self):
        file_path = filedialog.askopenfilename(
            title="请选择思源黑体字体文件",
            filetypes=[("字体文件", "*.otf *.ttf *.ttc"), ("所有文件", "*.*")],
        )
        if file_path:
            self.font_var.set(file_path)

    def validate_inputs(self):
        template_path = Path(self.template_var.get().strip())
        excel_path = Path(self.excel_var.get().strip())
        output_dir = Path(self.output_var.get().strip())
        font_path = Path(self.font_var.get().strip()) if self.font_var.get().strip() else None

        if not template_path.exists():
            raise FileNotFoundError("请先选择有效的 PDF 模板文件。")
        if not excel_path.exists():
            raise FileNotFoundError("请先选择有效的 Excel 数据文件。")
        if font_path is None or not font_path.exists():
            raise FileNotFoundError("未找到思源黑体字体文件，请手动选择。")

        return template_path, excel_path, output_dir, font_path

    def generate(self):
        try:
            template_path, excel_path, output_dir, font_path = self.validate_inputs()
            self.log_text.delete("1.0", "end")
            self.log(f"已选择模板：{template_path}")
            self.log(f"已选择Excel：{excel_path}")
            self.log(f"输出目录：{output_dir}")
            self.log(f"字体文件：{font_path}")
            self.log("开始处理...")

            wb = openpyxl.load_workbook(str(excel_path), data_only=True)
            ws = wb.active

            output_dir.mkdir(parents=True, exist_ok=True)
            serial = get_next_serial(output_dir)
            generated = 0

            for row_idx in range(2, ws.max_row + 1):
                a = ws[f"A{row_idx}"].value
                b = ws[f"B{row_idx}"].value
                c = ws[f"C{row_idx}"].value
                d = ws[f"D{row_idx}"].value

                if all(v in (None, "") for v in (a, b, c, d)):
                    continue

                output_pdf = output_dir / f"{serial}.pdf"
                fill_one_pdf(template_path, output_pdf, font_path, a, b, c, d)
                generated += 1
                self.log(f"第 {row_idx} 行已完成 -> {output_pdf}")
                serial += 1

            if generated == 0:
                messagebox.showinfo("完成", "Excel 从第2行开始没有可处理的数据。")
                self.log("未发现可处理数据。")
            else:
                messagebox.showinfo("完成", f"已生成 {generated} 个 PDF 文件。")
                self.log(f"处理完成，共生成 {generated} 个 PDF 文件。")

        except Exception as e:
            messagebox.showerror("错误", str(e))
            self.log(f"发生错误：{e}")


def main():
    root = tk.Tk()
    CertificateApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
