import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

HEADERS = ["姓名", "证件类型", "证件号码", "出生日期", "性别"]


def parse_text(text):
    rows = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        # 按空白（空格/制表符）切分，连续空白视为一个分隔符
        parts = line.split()
        # 期望字段：姓 名 性别 证件号 出生日期，共 5 项
        # 注意：姓名本身可能含空格，但样例中“姓 名”是两个独立 token，
        # 所以按 5 项解析；若某行 token 数不足 5，跳过并记录。
        if len(parts) < 5:
            continue
        # 从右往左取固定字段，避免姓名含空格时错位：
        # 最后一项=出生日期，倒数第二=证件号，倒数第三=性别，
        # 前面剩下的全部作为“姓 名”
        birth = parts[-1].replace("-", "/")   # 出生日期年月日之间用 / 代替 -
        id_no = parts[-2]
        gender = parts[-3]
        name_tokens = parts[:-3]
        full_name = " ".join(name_tokens)     # 姓名之间用空格代替逗号
        rows.append([full_name, "护照", id_no, birth, gender])
    return rows


def convert_and_save():
    text = text_box.get("1.0", tk.END)
    rows = parse_text(text)
    if not rows:
        messagebox.showwarning("提示", "没有解析到有效数据，请检查文本格式。")
        return

    path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel 文件", "*.xlsx")],
        title="保存 Excel 文件"
    )
    if not path:
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "数据"

    # 写入表头并加粗
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # 写入数据
    for r in rows:
        ws.append(r)

    # 简单列宽调整
    widths = [28, 10, 16, 14, 8]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    wb.save(path)
    messagebox.showinfo("完成", f"已保存 {len(rows)} 条记录到：\n{path}")


root = tk.Tk()
root.title("文本转 Excel（护照信息）")
root.geometry("820x560")

tk.Label(root, text="请粘贴文本（每行一条：姓 名 性别 证件号 出生日期）：").pack(anchor="w", padx=10, pady=(10, 4))
text_box = tk.Text(root, width=100, height=24)
text_box.pack(padx=10, pady=4, fill="both", expand=True)

btn = tk.Button(root, text="转换并保存为 Excel", command=convert_and_save)
btn.pack(pady=10)

root.mainloop()