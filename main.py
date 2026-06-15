import tkinter as tk
from tkinter import messagebox

import json
import os

from tkinter import colorchooser

try:
    import win32com.client
except ImportError:
    win32com = None


# Excel用の色コードは「BGR形式」に近い指定になるため、
# RGBからExcel用の数値へ変換する関数を作る
def rgb_to_excel_color(r, g, b):
    return r + (g * 256) + (b * 256 * 256)

def excel_color_to_hex(color_value):
    color_value = int(color_value)

    r = color_value % 256
    g = (color_value // 256) % 256
    b = (color_value // 65536) % 256

    return f"#{r:02X}{g:02X}{b:02X}"

def hex_to_excel_color(color_hex):
    color_hex = color_hex.replace("#", "")

    r = int(color_hex[0:2], 16)
    g = int(color_hex[2:4], 16)
    b = int(color_hex[4:6], 16)

    return rgb_to_excel_color(r, g, b)

COLORS = {
    "#FFFF00": rgb_to_excel_color(255, 255, 0),     # 黄
    "#00B050": rgb_to_excel_color(0, 176, 80),      # 緑
    "#FF0000": rgb_to_excel_color(255, 0, 0),       # 赤
    "#7030A0": rgb_to_excel_color(112, 48, 160),    # 紫
    "#5B9BD5": rgb_to_excel_color(91, 155, 213),    # 青
    "#F4B183": rgb_to_excel_color(244, 177, 131),   # オレンジ
    "#D9D9D9": rgb_to_excel_color(217, 217, 217),   # 灰
}

FAVORITE_COLORS = {}
SAVE_FILE = "favorite_colors.json"

MAX_COLS = 7
MAX_FAVORITES = 14

current_mode = "cell"
last_cell_address = None
last_mode_text = None

COPIED_COLORS = {}

def set_mode(mode):
    global current_mode
    current_mode = mode

    if mode == "cell":
    
        cell_mode_btn.config(bg="#BFE3F5")
        font_mode_btn.config(bg="#E6E6E6")

    elif mode == "font":

        font_mode_btn.config(bg="#BFE3F5")
        cell_mode_btn.config(bg="#E6E6E6")
    
    update_status_label()

def update_status_label():
    global last_cell_address
    global last_mode_text

    excel = get_excel_app()

    cell_address = "不明"

    if excel is not None:
        try:
            selection = excel.Selection
            cell_address = selection.Address.replace("$", "")
        except Exception:
            cell_address = "不明"

    if current_mode == "cell":
        mode_text = "セル色"
    else:
        mode_text = "文字色"

    if cell_address == last_cell_address and mode_text == last_mode_text:
        return

    last_cell_address = cell_address
    last_mode_text = mode_text

    mode_label.config(
        text=f"{mode_text} ｜ {cell_address}"
    )

def auto_update_status():
    update_status_label()
    root.after(300, auto_update_status)

def get_excel_app():
    if win32com is None:
        messagebox.showerror(
            "エラー",
            "pywin32 がインストールされていません。\n\npip install pywin32 を実行してください。"
        )
        return None

    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        return excel
    except Exception:
        messagebox.showerror("エラー", "Excelが起動していません。")
        return None


def apply_color(color_value):
    excel = get_excel_app()
    if excel is None:
        return

    try:
        selection = excel.Selection

        if current_mode == "cell":
            selection.Interior.Color = color_value
        elif current_mode == "font":
            selection.Font.Color = color_value
        
        excel.Visible = True
        excel.Application.WindowState = -4143  # 通常表示
        excel.Application.ActiveWindow.Activate()   

    except Exception as e:
        messagebox.showerror(
            "エラー",
            f"Excelへの色付けに失敗しました。\n\n{e}"
        )
    
    update_status_label()

def pick_color():
    excel = get_excel_app()
    if excel is None:
        return

    try:
        selection = excel.Selection

        if current_mode == "cell":

            if selection.Interior.ColorIndex == -4142:
                messagebox.showinfo(
                    "確認",
                    "セルに色が設定されていません。"
                )
                return

            color_value = selection.Interior.Color

        elif current_mode == "font":

            # 文字色が「自動」の場合
            if selection.Font.ColorIndex == -4105:
                messagebox.showinfo(
                    "確認",
                    "文字色が自動設定のため、色を取得できません。"
                )
                return

            color_value = selection.Font.Color
        else:
            return

        color_value = int(color_value)
        color_hex = excel_color_to_hex(color_value)

        if color_hex in COPIED_COLORS:
            del COPIED_COLORS[color_hex]

        if len(COPIED_COLORS) >= MAX_COLS:
            oldest_color = next(iter(COPIED_COLORS))
            del COPIED_COLORS[oldest_color]

        COPIED_COLORS[color_hex] = color_value
        refresh_copied_buttons()

    except Exception as e:
        messagebox.showerror(
            "エラー",
            f"色の取得に失敗しました。\n\n{e}"
        )

def apply_copied_color(color_value):
    apply_color(color_value)

def refresh_copied_buttons():
    for widget in copied_frame.winfo_children():
        widget.destroy()

    create_color_buttons(
        copied_frame,
        COPIED_COLORS,
        can_register_favorite=True
    )

def save_favorite_colors():
    data = {
        "favorite_colors": list(FAVORITE_COLORS.keys())
    }

    with open(SAVE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def load_favorite_colors():
    if not os.path.exists(SAVE_FILE):
        return

    try:
        with open(SAVE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)

        for color_hex in data.get("favorite_colors", []):
            FAVORITE_COLORS[color_hex] = hex_to_excel_color(color_hex)

    except Exception as e:
        messagebox.showerror(
            "エラー",
            f"お気に入り色の読み込みに失敗しました。\n\n{e}"
        )

def add_favorite_color(color_hex, color_value):
    if color_hex in FAVORITE_COLORS:
        messagebox.showinfo("確認", "この色はすでに登録されています。")
        return

    if len(FAVORITE_COLORS) >= MAX_FAVORITES:
        oldest_color = next(iter(FAVORITE_COLORS))
        del FAVORITE_COLORS[oldest_color]

    FAVORITE_COLORS[color_hex] = color_value
    save_favorite_colors()
    refresh_favorite_buttons()

def choose_custom_color():
    color = colorchooser.askcolor(title="色を選択")

    if color[1] is None:
        return

    color_hex = color[1].upper()
    color_value = hex_to_excel_color(color_hex)

    add_favorite_color(color_hex, color_value)

def refresh_favorite_buttons():
    for widget in favorite_frame.winfo_children():
        widget.destroy()

    create_color_buttons(
        favorite_frame,
        FAVORITE_COLORS,
        can_register_favorite=False
    )

def clear_cell_color():
    excel = get_excel_app()
    if excel is None:
        return

    try:
        selection = excel.Selection
        selection.Interior.ColorIndex = -4142  # 塗りつぶしなし
    except Exception as e:
        messagebox.showerror(
            "エラー",
            f"塗りつぶしなしに戻せませんでした。\n\n{e}"
        )

root = tk.Tk()
root.title("Excel Palette")
root.geometry("260x290")
root.attributes("-topmost", True)

root.attributes("-alpha", 0.85)

root.configure(bg="#F3F3F3")

load_favorite_colors()

mode_button_style = {
    "width": 4,
    "relief": "flat",
    "bd": 0,
    "highlightthickness": 1,
    "bg": "#E6E6E6",
    "activebackground": "#DADADA"
}

mode_frame = tk.Frame(root, bg="#F3F3F3")
mode_frame.pack(pady=2)

cell_mode_btn = tk.Button(
    mode_frame,
    text="🖌",
    command=lambda: set_mode("cell"),
    **mode_button_style
)
cell_mode_btn.grid(row=0, column=0, padx=2)

font_mode_btn = tk.Button(
    mode_frame,
    text="A",
    command=lambda: set_mode("font"),
    **mode_button_style
)
font_mode_btn.grid(row=0, column=1, padx=2)

eyedropper_btn = tk.Button(
    mode_frame,
    text="🎯",
    command=pick_color,
    **mode_button_style
)
eyedropper_btn.grid(row=0, column=2, padx=2)

clear_btn = tk.Button(
    mode_frame,
    text="□",
    command=clear_cell_color,
    **mode_button_style
)
clear_btn.grid(row=0, column=3, padx=2)

custom_color_btn = tk.Button(
    mode_frame,
    text="＋",
    command=choose_custom_color,
    **mode_button_style
)
custom_color_btn.grid(row=0, column=4, padx=2)

mode_label = tk.Label(
    root,
    text="",
    font=("Meiryo", 9),
    fg="#666666",
    bg="#F3F3F3"
)
mode_label.pack(pady=(0, 2))
cell_mode_btn.config(bg="#BFE3F5")
auto_update_status()

def create_color_buttons(parent, color_dict, can_register_favorite=True):
    row = 0
    col = 0

    for color_hex, color_value in color_dict.items():
        btn = tk.Button(
            parent,
            text="",
            bg=color_hex,
            activebackground=color_hex,
            width=4,
            height=2,
            bd=0,
            relief="flat",
            highlightthickness=0,
            command=lambda v=color_value: apply_color(v)
        )

        if can_register_favorite:
            btn.bind(
                "<Button-3>",
                lambda event, h=color_hex, v=color_value: add_favorite_color(h, v)
            )

        btn.grid(row=row, column=col, padx=1, pady=1)

        col += 1
        if col >= MAX_COLS:
            col = 0
            row += 1

basic_label = tk.Label(
    root,
    text="標準色",
    font=("Meiryo", 8),
    fg="#666666",
    bg="#F3F3F3"
    )
basic_label.pack(pady=(2, 0))

frame = tk.Frame(root, bg="#F3F3F3")
frame.pack(pady=(0, 2))

create_color_buttons(frame, COLORS)

copy_label = tk.Label(
    root,
    text="スポイト色",
    font=("Meiryo", 8),
    fg="#666666",
    bg="#F3F3F3"
    )
copy_label.pack(pady=(3, 0))

copied_frame = tk.Frame(root, bg="#F3F3F3")
copied_frame.pack(pady=(0, 2))

create_color_buttons(
    copied_frame,
    COPIED_COLORS,
    can_register_favorite=True
)

favorite_label = tk.Label(
    root,
    text="お気に入り",
    font=("Meiryo", 8),
    fg="#666666",
    bg="#F3F3F3"
    )
favorite_label.pack(pady=(3, 0))

favorite_frame = tk.Frame(root, bg="#F3F3F3")
favorite_frame.pack(pady=(0, 2))

create_color_buttons(
    favorite_frame,
    FAVORITE_COLORS,
    can_register_favorite=False
)

root.mainloop()