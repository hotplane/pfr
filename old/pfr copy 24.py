# -*- coding: utf-8 -*-”

'''
Created on 2026年11月21日
@author: hotplane
version: 0.1
Description: 1.由AGC程序修改过来
  
'''
import tkinter
from tkinter import messagebox, filedialog, Entry, Label, Button, Checkbutton, Frame, Scrollbar, ttk, simpledialog
from tkinter.filedialog import askopenfilename
from tkinter import END, HORIZONTAL, VERTICAL, CENTER, BOTTOM, TOP, LEFT, RIGHT, BOTH, N, S, E, W, X, Y
from tkinter import Text
#import tkinter.messagebox
import openpyxl 
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment 
import re 
import math
import os
import sys
from dataclasses import dataclass, field
from docx import Document
from docx.shared import Pt, RGBColor, Cm
# from docx.oxml import parse_xml  # 插入表格用的库文件 
# from docx.enum.text import WD_ALIGN_PARAGRAPH
from copy import deepcopy
import time as systime
from datetime import datetime, date, time, timedelta
from dateutil import parser
from PIL import Image, ImageDraw, ImageFont, ImageTk
# 调用配置文件的模块
import configparser
import json
# 修改目录用的模块
import win32com.client as win32
from win32com.client import constants
# 打包文件
import shutil
import pickle
import atexit
# 描述文字
import PFRdes  

"""全局变量"""
@dataclass
class UnitInfo:
    """
    机组信息类，用于存储和管理机组的基本信息
    """
    unit_name: str = ''  # 机组名称，字符串类型
    unit_no: int = 1     # 机组编号，整数类型，默认值为1
    unit_cap: int = 1    # 机组容量，整数类型，默认值为0
    unit_date: date = field(default_factory=date.today)
    unit_condition: int = 0 #机组工况：0纯凝工况，1：供热工况
    unit_type: int = 0 #机组类型编码：0：燃煤；1：燃气
    speed_type: int = 0 #转速类型编码：0：实际-设定；1：设定-实际
    speed_droop: float = 4.5 #转速不等率（%）

unit_info = UnitInfo() # 机组信息数据


data_info = {} # 所有数据
data_tree_item_keys = {}
data_speedfun = [] # 转速不等率函数
statisic_data = {} # 最终统计数据，用于生成报告
standard_droop = 0.05 # 不等率计算标准
LOAD_POINT_TOLERANCE_PERCENT = 0.5 # 负荷点容差百分比
# 数据标准
data_standard = {}
standard_ini_path = ''
# 报告周期顺序（拖拽/修改周期后的顺序，未调整前为空列表）
report_cycle_order = []
# 最近生成/导出的数据文件名，避免未生成时直接访问未定义变量
excelfilename = ""
docfilename = ""

# 机组类型编码与名称映射（数据标准/报告统一使用）
UNIT_TYPE_NAMES = {
    0: "常规燃煤机组",
    1: "燃机",
}
UNIT_CONDITION_NAMES = {
    0: "纯凝工况",
    1: "供热工况",
}


def unit_type_keydes():
    '''返回当前机组类型对应的标准名称，未设置时返回 None'''
    return UNIT_TYPE_NAMES.get(unit_info.unit_type)

#时间单独输入框的类
class TimeEntry(tkinter.Frame):
    def __init__(self, master, value, font):
        super().__init__(master)
        self.parts = []
        time_parts = value.split(":")
        if len(time_parts) != 3:
            raise ValueError("时间必须包含时、分、秒")
        for index, part in enumerate(time_parts):
            if index:
                Label(self, text=":", font=font).grid(row=0, column=index * 2 - 1)
            entry = Entry(self, width=2, font=font, bd=2, justify=CENTER)
            entry.grid(row=0, column=index * 2, padx=1, pady=2)
            entry.insert(0, part)
            self.parts.append(entry)

    def get(self):
        return ":".join(part.get() for part in self.parts)

    def set(self, value):
        time_parts = value.split(":")
        if len(time_parts) != 3:
            raise ValueError("时间必须包含时、分、秒")
        for entry, part in zip(self.parts, time_parts):
            entry.delete(0, END)
            entry.insert(0, part)

# 输入值超出范围异常类
class InputValueOut(Exception):
    def __init__(self, message):
        self.message = message
        super().__init__(message)

##########################################01基本信息对话框函数############################
# btn1 基本信息按钮响应函数
def btn_infowin(lb_main_info, x, y):
    '''基本信息响应函数-btn1(基本信息）'''
    baseinfo_window = tkinter.Toplevel()
    baseinfo_window.title("基本信息")
    baseinfo_window.geometry('{}x{}+{}+{}'.format(500, 200, x, y))
    baseinfo_window.grab_set()
    for row in range(3):
        baseinfo_window.grid_rowconfigure(row, weight=1, uniform="unit_options")

    lb1 = Label(baseinfo_window, text='厂名', font=('宋体', 14), fg='blue')
    lb1.grid(row=0, column=0)
    en1 = Entry(baseinfo_window, bd=5)
    en1.grid(row=0, column=1)
    en1.insert(0, unit_info.unit_name)
    # unit_info.unit_name=en1.get()

    lb2 = Label(baseinfo_window, text='机组编号', font=('宋体', 14), fg='blue')
    lb2.grid(row=1, column=0)
    en2 = Entry(baseinfo_window, bd=5)
    en2.grid(row=1, column=1)
    en2.insert(0, unit_info.unit_no)
    # unit_info.unit_no=en2.get()

    lb3 = Label(baseinfo_window, text='机组容量', font=('宋体', 14), fg='blue')
    lb3.grid(row=2, column=0)
    en3 = Entry(baseinfo_window, bd=5)
    en3.grid(row=2, column=1)
    en3.insert(0, unit_info.unit_cap)
    
    lb4 = Label(baseinfo_window, text='试验日期', font=('宋体', 14), fg='blue')
    lb4.grid(row=3, column=0)
    en4 = Entry(baseinfo_window, bd=5)
    en4.grid(row=3, column=1)
    date_str = unit_info.unit_date.strftime("%Y-%m-%d")
    en4.insert(0, date_str)

    # 机组类型 Combobox
    lb5 = Label(baseinfo_window, text='机组类型', font=('宋体', 14), fg='blue')
    lb5.grid(row=0, column=2)   
    combo_type = ttk.Combobox(
        baseinfo_window,
        values=list(UNIT_TYPE_NAMES.values()),
        state="readonly"
    )
    combo_type.grid(row=0, column=3, padx=0, pady=5)#, columnspan=2
    combo_type.set(UNIT_TYPE_NAMES.get(unit_info.unit_type, "***"))
    def on_select_type(event):
        name_to_type = {v: k for k, v in UNIT_TYPE_NAMES.items()}
        unit_info.unit_type = name_to_type.get(combo_type.get(), -1)
    combo_type.bind("<<ComboboxSelected>>", on_select_type)

    # 运行工况 Combobox
    lb6 = Label(baseinfo_window, text='运行工况', font=('宋体', 14), fg='blue')
    lb6.grid(row=1, column=2)
    combo_unit_condition = ttk.Combobox(
        baseinfo_window,
        values=list(UNIT_CONDITION_NAMES.values()),
        state="readonly"
    )
    combo_unit_condition.grid(row=1, column=3, padx=0, pady=5)
    combo_unit_condition.set(
        UNIT_CONDITION_NAMES.get(unit_info.unit_condition, "***")
    )

    def on_select_unit_condition(event):
        condition_to_code = {
            name: code for code, name in UNIT_CONDITION_NAMES.items()
        }
        unit_info.unit_condition = condition_to_code.get(
            combo_unit_condition.get(), -1
        )

    combo_unit_condition.bind(
        "<<ComboboxSelected>>", on_select_unit_condition
    )

    # 转差类型 Combobox
    lb7 = Label(baseinfo_window, text='转差类型', font=('宋体', 14), fg='blue')
    lb7.grid(row=2, column=2)
    combo_condition = ttk.Combobox(
        baseinfo_window,
        values=["实际-设定", "设定-实际",], 
        state="readonly"  
    ) 
    combo_condition.grid(row=2, column=3, padx=0, pady=5)#, columnspan=2

    match unit_info.speed_type:
        case 0:
            combo_condition.set("实际-设定") 
        case 1:
            combo_condition.set("设定-实际")
        case _:
            combo_condition.set("***")
    def on_select_condition(event):
        match combo_condition.get():
            case "实际-设定":
                unit_info.speed_type = 0
            case "设定-实际":
                unit_info.speed_type = 1
            case _:
                unit_info.speed_type = -1
    combo_condition.bind("<<ComboboxSelected>>", on_select_condition)

    lb8 = Label(baseinfo_window, text='转速不等率', font=('宋体', 14), fg='blue')
    lb8.grid(row=3, column=2)
    en8 = Entry(baseinfo_window, bd=5)
    en8.grid(row=3, column=3)
    en8.insert(0, unit_info.speed_droop)


    separator = ttk.Separator(baseinfo_window, orient="horizontal")
    separator.grid(row=4, column=0, columnspan=10, sticky="ew", padx=5, pady=10)

    # 转差曲线
    btn_curve = Button(
        baseinfo_window,
        text='转差-负荷曲线',
        command=lambda: btn_slip_load_curve(baseinfo_window, x, y)
    )
    btn_curve.grid(row=7, column=0, columnspan=3, padx=5, pady=5)
    

    btn1 = Button(baseinfo_window, text='确定',command=lambda: btn_infowin_ack(en1, en2, en3, en4, lb_main_info))
    btn1.grid(row=7, column=2, columnspan=1, padx=0, pady=5)
    btn2 = Button(baseinfo_window, text='关闭',command=baseinfo_window.destroy)
    btn2.grid(row=7, column=3, columnspan=1,  padx=0, pady=10)
  
    baseinfo_window.wait_window()
    baseinfo_window.destroy()

# 转差-负荷曲线
def _slip_load_chart(slip_values, load_values):
    """Create the preview/export image for the slip-load curve."""
    width, height = 900, 480
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    font = None
    for font_name in ("msyh.ttc", "simhei.ttf", "simsun.ttc"):
        font_path = os.path.join(fonts_dir, font_name)
        if os.path.isfile(font_path):
            font = ImageFont.truetype(font_path, 16)
            break
    if font is None:
        font = ImageFont.load_default()
    title_font = ImageFont.truetype(font.path, 22) if hasattr(font, "path") else font

    plot_left, plot_top = 105, 65
    plot_right, plot_bottom = 820, 390
    x_min, x_max = -20.0, 20.0
    max_load = max((abs(value) for value in load_values), default=0.0)
    y_limit = max(10, int(math.ceil(max_load / 10.0) * 10))
    y_min, y_max = -float(y_limit), float(y_limit)

    def to_canvas(x_value, y_value):
        x = plot_left + (x_value - x_min) / (x_max - x_min) * (plot_right - plot_left)
        y = plot_bottom - (y_value - y_min) / (y_max - y_min) * (plot_bottom - plot_top)
        return x, y

    draw.rectangle((8, 8, width - 9, height - 9), outline="#888888")
    draw.text((width / 2, 34), "负荷MW", fill="black", font=title_font, anchor="mm")

    zero_x, zero_y = to_canvas(0, 0)
    axis_color = "#888888"
    draw.line((plot_left, zero_y, plot_right, zero_y), fill=axis_color, width=1)
    draw.line((zero_x, plot_top, zero_x, plot_bottom), fill=axis_color, width=1)

    for x_tick in range(-20, 31, 10):
        tick_x, _ = to_canvas(x_tick, 0)
        draw.line((tick_x, zero_y - 4, tick_x, zero_y + 4), fill=axis_color, width=1)
        draw.text((tick_x, zero_y + 18), str(x_tick), fill="black", font=font, anchor="mm")

    for y_tick in range(-y_limit, y_limit + 1, 10):
        _, tick_y = to_canvas(0, y_tick)
        draw.line((zero_x - 4, tick_y, zero_x + 4, tick_y), fill=axis_color, width=1)
        draw.text((zero_x - 12, tick_y), str(y_tick), fill="black", font=font, anchor="rm")

    for index in range(len(slip_values) - 1):
        x1, y1 = slip_values[index], load_values[index]
        x2, y2 = slip_values[index + 1], load_values[index + 1]
        if x_min <= x1 <= x_max and x_min <= x2 <= x_max:
            draw.line((*to_canvas(x1, y1), *to_canvas(x2, y2)), fill="#4F81BD", width=4)
    if len(slip_values) == 1 and x_min <= slip_values[0] <= x_max:
        point_x, point_y = to_canvas(slip_values[0], load_values[0])
        draw.ellipse(
            (point_x - 4, point_y - 4, point_x + 4, point_y + 4),
            fill="#4F81BD"
        )

    draw.text((plot_right - 4, zero_y - 18), "转差 r/min", fill="black", font=font, anchor="rs")
    legend_y = 440
    legend_x = width // 2 - 60
    draw.line((legend_x, legend_y, legend_x + 42, legend_y), fill="#4F81BD", width=4)
    draw.text((legend_x + 50, legend_y), "负荷变化", fill="black", font=font, anchor="lm")
    return image

#   生成转差-负荷曲线按钮
def btn_slip_load_curve(parent, x, y):
    """Open the editable slip/load table and curve preview."""
    global data_speedfun

    curve_window = tkinter.Toplevel(parent)
    curve_window.title("转差-负荷曲线")
    curve_window.geometry("1000x760+{}+{}".format(max(0, x), max(0, y)))
    curve_window.transient(parent)
    curve_window.grab_set()

    if data_speedfun:
        slip_values = [f"{slip:g}" for slip, _ in data_speedfun]
        load_values = [f"{load:g}" for _, load in data_speedfun]
    else:
        slip_values = ["-135", "-15.5", "-2", "2", "15.5", "135"]
        load_values = ["32", "32", "0", "0", "-32", "-32"]
    entries = [[], []]

    count_frame = Frame(curve_window)
    count_frame.pack(fill=X, padx=10, pady=(8, 4))
    Label(count_frame, text="列数（1-30）：").pack(side=LEFT)
    column_count = tkinter.StringVar(value=str(len(slip_values)))
    ttk.Spinbox(
        count_frame, from_=1, to=30, width=5, textvariable=column_count
    ).pack(side=LEFT, padx=(0, 8))
    table_frame = Frame(curve_window)
    table_frame.pack(fill=X, padx=10)
    table_canvas = tkinter.Canvas(table_frame, height=92, highlightthickness=0)
    table_scroll = ttk.Scrollbar(table_frame, orient=HORIZONTAL, command=table_canvas.xview)
    table_canvas.configure(xscrollcommand=table_scroll.set)
    table_canvas.pack(fill=X)
    table_scroll.pack(fill=X)
    table_inner = Frame(table_canvas)
    table_canvas_window = table_canvas.create_window(
        (0, 0), window=table_inner, anchor="nw"
    )
    table_inner.bind(
        "<Configure>",
        lambda event: table_canvas.configure(
            scrollregion=table_canvas.bbox("all")
        )
    )

    def render_table():
        for widget in table_inner.winfo_children():
            widget.destroy()
        entries[0].clear()
        entries[1].clear()
        Label(table_inner, text="参数", width=14).grid(row=0, column=0, padx=2, pady=2)
        for column in range(len(slip_values)):
            Label(table_inner, text=str(column + 1), width=10).grid(
                row=0, column=column + 1, padx=2, pady=2
            )
        for row, (label, values) in enumerate(
            (("转差 (r/min)", slip_values), ("负荷 (MW)", load_values)), start=1
        ):
            Label(table_inner, text=label, width=14).grid(
                row=row, column=0, padx=2, pady=2
            )
            for column, value in enumerate(values):
                entry = Entry(table_inner, width=10, justify=CENTER)
                entry.grid(row=row, column=column + 1, padx=2, pady=2)
                entry.insert(0, value)
                entries[row - 1].append(entry)
        table_canvas.itemconfigure(table_canvas_window, height=100)
        table_canvas.configure(scrollregion=table_canvas.bbox("all"))

    def apply_column_count():
        try:
            new_count = int(column_count.get())
        except ValueError:
            messagebox.showerror("列数错误", "列数必须是 1 到 30 之间的整数。", parent=curve_window)
            return
        if not 1 <= new_count <= 30:
            messagebox.showerror("列数错误", "列数必须是 1 到 30 之间的整数。", parent=curve_window)
            return

        current_slips = [entry.get() for entry in entries[0]]
        current_loads = [entry.get() for entry in entries[1]]
        if new_count < len(slip_values) and any(
            value.strip() for value in current_slips[new_count:] + current_loads[new_count:]
        ):
            if not messagebox.askyesno(
                "确认减少列数", "减少列数会删除末尾数据，是否继续？", parent=curve_window
            ):
                column_count.set(str(len(slip_values)))
                return
        slip_values[:] = (current_slips + [""] * new_count)[:new_count]
        load_values[:] = (current_loads + [""] * new_count)[:new_count]
        render_table()

    count_button = Button(count_frame, text="应用列数", command=apply_column_count)
    count_button.pack(side=LEFT)
    render_table()

    chart_image = _slip_load_chart(
        [float(value) for value in slip_values],
        [float(value) for value in load_values]
    )
    chart_photo = ImageTk.PhotoImage(chart_image)
    preview = Label(curve_window, image=chart_photo)
    preview.image = chart_photo
    preview.pack(padx=10, pady=5)

    def draw_curve():
        global data_speedfun

        parsed_slips = []
        parsed_loads = []
        for index, (slip_entry, load_entry) in enumerate(zip(*entries), start=1):
            try:
                slip = float(slip_entry.get())
                load = float(load_entry.get())
            except ValueError:
                messagebox.showerror(
                    "输入错误", f"第 {index} 列转差和负荷必须填写有效数字。",
                    parent=curve_window
                )
                return False
            if not math.isfinite(slip) or not math.isfinite(load):
                messagebox.showerror(
                    "输入错误", f"第 {index} 列转差和负荷必须是有限数值。",
                    parent=curve_window
                )
                return False
            parsed_slips.append(slip)
            parsed_loads.append(load)

        updated_image = _slip_load_chart(parsed_slips, parsed_loads)
        updated_photo = ImageTk.PhotoImage(updated_image)
        preview.configure(image=updated_photo)
        preview.image = updated_photo
        curve_window.chart_image = updated_image
        data_speedfun = list(zip(parsed_slips, parsed_loads))
        return True

    curve_window.chart_image = chart_image
    draw_button = Button(curve_window, text="绘制/更新曲线", command=draw_curve)
    draw_button.pack(pady=(4, 8))

    def save_chart():
        if not draw_curve():
            return
        output_path = filedialog.asksaveasfilename(
            parent=curve_window,
            title="保存转差-负荷曲线",
            defaultextension=".png",
            filetypes=[
                ("PNG 图片", "*.png"),
                ("JPEG 图片", "*.jpg"),
                ("JPEG 图片", "*.jpeg"),
                ("所有文件", "*.*")
            ]
        )
        if not output_path:
            return
        try:
            curve_window.chart_image.save(output_path)
        except (OSError, ValueError) as error:
            messagebox.showerror("保存失败", f"无法保存图片：\n{error}", parent=curve_window)
            return
        messagebox.showinfo("保存成功", f"图片已保存到：\n{output_path}", parent=curve_window)

    save_button = Button(curve_window, text="保存图片", command=save_chart)
    save_button.pack(pady=(0, 8))

    curve_window.wait_window()


# 基本信息在主界面的显示函数 按钮响应函数
def btn_infowin_ack(_en1, _en2, _en3, _en4, lb_main_info):  # 基本信息窗口，确定按钮函数
    '''
    基本信息窗口，确定按钮函数
    '''
    if _en1.get() != "":
        unit_info.unit_name = _en1.get()
    else:
        unit_info.unit_name = ''

    if _en2.get() != "":
        unit_no_str = _en2.get()
    else:
        unit_no_str = '1'

    if _en3.get() != "":
        unit_cap_str = _en3.get()
    else:
        unit_cap_str = '660'
        
    try:
        unit_info.unit_date = datetime.strptime(_en4.get(), "%Y-%m-%d")
        # print(type(unit_info.unit_date.strftime('%Y-%m-%d')),unit_info.unit_date.strftime('%Y-%m-%d'))
    except ValueError as e:
        tkinter.messagebox.showinfo('Tips',  f'基本信息输入有误，请重新输入!, {e}!')
        return
    
    try:
        unit_info.unit_no = int(unit_no_str)
        unit_info.unit_cap = int(unit_cap_str)
    except ValueError as e:
        tkinter.messagebox.showinfo('Tips',  f'容量、编号数据出错{e}!')
        return
    speed_type_text = {
        0: "实际-设定",
        1: "设定-实际",
    }.get(unit_info.speed_type, "***")
    unit_condition_text = UNIT_CONDITION_NAMES.get(
        unit_info.unit_condition, "***"
    )
    # 校验通过后再更新主界面标签
    lb_main_info.config(text="电厂名称：" + unit_info.unit_name + "  机组编号："
                        + unit_no_str + "号" + "   机组容量："
                        + unit_cap_str+"MW" + "   运行工况："
                        + unit_condition_text + "   转差类型："
                        + speed_type_text +"   试验日期："
                        + unit_info.unit_date.strftime('%Y-%m-%d')
                        )
##########################################01基本信息对话框函数完毕

##########################################02增加数据响应函数############################
# 是否修改日期，在增加数据、修改数据窗口中应用
def btn_modfiydate(btn3, en3_date, en6_date, en9_date):
    '''增加数据、修改数据窗口，日期entry设置是否可以修改
    '''
    # 如果按钮的文本为"修改日期"
    if btn3.cget("text") == "修改日期":
        # 将日期输入框设置为可编辑状态
        en3_date.config(state='normal')
        en6_date.config(state='normal')
        en9_date.config(state='normal')
        # 将按钮的文本设置为"禁止修改"
        btn3.config(text="禁止修改")
    else:
        # 将日期输入框设置为不可编辑状态
        en3_date.config(state='disabled')
        en6_date.config(state='disabled')
        en9_date.config(state='disabled')
        # 将按钮的文本设置为"修改日期"
        btn3.config(text="修改日期")

# btn2 添加数据按钮响应函数
# 配合增加数据窗口使用的窗口数据动态更新函数
def bind_dynamic_update(
    source, callback, sequences=("<KeyRelease>", "<<Paste>>", "<<Cut>>")
):
    if isinstance(source, tkinter.Variable):
        source.trace_add("write", lambda *_: callback(source))
        return

    def schedule_update(event):
        event.widget.after_idle(callback, event.widget)

    for sequence in sequences:
        source.bind(sequence, schedule_update)
'''
# 数据校验函数
def checkdata(value, data_type, min_value=None, max_value=None):
    """
    按指定类型检查并转换输入值；无效时显示错误提示并返回 None。
    """
    type_names = {
        float: "浮点数",
        int: "整数",
        str: "字符串",
        datetime: "日期时间",
    }
    type_name = type_names.get(data_type, getattr(data_type, "__name__", str(data_type)))

    try:
        if data_type is str:
            if value is None:
                raise ValueError("内容不能为空")
            converted = str(value)
        elif data_type is datetime:
            if isinstance(value, datetime):
                converted = value
            elif isinstance(value, date):
                converted = datetime.combine(value, time.min)
            else:
                text = str(value).strip()
                if not text or re.fullmatch(r"\d{1,2}:\d{2}(:\d{2})?", text):
                    raise ValueError("日期时间必须包含日期")
                normalized = re.sub(r"[年月]", "-", text).replace("日", " ")
                converted = parser.parse(normalized)
        else:
            converted = data_type(value)
    except (TypeError, ValueError, OverflowError) as error:
        messagebox.showerror(
            "输入错误", f"输入内容不是有效的{type_name}：{error}"
        )
        return None

    if data_type in (float, int):
        if isinstance(converted, float) and not math.isfinite(converted):
            messagebox.showerror("输入错误", "数值必须是有限值")
            return None
        try:
            if min_value is not None and converted < min_value:
                messagebox.showerror("输入错误", f"数值不能小于 {min_value}")
                return None
            if max_value is not None and converted > max_value:
                messagebox.showerror("输入错误", f"数值不能大于 {max_value}")
                return None
        except TypeError as error:
            messagebox.showerror("校验设置错误", f"数值上下限类型不正确：{error}")
            return None
    elif min_value is not None or max_value is not None:
        messagebox.showerror("校验设置错误", "只有整数和浮点数支持数值上下限")
        return None

    return converted
'''
################ 主界面增加数据按钮响应函数###########
class AddDataDialog(tkinter.Toplevel):
    def __init__(
        self, x, y, btn_calc, table, initial_record=None, edit_key=None
    ):
        super().__init__()
        _build_add_data_dialog(
            self, x, y, btn_calc, table, initial_record, edit_key
        )


class ModifyDataDialog(AddDataDialog):
    def __init__(self, x, y, btn_modify, table, initial_record, edit_key):
        super().__init__(
            x, y, btn_modify, table, initial_record, [edit_key]
        )


def btn_addwin(x, y, btn_calc, table):  # 增加数据窗口
    AddDataDialog(x, y, btn_calc, table)


def _build_add_data_dialog(
    addinfo_window, x, y, btn_calc, table, initial_record=None, edit_key=None
):

    '''增加数据窗口'''
    #数据定义
    # list_load = []
    # list_speed = []
    # time_start = datetime.now()
    # list_test_before = []
    # list_test_after = []
    # list_process = []
    # list_result = []
    # list_flag = []

    is_editing = initial_record is not None
    addinfo_window.title("修改数据" if is_editing else "增加数据")
    addinfo_window.geometry('{}x{}+{}+{}'.format(840, 500, x, y))
    addinfo_window.resizable(width=False, height=False)

    for row in range(18):
        addinfo_window.grid_rowconfigure(row, pad=4)

    addinfo_window.grab_set()
    right_separator = Frame(addinfo_window, width=2, bg='black')
    right_separator.place(x=660, rely=0.01, relheight=0.82)
    # addinfo_window.overrideredirect(True)
    font = ('宋体', 13)
    fg = 'blue'
    # 输入数据
    # 第0行 负荷点
    lb00 = Label(addinfo_window, text='负荷点(MW):', font=font, fg=fg)
    lb00.grid(row=0, column=0)
    en01 = Entry(addinfo_window, width=6, font=font, bd=2)
    en01.grid(row=0, column=1, sticky='w', pady=2)
     
    lb02 = Label(addinfo_window, text='负荷点(%):', font=font, fg=fg)
    lb02.grid(row=0, column=2)
    en03 = Entry(addinfo_window, width=6, font=font, bd=2)
    en03.grid(row=0, column=3, sticky='w', pady=2)

    # 负荷点和负荷点百分比的联动更新
    def update_load_point(source):
        target = en03 if source is en01 else en01
        try:
            value = float(source.get())
            if unit_info.unit_cap <= 0:
                raise ValueError("机组容量未设置")
            converted = (
                value / unit_info.unit_cap * 100
                if source is en01
                else value * unit_info.unit_cap / 100
            )
        except ValueError:
            target.delete(0, END)
            return

        target.delete(0, END)
        target.insert(0, f"{converted:.1f}")

    for load_point_entry in (en01, en03):
        bind_dynamic_update(load_point_entry, update_load_point)
    # 第1行 转速
    lb10 = Label(addinfo_window, text='实际转速:', font=font, fg=fg)
    lb10.grid(row=1, column=0)
    speed_value = tkinter.StringVar()
    slip_value = tkinter.StringVar()
    frequency_value = tkinter.StringVar()
    en11 = Entry(
        addinfo_window, width=6, font=font, bd=2, textvariable=speed_value
    )
    en11.grid(row=1, column=1, sticky='w', pady=2)

    lb12 = Label(addinfo_window, text='转差:', font=font, fg=fg)
    lb12.grid(row=1, column=2)
    en13 = Entry(
        addinfo_window, width=6, font=font, bd=2, textvariable=slip_value
    )
    en13.grid(row=1, column=3, sticky='w', pady=2)

    lb14 = Label(addinfo_window, text='频差:', font=font, fg=fg)
    lb14.grid(row=1, column=4)
    en15 = Entry(
        addinfo_window, width=6, font=font, bd=2, textvariable=frequency_value
    )
    en15.grid(row=1, column=5, sticky='w', pady=2)

    updating_speed_fields = False
    loading_initial_record = False
    #填写三项的数据关系
    def update_speed_fields(source, *_):
        nonlocal updating_speed_fields
        if (
            updating_speed_fields
            or loading_initial_record
            or unit_info.speed_type not in (0, 1)
        ):
            return

        source_value = {
            "speed": speed_value,
            "slip": slip_value,
            "frequency": frequency_value,
        }[source]
        try:
            value = float(source_value.get())
        except ValueError:
            return

        if source == "speed":
            slip = value - 3000 if unit_info.speed_type == 0 else 3000 - value
        elif source == "slip":
            slip = value
        else:
            slip = value * 60

        speed = 3000 + slip if unit_info.speed_type == 0 else 3000 - slip
        updating_speed_fields = True
        try:
            if source != "speed":
                speed_value.set(f"{speed:g}")
            if source != "slip":
                slip_value.set(f"{slip:g}")
            if source != "frequency":
                frequency_value.set(f"{slip / 60:.3f}")
        finally:
            updating_speed_fields = False

    for value, field in (
        (speed_value, "speed"),
        (slip_value, "slip"),
        (frequency_value, "frequency"),
    ):
        bind_dynamic_update(
            value, lambda _source, field=field: update_speed_fields(field)
        )

    def format_frequency_on_focus_out(_source):
        try:
            frequency = float(frequency_value.get())
        except ValueError:
            return
        frequency_value.set(f"{frequency:.3f}")

    bind_dynamic_update(en15, format_frequency_on_focus_out, ("<FocusOut>",))

    separator = Frame(addinfo_window, height=2, bg='black')
    separator.grid(row=2, column=0, columnspan=8, sticky="ew", padx=5, pady=5)
    #第一行 序号、转差、转速、频差结束，占据2行

###数据表格
# 第三行标题行
    lb31 = Label(addinfo_window, text='负荷指令(MW)', font=font, fg=fg)
    lb31.grid(row=3, column=1)
    lb32 = Label(addinfo_window, text='负荷(MW)', font=font, fg=fg)
    lb32.grid(row=3, column=2)
    lb33 = Label(addinfo_window, text='压力(Mpa)', font=font, fg=fg)
    lb33.grid(row=3, column=3)
    lb34 = Label(addinfo_window, text='阀位(%)', font=font, fg=fg)
    lb34.grid(row=3, column=4)
    # 第四行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                               bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=4, column=0, columnspan=6, sticky='ew', padx=5)
# 第五行数据行
    lb51 = Label(addinfo_window, text='试验前:', font=font, fg=fg)
    lb51.grid(row=5, column=0)
    en51 = Entry(addinfo_window, width=6, font=font, bd=2)#试验前负荷指令
    en51.grid(row=5, column=1, sticky='w', pady=2)
    en52 = Entry(addinfo_window, width=6, font=font, bd=2)#试验前实际负荷
    en52.grid(row=5, column=2, sticky='w', pady=2)
    en53 = Entry(addinfo_window, width=6, font=font, bd=2)#试验前实际压力
    en53.grid(row=5, column=3, sticky='w', pady=2)
    en54 = Entry(addinfo_window, width=6, font=font, bd=2)#试验前阀位
    en54.grid(row=5, column=4, sticky='w', pady=2)

    # 第六行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                                   bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=6, column=0, columnspan=6, sticky='ew', padx=5)

# 第七行动作时刻行、滞后时间
    lb70 = Label(addinfo_window, text='动作时刻:', font=font, fg=fg)
    lb70.grid(row=7, column=0)

    en71 = Entry(addinfo_window, width=10, font=font, bd=2)
    en71.grid(row=7, column=1, sticky='w', pady=2)
    start_date = datetime.now().date()
    start_date_str = start_date.strftime("%Y-%m-%d")
    en71.insert(0, start_date_str)
    en71.config(state='disabled')

    current_time = datetime.now().time()   
    current_time_str = current_time.strftime("%H:%M:%S")  # 插入当前时间
    en72 = TimeEntry(addinfo_window, current_time_str, font)
    en72.grid(row=7, column=2, sticky='w', pady=2)

    lb73 = Label(addinfo_window, text='滞后时间(s):', font=font, fg=fg)
    lb73.grid(row=7, column=4)
    en75 = Entry(addinfo_window, width=6, font=font, bd=2)
    en75.grid(row=7, column=5, sticky='w', pady=2)

    # 第八行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                                    bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=8, column=0, columnspan=6, sticky='ew', padx=5)
# 第九行15s，30s数据行
    #15s幅值(MW)
    lb90 = Label(addinfo_window, text='15s幅值(MW):', font=font, fg=fg)
    lb90.grid(row=9, column=0)
    lb91 = Label(addinfo_window, text='', font=font, fg=fg)#显示15s时间
    lb91.grid(row=9, column=1)
    en92 = Entry(addinfo_window, width=6, font=font, bd=2)
    en92.grid(row=9, column=2, sticky='w', pady=2)

    #30s幅值(MW)
    lb93 = Label(addinfo_window, text='30s幅值(MW):', font=font, fg=fg)
    lb93.grid(row=9, column=3)
    lb94 = Label(addinfo_window, text='', font=font, fg=fg)#显示30s时间
    lb94.grid(row=9, column=4)
    en95 = Entry(addinfo_window, width=6, font=font, bd=2)
    en95.grid(row=9, column=5, sticky='w', pady=2)

    def update_second_time(lb1, lb2, event=None):
            try:
                action_time = datetime.strptime(
                    f"{en71.get()} {en72.get()}",
                    "%Y-%m-%d %H:%M:%S",
                )
            except ValueError:
                return
            lb1.config(
                text=(action_time + timedelta(seconds=15)).strftime("%H:%M:%S")
            )
            lb2.config(
                text=(action_time + timedelta(seconds=30)).strftime("%H:%M:%S")
            )
    
    update_second_time(lb91, lb94)
    for time_part in en72.parts:
        bind_dynamic_update(time_part, lambda _source: update_second_time(lb91, lb94))
    
    # 第十行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                                    bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=10, column=0, columnspan=6, sticky='ew', padx=5)

#试验后数据行
    lb111 = Label(addinfo_window, text='试验后:', font=font, fg=fg)
    lb111.grid(row=11, column=0)
    en111 = Entry(addinfo_window, width=6, font=font, bd=2)#试验后负荷指令
    en111.grid(row=11, column=1, sticky='w', pady=2)
    en112 = Entry(addinfo_window, width=6, font=font, bd=2)#试验后实际负荷
    en112.grid(row=11, column=2, sticky='w', pady=2)
    en113 = Entry(addinfo_window, width=6, font=font, bd=2)#试验后实际压力
    en113.grid(row=11, column=3, sticky='w', pady=2)
    en114 = Entry(addinfo_window, width=6, font=font, bd=2)#试验后阀位
    en114.grid(row=11, column=4, sticky='w', pady=2)

    # 第十三行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                                    bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=13, column=0, columnspan=6, sticky='ew', padx=5) 
    
    # 第十四行动作负荷
    # 90%动作负荷
    lb140 = Label(addinfo_window, text='90%时间:', font=font, fg=fg)
    lb140.grid(row=14, column=0)
    lb141 = Label(addinfo_window, text='', font=font, fg=fg)
    lb141.grid(row=14, column=1)

    en142 = Entry(addinfo_window, width=10, font=font, bd=2)#日期
    en142.grid(row=14, column=2, sticky='w', pady=2)
    en142.insert(0, start_date_str)#用的en71_date行的变量
    en142.config(state='disabled')
    en143 = TimeEntry(addinfo_window, current_time_str, font)#时间
    en143.grid(row=14, column=3, sticky='w', pady=2)

    # 95%动作负荷
    lb150 = Label(addinfo_window, text='95%时间:', font=font, fg=fg)
    lb150.grid(row=15, column=0)
    lb151 = Label(addinfo_window, text='', font=font, fg=fg)
    lb151.grid(row=15, column=1)

    en152 = Entry(addinfo_window, width=10, font=font, bd=2)#日期
    en152.grid(row=15, column=2, sticky='w', pady=2)
    en152.insert(0, start_date_str)#用的en71_date行的变量
    en152.config(state='disabled')
    en153 = TimeEntry(addinfo_window, current_time_str, font)#时间
    en153.grid(row=15, column=3, sticky='w', pady=2)

    # 动作负荷计算
    def update_load(input1_label, input2_label, input3_label, output_label, modify_value=0.9, event=None):
        values = (input1_label.get(), input2_label.get(), input3_label.get())
        if any(not value.strip() for value in values):
            output_label.config(text='')
            return
        try:
            load = (
                (float(values[0]) - float(values[1])) * modify_value + float(values[2])
            )
        except ValueError:
            output_label.config(text='输入无效')
            return
        output_label.config(text=f'{load:.2f} MW')

    def update_load_after_edit(_source):
        for output_label, modify_value in ((lb141, 0.9), (lb151, 0.95)):
            update_load(en111, en51, en52, output_label, modify_value)

    for load_entry in (en111, en51, en52):
        bind_dynamic_update(load_entry, update_load_after_edit)

    # 第十六行分割线
    separator = tkinter.Canvas(addinfo_window, height=8, highlightthickness=0,
                                    bg=addinfo_window.cget('bg'))
    separator.create_line(0, 4, 2000, 4, fill='black', dash=(4, 3))
    separator.grid(row=16, column=0, columnspan=6, sticky='ew', padx=5)         
    

# 第十六行图号，选中标记、备注、，
    lb170 = Label(addinfo_window, text='图号:', font=font, fg=fg)
    lb170.grid(row=17, column=0)
    en171 = Entry(addinfo_window, width=6, font=font, bd=2)
    en171.grid(row=17, column=1, sticky='w', pady=2) 

    selected_flag = tkinter.IntVar(value=0)
    check172 = Checkbutton(
        addinfo_window, text="选中标记", font=font, fg=fg,
        variable=selected_flag
    )
    check172.grid(row=17, column=2, sticky='w', pady=2) 

    lb173 = Label(addinfo_window, text='备注:', font=font, fg=fg)   
    lb173.grid(row=17, column=3)
    en173 = Entry(addinfo_window, width=16, font=font, bd=2)
    en173.grid(row=17, column=4, sticky='w', pady=2)
 
    # 第十八行分割线
    separator = Frame(addinfo_window, height=2, bg='black')
    separator.grid(row=18, column=0, columnspan=20, sticky="ew", padx=5, pady=5)
    if initial_record is not None:
        load_key, speed_key, time_key = edit_key[0]
        before, after, measurements, results, flags, extra = initial_record
        start_time = time_key[0] if isinstance(time_key, (list, tuple)) else time_key

        def set_entry(entry, value):
            was_disabled = entry.cget("state") == "disabled"
            if was_disabled:
                entry.config(state="normal")
            entry.delete(0, END)
            entry.insert(0, value)
            if was_disabled:
                entry.config(state="disabled")

        set_entry(en01, load_key[0])
        set_entry(en03, load_key[1])
        loading_initial_record = True
        try:
            set_entry(en11, speed_key[0])
            set_entry(en13, speed_key[1])
            set_entry(en15, speed_key[2])
        finally:
            loading_initial_record = False
        set_entry(en71, start_time.strftime("%Y-%m-%d"))
        en72.set(start_time.strftime("%H:%M:%S"))
        set_entry(en75, results[3])

        set_entry(en51, before[0])
        set_entry(en52, before[1])
        set_entry(en53, before[2])
        set_entry(en54, before[3])
        set_entry(en111, after[0])
        set_entry(en112, after[1])
        set_entry(en113, after[2])
        set_entry(en114, after[3])

        set_entry(en92, measurements[0])
        set_entry(en95, measurements[1])
        set_entry(en142, measurements[4].strftime("%Y-%m-%d"))
        en143.set(measurements[4].strftime("%H:%M:%S"))
        set_entry(en152, measurements[6].strftime("%Y-%m-%d"))
        en153.set(measurements[6].strftime("%H:%M:%S"))
        set_entry(en171, extra[0])
        set_entry(en173, extra[1])
        selected_flag.set(flags[7])

    update_second_time(lb91, lb94)
    if initial_record is not None:
        lb141.config(text=f"{measurements[3]:.2f} MW")
        lb151.config(text=f"{measurements[5]:.2f} MW")

    # 计算结果区域
    # 最大转差标记
    max_slip_flag = tkinter.IntVar(value=0)
    max_slip_check = Checkbutton(
            addinfo_window, text='最大转差', font=font, fg=fg,
            variable=max_slip_flag
        )
    max_slip_check.place(x=665, y=32)#窗口向右x增大--->x  向下y增大
    if initial_record is not None:
        max_slip_flag.set(flags[8])

    # 15s动作百分比
    out_lb20 = Label(addinfo_window, text='15s动作(%):', font=font, fg=fg) 
    out_lb20.place(x=665, y=62)
    out_lb21 = Label(addinfo_window, text='', font=font, fg=fg) 
    out_lb21.place(x=780, y=62)

    # 30s动作百分比
    out_lb30 = Label(addinfo_window, text='30s动作(%):', font=font, fg=fg) 
    out_lb30.place(x=665, y=92)
    out_lb31 = Label(addinfo_window, text='', font=font, fg=fg) 
    out_lb31.place(x=780, y=92)

    # 滞后时间
    out_lb40 = Label(addinfo_window, text='滞后时间(s):', font=font, fg=fg) 
    out_lb40.place(x=665, y=132)
    out_lb41 = Label(addinfo_window, font=font, fg=fg)
    out_lb41.place(x=780, y=132)

    # 上升时间
    out_lb50 = Label(addinfo_window, text='上升时间(s):', font=font, fg=fg) 
    out_lb50.place(x=665, y=162)
    out_lb51 = Label(addinfo_window, text='', font=font, fg=fg) 
    out_lb51.place(x=780, y=162)

    # 调节时间
    out_lb60 = Label(addinfo_window, text='调节时间(s):', font=font, fg=fg)
    out_lb60.place(x=665, y=192)
    out_lb61 = Label(addinfo_window, text='', font=font, fg=fg)
    out_lb61.place(x=780, y=192)

    # 负荷变化量
    out_lb70 = Label(addinfo_window, text='负荷变化(MW):', font=font, fg=fg)  
    out_lb70.place(x=665, y=232)
    out_lb71 = Label(addinfo_window, text='', font=font, fg=fg)
    out_lb71.place(x=780, y=232)

    out_lb80 = Label(addinfo_window, text='负荷变化(%):', font=font, fg=fg)  
    out_lb80.place(x=665, y=262)
    out_lb81 = Label(addinfo_window, text='', font=font, fg=fg)
    out_lb81.place(x=780, y=262)

    # 转速不等率
    out_lb90 = Label(addinfo_window, text='不等率(%):', font=font, fg=fg)
    out_lb90.place(x=665, y=302)
    out_lb91 = Label(addinfo_window, text='0.1', font=font, fg=fg)
    out_lb91.place(x=780, y=302)

    if initial_record is not None:
        output_fields = (
            (out_lb21, results[0], flags[0]),
            (out_lb31, results[1], flags[1]),
            (out_lb41, results[3], flags[3]),
            (out_lb51, results[4], flags[4]),
            (out_lb61, results[5], flags[5]),
            (out_lb71, measurements[2], flags[2]),
            (out_lb81, results[2], flags[2]),
            (out_lb91, results[6], flags[6]),
        )
        for label, result, failed in output_fields:
            label.config(
                text=result,
                fg='GoldenRod' if failed else 'black',
            )
    
    # 计算按钮
    btn1 = Button(addinfo_window, text="保存修改" if is_editing else "计算数据", font=font,
                  command=lambda: btn_addwin_cal(1 if is_editing else 0, -1, 0,
                                                 en01=en01, en03=en03,                                   # 负荷点
                                                 en11=en11, en13=en13, en15=en15,                        # 转速、转差、频差
                                                 en71=en71, en72=en72, en75=en75,                         
                                                 en142=en142, en143=en143, en152=en152, en153=en153,     # 动作时刻、滞后时间、90%动作时刻、95%动作时刻
                                                 en51=en51, en52=en52, en53=en53, en54=en54,             # 试验前负荷指令、负荷、压力、阀位
                                                 en111=en111, en112=en112, en113=en113, en114=en114,     # 试验后负荷指令、负荷、压力、阀位
                                                 en92=en92, en95=en95, lb141=lb141, lb151=lb151,         # 15s、30s负荷 90%负荷，95%负荷
                                                 en171=en171, selected_flag=selected_flag, en173=en173,  # 图号、选中标记、备注
                                                 max_slip_check = max_slip_check,                           #输出
                                                 out_lb21=out_lb21, out_lb31=out_lb31,                   # 15s动作百分比 # 30s动作百分比                   
                                                 out_lb41=out_lb41, out_lb51=out_lb51, out_lb61=out_lb61, # 滞后时间 上升时间 调节时间
                                                 out_lb71=out_lb71, out_lb81=out_lb81, out_lb91=out_lb91,  # 负荷变化量 负荷变化量 不等率                           # 最大转差标记
                                                 table=table,
                                                 edit_key=edit_key,
                                                 ))
    btn1.grid(row=20, column=0, columnspan=2, padx=6, pady=6, sticky='ew')

    btn3 = Button(addinfo_window, text="修改日期", font=font, command=lambda: btn_modfiydate(btn3, en71, en142, en152))
    btn3.grid(row=20, column=2, columnspan=2, padx=6, pady=6, sticky='ew')
    btn2 = Button(addinfo_window, text="关闭", font=font, command=lambda: btn_addwin_close(addinfo_window, btn_calc))
    btn2.grid(row=20, column=4, columnspan=2, padx=6, pady=6, sticky='ew')
    
    #var5.trace_add('write', addwin_en5_on_change(en4, en5, en7, en8))
    btn_calc['state'] = 'disabled'
#   en7.bind("<KeyRelease>", lambda event: addwin_en7_on_change(event, en4, en5, en7, en8))
    #win_main.attributes("-disabled", 0)
    # 点击窗口右上角X关闭时，同样调用btn_addwin_close恢复按钮状态
    addinfo_window.protocol("WM_DELETE_WINDOW", lambda:btn_addwin_close(addinfo_window, btn_calc))
    # Toplevel 不调用 mainloop()，事件由主窗口 mainloop 处理，避免嵌套事件循环堆积

def is_load_direction_invalid(speed, initial_load, measured_load):
    load_change = measured_load - initial_load
    return (
        (speed > 3000 and load_change >= 0)
        or (speed < 3000 and load_change <= 0)
    )


######### 增加数据窗口计算按钮
def btn_addwin_cal(modify_flag, oldpoint, item, **contrl):  # 输入数据窗口计算按钮，新增/修改共用

    '''输入数据窗口计算按钮
    计算所有数据，并显示在输入数据窗口
    判断输入数据是否合法，不合法则弹出提示框
    1.调用计算函数calcate，计算所有数据，并显示
    2.调用addtodata,将数据加入数据库
    3.调用tabled_updata,更新表格数据

    modify_flag: 0-计算 1-修改
    oldpoint: 原有的数据负荷点
    item: tabled中选中的行
    en01=en01, en03=en03,                                   # 负荷点
    en11=en11, en13=en13, en15=en15,                        # 转速、转差、频差
    en71=en71, en72=en72, en75=en75,                         
    en142=en142, en143=en143, en152=en152, en153=en153,     # 动作时刻、滞后时间、90%动作时刻、95%动作时刻
    en51=en51, en52=en52, en53=en53, en54=en54,             # 试验前负荷指令、负荷、压力、阀位
    en111=en111, en112=en112, en113=en113, en114=en114,     # 试验后负荷指令、负荷、压力、阀位
    en92=en92, en95=en95  lb141=lb141, lb151=lb151,         # 15s动作负荷，30s动作负荷 , 90%负荷值，95%负荷值
    en171=en171, selected_flag=selected_flag, en173=en173,  # 图号、选中标记、备注
    max_slip_check = max_slip_check,                           #输出
    out_lb21=out_lb21, out_lb31=out_lb31,                   # 15s动作百分比 # 30s动作百分比                   
    out_lb41=out_lb41, out_lb51=out_lb51, out_lb61=out_lb61 # 滞后时间 上升时间 调节时间
    out_lb71=out_lb71, out_lb81=out_lb81, out_lb91=out_lb91,  # 负荷变化量 负荷变化量 不等率
    '''
    #global data_info
    overrange = 0.2
    # 负荷点 en01, en03,# 负荷点 0 1
    try:  
        load_point = round(float(contrl['en01'].get()), 2)  
        if load_point < 0 or load_point > unit_info.unit_cap*(1+overrange):
            raise InputValueOut("负荷点超出范围")
    except (ValueError, InputValueOut):
        tkinter.messagebox.showinfo('Tips',  "负荷点输入错误")
        return  
    try:  
        load_point_per = round(float(contrl['en03'].get()), 2)
        if load_point_per < 0 or load_point_per > 120:
            raise InputValueOut("负荷点百分比超出范围")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "负荷点百分比输入错误") 
        return
    # 转速、转差、频差 en11, en13, en15, # 转速、转差、频差 2 3 4
    try:  
        speed = round(float(contrl['en11'].get()), 2)
        if speed < 0 or speed > 3000*(1+overrange):
            raise InputValueOut("转速超出范围")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "转速输入错误") 
        return
    try:  
        slip = round(float(contrl['en13'].get()), 2)
        if slip < -30 or slip > 30:
            raise InputValueOut("转差超出范围")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "转差输入错误") 
        return
    try:  
        diff = round(float(contrl['en15'].get()), 3)
        if diff < -1 or diff > 1:
            raise InputValueOut("频差超出范围")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "转差输入错误") 
        return    

    # en71,en72, en75, en142,en143, en152,en153,# 动作时刻5 6、滞后时间7、90%动作时刻8 9、95%动作时刻10 11 
    try:  # 动作时刻
        time_start_str = f"{contrl['en71'].get()} {contrl['en72'].get()}"
        time_start = datetime.strptime(time_start_str, "%Y-%m-%d %H:%M:%S")
        #print(type(start_time),start_time)
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "动作时刻输入错误")  
        return
    try:  # 滞后时间
        delaysecond = round(float(contrl['en75'].get()), 1)
        if delaysecond < 0 :
            raise InputValueOut("滞后时间超出范围")
        #print(type(resp_time),resp_time)
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "滞后时间输入错误")
        return
    try:  # 90%动作时刻
        time_load_90_str = f"{contrl['en142'].get()} {contrl['en143'].get()}"
        time_load_90 = datetime.strptime(time_load_90_str, "%Y-%m-%d %H:%M:%S")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "90%动作时刻输入错误")
        return
    try:  # 95%动作时刻
        time_load_95_str = f"{contrl['en152'].get()} {contrl['en153'].get()}"
        time_load_95 = datetime.strptime(time_load_95_str, "%Y-%m-%d %H:%M:%S")
    except ValueError:
        tkinter.messagebox.showinfo('Tips',  "95%动作时刻输入错误")
        return

    # en51, en52, en53, en54, # 试验前负荷指令、负荷、压力、阀位 12 13 14 15
    try:  # 试验前负荷指令
        ldc_before = round(float(contrl['en51'].get()), 2)
        if ldc_before < 0 or ldc_before > unit_info.unit_cap*(1+overrange):
            raise InputValueOut("试验前负荷指令超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验前负荷指令输入错误{e}")
        return
    try:  # 试验前负荷
        load_before = round(float(contrl['en52'].get()), 2)
        if load_before < 0 or load_before > unit_info.unit_cap*(1+overrange):
            raise InputValueOut("试验前负荷超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验前负荷输入错误{e}")
        return
    try:  # 试验前压力
        press_before = round(float(contrl['en53'].get()), 2)
        if press_before < 0 or press_before > 30:
            raise InputValueOut("试验前压力超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验前压力输入错误{e}")
        return
    try:  # 试验前阀位
        vlv_before = round(float(contrl['en54'].get()), 2)
        if vlv_before < 0 or vlv_before > 100:
            raise InputValueOut("试验前阀位超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验前阀位输入错误{e}")
        return
    # en111, en112, en113, en114, # 试验后负荷指令、负荷、压力、阀位 16 17 18 19
    try:  # 试验后负荷指令
        ldc_after = round(float(contrl['en111'].get()), 2)
        if ldc_after < 0 or ldc_after > unit_info.unit_cap*(1+overrange):
            raise InputValueOut("试验后负荷指令超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验后负荷指令输入错误{e}")
        return
    try:  # 试验后负荷
        load_after = round(float(contrl['en112'].get()), 2)
        if load_after < 0 or load_after > unit_info.unit_cap*(1+overrange):
            raise InputValueOut("试验后负荷超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验后负荷输入错误{e}")
        return
    try:  # 试验后压力
        press_after = round(float(contrl['en113'].get()), 2)
        if press_after < 0 or press_after > 30:
            raise InputValueOut("试验后压力超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验后压力输入错误{e}")
        return
    try:  # 试验后阀位
        vlv_after = round(float(contrl['en114'].get()), 2)
        if vlv_after < 0 or vlv_after > 100:
            raise InputValueOut("试验后阀位超出范围")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"试验后阀位输入错误{e}")
        return

    try:  # 15s负荷
        load_15s = round(float(contrl['en92'].get()), 2)
        if load_15s < 0 or is_load_direction_invalid(
            speed, load_before, load_15s
        ):
            raise InputValueOut("15s负荷错误")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"15s负荷输入错误{e}")
        return
    try:  # 30s负荷
        load_30s = round(float(contrl['en95'].get()), 2)
        if load_30s < 0 or is_load_direction_invalid(
            speed, load_before, load_30s
        ):
            raise InputValueOut("30s负荷错误")
    except (ValueError, InputValueOut) as e:
        tkinter.messagebox.showinfo('Tips',  f"30s负荷输入错误{e}")
        return
    
    # en171, en172, en173, # 图号、选中标记、备注 20 21 22
    fig_num = contrl['en171'].get().strip()
    if not fig_num:
        tkinter.messagebox.showinfo('Tips',  '图号输入错误')
        return
    selected_flag = contrl['selected_flag'].get()
    remark = contrl["en173"].get().strip()
    # 数据列表结构说明
    # out_list: [0load_15s_per, 1load_30s_per, 2load_dev_per, 3load_dev
    #           4delaysecond, 5risesecond, 6settlesecond, 7droop,
    #           8load_15s_NOOK, 9load_30s_NOOK, 10load_dev_NOOK, 
    #           11delaysecond_NOOK, 12risesecond_NOOK, 13settlesecond_NOOK, 14droop_NOOK 15max_slip_flag]

    out_list = calcate([load_point_per, speed, 
                        ldc_before, load_before,
                        ldc_after, load_after,
                        load_15s,  load_30s,
                        time_start, time_load_90, time_load_95,
                        delaysecond])
    if out_list is None:
        return
    failcolor = 'GoldenRod'
    passcolor = 'black'
    #15s%负荷
    load_15s_NOOK = out_list[8]
    load_15s_per = out_list[0]
    if not load_15s_NOOK:
        contrl['out_lb21'].config(text=load_15s_per, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb21'].config(text=load_15s_per, font=("宋体", 13), fg=failcolor)
    # 30s%负荷
    load_30s_NOOK = out_list[9]
    load_30s_per = out_list[1]
    if not load_30s_NOOK:
        contrl['out_lb31'].config(text=load_30s_per, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb31'].config(text=load_30s_per, font=("宋体", 13), fg=failcolor)

    # 滞后时间
    delaysecond_NOOK = out_list[11]
    delaysecond = out_list[4]
    if not delaysecond_NOOK:
        contrl['out_lb41'].config(text=delaysecond, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb41'].config(text=delaysecond, font=("宋体", 13), fg=failcolor)
    # 上升时间
    risesecond_NOOK = out_list[12]
    risesecond = out_list[5]
    if not risesecond_NOOK:
        contrl['out_lb51'].config(text=risesecond, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb51'].config(text=risesecond, font=("宋体", 13), fg=failcolor)
    # 调节时间
    settlesecond_NOOK = out_list[13]
    settlesecond = out_list[6]
    if not settlesecond_NOOK:
        contrl['out_lb61'].config(text=settlesecond, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb61'].config(text=settlesecond, font=("宋体", 13), fg=failcolor)

    # 负荷变化量
    load_dev_NOOK = out_list[10]
    load_dev_per = out_list[2]
    load_dev = out_list[3]
    if not load_dev_NOOK:
        contrl['out_lb71'].config(text=load_dev, font=("宋体", 13), fg=passcolor)
        contrl['out_lb81'].config(text=load_dev_per, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb71'].config(text=load_dev, font=("宋体", 13), fg=failcolor)
        contrl['out_lb81'].config(text=load_dev_per, font=("宋体", 13), fg=failcolor)

    # 转速不等率
    droop_NOOK = out_list[14]
    droop = out_list[7]
    if not droop_NOOK:
        contrl['out_lb91'].config(text=droop, font=("宋体", 13), fg=passcolor)
    else:
        contrl['out_lb91'].config(text=droop, font=("宋体", 13), fg=failcolor)

    max_slip_flag = out_list[15]
    if max_slip_flag:
        contrl['max_slip_check'].select()
    else:
        contrl['max_slip_check'].deselect()

    load_90 = round((ldc_after - ldc_before) * 0.9 + load_before, 2)
    load_95 = round((ldc_after - ldc_before) * 0.95 + load_before, 2)
    # 添加进数据库
    main_key = [load_point, load_point_per]
    sub_key = [speed, slip, diff]
    sub2_key = [time_start]
    value =[
                [ldc_before, load_before, press_before, vlv_before],
                [ldc_after, load_after, press_after, vlv_after],
                [load_15s, load_30s, load_dev, load_90, time_load_90, load_95, time_load_95],
                [load_15s_per, load_30s_per, load_dev_per,  delaysecond, risesecond, settlesecond, droop],
                [load_15s_NOOK, load_30s_NOOK, load_dev_NOOK, 
                 delaysecond_NOOK, risesecond_NOOK, settlesecond_NOOK, droop_NOOK,
                 selected_flag, max_slip_flag],
                [fig_num, remark], 
            ]
    edit_key = contrl.get("edit_key")
    if edit_key is not None:
        if replace_data_record(
            edit_key[0], main_key, sub_key, sub2_key, value
        ):
            edit_key[0] = (
                tuple(main_key), tuple(sub_key), tuple(sub2_key)
            )
            refresh_data_table(contrl['table'])
    elif addtodata(main_key, sub_key, sub2_key, value):
        refresh_data_table(contrl['table'])
    #print(data_info)
    return

# 计算函数
def calcate(input_list):
    '''
    # input_list: [0loadpoint,
        #          1speed, 2ldc_before, 3load_before,
        #          4ldc_after, 5load_after,
        #          6load_15s,  7load_30s,
        #          8time_start, 9time_load_90, 10time_load_95,
        #          11 delaysecond]
        # out_list: [0load_15s_per, 1load_30s_per, 2load_dev_per, 3load_dev
        #           4delaysecond, 5risesecond, 6settlesecond, 7droop,
        #           8load_15s_NOOK, 9load_30s_NOOK, 10load_dev_NOOK, 
        #           11delaysecond_NOOK, 12risesecond_NOOK, 13settlesecond_NOOK, 14droop_NOOK 15max_slip_flag]
    '''
    #global data_standard
    out_list = []
    loadpoint_per = input_list[0]
    speed = input_list[1]
    if is_load_direction_invalid(speed, input_list[3], input_list[5]):
        tkinter.messagebox.showinfo(
            'Tips',
            '转速大于3000转时，负荷应下降；转速小于3000转时，负荷应上升！数据存在问题！',
        )
        return None

    if unit_info.unit_cap <= 0 or standard_droop <= 0 or abs(speed - 3000) <= 2:
            tkinter.messagebox.showinfo('Tips', '机组容量、转速不等率必须大于0，且转速与3000转的差值必须大于2转')
            return None
    load_rpm = (
            unit_info.unit_cap / (3000 * standard_droop) * (abs(speed - 3000) - 2)
        )

    # 计算15s变化%
    load_15s = input_list[6] - input_list[3]
    load_15s_per = round(abs(load_15s) / load_rpm * 100, 2)
    #print("load_15s_per", load_15s_per)
    # 计算30s变化%
    load_30s = input_list[7] - input_list[3]
    load_30s_per = round(abs(load_30s) / load_rpm * 100, 2)
    #print("load_15s_per, load_30s_per\n", load_15s_per, load_30s_per)
    # 负荷变化%
    load_dev = round(input_list[5] - input_list[3], 2)
    load_dev_per = round(abs(load_dev/ load_rpm*100), 2)

    # 计算滞后时间
    delaysecond = input_list[11]
    risesecond = (input_list[9] - input_list[8]).total_seconds()
    settlesecond = (input_list[10] - input_list[8]).total_seconds()
    if delaysecond < 0 :
        tkinter.messagebox.showinfo('Tips', '滞后时间不能为负数，请查看输入！')
        return None
    if risesecond < 0 :
        tkinter.messagebox.showinfo('Tips', '上升时间不能为负数，请查看输入！')
        return None
    if settlesecond < 0 :
        tkinter.messagebox.showinfo('Tips', '调节时间不能为负数，请查看输入！')
        return None
    #print("delaysecond,risesecond,settlesecond\n", delaysecond,risesecond,settlesecond)
    # 转速不等率
    droop = round(unit_info.unit_cap/(abs(load_dev)/(abs(speed -3000)-2))/30, 2)

    # 检查数据是否合格(unit_type, unit_cap, load)unit_info
    standerdlist = group_to_standard(unit_info.unit_type, unit_info.unit_cap, loadpoint_per)
    #返回[转速不等率list, 15s百分比75, 30s百分比90, 延时时间2,上升时间30, 调节时间45, 对应负荷段的幅值要求(6)]
    #判断转速不等率
    if droop < standerdlist[0][0] or droop > standerdlist[0][1]:
        droop_NOOK = 1
    else:
        droop_NOOK = 0
    # 判断15s变化率
    if load_15s_per < standerdlist[1]:
        load_15s_NOOK = 1
    else:
        load_15s_NOOK = 0
    # 判断30s变化率
    if load_30s_per < standerdlist[2]:
        load_30s_NOOK = 1
    else:
        load_30s_NOOK = 0
    # 判断滞后时间
    if delaysecond > standerdlist[3]:
        delaysecond_NOOK = 1
    else:
        delaysecond_NOOK = 0
    # 判断上升时间
    if risesecond > standerdlist[4]:
        risesecond_NOOK = 1
    else:
        risesecond_NOOK = 0
    # 判断调节时间   
    if settlesecond > standerdlist[5]:
        settlesecond_NOOK = 1
    else:
        settlesecond_NOOK = 0
    # 判断最大滑差
    max_slip_flag = 0
    #print(100*abs(load_dev)/unit_info.unit_cap)
    if 100*abs(load_dev)/unit_info.unit_cap >= standerdlist[6]:
        max_slip_flag = 1
    load_dev_NOOK = 0
    if load_dev_per <  100:
        load_dev_NOOK = 1

    out_list = [load_15s_per, load_30s_per, load_dev_per, load_dev,
                delaysecond, risesecond, settlesecond, droop,
                load_15s_NOOK, load_30s_NOOK, load_dev_NOOK,
                delaysecond_NOOK, risesecond_NOOK, settlesecond_NOOK, droop_NOOK, max_slip_flag]
    return out_list

# 数据库data_info增加数据
def addtodata(main_key, sub_key, sub2_key, value):
    '''# data_info 字典结构：
{
    (load_point(负荷点MW)  load_point_per(负荷点%)): {
        (speed(实际转速rpm)  slip(转差rpm) diff(频差Hz))]: 
            {
                (time_start(试验开始时间datatime)): [
                        [ldc_before试验前负荷指令(MW) load_before试验前负荷(MW) mpress_before试验前压力(Mpa) vlv_before试验前阀位(%)]
                        [ldc_after试验后负荷指令(MW) load_after试验后负荷(MW) mpress_after试验后压力(Mpa) vlv_after试验后阀位(%)]
                        [load_15s(15s负荷MW)  load_30s(30s负荷MW)  load_dev稳定后负荷变化量(MW) load_90(90%动作负荷MW) time_load_90(90%动作负荷时间) load_95(95%动作负荷MW)  time_load_95(95%动作负荷时间)]
                        [load_15s_per(15s负荷%) load_30s_per(30s负荷%) load_dev_per稳定后负荷变化量(%) delaysecond滞后时间(s) risesecond上升时间(s) settlesecond调节时间(s) droop转速不等率(%) ]
                        [load_15s_NOOK(15s负荷不合格) load_30s_NOOK(30s负荷不合格) load_dev_NOOK(稳定后负荷变化量不合格) 
                            delaysecond_NOOK(滞后时间不合格) risesecond_NOOK(上升时间不合格) settlesecond_NOOK(调节时间不合格) droop_NOOK(转速不等率不合格) 
                            selected_flag(选中标志) max_slip_flag(最大转差标志)]
                        [fig_num remark(备注str)]
                    ]
                ]
            }
}
    '''
    global data_info

    def dict_key(key):
        if isinstance(key, (list, tuple)):
            return tuple(key)
        return key

    main_key = dict_key(main_key)
    sub_key = dict_key(sub_key)
    sub2_key = dict_key(sub2_key)

    if main_key not in data_info:
        data_info[main_key] = {}

    main_data = data_info[main_key]
    if sub_key not in main_data:
        main_data[sub_key] = {}

    sub_data = main_data[sub_key]
    if sub2_key in sub_data:
        response = messagebox.askyesno(
            title='覆盖数据',
            message='该试验数据已存在，是否覆盖？'
        )
        if not response:
            return False

    sub_data[sub2_key] = value
    return True


def replace_data_record(old_path, main_key, sub_key, sub2_key, value):
    """Replace an existing record or add a new one when its key changes."""
    old_main, old_sub, old_time = old_path
    new_path = (tuple(main_key), tuple(sub_key), tuple(sub2_key))

    old_tests = data_info.get(old_main, {}).get(old_sub, {})
    if old_time not in old_tests:
        messagebox.showerror("修改失败", "原记录已不存在，请刷新数据表后重试。")
        return False

    if new_path != old_path:
        response = messagebox.askyesnocancel(
            title="保存修改",
            message="负荷点、实际转速或试验开始时间已修改。\n"
            "选择“是”覆盖原数据；选择“否”新增数据并保留原数据。",
        )
        if response is None:
            return False
        if not response:
            return addtodata(main_key, sub_key, sub2_key, value)

    new_tests = data_info.get(new_path[0], {}).get(new_path[1], {})
    if new_path[2] in new_tests and new_path != old_path:
        if not messagebox.askyesno(
            title="覆盖数据", message="修改后的试验数据已存在，是否覆盖？"
        ):
            return False

    if new_path != old_path:
        del old_tests[old_time]
        if not old_tests:
            del data_info[old_main][old_sub]
            if not data_info[old_main]:
                del data_info[old_main]

    data_info.setdefault(new_path[0], {}).setdefault(new_path[1], {})[
        new_path[2]
    ] = value
    return True


def refresh_data_table(table):
    """按负荷点、实际转速和试验开始时间重建分层数据表。"""
    global data_tree_item_keys, statisic_data
    data_tree_item_keys = {}
    statisic_data = {}
    table.delete(*table.get_children())
    failure_labels = (
        '15s负荷', '30s负荷', '总变化量',
        '滞后时间', '上升时间', '调节时间', '不等率',
    )

    for load_key, speed_groups in data_info.items():
        load_item = table.insert(
            '', 'end',
            text=f'负荷点:{load_key[0]}MW({load_key[1]}%)',
            open=True,
        )
        for speed_key, tests in speed_groups.items():
            speed_item = table.insert(
                load_item, 'end',
                text=(f'实际转速:{speed_key[0]}rpm'),
                open=True,
            )
            for time_key, value in tests.items():
                before, after, measurements, results, flags, extra = value
                failures = [
                    label for label, failed in zip(failure_labels, flags[:7])
                    if failed
                ]
                tags = []
                if failures:
                    tags.append('fail')
                if flags[7]:
                    tags.append('selected')

                before_text = (
                    f'指令: {before[0]} MW; 负荷: {before[1]} MW; '
                    f'压力: {before[2]} MPa; 阀位: {before[3]}%'
                )
                after_text = (
                    f'指令: {after[0]} MW; 负荷: {after[1]} MW; '
                    f'压力: {after[2]} MPa; 阀位: {after[3]}%'
                )
                during_text = (
                    f'15s负荷: {measurements[0]} MW; '
                    f'30s负荷: {measurements[1]} MW; '
                    f'总变化量: {measurements[2]} MW; '
                    f'90%动作负荷: {measurements[3]} MW ({measurements[4]}); '
                    f'95%动作负荷: {measurements[5]} MW ({measurements[6]}); ' 
                )                  
                other_text = (
                    f'图号: {extra[0]}; 备注: {extra[1]}'
                )
                test_time = time_key[0] if isinstance(time_key, (list, tuple)) else time_key
                if isinstance(test_time, datetime):
                    test_time = test_time.strftime('%Y-%m-%d %H:%M:%S')

                record_item = table.insert(
                    speed_item, 'end',
                    text=str(test_time),
                    values=(
                        results[0], results[1], results[2], results[3],
                        results[4], results[5], results[6],
                        '、'.join(failures) if failures else '无',
                        int(bool(flags[7])), int(bool(flags[8])),
                        before_text, after_text, during_text,other_text,
                    ),
                    tags=tuple(tags),
                )
                data_tree_item_keys[record_item] = (
                    load_key, speed_key, time_key
                )
    save_temp_state()


def btn_addwin_close(addinfo_window, btn_calc):
    """添加数据响应窗口关闭
    参数:
        addinfo_window (tkinter.Toplevel): 添加数据窗口
    """
    addinfo_window.grab_release()
    addinfo_window.destroy()
    btn_calc['state'] = 'normal'
##########################################02增加数据响应函数完毕

##########################################03删除数据响应函数############################
def btn_del(table):  # 删除数据响应函数

    selected_items = table.selection()
    if not selected_items:
        messagebox.showwarning('至少选择一条记录', '请选择')
        return

    selected_paths = [data_tree_item_keys.get(item) for item in selected_items]
    if any(path is None for path in selected_paths):
        messagebox.showwarning("无法删除", "请选择试验数据记录，而不是分组节点。")
        return

    for load_key, speed_key, time_key in selected_paths:
        speed_groups = data_info.get(load_key)
        tests = speed_groups.get(speed_key) if speed_groups is not None else None
        if tests is None or time_key not in tests:
            messagebox.showerror("删除失败", "所选记录已不存在，请刷新数据表后重试。")
            return

    confirm = messagebox.askyesno(
        title="确认删除",
        message=f"确定删除选中的 {len(selected_paths)} 条记录吗？",
    )
    if not confirm:
        return

    for load_key, speed_key, time_key in selected_paths:
        speed_groups = data_info[load_key]
        tests = speed_groups[speed_key]
        del tests[time_key]
        if not tests:
            del speed_groups[speed_key]
        if not speed_groups:
            del data_info[load_key]

    refresh_data_table(table)
##########################################03删除数据响应函数完毕

##########################################04修改数据响应函数############################
def btn_modifywin(table, x, y, btn_modify):  # 修改数据响应窗口
    selected_items = table.selection()
    if not selected_items:
        messagebox.showwarning('至少选择一条记录', '请选择')
        return
    if len(selected_items) > 1:
        table.selection_set((selected_items[-1],))
        return

    item = selected_items[0]
    edit_key = data_tree_item_keys.get(item)
    if edit_key is None:
        messagebox.showwarning("无法修改", "请选择一条试验数据记录")
        return

    load_key, speed_key, time_key = edit_key
    initial_record = data_info[load_key][speed_key][time_key]
    ModifyDataDialog(
        x, y, btn_modify, table, initial_record, edit_key
    )

def btn_modifywin_close(modinfo_window, btn_modify):  # 修改数据窗口关闭
    '''修改数据窗口关闭时，恢复主窗口可操作状态'''
    modinfo_window.grab_release()
    modinfo_window.destroy()
    btn_modify['state'] = 'normal'
##########################################04修改数据响应函数完毕

##########################################05全部计算数据响应函数############################
def btn_allcal(table):
    """Recalculate every hierarchical test record and rebuild the table."""
    response = messagebox.askyesno(
        title="警告",
        message="重新计算数据库中的所有试验数据并更新数据表，是否继续？",
    )
    if not response:
        return

    try:
        updates = []
        for main_key, speed_groups in data_info.items():
            for speed_key, tests in speed_groups.items():
                for time_key, value in tests.items():
                    before, after, measurements, results, flags, extra = value
                    time_start = (
                        time_key[0]
                        if isinstance(time_key, (list, tuple))
                        else time_key
                    )
                    outlist = calcate([
                        main_key[1],
                        speed_key[0],
                        before[0],
                        before[1],
                        after[0],
                        after[1],
                        measurements[0],
                        measurements[1],
                        time_start,
                        measurements[4],
                        measurements[6],
                        results[3],
                    ])
                    if outlist is None:
                        raise ValueError(
                            f"负荷点 {main_key[0]} MW、转速 {speed_key[0]} rpm、"
                            f"时间 {time_start} 的记录计算失败，请检查。"
                        )

                    load_90 = round(
                        (after[0] - before[0]) * 0.9 + before[1], 2
                    )
                    load_95 = round(
                        (after[0] - before[0]) * 0.95 + before[1], 2
                    )
                    updated_measurements = [
                        measurements[0],
                        measurements[1],
                        outlist[3],
                        load_90,
                        measurements[4],
                        load_95,
                        measurements[6],
                    ]
                    updated_results = [
                        outlist[0],
                        outlist[1],
                        outlist[2],
                        outlist[4],
                        outlist[5],
                        outlist[6],
                        outlist[7],
                    ]
                    selected_flag = flags[7] if len(flags) > 7 else 0
                    updated_flags = [
                        *outlist[8:15],
                        selected_flag,
                        outlist[15],
                    ]
                    updates.append((
                        tests,
                        time_key,
                        [
                            before,
                            after,
                            updated_measurements,
                            updated_results,
                            updated_flags,
                            extra,
                        ],
                    ))

        for tests, time_key, updated_record in updates:
            tests[time_key] = updated_record
        refresh_data_table(table)
    except (
        ValueError,
        TypeError,
        KeyError,
        IndexError,
        ZeroDivisionError,
        OverflowError,
    ) as error:
        messagebox.showerror(
            title="全部计算失败",
            message=f"重新计算失败，数据未更新：{error}",
        )
##########################################0全部计算数据响应函数完毕

def sync_report_cycle_order(order=None):
    '''用当前数据或指定顺序同步报告周期记录，保证顺序持续保存。'''
    global data_info, report_cycle_order
    if order is None:
        order = list(data_info.keys())
    norm = []
    seen = set()
    for cyc in order:
        try:
            cyc_value = float(cyc)
        except (TypeError, ValueError):
            continue
        if cyc_value in data_info and cyc_value not in seen:
            norm.append(cyc_value)
            seen.add(cyc_value)
    for cyc in data_info.keys():
        if float(cyc) not in seen:
            norm.append(float(cyc))
    report_cycle_order = norm
    data_info = {cyc: data_info[cyc] for cyc in report_cycle_order}


##########################################06排序数据响应函数################################
def btn_sort(table):
    global data_info
    if not data_info:
        messagebox.showinfo("数据排序", "当前没有可排序的数据。")
        return

    select_all = messagebox.askyesnocancel(
        title="数据排序",
        message=(
            "是否选择全部数据进行排序？\n"
            "选择“是”：将全部试验数据的选中标志置为1；\n"
            "选择“否”：只排序选中标志为1的数据，未选数据置于末尾。"
        ),
    )
    if select_all is None:
        return

    sort_by_time = messagebox.askyesnocancel(
        title="选择排序顺序",
        message=(
            "选择“是”：按时间顺序（早到晚）；\n"
            "选择“否”：按负荷顺序（从低到高）；\n"
            "选择“取消”：不排序。"
        ),
    )
    if sort_by_time is None:
        return

    def is_selected(value):
        flags = value[4]
        return len(flags) > 7 and bool(flags[7])

    def test_time(time_key):
        return time_key[0] if isinstance(time_key, (list, tuple)) else time_key

    def selected_times(tests):
        return [
            test_time(time_key)
            for time_key, value in tests.items()
            if is_selected(value)
        ]

    if select_all:
        for speed_groups in data_info.values():
            for tests in speed_groups.values():
                for value in tests.values():
                    value[4][7] = 1
    elif not any(
        is_selected(value)
        for speed_groups in data_info.values()
        for tests in speed_groups.values()
        for value in tests.values()
    ):
        messagebox.showwarning(
            "数据排序", "没有选中标志为1的数据，请先选择要排序的记录。"
        )
        return

    main_items = list(enumerate(data_info.items()))
    if sort_by_time:
        main_items.sort(
            key=lambda indexed_item: (
                not bool(
                    [
                        moment
                        for tests in indexed_item[1][1].values()
                        for moment in selected_times(tests)
                    ]
                ),
                min(
                    moment
                    for tests in indexed_item[1][1].values()
                    for moment in selected_times(tests)
                )
                if any(
                    is_selected(value)
                    for tests in indexed_item[1][1].values()
                    for value in tests.values()
                )
                else indexed_item[0],
                indexed_item[0],
            )
        )
    else:
        main_items.sort(
            key=lambda indexed_item: (
                not any(
                    is_selected(value)
                    for tests in indexed_item[1][1].values()
                    for value in tests.values()
                ),
                indexed_item[1][0][0],
                indexed_item[0],
            )
        )

    sorted_data = {}
    for _, (main_key, speed_groups) in main_items:
        speed_items = list(enumerate(speed_groups.items()))
        if sort_by_time:
            speed_items.sort(
                key=lambda indexed_item: (
                    not bool(selected_times(indexed_item[1][1])),
                    min(selected_times(indexed_item[1][1]))
                    if selected_times(indexed_item[1][1])
                    else indexed_item[0],
                    indexed_item[0],
                )
            )
        else:
            speed_items.sort(
                key=lambda indexed_item: (
                    not any(
                        is_selected(value)
                        for value in indexed_item[1][1].values()
                    ),
                    abs(indexed_item[1][0][1]),
                    0 if indexed_item[1][0][1] < 0 else 1,
                    indexed_item[0],
                )
            )

        sorted_speed_groups = {}
        for _, (speed_key, tests) in speed_items:
            test_items = list(enumerate(tests.items()))
            test_items.sort(
                key=lambda indexed_item: (
                    not is_selected(indexed_item[1][1]),
                    test_time(indexed_item[1][0])
                    if is_selected(indexed_item[1][1])
                    else indexed_item[0],
                    indexed_item[0],
                )
            )
            sorted_speed_groups[speed_key] = {
                time_key: value for _, (time_key, value) in test_items
            }
        sorted_data[main_key] = sorted_speed_groups

    data_info = sorted_data
    refresh_data_table(table)
##########################################06排序数据响应函数完毕

##########################################07数据导出响应函数################################
def btn_output_excel():
    """Export the database using the same column layout accepted by btn_input."""
    global excelfilename

    record_groups = []
    records = []
    next_column = 2
    for main_key, speed_records in data_info.items():
        group_start = next_column
        group_count = 0
        for sub_key, time_records in speed_records.items():
            for sub2_key, value in time_records.items():
                records.append((main_key, sub_key, sub2_key, value))
                next_column += 1
                group_count += 1
        if group_count:
            record_groups.append(
                (group_start, next_column - 1, main_key[0],main_key[1])
            )

    if not records:
        messagebox.showwarning('数据导出', '当前没有可导出的试验数据。')
        return

    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = '调频试验记录'
    speedfun_ws = workbook.create_sheet(title='转差函数')
    speedfun_ws.cell(row=1, column=1, value='转差 (r/min)')
    speedfun_ws.cell(row=2, column=1, value='负荷 (MW)')
    speedfun_ws.column_dimensions['A'].width = 16
    for column, (slip, load) in enumerate(data_speedfun, start=2):
        speedfun_ws.cell(row=1, column=column, value=slip)
        speedfun_ws.cell(row=2, column=column, value=load)

    row_labels = {
        1: '负荷工况',
        2: '扰动量/Hz',
        3: (
            '扰动量(实际-额定)/rpm'
            if unit_info.speed_type == 0
            else '扰动量(额定-实际)/rpm'
        ),
        4: '试验开始时间',
        5: '试验前负荷指令/MW',
        6: '试验前实际负荷/MW',
        7: '试验前主汽压力/MPa',
        8: '试验前综合阀位/%',
        9: '15s机组负荷/MW',
        10: '15s负荷变化幅度/%',
        11: '30s机组负荷/MW',
        12: '30s负荷变化幅度/%',
        13: '试验后负荷指令/MW',
        14: '试验后实际负荷/MW',
        15: '试验后主汽压力/MPa',
        16: '试验后综合阀位/%',
        17: '稳定后负荷变化量/MW',
        18: '稳定后负荷变化幅度/%',
        19: '实际转速不等率/%',
        20: '90%阶跃量负荷/MW',
        21: '90%阶跃量时间',
        22: '95%阶跃量负荷/MW',
        23: '95%阶跃量时间',
        24: '滞后时间/s',
        25: '上升时间/s',
        26: '调节时间/s',
        27: '图号',
        28: '备注',
        29: '选中标志',
    }
    for row, label in row_labels.items():
        worksheet.cell(row=row, column=1, value=label)

    for index, (main_key, sub_key, sub2_key, value) in enumerate(records):
        column = index + 2
        before, after, measurements, results, flags, extra = value
        time_start = sub2_key[0] if isinstance(sub2_key, (list, tuple)) else sub2_key

        def excel_datetime_text(value):
            if isinstance(value, datetime):
                return value.strftime('%Y-%m-%d\n%H:%M:%S')
            if isinstance(value, time):
                return value.strftime('%H:%M:%S')
            return value

        row_values = {
            1: main_key[0],
            2: sub_key[2],
            3: sub_key[1],
            4: excel_datetime_text(time_start),
            5: before[0],
            6: before[1],
            7: before[2],
            8: before[3],
            9: measurements[0],
            10: results[0],
            11: measurements[1],
            12: results[1],
            13: after[0],
            14: after[1],
            15: after[2],
            16: after[3],
            17: measurements[2],
            18: results[2],
            19: results[6],
            20: measurements[3],
            21: excel_datetime_text(measurements[4]),
            22: measurements[5],
            23: excel_datetime_text(measurements[6]),
            24: results[3],
            25: results[4],
            26: results[5],
            27: extra[0],
            28: extra[1],
            29: flags[7] if len(flags) > 7 else 0,
        }
        for row, cell_value in row_values.items():
            worksheet.cell(row=row, column=column, value=cell_value)

    for start_column, end_column, load_point, load_point_per in record_groups:
        worksheet.cell(row=1, column=start_column, value=f'{load_point}MW {load_point_per}%Pe')
        if end_column > start_column:
            worksheet.merge_cells(
                start_row=1,
                start_column=start_column,
                end_row=1,
                end_column=end_column,
            )

    metadata_column = max(25, next_column + 1)
    speed_type_text = {
        0: '实际-设定',
        1: '设定-实际',
    }.get(unit_info.speed_type)
    metadata = (
        ('额定负荷', unit_info.unit_cap),
        ('机组名称', unit_info.unit_name),
        ('机组编号', unit_info.unit_no),
        ('试验时间', unit_info.unit_date),
        ('机组工况', UNIT_CONDITION_NAMES.get(
            unit_info.unit_condition, unit_info.unit_condition
        )),
        ('转差类型', speed_type_text),
    )
    for offset, (label, cell_value) in enumerate(metadata):
        column = metadata_column + offset
        worksheet.cell(row=1, column=column, value=label)
        worksheet.cell(row=2, column=column, value=cell_value)

    font_title = Font(name='宋体', size=11, bold=True, color='000000')
    font_red = Font(name='宋体', size=11, color='FF0000')
    background_gray = PatternFill(
        start_color='D3D3D3', end_color='D3D3D3', fill_type='solid'
    )
    background_light = PatternFill(
        start_color='D2F1FC', end_color='D2F1FC', fill_type='solid'
    )
    header_blue = PatternFill(
        start_color='00B0F0', end_color='00B0F0', fill_type='solid'
    )
    header_light_blue = PatternFill(
        start_color='9BC2E6', end_color='9BC2E6', fill_type='solid'
    )
    input_green = PatternFill(
        start_color='92D050', end_color='92D050', fill_type='solid'
    )
    input_dark_green = PatternFill(
        start_color='70AD47', end_color='70AD47', fill_type='solid'
    )
    align_center = Alignment(
        horizontal='center', vertical='center', wrap_text=True
    )
    border_thin = Border(
        top=Side(style='thin'),
        bottom=Side(style='thin'),
        left=Side(style='thin'),
        right=Side(style='thin'),
    )
    last_column = metadata_column + len(metadata) - 1
    worksheet.column_dimensions['A'].width = 22
    for column in range(2, next_column):
        worksheet.column_dimensions[
            openpyxl.utils.get_column_letter(column)
        ].width = 11
    for column in range(metadata_column, last_column + 1):
        worksheet.column_dimensions[
            openpyxl.utils.get_column_letter(column)
        ].width = 18
    worksheet.row_dimensions[1].height = 30
    worksheet.freeze_panes = 'B2'
    for row in worksheet.iter_rows(
        min_row=1,
        max_row=29,
        min_col=1,
        max_col=last_column,
    ):
        for cell in row:
            cell.border = border_thin
            cell.alignment = align_center
            if cell.row == 1:
                cell.font = font_title
                cell.fill = background_gray
            elif cell.column == 1:
                cell.fill = background_gray
            else:
                cell.fill = background_light

    green_rows = {3, 4, 5, 6, 7, 8, 9, 11, 13, 14, 15, 16, 21, 23}
    for group_index, (start_column, end_column, load_point, load_point_per) in enumerate(record_groups):
        header_fill = header_blue if group_index % 2 == 0 else header_light_blue
        input_fill = input_green if group_index % 2 == 0 else input_dark_green
        for column in range(start_column, end_column + 1):
            worksheet.cell(row=1, column=column).fill = header_fill
            for row in green_rows:
                worksheet.cell(row=row, column=column).fill = input_fill

    failure_rows = {
        0: (10,),
        1: (12,),
        2: (17, 18),
        3: (24,),
        4: (25,),
        5: (26,),
        6: (19,),
    }
    for record_index, (main_key, sub_key, sub2_key, value) in enumerate(records):
        column = record_index + 2
        flags = value[4]
        for flag_index, rows in failure_rows.items():
            if len(flags) > flag_index and flags[flag_index]:
                for row in rows:
                    worksheet.cell(row=row, column=column).font = font_red

    def write_statistics_section(
        ws, title_row, title, headers, rows, merge_columns=()
    ):
        last_column = len(headers)
        ws.merge_cells(
            start_row=title_row,
            start_column=1,
            end_row=title_row,
            end_column=last_column,
        )
        title_cell = ws.cell(row=title_row, column=1, value=title)
        title_cell.font = font_title
        title_cell.fill = header_blue
        title_cell.alignment = align_center
        title_cell.border = border_thin

        header_row = title_row + 1
        for column, heading in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=column, value=heading)
            cell.font = font_title
            cell.fill = background_gray
            cell.alignment = align_center
            cell.border = border_thin
            column_letter = openpyxl.utils.get_column_letter(column)
            width = max(12, min(28, len(str(heading)) * 2))
            current_width = ws.column_dimensions[column_letter].width or 0
            ws.column_dimensions[column_letter].width = max(
                current_width, width
            )

        data_start_row = header_row + 1
        for row_offset, values in enumerate(rows, start=data_start_row):
            for column, value in enumerate(values, start=1):
                cell = ws.cell(row=row_offset, column=column, value=value)
                cell.alignment = align_center
                cell.border = border_thin
                cell.fill = background_light
                if isinstance(value, (int, float)):
                    cell.number_format = "0.00"

        for pair_offset in range(0, len(rows) - 1, 2):
            first_row = data_start_row + pair_offset
            second_row = first_row + 1
            for column in merge_columns:
                excel_column = column + 1
                ws.merge_cells(
                    start_row=first_row,
                    start_column=excel_column,
                    end_row=second_row,
                    end_column=excel_column,
                )
                ws.cell(
                    row=first_row, column=excel_column
                ).alignment = align_center
        return header_row + len(rows) + 1

    for load_key, load_tables in statisic_data.items():
        load_percent = load_key[1]
        if isinstance(load_percent, (int, float)):
            load_percent = f"{load_percent:g}"
        stats_ws = workbook.create_sheet(
            title=f"{load_percent}%Pe"[:31]
        )
        write_statistics_section(
            stats_ws,
            1,
            "试验数据",
            load_tables["detail_headers"],
            load_tables["detail_rows"],
            load_tables["detail_merge_columns"],
        )
        statistics_title_row = len(load_tables["detail_rows"]) + 4
        write_statistics_section(
            stats_ws,
            statistics_title_row,
            "统计数据",
            load_tables["statistics_headers"],
            load_tables["statistics_rows"],
        )
        stats_ws.freeze_panes = "A3"

    filetypes = [('Excel files', '*.xlsx'), ('所有文件', '*.*')]
    excelfilename = (
        f"{unit_info.unit_name}{unit_info.unit_no}号机组数据文件_"
        f"{unit_info.unit_date.strftime('%Y%m%d')}.xlsx"
    )
    output_file(workbook, excelfilename, filetypes, '.xlsx', '数据')
 


    # try:
    #     int(var)
    #     return True
    # except (ValueError, TypeError):
    #     return False    


###########导入excel数据相关函数###########
def inputtimedata_check(ws, row, col):
    '''读取单元格时间并转为datetime：
    - datetime类型：直接使用
    - time类型：补试验日期unit_date
    - 字符串：含日期标识的任意格式直接解析；
      纯时间字符串（无日期标识）补试验日期，避免dateutil默认补当天日期
    '''
    value = ws.cell(row=row, column=col).value
    if isinstance(value, datetime):
        return value
    if isinstance(value, time):
        return datetime.combine(unit_info.unit_date, value)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            converted = openpyxl.utils.datetime.from_excel(
                value, ws.parent.epoch
            )
        except (TypeError, ValueError, OverflowError) as error:
            messagebox.showerror(
                '试验时间错误',
                f'第{row}行第{col}列试验时间无效：{error}',
            )
            return False
        if isinstance(converted, datetime):
            return converted
        if isinstance(converted, time):
            return datetime.combine(unit_info.unit_date, converted)
    if value is None or not str(value).strip():
        messagebox.showerror('试验时间错误', f'第{row}行第{col}列试验时间为空，请检查')
        return False

    text = str(value).strip()
    # 中文日期归一化为dateutil可识别格式：2026年9月21日 8:30 -> 2026-9-21 8:30
    normalized = re.sub(r'[年月]', '-', text).replace('日', ' ')
    try:
        parsed = parser.parse(normalized)
        # 无日期标识且含冒号 → 纯时间字符串，按试验日期处理
        has_date = any(sep in normalized for sep in ('-', '/', '年', '月', '日'))
        if not has_date and ':' in normalized:
            return datetime.combine(unit_info.unit_date, parsed.time())
        return parsed
    except (ValueError, OverflowError) as e:
        messagebox.showerror('试验时间错误', f'{e}\n请检查第{row}行第{col}列试验时间是否填写正确')
        return False

#读取第一个工作表中的数据基本信息
def find_labeled_value(ws, labels):
    """Find a metadata label and return its value from the cell below it."""
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue
            label_text = re.sub(r'\s+', '', cell.value).replace('：', ':')
            if not any(label in label_text for label in labels):
                continue

            value_below = ws.cell(row=cell.row + 1, column=cell.column).value
            if (value_below is not None
                    and str(value_below).strip()
                    and not str(value_below).strip().endswith((':', '：'))):
                return True, value_below

            # Older files exported by this app place metadata values to the right.
            value_right = ws.cell(row=cell.row, column=cell.column + 1).value
            if value_right is not None and str(value_right).strip():
                return True, value_right
            return True, value_below
    return False, None


def read_first_sheet_unit_info(ws):
    """Read required unit metadata and optional operating settings."""
    metadata_specs = (
        ('额定负荷', ('额定负荷', '机组容量'), True),
        ('机组名称', ('机组名称', '电厂名称'), True),
        ('试验时间', ('试验时间', '试验日期'), True),
        ('机组工况', ('机组工况', '运行工况'), False),
        ('转差类型', ('转差类型', '本机组转差'), False),
    )
    metadata = {}
    missing_fields = []
    for field, labels, required in metadata_specs:
        found, value = find_labeled_value(ws, labels)
        if not found or value is None or not str(value).strip():
            if required:
                missing_fields.append(field)
            continue
        metadata[field] = value

    if missing_fields:
        messagebox.showerror(
            '导入信息缺失',
            '第一个工作表中未找到以下必填信息或其值为空：'
            + '、'.join(missing_fields),
        )
        return None

    try:
        unit_cap = int(metadata['额定负荷'])
    except (TypeError, ValueError, OverflowError) as error:
        messagebox.showerror('额定负荷错误', f'额定负荷必须为整数：{error}')
        return None

    unit_name = str(metadata['机组名称']).strip()
    test_date_value = metadata['试验时间']
    try:
        if isinstance(test_date_value, datetime):
            unit_date = test_date_value.date()
        elif isinstance(test_date_value, date):
            unit_date = test_date_value
        else:
            date_text = re.sub(r'[年月]', '-', str(test_date_value)).replace('日', ' ')
            unit_date = parser.parse(date_text).date()
    except (TypeError, ValueError, OverflowError) as error:
        messagebox.showerror('试验时间错误', f'无法解析试验时间：{error}')
        return None

    condition_value = metadata.get('机组工况')
    unit_condition = 0
    if condition_value is not None and str(condition_value).strip():
        condition_text = str(condition_value).strip()
        try:
            condition_number = float(condition_text)
            if not condition_number.is_integer():
                raise ValueError('工况编码只能为0或1')
            unit_condition = int(condition_number)
        except ValueError:
            if '供热' in condition_text:
                unit_condition = 1
            elif '纯凝' in condition_text:
                unit_condition = 0
            else:
                messagebox.showerror(
                    '机组工况错误',
                    f'无法识别机组工况：{condition_text}',
                )
                return None
        if unit_condition not in UNIT_CONDITION_NAMES:
            messagebox.showerror(
                '机组工况错误',
                f'机组工况编码无效：{condition_value}',
            )
            return None

    speed_type_value = metadata.get('转差类型')
    if speed_type_value is None or not str(speed_type_value).strip():
        inline_slip_type = re.compile(
            r'本机组转差\s*[:：=＝]\s*(.+)'
        )
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                match = inline_slip_type.search(cell.value)
                if match:
                    speed_type_value = match.group(1).strip()
                    break
            if speed_type_value:
                break

    speed_type = unit_info.speed_type
    if speed_type_value is not None and str(speed_type_value).strip():
        speed_type_text = str(speed_type_value).strip()
        try:
            speed_type_number = float(speed_type_text)
            if not speed_type_number.is_integer():
                raise ValueError('转差类型编码只能为0或1')
            speed_type = int(speed_type_number)
        except ValueError:
            normalized_speed_type = (
                speed_type_text
                .replace('－', '-')
                .replace('—', '-')
                .replace('–', '-')
                .replace('−', '-')
            )
            actual_position = normalized_speed_type.find('实际')
            reference_positions = [
                normalized_speed_type.find(reference)
                for reference in ('设定', '额定')
            ]
            reference_positions = [
                position for position in reference_positions
                if position >= 0
            ]
            if actual_position == -1 or not reference_positions:
                messagebox.showerror(
                    '转差类型错误',
                    f'无法识别转差类型：{speed_type_text}',
                )
                return None
            reference_position = min(reference_positions)
            speed_type = 0 if actual_position < reference_position else 1

        if speed_type not in (0, 1):
            messagebox.showerror(
                '转差类型错误',
                f'转差类型编码无效：{speed_type_value}',
            )
            return None

    return unit_name, unit_cap, unit_date, unit_condition, speed_type


def load_input_workbook(file_path):
    """Load .xlsx files with openpyxl and convert legacy .xls sheets for import."""
    extension = os.path.splitext(file_path)[1].lower()
    if extension != '.xls':
        return load_workbook(file_path, read_only=True)

    try:
        import xlrd
    except ImportError as error:
        raise RuntimeError('读取 .xls 文件需要安装 xlrd。') from error

    source_workbook = xlrd.open_workbook(file_path, on_demand=True)
    workbook = openpyxl.Workbook()
    try:
        for sheet_index, source_sheet in enumerate(source_workbook.sheets()):
            sheet = (
                workbook.active
                if sheet_index == 0
                else workbook.create_sheet()
            )
            sheet.title = source_sheet.name
            for row_index in range(source_sheet.nrows):
                for column_index in range(source_sheet.ncols):
                    source_cell = source_sheet.cell(row_index, column_index)
                    value = source_cell.value
                    if source_cell.ctype == xlrd.XL_CELL_DATE:
                        parts = xlrd.xldate_as_tuple(
                            value, source_workbook.datemode
                        )
                        value = (
                            time(*parts[3:])
                            if parts[:3] == (0, 0, 0)
                            else datetime(*parts)
                        )
                    elif source_cell.ctype == xlrd.XL_CELL_EMPTY:
                        value = None
                    elif source_cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)
                    sheet.cell(
                        row=row_index + 1,
                        column=column_index + 1,
                        value=value,
                    )
    finally:
        source_workbook.release_resources()
    return workbook


def read_speed_function_sheet(worksheet):
    """Read slip/load points from a two-row or two-column worksheet."""
    max_row = worksheet.max_row or 0
    max_column = worksheet.max_column or 0
    if not max_row or not max_column:
        return []

    def is_empty(value):
        return value is None or (
            isinstance(value, str) and not value.strip()
        )

    def read_number(value, row, column, label):
        if isinstance(value, bool):
            raise ValueError(
                f'转差函数工作表第{row}行第{column}列的{label}无效：{value!r}'
            )
        try:
            number = float(value)
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError(
                f'转差函数工作表第{row}行第{column}列的{label}无效：{value!r}'
            ) from error
        if not math.isfinite(number):
            raise ValueError(
                f'转差函数工作表第{row}行第{column}列的{label}必须是有限数值'
            )
        return number

    slip_row = None
    load_row = None
    for row in range(1, max_row + 1):
        label = worksheet.cell(row=row, column=1).value
        if isinstance(label, str):
            if '转差' in label:
                slip_row = row
            elif '负荷' in label:
                load_row = row

    if slip_row is not None and load_row is not None:
        points = []
        for column in range(2, max_column + 1):
            slip_value = worksheet.cell(row=slip_row, column=column).value
            load_value = worksheet.cell(row=load_row, column=column).value
            if is_empty(slip_value) and is_empty(load_value):
                continue
            if is_empty(slip_value) or is_empty(load_value):
                raise ValueError(
                    f'转差函数工作表第{column}列的转差和负荷必须同时填写'
                )
            points.append((
                read_number(slip_value, slip_row, column, '转差'),
                read_number(load_value, load_row, column, '负荷'),
            ))
        return points

    slip_column = None
    load_column = None
    for column in range(1, max_column + 1):
        label = worksheet.cell(row=1, column=column).value
        if isinstance(label, str):
            if '转差' in label:
                slip_column = column
            elif '负荷' in label:
                load_column = column

    if slip_column is not None and load_column is not None:
        points = []
        for row in range(2, max_row + 1):
            slip_value = worksheet.cell(row=row, column=slip_column).value
            load_value = worksheet.cell(row=row, column=load_column).value
            if is_empty(slip_value) and is_empty(load_value):
                continue
            if is_empty(slip_value) or is_empty(load_value):
                raise ValueError(
                    f'转差函数工作表第{row}行的转差和负荷必须同时填写'
                )
            points.append((
                read_number(slip_value, row, slip_column, '转差'),
                read_number(load_value, row, load_column, '负荷'),
            ))
        return points

    if all(
        is_empty(worksheet.cell(row=row, column=column).value)
        for row in range(1, max_row + 1)
        for column in range(1, max_column + 1)
    ):
        return []
    raise ValueError(
        '“转差函数”工作表格式错误，应包含“转差”和“负荷”两行或两列。'
    )


def find_column_data_columns(ws):
    """Return populated record columns, stopping at the first blank column."""
    data_columns = []
    for column in range(2, (ws.max_column or 1) + 2):
        column_has_data = False
        for row in range(1, 30):
            value = ws.cell(row=row, column=column).value
            if value is not None and str(value).strip():
                column_has_data = True
                break
        if not column_has_data:
            break
        data_columns.append(column)
    return data_columns


def read_column_test_record(ws, column, existing_main_keys=()):
    """Read one column of test measurements into the data_info record shape."""
    def number_at(row, field, digits=2):
        value = ws.cell(row=row, column=column).value
        try:
            return round(float(value), digits)
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError(
                f"第{column}列第{row}行{field}无效：{value!r}"
            ) from error

    # def actual_and_command_rows(first_row, second_row):
    #     first_label = ws.cell(row=first_row, column=1).value
    #     second_label = ws.cell(row=second_row, column=1).value
    #     if (
    #         isinstance(first_label, str)
    #         and isinstance(second_label, str)
    #         and '负荷指令' in first_label
    #         and '实际负荷' in second_label
    #     ):
    #         return second_row, first_row
    #     return first_row, second_row

    if unit_info.unit_cap <= 0:
        raise ValueError('机组额定负荷必须大于0')

    diff = number_at(2, '频差', 3)
    slip = number_at(3, '转差')
    if unit_info.speed_type == 0:
        speed = round(3000 + slip, 2)
    elif unit_info.speed_type == 1:
        speed = round(3000 - slip, 2)
    else:
        raise ValueError(f'转差类型无效：{unit_info.speed_type}')

    time_start = inputtimedata_check(ws, 4, column)
    time_load_90 = inputtimedata_check(ws, 21, column)
    time_load_95 = inputtimedata_check(ws, 23, column)
    if not time_start or not time_load_90 or not time_load_95:
        return None

    load_point_value = number_at(5, '负荷点')
    load_point = round(load_point_value, 1)
    tolerance_mw = (
        unit_info.unit_cap * LOAD_POINT_TOLERANCE_PERCENT / 100
    )
    matching_keys = [
        key for key in existing_main_keys
        if abs(load_point - key[0]) <= tolerance_mw
    ]
    if matching_keys:
        main_key = min(
            matching_keys, key=lambda key: abs(load_point - key[0])
        )
    else:
        load_point_per = round(load_point / unit_info.unit_cap * 100, 1)
        main_key = (load_point, load_point_per)

    # load_before_row, ldc_before_row = actual_and_command_rows(5, 6)
    # load_after_row, ldc_after_row = actual_and_command_rows(13, 14)
    ldc_before = number_at(5, '试验前负荷指令')
    load_before = number_at(6, '试验前实际负荷')
    press_before = number_at(7, '试验前压力')
    vlv_before = number_at(8, '试验前阀位')
    load_15s = number_at(9, '15s负荷')
    load_15s_per = number_at(10, '15s负荷百分比')
    load_30s = number_at(11, '30s负荷')
    load_30s_per = number_at(12, '30s负荷百分比')
    ldc_after = number_at(13, '试验后负荷指令')
    load_after = number_at(14, '试验后实际负荷')
    press_after = number_at(15, '试验后压力')
    vlv_after = number_at(16, '试验后阀位')
    load_dev = number_at(17, '负荷变化量')
    load_dev_per = number_at(18, '负荷变化百分比')
    droop = number_at(19, '转速不等率')
    load_90 = number_at(20, '90%动作负荷')
    load_95 = number_at(22, '95%动作负荷')
    delaysecond = number_at(24, '滞后时间', 1)
    risesecond = number_at(25, '上升时间')
    settlesecond = number_at(26, '调节时间')

    fig_value = ws.cell(row=27, column=column).value
    fig_num = str(fig_value).strip() if fig_value is not None else '-1'
    remark_value = ws.cell(row=28, column=column).value
    remark = str(remark_value).strip() if remark_value is not None else ''
    selected_value = ws.cell(row=29, column=column).value
    if selected_value is None or not str(selected_value).strip():
        selected_flag = 0
    else:
        try:
            selected_number = float(selected_value)
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError(
                f'第{column}列第29行选中标志无效：{selected_value!r}'
            ) from error
        if not selected_number.is_integer() or int(selected_number) not in (0, 1):
            raise ValueError(
                f'第{column}列第29行选中标志必须为0或1：{selected_value!r}'
            )
        selected_flag = int(selected_number)

    sub_key = (speed, slip, diff)
    sub2_key = (time_start,)
    standard = group_to_standard(
        unit_info.unit_type, unit_info.unit_cap, main_key[1]
    )
    flags = [
        int(load_15s_per < standard[1]),
        int(load_30s_per < standard[2]),
        int(load_dev_per < 100),
        int(delaysecond > standard[3]),
        int(risesecond > standard[4]),
        int(settlesecond > standard[5]),
        int(droop < standard[0][0] or droop > standard[0][1]),
        selected_flag,
        int(100 * abs(load_dev) / unit_info.unit_cap >= standard[6]),
    ]
    value = [
        [ldc_before, load_before, press_before, vlv_before],
        [ldc_after, load_after,  press_after, vlv_after],
        [
            load_15s, load_30s, load_dev, load_90, time_load_90,
            load_95, time_load_95,
        ],
        [
            load_15s_per, load_30s_per, load_dev_per, delaysecond,
            risesecond, settlesecond, droop,
        ],
        flags,
        [fig_num, remark],
    ]
    return main_key, sub_key, sub2_key, value
##########################################07数据导出响应函数完毕

##########################################08数据导入响应函数################################
def btn_input(table):
    global data_info, data_speedfun
    
    if data_info:
        response = messagebox.askyesno('提示', '是否覆盖已输入数据？')
        if response == False:
            return
    file_path = askopenfilename(
        title="选择Excel文件",
        filetypes=[("Excel文件", ("*.xlsx", "*.xls")), ("所有文件", "*.*")])
    if not file_path:
        return

    wb = None
    try:
        wb = load_input_workbook(file_path)
        metadata_ws = (
            wb['调频试验记录']
            if '调频试验记录' in wb.sheetnames
            else wb.worksheets[0]
        )
        ws = metadata_ws

        unit_metadata = read_first_sheet_unit_info(metadata_ws)
        if unit_metadata is None:
            return
        (
            unit_info.unit_name,
            unit_info.unit_cap,
            unit_info.unit_date,
            unit_info.unit_condition,
            unit_info.speed_type,
        ) = unit_metadata

        speed_type_text = {
            0: '实际-设定',
            1: '设定-实际',
        }.get(unit_info.speed_type, '***')
        lb_main_info.config(text="电厂名称：" + unit_info.unit_name + "   机组编号：" 
                        + str(unit_info.unit_no) + "号" + "   机组容量：" 
                        + str(unit_info.unit_cap)+"MW" + "   运行工况："
                        + UNIT_CONDITION_NAMES.get(unit_info.unit_condition, "***")
                        + "   转差类型：" + speed_type_text + "   试验日期："
                        + unit_info.unit_date.strftime('%Y-%m-%d'))
        # 数据按列排列；首个1至29行均为空的列作为结束标记。
        data_columns = find_column_data_columns(ws)
        if not data_columns:
            messagebox.showerror('导入数据错误', '第一个数据列为空，未找到试验记录。')
            return

        imported_data = {}
        for column in data_columns:
            record = read_column_test_record(
                ws, column, imported_data.keys()
            )
            if record is None:
                return
            main_key, sub_key, sub2_key, value = record

            main_data = imported_data.setdefault(main_key, {})
            speed_data = main_data.setdefault(sub_key, {})
            if sub2_key in speed_data:
                messagebox.showerror(
                    '重复试验数据',
                    f'第{column}列与已有记录的负荷点、转速和试验时间重复。',
                )
                return
            speed_data[sub2_key] = value

        if '转差函数' in wb.sheetnames:
            imported_speedfun = read_speed_function_sheet(wb['转差函数'])
        else:
            imported_speedfun = []
            messagebox.showinfo(
                '提示',
                '未找到“转差函数”工作表，已继续导入其他数据。'
            )

        data_info = imported_data
        data_speedfun = imported_speedfun
        refresh_data_table(table)
        #print(data_info)
    except FileNotFoundError:
        tkinter.messagebox.showerror(title="提示",  message="'data.xlsx'未找到，请检查文件路径！")
        return
    except KeyError as ke:
        tkinter.messagebox.showerror(title="提示",  message=f"导入数据键值错误:{ke}")
        return
    except ValueError as ve:
        tkinter.messagebox.showerror(title="提示",  message=f"导入数据值错误: {ve}")
    except Exception as e:
        tkinter.messagebox.showerror(title="提示",  message=f"导入数据失败: {e}")
    finally:
        if wb is not None:
            wb.close()
##########################################08数据导入响应函数完毕  

##########################################09统计按钮响应函数################################
def btn_statis(table):
    """Calculate selected records, then show their statistics."""
    statis(table)
    if not statisic_data:
        message = (
            "当前没有可统计的数据。"
            if not data_info
            else "没有选中标志为1的数据，请先选择要统计的记录。"
        )
        messagebox.showwarning("统计计算", message)
        return

    window = tkinter.Toplevel(table.winfo_toplevel())
    window.title("选中数据统计")
    window.geometry("1250x760")
    notebook = ttk.Notebook(window)
    notebook.pack(fill=BOTH, expand=True, padx=8, pady=8)

    def create_table(parent, columns, headings, widths, height):
        frame = Frame(parent)
        frame.pack(fill=BOTH, expand=True, padx=6, pady=4)
        tree = ttk.Treeview(
            frame, columns=columns, show="headings", height=height
        )
        for column, heading, width in zip(columns, headings, widths):
            tree.heading(column, text=heading, anchor=CENTER)
            tree.column(column, width=width, minwidth=60, anchor=CENTER)

        vertical_scroll = Scrollbar(
            frame, orient=VERTICAL, command=tree.yview
        )
        horizontal_scroll = Scrollbar(
            frame, orient=HORIZONTAL, command=tree.xview
        )
        tree.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set,
        )
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical_scroll.grid(row=0, column=1, sticky="ns")
        horizontal_scroll.grid(row=1, column=0, sticky="ew")
        return tree

    def format_number(value):
        if value is None:
            return ""
        return f"{value:.2f}" if isinstance(value, (int, float)) else str(value)

    def create_merged_detail_table(
        parent, rows, headings, widths, merged_columns
    ):
        frame = Frame(parent)
        frame.pack(fill=BOTH, expand=True, padx=6, pady=4)
        canvas = tkinter.Canvas(frame, highlightthickness=0)
        vertical_scroll = Scrollbar(
            frame, orient=VERTICAL, command=canvas.yview
        )
        horizontal_scroll = Scrollbar(
            frame, orient=HORIZONTAL, command=canvas.xview
        )
        canvas.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set,
        )
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        canvas.grid(row=0, column=0, sticky="nsew")
        vertical_scroll.grid(row=0, column=1, sticky="ns")
        horizontal_scroll.grid(row=1, column=0, sticky="ew")

        content = Frame(canvas)
        content_window = canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )
        content.bind(
            "<Configure>",
            lambda _event: canvas.configure(
                scrollregion=canvas.bbox("all")
            ),
        )
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(
                content_window,
                width=max(content.winfo_reqwidth(), event.width),
            ),
        )

        header_background = "#D9EAF7"
        for column, (heading, width) in enumerate(zip(headings, widths)):
            content.grid_columnconfigure(column, minsize=width)
            Label(
                content,
                text=heading,
                font=("宋体", 10, "bold"),
                anchor=CENTER,
                justify=CENTER,
                wraplength=width - 8,
                relief="solid",
                borderwidth=1,
                background=header_background,
            ).grid(row=0, column=column, sticky="nsew")
        content.grid_rowconfigure(0, minsize=42)

        for pair_index in range(0, len(rows), 2):
            before_row = pair_index + 1
            after_row = before_row + 1
            content.grid_rowconfigure(before_row, minsize=30)
            content.grid_rowconfigure(after_row, minsize=30)
            for column, width in enumerate(widths):
                if column in merged_columns:
                    value = rows[pair_index][column]
                    Label(
                        content,
                        text=format_number(value),
                        anchor=CENTER,
                        justify=CENTER,
                        wraplength=width - 8,
                        relief="solid",
                        borderwidth=1,
                    ).grid(
                        row=before_row,
                        column=column,
                        rowspan=2,
                        sticky="nsew",
                    )
                    continue
                for row_index, data_row in (
                    (before_row, rows[pair_index]),
                    (after_row, rows[pair_index + 1]),
                ):
                    Label(
                        content,
                        text=format_number(data_row[column]),
                        anchor=CENTER,
                        justify=CENTER,
                        wraplength=width - 8,
                        relief="solid",
                        borderwidth=1,
                    ).grid(
                        row=row_index, column=column, sticky="nsew"
                    )
        return frame

    statistic_columns = (
        "slip", "deadband", "load_change", "droop", "response",
        "rise", "settle", "load15_percent", "load30_percent",
        "steady_percent",
    )
    detail_widths = (
        90, 155, 85, 110, 105, 110, 110, 90, 90, 90, 105, 105, 100, 75
    )
    statistic_widths = (85, 85, 105, 95, 95, 95, 95, 130, 130, 130)

    for load_key, load_data in statisic_data.items():
        tab = Frame(notebook)
        notebook.add(tab, text=f"{load_key[0]} MW ({load_key[1]}%)")
        detail_headings = load_data["detail_headers"]
        detail_rows = load_data["detail_rows"]
        detail_merge_columns = load_data["detail_merge_columns"]
        statistic_rows = load_data["statistics_rows"]
        statistic_headings = load_data["statistics_headers"]
        Label(tab, text="试验数据").pack(anchor="w", padx=8, pady=(6, 0))
        create_merged_detail_table(
            tab,
            detail_rows,
            detail_headings,
            detail_widths,
            detail_merge_columns,
        )
        Label(tab, text="统计数据").pack(
            anchor="w", padx=8, pady=(6, 0)
        )
        statistic_table = create_table(
            tab,
            statistic_columns,
            statistic_headings,
            statistic_widths,
            height=8,
        )
        for row in statistic_rows:
            statistic_table.insert(
                "", "end",
                values=tuple(format_number(value) for value in row),
            )

def statis(table=None):
    """Calculate selected test records and save results for display/export."""
    del table
    global statisic_data
    statisic_data = {}
    if not data_info:
        return

    records_by_load = {}
    for load_key, speed_groups in data_info.items():
        for speed_key, tests in speed_groups.items():
            for time_key, value in tests.items():
                if len(value[4]) <= 7 or not value[4][7]:
                    continue
                time_start = (
                    time_key[0]
                    if isinstance(time_key, (list, tuple))
                    else time_key
                )
                if isinstance(time_start, datetime):
                    time_start = time_start.strftime("%Y-%m-%d %H:%M:%S")
                records_by_load.setdefault(load_key, []).append(
                    (speed_key, str(time_start), value)
                )

    detail_headings = (
        "试验阶段", "试验开始时间", "转差(rpm)", "主汽压力(MPa)", "综合阀位(%)",
        "负荷设定(MW)", "实际负荷(MW)", "响应时间(s)", "上升时间(s)",
        "调节时间(s)", "15s负荷(MW)", "30s负荷(MW)", "最大转差标志", "图号",
    )
    statistic_headings = (
        "转差(rpm)", "死区(rpm)", "负荷变化(MW)", "不等率(%)",
        "响应时间(s)", "上升时间(s)", "调节时间(s)",
        "15s负荷变化幅度(%)", "30s负荷变化幅度(%)",
        "稳定负荷变化幅度(%)",
    )
    detail_merge_columns = (1, 7, 8, 9, 10, 11, 12, 13)

    for load_key, records in records_by_load.items():
        detail_rows = []
        statistic_rows = []
        for speed_key, time_start, value in records:
            before, after, measurements, results, flags, extra = value
            slip = speed_key[1]
            slip_text = f"{slip:+g}"
            max_slip_flag = int(bool(flags[8])) if len(flags) > 8 else 0
            figure_number = extra[0]
            detail_rows.extend(
                (
                    (
                        "试验前", time_start, "0", before[2], before[3], before[0],
                        before[1], results[3], results[4], results[5],
                        measurements[0], measurements[1], max_slip_flag,
                        figure_number,
                    ),
                    (
                        "试验后", time_start, slip_text, after[2], after[3], after[0],
                        after[1], None, None, None, None, None, max_slip_flag,
                        figure_number,
                    ),
                )
            )
            statistic_rows.append(
                (
                    slip_text, "±2", measurements[2], results[6],
                    results[3], results[4], results[5],
                    results[0], results[1], results[2],
                )
            )

        if not statistic_rows:
            continue
        average_values = []
        for index in range(3, 10):
            average = sum(
                row[index] for row in statistic_rows
            ) / len(statistic_rows)
            average_values.append(round(average, 2))
        statistic_rows.append(("平均值", "±2", "—", *average_values))

        statisic_data[load_key] = {
            "detail_headers": detail_headings,
            "detail_rows": detail_rows,
            "detail_merge_columns": detail_merge_columns,
            "statistics_headers": statistic_headings,
            "statistics_rows": statistic_rows,
        }
##########################################09统计按钮响应函数完毕

def statis_report_groups(listdata):
    """Group report records by their load-change ranges."""
    global data_info, report_cycle_order

    cycle_order_index = {}
    if report_cycle_order:
        for idx, item in enumerate(report_cycle_order):
            cycle_order_index[float(item)] = idx

    listdic = {}
    for sublist in listdata:
        for element in sublist:
            start_load = round(data_info[element][18][0], 1)
            end_load = round(data_info[element][18][1], 1)
            flag_ud = 0 if start_load > end_load else 1
            if not listdic:
                listdic[(start_load, end_load, flag_ud)] = [element]
                continue

            for key in listdic:
                if abs(start_load - key[0]) < 2 and abs(end_load - key[1]) < 2:
                    listdic[key].append(element)
                    break
            else:
                listdic[(start_load, end_load, flag_ud)] = [element]

    if report_cycle_order:
        sorted_list = sorted(
            listdic.items(),
            key=lambda item: cycle_order_index.get(float(item[1][0]), 10**9),
        )
    else:
        sorted_list = sorted(listdic.items(), key=lambda item: item[0][2])
    sorted_dic = dict(sorted_list)

    for value in sorted_dic.values():
        if report_cycle_order:
            value.sort(key=lambda item: cycle_order_index.get(float(item), 10**9))
        else:
            value.sort(key=lambda item: data_info[item][1])
    return sorted_dic


def insert_para(doc, findtext, parastyle, charstyle, content):
    '''在文档中插入段落, 替换占位符
    参数：
    doc：文档对象
    findtext：要查找的文本
    parastyle：段落样式
    charstyle：字符样式
    args：要插入的文本
    content：[[文本，颜色],[文本，颜色]。。。]
    '''
    # print(type(args))
    found = 0
    for paragraph in doc.paragraphs:
        if findtext in paragraph.text:               
            # 当前段落的位置               
            p = paragraph._element
            parent = p.getparent()
            index = parent.index(p)  
            i = 1
            for inserttext in content:
                # 创建新段落
                new_p = doc.add_paragraph(style=parastyle[i-1])
                run = new_p.add_run(inserttext[0], style=charstyle[i-1])
                if '标题' in charstyle[i-1]: run.font.bold = True #强制把有标题样式的字体加粗
                if inserttext[1] == 1: run.font.color.rgb = RGBColor(255, 0, 0) #红色
                new_p._element = parent.insert(index + i, new_p._element)
                i += 1
            # 删除原段落
            parent.remove(p)
            found = 1
            break
    if found: 
        return True
    return False


def insert_table(target_doc, finddic):
    '''在文档中插入表格, 替换占位符
    参数：
    target_doc：目标文档对象
    finddic：要查找文档中要替换占位符的字典。字典结构: {"table6-1": [1.01]}
    '''
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    # script_dir = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(script_dir, "config", "templates", "tabletemplate.docx")
    if not os.path.exists(template_path):
        tkinter.messagebox.showerror(title="错误", message="数据表格模板文件不存在")
        return
    template_doc = Document(template_path)
    if not template_doc.tables:
        raise ValueError("模板文档中没有找到表格")   
    
    # 遍历所有要插入的表格和占位符
    for table_name, values in finddic.items():
        # 修改模板中的表格内容
        template_table = template_doc.tables[0]

        # cloned_tbl = parse_xml(template_table._tbl.xml)
        # cloned_tbl = deepcopy(template_table._tbl)

        starnddata = group_to_standard(values,[0,0],0)
        # 在目标文档中创建新表格并注入克隆的 XML
        # new_table = target_doc.add_table(rows=10, cols=7)
        # new_table._tbl = cloned_tbl_xml

        # 更新单元格内容
        def set_cell_style(table, row, col, text, error=0):
            cell = table.cell(row, col)
            cell.text = ''
            for p in cell.paragraphs:
                p.paragraph_format.first_line_indent = 0 
                p.style = "Tabletext" 
            p = cell.paragraphs[0]
            p.add_run(text)
            for run in p.runs:
                run.font.name = '宋体'  # 设置字体为宋体
                run.font.size = Pt(10)
                if error == 1:
                    run.font.color.rgb = RGBColor(255, 0, 0) 
                else:
                    run.font.color.rgb = RGBColor(0, 0, 0)
        
        set_cell_style(template_table, 1, 4, f"≥{starnddata[0]}")
        set_cell_style(template_table, 2, 4, f"≤{starnddata[1]}")
        set_cell_style(template_table, 3, 4, f"≤{starnddata[2]}")
        set_cell_style(template_table, 4, 4, f"≤{starnddata[3]}")

        if round(data_info[values[0]][13] / (0.01*unit_info.unit_cap), 2) >= starnddata[0]:  # 速率判断
            error = 0
        else:
            error = 1
            # print(data_info[values[0]])
            # print(round(data_info[values[0]][13] / (0.01*unit_info.unit_cap), 2))
        set_cell_style(template_table, 1, 5, str(round(data_info[values[0]][13] / (0.01*unit_info.unit_cap), 2)), error)
        if data_info[values[0]][12] <= starnddata[1]:  # 响应时间判断
            error = 0
        else:
            error = 1
        set_cell_style(template_table, 2, 5, str(data_info[values[0]][12]), error)
        if data_info[values[0]][15] <= starnddata[2]:  # 动态偏差判断
            error = 0
        else:
            error = 1
        set_cell_style(template_table, 3, 5, str(data_info[values[0]][15]), error)
        if data_info[values[0]][17] <= starnddata[3]:  # 静态偏差判断
            error = 0
        else:
            error = 1
        set_cell_style(template_table, 4, 5, str(data_info[values[0]][17]), error)
 
        cloned_tbl = deepcopy(template_table._tbl)
        target_doc_body = target_doc.element.body
        found = False        
        #  使用正确的命名空间查询
        for p in target_doc.paragraphs:
            if table_name in p.text:
                #  在段落后面插入表格
                tbl_index = target_doc_body.index(p._p) + 1
                target_doc_body.insert(tbl_index, cloned_tbl)
                #  删除原占位符段落
                p._p.getparent().remove(p._p)
                found = True
                break

        if not found:
            raise ValueError(f"未找到标记 {table_name}")


def output_file(file_handle, file_name, filetypes, fileexten, filedes): # 输出文件
    '''文件输出函数
    参数：file_handle: 文件句柄
          file_name: 文件名
          filetypes: 文件类型
          fileexten: 文件扩展名
          filedes:   文件描述
    返回值：[返回状态  新文件名] 返回状态：0-错误 1-成功文件名不变 2-成功文件名改变，
    '''   
    return_value = 0
    return_filename = ''
    try:
    # 构建默认保存路径
        script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
        output_path = os.path.join(script_dir, file_name)
        # print("目标保存路径:", output_path)
    
    # 检查文件是否存在
        if os.path.exists(output_path):
            # 弹窗询问是否覆盖
            response = messagebox.askyesno('提示', f'{filedes}文件已存在，是否覆盖？')
            if response:
                file_handle.save(output_path)
                messagebox.showinfo('提示', f'文件已覆盖！\n路径：{output_path}')
                return_value = 1 
            else:
                # 打开另存为对话框
                new_file_name = filedialog.asksaveasfilename(
                    title="请选择保存位置",
                    defaultextension=fileexten,
                    filetypes=filetypes,
                    initialdir=script_dir  # 默认打开当前脚本目录
                )
                # 检查用户是否选择了路径（非取消操作）
                if new_file_name:
                    output_path = new_file_name  # 直接使用完整路径
                    file_handle.save(output_path)
                    messagebox.showinfo('成功', f'文件已保存至：\n{output_path}')
                    return_value = 2 
                    return_filename = output_path
                else:
                    messagebox.showwarning('取消', '用户取消了保存操作')
                    return_value = 0
        else:
            # 直接保存新文件
            file_handle.save(output_path)
            messagebox.showinfo('成功', f'文件已保存至：\n{output_path}')
            return_value = 1
            

    except PermissionError as pe:
        # 处理权限错误（如文件被其他程序占用）
        messagebox.showerror('权限错误', f'无法保存文件，请检查：\n1. 文件是否被其他程序打开\n2. 是否具有写入权限\n错误详情：{str(pe)}')
        return_value = 0
    except FileNotFoundError as fnfe:
        # 路径无效错误
        messagebox.showerror('路径错误', f'指定的保存路径无效：\n{output_path}\n错误详情：{str(fnfe)}')
        return_value = 0
    except Exception as e:
        # 其他未知错误
        messagebox.showerror('未知错误', f'保存文件时发生意外错误：\n{str(e)}')
        return_value = 0
    
    return [return_value, return_filename]


def open_report_in_word(file_name):
    """检测 Word 并打开已生成的报告。"""
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    report_path = os.path.abspath(os.path.join(script_dir, file_name))
    if not os.path.exists(report_path):
        messagebox.showerror("错误", f"报告文件不存在：{report_path}")
        return False

    try:
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = True
        word.Documents.Open(report_path)
        return True
    except Exception as error:
        try:
            os.startfile(report_path)
            return True
        except OSError:
            messagebox.showerror("错误", f"无法打开 Word 报告：{error}")
            return False


def insert_fig(doc, figlist):
    '''插入图片
    参数：doc: 文档对象
          figlist: 图片列表
    返回值：无
    '''   
    # 获取当前脚本所在的目录
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    
    # 遍历文档中的每个段落
    for para in doc.paragraphs:
        # 遍历图片列表
        for figno in figlist:
            # 如果图片编号在段落文本中
            if figno[0] in para.text:
                # 清空段落文本
                para.clear()
                found = False
                # 遍历图片格式
                for exent in ['.jpg', '.jpeg','.jpe','.png', '.bmp']:
                    # 构造图片路径
                    pic_path = os.path.join(script_dir, 'pic',str(figno[1])+exent)
                    # 如果图片存在
                    if os.path.exists(pic_path):
                        found = True
                        break
                
                # 如果找到图片
                if found:
                    # 在段落中插入图片
                    para.add_run().add_picture(pic_path, width=Cm(15))
                    para.add_run()
                else:
                    # 如果没有找到图片，则在段落中插入错误信息
                    run = para.add_run(f"图片{figno[1]}不存在")
                    font = run.font
                    font.color.rgb = RGBColor.from_string("FF0000")
                    
    
    # for fig in figlist:
    #     try:
    #         doc.add_picture(fig, width=Inches(5.5))
    #     except Exception as e:
    #         tkinter.messagebox.showerror(title="错误", message=f"插入图片失败{str(e)}")


def conclusiondic(original_dict):
    '''报告最终结论数据统计分类
    参数：original_dict: 原始数据字典{(50.0, 40.0, 0): [1.02, 2.02, 3.02], (40.0, 50.0, 1): [1.01, 2.01, 3.01]}
    返回值：按照标准的负荷进行分类。分类后的字典列表
    '''
    global data_standard, data_info

    keydes = unit_type_keydes()
    if keydes is None:
        return -1
    # 获取指定类型机组的负荷范围，组成list
    loadlists = []
    for i in range(len(data_standard[keydes])):
        loadlists.append(data_standard[keydes][i]['负荷范围'])
    loadlists.sort()
    # 构建分组字典
    loaddic = {}
    for loadlist in loadlists:
        loaddic.setdefault(tuple(loadlist),[])

    # 每个源数据组只归入一个匹配的标准负荷段，避免边界重叠时重复计数
    for source_key, source_value in original_dict.items():
        source_maxvalue = max(source_key[0], source_key[1])
        source_minvalue = min(source_key[0], source_key[1])
        for target_key in loaddic.keys():
            if source_maxvalue <= max(target_key) + 2 and source_minvalue >= min(target_key) - 2:
                loaddic[target_key].append(source_value)
                break

    return loaddic


def update_catalog(file_name):
    '''更新目录
    参数：doc: 文档对象
    返回值：无
    '''   
    word = None
    doc = None
    try:
        word = win32.gencache.EnsureDispatch('Word.Application')
        #word = win32.gencache.Dispatch('Word.Application')
        script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
        file_path = os.path.join(script_dir, file_name)
        doc = word.Documents.Open(file_path)

        # 关键步骤：触发完整目录更新
        toc = doc.TablesOfContents(1)  # 获取第一个目录对象
        toc.Update()                   # 专用目录更新方法
        toc.Update()                  # 重复更新以确保所有域同步更新

        section = doc.Sections(3)  # 获得目录章节
        for para in section.Range.Paragraphs:
            # para.Style = doc.Styles("目录")
            # # 首行不缩进
            # para.Format.FirstLineIndent = 0
            # 居中对齐
            para.Format.Alignment = constants.wdAlignParagraphCenter
            # 单倍行距
            para.Format.LineSpacingRule = constants.wdLineSpaceSingle
            
            para.Range.Font.Name = "宋体"
            para.Range.Font.Size = 10.5

            para.Format.FirstLineIndent = 0  # 以磅为单位，清除西文首行缩进&#8203;:contentReference[oaicite:1]{index=1}
            para.Format.CharacterUnitFirstLineIndent = 0  # 以字符为单位，清除中文首行缩进&#8203;:contentReference[oaicite:2]{index=2}
            # for run in para.runs:
            #     run.font.name = font_name    # 设置宋体 :contentReference[oaicite:11]{index=11}
            #     run.font.size = Pt(10.5)  # 设置五号约10.5磅 :contentReference[oaicite:12]{index=12}
            if '目    录' in para.Range.Text:
                para.Range.Font.Name = "宋体"
                para.Range.Font.Size = 12  # 4号字体
                para.Range.Font.Bold = True  # 加粗
                para.Format.Alignment = constants.wdAlignParagraphCenter
                para.Format.LineSpacingRule = constants.wdLineSpaceSingle
                para.Format.FirstLineIndent = 0
                para.Format.CharacterUnitFirstLineIndent = 0
        # 补充操作：确保所有域同步更新
        doc.Fields.Update()     
    
    except Exception as e:
        tkinter.messagebox.showerror(title="错误", message=f"修改目录失败{str(e)}")
        gen_path = os.path.join(os.environ['LOCALAPPDATA'], 'Temp', 'gen_py')
        shutil.rmtree(gen_path, ignore_errors=True)

    finally:
        # 保存并关闭文档（打开失败时 doc/word 可能未定义，需判空保护）
        if doc is not None:
            try:
                doc.Save()
                doc.Close()
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def btn_creatreport(winname, btn_creat, test_type, text_preface):
    '''生成报告按钮响应函数
    参数：deepdic: 深度调峰数据字典
          normaldic_deep: 全程部分深调数据字典
          normaldic_low: 全程部分低负荷数据字典
          normaldic_high: 全程部分高负荷数据字典
    返回值：无
    '''
    global data_info, statisic_data, docfilename
    if not data_info or not statisic_data:
        tkinter.messagebox.showerror("错误", "请先导入数据")
        return
    # 显示进度或其他信息
    btn_creat['state'] = 'disabled'
    progress = tkinter.Label(winname, text="报告生成中...", bg='white', fg='black')
    progress.place(relx=0.5, rely=0.9, anchor='center')      
    winname.update()
        
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    # script_dir = os.path.dirname(os.path.abspath(__file__))
    # tkinter.messagebox.showerror(title="错误", message=f"{script_dir}")
    template_path = os.path.join(script_dir, 
                                 "config", "templates", 
                                 "PFRtemplate.docx")
    # tkinter.messagebox.showerror(title="错误", message=f"{template_path}")
    if not os.path.exists(template_path):
        tkinter.messagebox.showerror(title="错误", message=f"PFR模板文件不存在")
        return
    try:
        doc = Document(template_path)
    except IOError as e:
        tkinter.messagebox.showerror(title="错误", message=f"模板文件{str(e)}")
        return
    except Exception as e:
        tkinter.messagebox.showerror(title="错误", message=f"模板文件{str(e)}")
        return
    
    if not hasattr(doc, 'styles') or len(doc.styles) == 0:
        tkinter.messagebox.showerror(title="错误", message="错误：模板文件中没有样式")
        return

    try:
        style_names = [style.name for style in doc.styles]
        # print(style_names,len(style_names))
    except Exception as e:
        tkinter.messagebox.showerror(title="错误", message=f"获取样式失败{str(e)}")
        return
    
    progress.config(text=f"修改页眉... 5%")
    winname.update()
    # 页眉
    for section in doc.sections:
    # 获取页眉
        header = section.header
        for paragraph in header.paragraphs:
            if '{page_header}' in paragraph.text:
                paragraph.text = (
                    f"{unit_info.unit_name}{unit_info.unit_no}号机组{test_type}报告"
                )

    parastyle = []  # aintext" 
    charstyle = []  # "Default Paragraph Font"  
    content = []
    alphno = ['a)', 'b)', 'c)', 'd)', 'e)', 'f)', 'g)', 'h)', 'i)', 'j)', 'k)', 'l)', 'm)', 'n)', 'o)', 'p)', 'q)', 'r)', 's)', 't)', 'u)', 'v)', 'w)', 'x)', 'y)', 'z)']    
    chineseNo = ['一','二','三','四','五','六','七','八','九','十','十一','十二']
    i = 0 
    tablenum = 1
    fignum = 1
    figdic = {} # 插图的排序，采用字典，key为文中图编号，value为data_info中的序号
                #{'A.1': ['图A.1   深度调峰负荷段50%Pe~40%Pe第一周期降负荷试验曲线', 19, 1.01],

    # deep_maxvalue, ndeep_maxvalue, nlow_maxvalue, nhigh_maxvalue = 0, 0, 0, 0
    # deep_minvalue, ndeep_minvalue, nlow_minvalue, nhigh_minvalue = 100, 100, 100, 100
    # 处理statisic_data
    def find_loadpoint(statisic_data):
        loadpoints = sorted(key[1] for key in statisic_data)
        if not loadpoints:
            return None, None, 0, []
        return loadpoints[-1], loadpoints[0], len(loadpoints), loadpoints
    # 负荷区段描述
    max_load, min_load, loadpoint_count, loadpoints = find_loadpoint(statisic_data)
    load_range_text = f"{min_load}%Pe~{max_load}%Pe" if loadpoint_count > 1 else f"{max_load}%"
    # 负荷点描述
    if loadpoint_count > 1:
        load_point_text = "、".join(
            f"{load_point}%Pe" for load_point in loadpoints
        )
    else:
        load_point_text = f"{max_load}%Pe"
    
#    print(load_range_text, load_point_text)
   

    if unit_info.unit_condition:
        unit_conditiontext = "供热工况"
    else:
        unit_conditiontext = "纯凝工况"

    if not unit_info.speed_type:
        speed_typetext = "转差=（实际转速-额定转速）r/min，频差=（实际频率-额定频率）Hz。"
    else:
        speed_typetext = "转差=（额定转速-实际转速）r/min，频差=（额定频率-实际频率）Hz。"


    #print(statisic_data)
    # 首页标题
    titletext = f"{unit_info.unit_name}{unit_info.unit_no}号机组{test_type}报告"
    content.append([titletext, 0])
    parastyle.append("标题 0")
    charstyle.append("标题 0 字符")
    insert_para(doc, '{title_0}', parastyle, charstyle, content)
    content.clear()
    parastyle.clear()
    charstyle.clear()

    # 首页日期
    titledate = unit_info.unit_date.strftime("%Y年%m月")
    content.append([titledate, 0])
    parastyle.append("标题日期")
    charstyle.append("标题日期 字符")
    insert_para(doc, '{title_0date}', parastyle, charstyle, content)
    content.clear()
    parastyle.clear()
    charstyle.clear()

    # 第二页题目
    titletext1 = f"《{titletext}》"
    content.append([titletext1, 0])
    parastyle.append("标题02")
    charstyle.append("标题02 字符")
    insert_para(doc, '{title_02}', parastyle, charstyle, content)
    content.clear()
    parastyle.clear()
    charstyle.clear()

    # 正文题目
    content.append([titletext, 0])
    parastyle.append("标题02")
    charstyle.append("标题02 字符")
    insert_para(doc, '{title_03}', parastyle, charstyle, content)
    content.clear()
    parastyle.clear()
    charstyle.clear()

    # 摘要
    progress.config(text=f"修改摘要... 5%")
    winname.update()
    systime.sleep(2)

    content.clear()
    parastyle.clear()
    charstyle.clear()
    PFRdes.unit_date = unit_info.unit_date.strftime("%Y年%m月%d日")
    PFRdes.unit_name = unit_info.unit_name
    PFRdes.unit_no = unit_info.unit_no
    PFRdes.unit_condition = unit_conditiontext
    PFRdes.load_range_text = load_range_text
    PFRdes.load_point_text = load_point_text
    PFRdes.test_type = test_type
    textvalue = PFRdes.report_des["abstract"]()
    content.append([textvalue, 0]) 
    parastyle.append("Normal")
    charstyle.append("Default Paragraph Font")
    insert_para(doc, '{abstract}', parastyle, charstyle, content)    

    # 前言
    progress.config(text=f"修改前言... 10%")
    winname.update()
    systime.sleep(2)
    # 前言1
    content.clear()
    parastyle.clear()
    charstyle.clear()
    preface_text = text_preface.get("1.0", "end-1c")
    content.append([preface_text, 0])
    parastyle.append("Normal")
    charstyle.append("Default Paragraph Font")
    insert_para(doc, '{preface1}', parastyle, charstyle, content)  
    # 前言2
    content.clear()
    parastyle.clear()
    charstyle.clear()
    PFRdes.unit_name = unit_info.unit_name
    PFRdes.unit_no = unit_info.unit_no
    PFRdes.unit_condition = unit_conditiontext
    PFRdes.load_range_text = load_range_text
    textvalue = PFRdes.report_des["preface2"]()
    content.append([textvalue, 0]) 
    parastyle.append("Normal")
    charstyle.append("Default Paragraph Font")
    insert_para(doc, '{preface2}', parastyle, charstyle, content)  

    # 第三节内容  3 试验内容
    # 3.1内容
    content.clear()
    parastyle.clear()
    charstyle.clear()
    content.append([f'2) {speed_typetext}', 0]) 
    parastyle.append("Normal")
    charstyle.append("Default Paragraph Font")
    insert_para(doc, '{content_312}', parastyle, charstyle, content)  
    # 3.1.4 负荷幅值


    {
    # if deepdic:
    #     deep_maxvalue, deep_minvalue = 0.0, 100.0
    #     for key in deepdic.keys():
    #         # print(key[])
    #         if deep_maxvalue < max(key[0],key[1]):
    #             deep_maxvalue = max(key[0],key[1])
    #         if deep_minvalue > min(key[0],key[1]):
    #             deep_minvalue = min(key[0],key[1])       
    #     content.append([alphno[i] +"深度调峰负荷段："+str(round(deep_minvalue, 1))+"%Pe~"+str(round(deep_maxvalue, 1))+"%Pe。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")
    #     i += 1
    # elif normaldic_deep:
    #     ndeep_maxvalue, ndeep_minvalue = 0.0, 100.0
    #     for key in normaldic_deep.keys():
    #         # print(key[])
    #         if ndeep_maxvalue < max(key[0], key[1]):
    #             ndeep_maxvalue = max(key[0], key[1])
    #         if ndeep_minvalue > min(key[0], key[1]):
    #             ndeep_minvalue = min(key[0], key[1])
    #     content.append([alphno[i] + "深度调峰负荷段："+str(round(ndeep_minvalue, 1))+"%Pe~"+str(round(ndeep_maxvalue, 1))+"%Pe。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")
    #     i += 1
    # if normaldic_low:
    #     nlow_maxvalue, nlow_minvalue = 0.0, 100.0
    #     for key in normaldic_low.keys():
    #         # print(key[])
    #         if nlow_maxvalue < max(key[0], key[1]):
    #             nlow_maxvalue = max(key[0], key[1])
    #         if nlow_minvalue > min(key[0], key[1]):
    #             nlow_minvalue = min(key[0], key[1])       
    #     content.append([alphno[i] + "低负荷段："+str(round(nlow_minvalue, 1))+"%Pe~"+str(round(nlow_maxvalue, 1))+"%Pe。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")
    #     i += 1
    # if normaldic_high:
    #     nhigh_maxvalue, nhigh_minvalue = 0.0, 100.0
    #     for key in normaldic_high.keys():
    #         # print(key[])
    #         if nhigh_maxvalue < max(key[0], key[1]):
    #             nhigh_maxvalue = max(key[0], key[1])
    #         if nhigh_minvalue > min(key[0], key[1]):
    #             nhigh_minvalue = min(key[0], key[1])       
    #     content.append([alphno[i] + "高负荷段："+str(round(nhigh_minvalue, 1))+"%Pe~"+str(round(nhigh_maxvalue, 1))+"%Pe。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")
    #     i += 1 
    # if normaldic_deep:
    #     ndeep_maxvalue, ndeep_minvalue = 0.0, 100.0
    #     for key in normaldic_deep.keys():
    #         # print(key[])
    #         if ndeep_maxvalue < max(key[0], key[1]):
    #             ndeep_maxvalue = max(key[0], key[1])
    #         if ndeep_minvalue > min(key[0], key[1]):
    #             ndeep_minvalue = min(key[0], key[1]) 
    
    # if deepdic:  # 深调部分描述5.3节
    #     # 5.3总述
    #     content.append(["深度调峰负荷段变动负荷性能测试", 0])
    #     parastyle.append("Heading 2")
    #     charstyle.append("标题 2 字符")

    #     content.append([PFRdes.report_des["deepdes"], 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")

    #     content.append([f"本机组在{unit_conditiontext}下采用单向斜坡变动的负荷指令变动模式，在机组深度调峰"+str(round(deep_minvalue, 1))+"%Pe~"+str(round(deep_maxvalue, 1))+"%Pe负荷段进行试验。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")

    #     # 深调区段描述，5.3.*节
    #     # 先遍历相同降（后升）负荷段，在对每个周期进行描述
    #     for key, value in deepdic.items():
    #         if key[2] == 0:
    #             state = "降负荷"
    #         else:
    #             state = "升负荷"
            
    #         content.append(["深度调峰负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe"+state+"试验", 0])
    #         parastyle.append("Heading 3")
    #         charstyle.append("标题 3 字符")
    #         # print(value[0])
    #         # print(data_info[value[0]][1])
    #         textvalue = "试验时间："+data_info[value[0]][1].strftime("%Y年%m月%d日")+"；"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         textvalue = "负荷范围："+str(round(key[0]*0.01*unit_info.unit_cap, 1))+"MW~"+str(round(key[1]*0.01*unit_info.unit_cap, 1))+"MW；"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         textvalue = "负荷变化速率设定："+str(data_info[value[0]][10])+"MW/min。"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")
    #         i = 0
    #         for cyc in value:               
    #             PFRdes.cycno = chineseNo[i]
    #             PFRdes.startload = data_info[cyc][3]
    #             PFRdes.endcmd = data_info[cyc][8]
    #             PFRdes.setrate = data_info[cyc][10]
    #             PFRdes.starttime = data_info[cyc][1].strftime("%Y年%m月%d日%H时%M分%S秒")
    #             PFRdes.endtime = data_info[cyc][7].strftime("%Y年%m月%d日%H时%M分%S秒")
    #             PFRdes.overtime = data_info[cyc][7].strftime("%H时%M分")
    #             PFRdes.tablenum = "6-"+str(tablenum)
    #             PFRdes.fignum = fignum  # data_info[cyc][19]
    #             textvalue = PFRdes.report_des["cycdes"]()
    #             content.append([textvalue, 0])
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")
    #             # 插图用
    #             figkey = f"A.{fignum}"
    #             figvalue = [f"图A.{fignum}   深度调峰负荷段{str(round(key[0], 1))}%Pe~{str(round(key[1], 1))}%Pe第{chineseNo[i]}周期{state}试验曲线",
    #                         data_info[cyc][19],
    #                         cyc]
    #             figdic[figkey] = figvalue
    #             fignum += 1
    #             i += 1
    #             tablenum += 1
                
    #     # insert_para(doc, '{content_53}', parastyle, charstyle, content)

    # tablenum = 1
    # ordered_normal_groups = []  # 全负荷段各组：按用户调整后的周期顺序(report_cycle_order)排序，正文与第七节表格共用
    # if normaldic_deep or normaldic_low or normaldic_high: # 全负荷部分描述5.4节
    #     cycle_order_index = {
    #         float(cycle): index for index, cycle in enumerate(report_cycle_order)
    #     }
    #     for segment_name, segment_groups, annex_number in (
    #         ("深度调峰", normaldic_deep, "2"),
    #         ("低", normaldic_low, "1"),
    #         ("高", normaldic_high, "1"),
    #     ):
    #         for key, values in segment_groups.items():
    #             first_cycle_index = min(
    #                 cycle_order_index.get(float(cycle), 10**9)
    #                 for cycle in values
    #             )
    #             ordered_normal_groups.append(
    #                 (first_cycle_index, segment_name, annex_number, key, values)
    #             )
    #     ordered_normal_groups.sort(key=lambda item: item[0])
    #     # 全负荷段表格所在章节号：有深调数据时为第7节，否则为第6节
    #     full_table_section = 7 if deepdic else 6
    #     content.append(["全负荷段变动负荷性能测试", 0])
    #     parastyle.append("Heading 2")
    #     charstyle.append("标题 2 字符")

    #     content.append([PFRdes.report_des["fulldes"], 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")

    #     fullmin = min(ndeep_minvalue, nlow_minvalue, nhigh_minvalue)
    #     fullmax = max(ndeep_maxvalue, nlow_maxvalue, nhigh_maxvalue)
    #     # if normaldic_low:
    #     #     fullmin = min(ndeep_minvalue, nlow_minvalue, nhigh_minvalue)
    #     # else:
    #     #     fullmin = min(nlow_minvalue, nhigh_minvalue)

    #     # if nlow_maxvalue:
    #     #     fullmax = max(ndeep_maxvalue, nlow_maxvalue, nhigh_maxvalue)
    #     # else:
    #     #     fullmax = nhigh_maxvalue
        
    #     content.append([f"本机组在{unit_conditiontext}下采用单向斜坡变动的负荷指令变动模式，在机组全负荷"+str(round(fullmin, 1))+"%Pe~"+str(round(fullmax, 1))+"%Pe段进行试验。", 0])
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")

    #     # 全负荷部分描述5.4.*节（与第七节表格同序，随用户调整后的周期顺序生成）
    #     for _, segment_name, annex_number, key, value in ordered_normal_groups:
    #         segment_title = segment_name + "负荷段"
    #         if key[2] == 0:
    #             state = "降负荷"
    #         else:
    #             state = "升负荷"
    #         content.append([segment_title+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe"+state+"试验", 0])
    #         parastyle.append("Heading 3")
    #         charstyle.append("标题 3 字符")
    #         textvalue = "试验时间："+data_info[value[0]][1].strftime("%Y年%m月%d日")+"；"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         textvalue = "负荷范围："+str(round(key[0]*0.01*unit_info.unit_cap, 1))+"MW~"+str(round(key[1]*0.01*unit_info.unit_cap, 1))+"MW；"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         textvalue = "负荷变化速率设定："+str(data_info[value[0]][10])+"MW/min。"
    #         content.append([textvalue, 0])
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")
    #         i = 0
    #         for cyc in value:
    #             PFRdes.cycno = chineseNo[i]
    #             PFRdes.startload = data_info[cyc][3]
    #             PFRdes.endcmd = data_info[cyc][8]
    #             PFRdes.setrate = data_info[cyc][10]
    #             PFRdes.starttime = data_info[cyc][1].strftime("%Y年%m月%d日%H时%M分%S秒")
    #             PFRdes.endtime = data_info[cyc][7].strftime("%Y年%m月%d日%H时%M分%S秒")
    #             PFRdes.overtime = data_info[cyc][7].strftime("%H时%M分")
    #             PFRdes.tablenum = str(full_table_section)+"-"+str(tablenum)
    #             PFRdes.fignum = fignum  # data_info[cyc][19]
    #             textvalue = PFRdes.report_des["cycdes"]()
    #             content.append([textvalue, 0])
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")
    #             # 插图用
    #             figkey = f"A.{fignum}"
    #             figvalue = [f"图A.{fignum}   {segment_title}{str(int(key[0]))}%Pe~{str(int(key[1]))}%Pe{state}试验曲线",
    #                     data_info[cyc][19],
    #                     cyc]
    #             figdic[figkey] = figvalue
    #             fignum += 1
    #             i += 1
    #             tablenum += 1
    # insert_para(doc, '{content_5}', parastyle, charstyle, content)  # 第五插入
    
    # progress.config(text=f"修改第六节... 10%")
    # winname.update()
    # # systime.sleep(2)
    # # 第六内容
    # seccount = 5  # 第六、七节共用，若没有深调段，就全负荷变为6
    # # 第六节数据分析
    # content.clear()
    # parastyle.clear()
    # charstyle.clear()
    # tableinsertdic = {}  # 待插入表格字典
    # tableno = 1  # 表格计数
    # if deepdic:
    #     seccount += 1
    #     content.append(["深度调峰负荷段试验主要数据及过程分析", 0]) # 6
    #     parastyle.append("Heading 1")
    #     charstyle.append("标题 1 字符")
    #     for key, values in deepdic.items():
    #         systime.sleep(0.1)
    #         if key[2] == 0:
    #             state = "降负荷"
    #         else:
    #             state = "升负荷"
    #         content.append(["深度调峰负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据及分析", 0]) # 6.1
    #         parastyle.append("Heading 2")
    #         charstyle.append("标题 2 字符")
    #         content.append(["深度调峰负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据", 0]) # 6.1.1
    #         parastyle.append("Heading 3")
    #         charstyle.append("标题 3 字符")
    #         groupno = 1
    #         minrate, respmaxtime, dynamicdev, staticdev = 100, 0, 0, 0
    #         for value in values:
    #             if len(values) > 1:
    #                 textvalue = "表"+str(seccount)+"-"+str(tableno)+"  深度调峰负荷段"+str(int(key[0]))+"%Pe~"+str(int(key[1]))+"%Pe第"+chineseNo[groupno-1]+"周期"+state+"试验主要数据记录表"
    #             elif len(values) == 1:
    #                 textvalue = "表"+str(seccount)+"-"+str(tableno)+"  深度调峰负荷段"+str(int(key[0]))+"%Pe~"+str(int(key[1]))+"%Pe"+state+"试验主要数据记录表"
    #             content.append([textvalue, 0]) # 表头
    #             parastyle.append("标题 Table")
    #             charstyle.append("标题 Table 字符")
    #             # 此处插入表格标记
    #             tableinsertlag = "{"+"table"+str(seccount)+"-"+str(tableno)+"}"
    #             content.append([tableinsertlag, 0]) 
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")

    #             tableinsertdic[tableinsertlag] = [value]
                
    #             minrate = min(minrate, round(data_info[value][13]/(0.01*unit_info.unit_cap), 2))  # 变负荷速率最小值
    #             respmaxtime = max(respmaxtime, data_info[value][12])  # 变负荷响应时间最大值
    #             dynamicdev = max(dynamicdev, data_info[value][15])  # 变负荷动态过调量最大值
    #             staticdev = max(staticdev, data_info[value][17])  # 变负荷稳态偏差最大值
    #             groupno += 1
    #             tableno += 1
    #         # 周期统计结论
    #         standardlist = group_to_standard(values,[0,0],0) # 深调段标准
    #         content.append(["深度调峰负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据分析", 0]) # 6.1.2
    #         parastyle.append("Heading 3")
    #         charstyle.append("标题 3 字符")
 
    #         PFRdes.minrate = minrate
    #         PFRdes.respmaxtime = respmaxtime
    #         PFRdes.dynamicdev = dynamicdev
    #         PFRdes.staticdev = staticdev
    #         PFRdes.annexnum = "2"
    #         if minrate < standardlist[0]:  # 速率判断
    #             error = 1
    #             PFRdes.conjudge = "不满足"
    #         else:
    #             error = 0
    #             PFRdes.conjudge = "满足"
    #         textvalue = PFRdes.report_des["cyccona"]()
    #         content.append([textvalue, error]) # 6.1.2.1
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         if respmaxtime > standardlist[1]:  # 响应时间判断
    #             error = 1
    #             PFRdes.conjudge = "不满足"
    #         else:
    #             error = 0
    #             PFRdes.conjudge = "满足"
    #         textvalue = PFRdes.report_des["cycconb"]()
    #         content.append([textvalue, error]) # 6.1.2.2
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         if dynamicdev > standardlist[2]:  # 动态过调量判断
    #             error = 1
    #             PFRdes.conjudge = "不满足"
    #         else:
    #             error = 0
    #             PFRdes.conjudge = "满足"
    #         textvalue = PFRdes.report_des["cycconc"]()
    #         content.append([textvalue, error]) # 6.1.2.3
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    #         if staticdev > standardlist[3]:  # 稳态偏差判断
    #             error = 1
    #             PFRdes.conjudge = "不满足"
    #         else:
    #             error = 0
    #             PFRdes.conjudge = "满足"
    #         textvalue = PFRdes.report_des["cyccond"]()
    #         content.append([textvalue, error]) # 6.1.2.4
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")
    # insert_para(doc, '{content_6}', parastyle, charstyle, content)  # 第六节插入

    # progress.config(text=f"修改第七节... 20%")
    # winname.update()
    # # systime.sleep(2)
    # #  第七节内容
    # content.clear()
    # parastyle.clear()
    # charstyle.clear()
    # tableno = 1  # 表格计数
    # if normaldic_deep or normaldic_low or normaldic_high:
    #     content.append(["全负荷段试验主要数据及过程分析", 0]) # 7
    #     parastyle.append("Heading 1")
    #     charstyle.append("标题 1 字符")
    #     seccount += 1
    #     # ordered_normal_groups 已在5.4节正文生成时按用户调整后的周期顺序构建并排序，
    #     # 此处直接复用，保证表格编号与正文"表x-x"引用一一对应

    #     for _, segment_name, annex_number, key, values in ordered_normal_groups:
    #             systime.sleep(0.1)
    #             if key[2] == 0:
    #                 state = "降负荷"
    #             else:
    #                 state = "升负荷"
    #             content.append([segment_name+"负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据及分析", 0]) # 7.1
    #             parastyle.append("Heading 2")
    #             charstyle.append("标题 2 字符")
    #             content.append([segment_name+"负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据", 0]) # 7.1.1
    #             parastyle.append("Heading 3")
    #             charstyle.append("标题 3 字符")

    #             groupno = 1
    #             minrate, respmaxtime, dynamicdev, staticdev = 100, 0, 0, 0
    #             for value in values:
    #                 if len(values) > 1:
    #                     textvalue = "表"+str(seccount)+"-"+str(tableno)+"  "+segment_name+"负荷段"+str(int(key[0]))+"%Pe~"+str(int(key[1]))+"%Pe第"+chineseNo[groupno-1]+"周期"+state+"试验主要数据记录表"
    #                 elif len(values) == 1:
    #                     textvalue = "表"+str(seccount)+"-"+str(tableno)+"  "+segment_name+"负荷段"+str(int(key[0]))+"%Pe~"+str(int(key[1]))+"%Pe"+state+"试验主要数据记录表"
    #                 content.append([textvalue, 0]) # 表头
    #                 parastyle.append("标题 Table")
    #                 charstyle.append("标题 Table 字符")
    #                 # 此处插入表格标记
    #                 tableinsertlag = "{"+"table"+str(seccount)+"-"+str(tableno)+"}"
    #                 content.append([tableinsertlag, 0]) 
    #                 parastyle.append("Normal")
    #                 charstyle.append("Default Paragraph Font")

    #                 tableinsertdic[tableinsertlag] = [value]
                    
    #                 minrate = min(minrate, round(data_info[value][13]/(0.01*unit_info.unit_cap), 2))  # 变负荷速率最小值
    #                 respmaxtime = max(respmaxtime, data_info[value][12])  # 变负荷响应时间最大值
    #                 dynamicdev = max(dynamicdev, data_info[value][15])  # 变负荷动态过调量最大值
    #                 staticdev = max(staticdev, data_info[value][17])  # 变负荷稳态偏差最大值
    #                 groupno += 1
    #                 tableno += 1
    #             # 周期统计结论
    #             standardlist = group_to_standard(values,[0,0],0) # 深调段标准
    #             content.append([segment_name+"负荷段"+str(round(key[0], 1))+"%Pe~"+str(round(key[1], 1))+"%Pe单向斜坡"+state+"试验数据分析", 0]) # 6.1.2
    #             parastyle.append("Heading 3")
    #             charstyle.append("标题 3 字符")
    
    #             PFRdes.minrate = minrate
    #             PFRdes.respmaxtime = respmaxtime
    #             PFRdes.dynamicdev = dynamicdev
    #             PFRdes.staticdev = staticdev
    #             PFRdes.annexnum = annex_number
    #             if minrate < standardlist[0]:  # 速率判断
    #                 error = 1
    #                 PFRdes.conjudge = "不满足"
    #             else:
    #                 error = 0
    #                 PFRdes.conjudge = "满足"
    #             textvalue = PFRdes.report_des["cyccona"]()
    #             content.append([textvalue, error]) # 7.1.2.1
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")

    #             if respmaxtime > standardlist[1]:  # 响应时间判断
    #                 error = 1
    #                 PFRdes.conjudge = "不满足"
    #             else:
    #                 error = 0
    #                 PFRdes.conjudge = "满足"
    #             textvalue = PFRdes.report_des["cycconb"]()
    #             content.append([textvalue, error]) # 6.1.2.2
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")

    #             if dynamicdev > standardlist[2]:  # 动态过调量判断
    #                 error = 1
    #                 PFRdes.conjudge = "不满足"
    #             else:
    #                 error = 0
    #                 PFRdes.conjudge = "满足"
    #             textvalue = PFRdes.report_des["cycconc"]()
    #             content.append([textvalue, error]) # 6.1.2.3
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")

    #             if staticdev > standardlist[3]:  # 稳态偏差判断
    #                 error = 1
    #                 PFRdes.conjudge = "不满足"
    #             else:
    #                 error = 0
    #                 PFRdes.conjudge = "满足"
    #             textvalue = PFRdes.report_des["cyccond"]()
    #             content.append([textvalue, error]) # 6.1.2.4
    #             parastyle.append("Normal")
    #             charstyle.append("Default Paragraph Font")
            
    # insert_para(doc, '{content_7}', parastyle, charstyle, content)  # 第七节插入

    # #  插入第六、七节表格
    # insert_table(doc, tableinsertdic)
    # progress.config(text=f"修改第八节... 30%")
    # winname.update()
    # # systime.sleep(2)
    # #  第八节结论
    # content.clear()
    # parastyle.clear()
    # charstyle.clear()
    # # print(deepdic)
    # no =0 # 序号
    #     # a)结论
    # maxload1 = max(deep_maxvalue, ndeep_maxvalue, nlow_maxvalue, nhigh_maxvalue)
    # minload1 = min(deep_minvalue, ndeep_minvalue, nlow_minvalue, nhigh_minvalue)
    # textvalue = (f"{alphno[no]} {unit_info.unit_name}{unit_info.unit_no}号机组{unit_conditiontext}PFR最低负荷{round(minload1/100*unit_info.unit_cap,2)}MW，"
    #              f"PFR负荷调节范围为：{round(minload1/100*unit_info.unit_cap,2)}MW~{round(maxload1/100*unit_info.unit_cap,2)}MW。")
    # content.append([textvalue, 0]) 
    # parastyle.append("Normal")
    # charstyle.append("Default Paragraph Font")

    # # b)深调部分
    # if deepdic:    
    #     # print(deepdic)  
    #     con_deepdic = conclusiondic(deepdic)
    #     for key, value in con_deepdic.items(): # 每个字典con_deepdic对应一个结论
    #         # print(con_deepdic)
    #         # 本负荷段没有数据
    #         color = 0
    #         if len(value) == 0:
    #             continue
    #         elif len(value)%2 != 0: # 升降次数不同
    #             tkinter.messagebox.showerror(title="错误", message=f"深调部分负荷段{key}升降次数不同")
    #             color = 1
    #         minrate = 100  # 变负荷速率最小值
    #         respmaxtime = 0  # 变负荷响应时间最大值
    #         dynamicdev = 0  # 变负荷动态过调量最大值
    #         staticdev = 0  # 变负荷稳态偏差最大值
    #         if len(value[0]) == 1:
    #             frequency = f""
    #         else:
    #             frequency = f"{chineseNo[len(value[0])-1]}个周期" # 变化次数frequency = f"{chineseNo[len(value[0])]}个周期" # 变化次数
    #         maxload = 0
    #         minload = 100
    #         # Lifting = '' # 升降
    #         # 所有周期提取出来成为一个list
    #         flattlists = [num for sublist in value for num in sublist]
    #         for i in range(len(flattlists)):
    #             if maxload < max(data_info[flattlists[i]][18]):
    #                 maxload = max(data_info[flattlists[i]][18])
    #             if minload > min(data_info[flattlists[i]][18]):
    #                 minload = min(data_info[flattlists[i]][18])
    #             if minrate > data_info[flattlists[i]][13]:
    #                 minrate = data_info[flattlists[i]][13]            
    #             if respmaxtime < data_info[flattlists[i]][12]:
    #                 respmaxtime = data_info[flattlists[i]][12]
    #             if dynamicdev < data_info[flattlists[i]][15]:
    #                 dynamicdev = data_info[flattlists[i]][15]
    #             if staticdev < data_info[flattlists[i]][17]:
    #                 staticdev = data_info[flattlists[i]][17]
    #         standardlist = group_to_standard(flattlists,[0,0],0) 
    #         # print(minrate,standardlist[0]) 
    #         if minrate/unit_info.unit_cap*100 < standardlist[0] or  respmaxtime > standardlist[1] \
    #         or dynamicdev > standardlist[2] or staticdev > standardlist[3]:
    #             color = 1
    #         conresult = "满足" if color == 0 else "不满足"
    #         no += 1
    #         textvalue = (f"{alphno[no]} 深度调峰{minload}%Pe({round(minload/100*unit_info.unit_cap,2)}MW)-{maxload}%Pe({round(maxload/100*unit_info.unit_cap,2)}MW)"
    #                      f"负荷段{frequency}升、降负荷试验中，负荷平均变化速率最小为{round(minrate/unit_info.unit_cap*100,2)}%Pe/min，响应时间最大为{respmaxtime}s，"
    #                      f"动态过调量最大为{dynamicdev}%Pe，稳态偏差最大为{staticdev}%Pe。指标{conresult}附录B.2中{standardlist[4]}的机组要求。"
    #                      f"指标负荷平均变化速率≥{standardlist[0]}%Pe/min、负荷响应时间≤{standardlist[1]}s、负荷动态过调量≤{standardlist[2]}%Pe、"
    #                      f"负荷稳态偏差≤{standardlist[3]}%Pe的要求。")
    #         content.append([textvalue, color]) 
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")
    # # c) 全程部分
    # if normaldic_deep:
    #     con_nordeepdic = conclusiondic(normaldic_deep)
    #     for key,value in con_nordeepdic.items(): # 每个字典con_deepdic对应一个结论
    #         # print(con_deepdic)
    #         # 本负荷段没有数据
    #         color = 0
    #         if len(value) == 0:
    #             continue
    #         elif len(value)%2 != 0: # 升降次数不同
    #             tkinter.messagebox.showerror(title="错误", message=f"深调部分负荷段{key}升降次数不同")
    #             color = 1
    #         minrate = 100  # 变负荷速率最小值
    #         respmaxtime = 0  # 变负荷响应时间最大值
    #         dynamicdev = 0  # 变负荷动态过调量最大值
    #         staticdev = 0  # 变负荷稳态偏差最大值
    #         if len(value[0]) == 1:
    #             frequency = f""
    #         else:
    #             frequency = f"{chineseNo[len(value[0])-1]}个周期" # 变化次数
    #         maxload = 0
    #         minload = 100
    #         # Lifting = '' # 升降
    #         # 所有周期提取出来成为一个list
    #         flattlists = [num for sublist in value for num in sublist]
    #         for i in range(len(flattlists)):
    #             if maxload < max(data_info[flattlists[i]][18]):
    #                 maxload = max(data_info[flattlists[i]][18])
    #             if minload > min(data_info[flattlists[i]][18]):
    #                 minload = min(data_info[flattlists[i]][18])
    #             if minrate > data_info[flattlists[i]][13]:
    #                 minrate = data_info[flattlists[i]][13]            
    #             if respmaxtime < data_info[flattlists[i]][12]:
    #                 respmaxtime = data_info[flattlists[i]][12]
    #             if dynamicdev < data_info[flattlists[i]][15]:
    #                 dynamicdev = data_info[flattlists[i]][15]
    #             if staticdev < data_info[flattlists[i]][17]:
    #                 staticdev = data_info[flattlists[i]][17]
    #         standardlist = group_to_standard(flattlists,[0,0],0) 
    #         # print(minrate,standardlist[0]) 
    #         if minrate/unit_info.unit_cap*100 < standardlist[0] or  respmaxtime > standardlist[1] \
    #         or dynamicdev > standardlist[2] or staticdev > standardlist[3]:
    #             color = 1
    #         conresult = "满足" if color == 0 else "不满足"
    #         no += 1
    #         textvalue = (f"{alphno[no]} 独立全行程{minload}%Pe({round(minload/100*unit_info.unit_cap,2)}MW)-{maxload}%Pe({round(maxload/100*unit_info.unit_cap,2)}MW)"
    #                      f"负荷段{frequency}升、降负荷试验中，负荷平均变化速率最小为{round(minrate/unit_info.unit_cap*100,2)}%Pe/min，响应时间最大为{respmaxtime}s，"
    #                      f"动态过调量最大为{dynamicdev}%Pe，稳态偏差最大为{staticdev}%Pe。指标{conresult}附录B.2中{standardlist[4]}的机组要求。"
    #                      f"指标负荷平均变化速率≥{standardlist[0]}%Pe/min、负荷响应时间≤{standardlist[1]}s、负荷动态过调量≤{standardlist[2]}%Pe、"
    #                      f"负荷稳态偏差≤{standardlist[3]}%Pe的要求。")
    #         content.append([textvalue, color]) 
    #         parastyle.append("Normal")
    #         charstyle.append("Default Paragraph Font")

    # # d) 全程部分，50%以上合并
    # merged_dict = {**normaldic_low, **normaldic_high}

    # con_merdic = conclusiondic(merged_dict)
    # for key,value in con_merdic.items(): # 每个字典con_deepdic对应一个结论
    #     # print(con_deepdic)
    #     # 本负荷段没有数据
    #     color = 0
    #     if len(value) == 0:
    #         continue
    #     elif len(value)%2 != 0: # 升降次数不同
    #         tkinter.messagebox.showerror(title="错误", message=f"深调部分负荷段{key}升降次数不同")
    #         color = 1
    #     minrate = 100  # 变负荷速率最小值
    #     respmaxtime = 0  # 变负荷响应时间最大值
    #     dynamicdev = 0  # 变负荷动态过调量最大值
    #     staticdev = 0  # 变负荷稳态偏差最大值
    #     if len(value[0]) == 1:
    #         frequency = f""
    #     else:
    #         frequency = f"{chineseNo[len(value[0])-1]}个周期" # 变化次数
    #     maxload = 0
    #     minload = 100
    #     # Lifting = '' # 升降
    #     # 所有周期提取出来成为一个list
    #     flattlists = [num for sublist in value for num in sublist]
    #     for i in range(len(flattlists)):
    #         if maxload < max(data_info[flattlists[i]][18]):
    #             maxload = max(data_info[flattlists[i]][18])
    #         if minload > min(data_info[flattlists[i]][18]):
    #             minload = min(data_info[flattlists[i]][18])
    #         if minrate > data_info[flattlists[i]][13]:
    #             minrate = data_info[flattlists[i]][13]            
    #         if respmaxtime < data_info[flattlists[i]][12]:
    #             respmaxtime = data_info[flattlists[i]][12]
    #         if dynamicdev < data_info[flattlists[i]][15]:
    #             dynamicdev = data_info[flattlists[i]][15]
    #         if staticdev < data_info[flattlists[i]][17]:
    #             staticdev = data_info[flattlists[i]][17]
    #     standardlist = group_to_standard(flattlists,[0,0],0) 
    #     # print(minrate,standardlist[0]) 
    #     if minrate/unit_info.unit_cap*100 < standardlist[0] or  respmaxtime > standardlist[1] \
    #     or dynamicdev > standardlist[2] or staticdev > standardlist[3]:
    #         color = 1
    #     conresult = "满足" if color == 0 else "不满足"
    #     no += 1
    #     textvalue = (f"{alphno[no]} 独立全行程{minload}%Pe({round(minload/100*unit_info.unit_cap,2)}MW)-{maxload}%Pe({round(maxload/100*unit_info.unit_cap,2)}MW)"
    #                     f"负荷段{frequency}升、降负荷试验中，负荷平均变化速率最小为{round(minrate/unit_info.unit_cap*100,2)}%Pe/min，响应时间最大为{respmaxtime}s，"
    #                     f"动态过调量最大为{dynamicdev}%Pe，稳态偏差最大为{staticdev}%Pe。指标{conresult}附录B.1中{standardlist[4]}的机组要求。"
    #                     f"指标负荷平均变化速率≥{standardlist[0]}%Pe/min、负荷响应时间≤{standardlist[1]}s、负荷动态过调量≤{standardlist[2]}%Pe、"
    #                     f"负荷稳态偏差≤{standardlist[3]}%Pe的要求。")
    #     content.append([textvalue, color]) 
    #     parastyle.append("Normal")
    #     charstyle.append("Default Paragraph Font")
   
    # # 最终结论：根据各周期合格标志（速率/响应时间/动态偏差/静态偏差）判定
    # all_nook = any(
    #     data_info[cyc][20] or data_info[cyc][21]
    #     or data_info[cyc][22] or data_info[cyc][23]
    #     for cyc in data_info
    # )
    # if all_nook:
    #     textvalue = (f"{unit_info.unit_name}{unit_info.unit_no}号机组{unit_conditiontext}{round(minload1,2)}%Pe~{round(maxload1,2)}%Pe"
    #                  f"深度调峰PFR试验中部分指标未达到标准要求，建议对相关控制系统进行优化调整后复测。")
    #     content.append([textvalue, 1])
    # else:
    #     textvalue = (f"{unit_info.unit_name}{unit_info.unit_no}号机组{unit_conditiontext}{round(minload1,2)}%Pe~{round(maxload1,2)}%Pe"
    #                  f"深度调峰PFR功能完善，负荷响应能力和负荷连续变化适应能力满足电网PFR运行管理要求。")
    #     content.append([textvalue, 0])
    # parastyle.append("Normal")
    # charstyle.append("Default Paragraph Font")
    # insert_para(doc, '{content_8}', parastyle, charstyle, content) 
    # # print(tableinsertdic)
    # # print(figdic)
    # progress.config(text=f"修改摘要... 40%")
    # winname.update()
    # systime.sleep(2)
    # 摘要
    }
    

    {
    # progress.config(text=f"修改前言... 50%")
    # winname.update()
    # # systime.sleep(2)
    # # 前言
    # content.clear()
    # parastyle.clear()
    # charstyle.clear()
    # preface_des = text_preface.get("1.0", "end-1c").strip()
    # if not preface_des:
    #     messagebox.showwarning("警告", "请输入设备描述内容，或后续补充到报告中！")
    #     preface_des = f"补充设备描述内容"
    #     content.append([preface_des, 1]) 
    # else:
    #     content.append([preface_des, 0])
    # parastyle.append("Normal")
    # charstyle.append("Default Paragraph Font")

    # progress.config(text=f"修改前言二... 60%")
    # winname.update()
    # # 前言第二部分
    # match unit_info.unit_type:
    #     case 0:
    #         unit_typedes = "直吹式制粉系统"
    #     case 1:
    #         unit_typedes = "中储式制粉系统"
    #     case 2:
    #         unit_typedes = "循环流化床"
    #     case 3:
    #         unit_typedes = "燃机"
    #     case _:
    #         unit_typedes = "未知类型"
    # PFRdes.unit_typedes = unit_typedes
    # PFRdes.unit_name = unit_info.unit_name
    # PFRdes.unit_no = unit_info.unit_no
    # PFRdes.unit_condition = unit_conditiontext
    # PFRdes.min_load = minload1
    # PFRdes.max_load = maxload1
    
    # textvalue = PFRdes.report_des["preface"]()
    # content.append([textvalue, 0])
    # parastyle.append("Normal")
    # charstyle.append("Default Paragraph Font")
    
    # insert_para(doc, '{preface}', parastyle, charstyle, content)
    
    # progress.config(text=f"插入图片... 70%")
    # winname.update()
    # # systime.sleep(2)
    # #  插入图
    # content.clear()
    # parastyle.clear()
    # charstyle.clear()
    # figlist = []
    # for key in figdic.keys():
    #     # 图占位符
    #     placeholder = "{fig"+f"{figdic[key][1]}"+"}"
    #     figlist.append([placeholder,figdic[key][1]])        
    #     content.append([placeholder, 1])
    #     parastyle.append("图片")
    #     charstyle.append("图片 字符")
    #     content.append([figdic[key][0], 0])
    #     parastyle.append("图片")
    #     charstyle.append("图片 字符")
    # insert_para(doc, '{fig}', parastyle, charstyle, content) 
    # # print(figlist)
    # insert_fig(doc, figlist)
    }
    # 保存文件
    progress.config(text=f"保存文件... 80%")
    winname.update()
    filetypes = [('Word文档', '*.docx'), ('所有文件', '*.*')]
    docfilename = f"{unit_info.unit_name}{unit_info.unit_no}号机组{test_type}报告_{unit_info.unit_date.strftime('%Y%m%d')}.docx"
    relist = output_file(doc, docfilename, filetypes, ".docx", "报告") 
    if relist[0]:
        progress.config(text=f"生成目录... 90%")
        winname.update()
        systime.sleep(1)
        if relist[0] == 2:
            docfilename = relist[1]
        update_catalog(docfilename)
#        open_report_in_word(docfilename)
        progress.config(text=f"完成报告生成... 100%")
        winname.update()
    
    progress.config(text=f"请检查报告内容，如有需要请重新生成报告。")
    winname.update()
    systime.sleep(2)
    if progress:
        progress.destroy()
    btn_creat['state'] = 'normal'

def btn_creatreport_safe(winname, btn_creat, test_type, text_preface):
    """生成报告的统一入口，确保异常可见且按钮状态可以恢复。"""
    try:
        btn_creatreport(
            winname, btn_creat, test_type, text_preface
        )
    except Exception as error:
        messagebox.showerror("报告生成失败", str(error))
    finally:
        btn_creat['state'] = 'normal'



def _sync_selected_report_order_from_tree(tree):
    """按报告窗口的拖拽顺序重建 data_info，并重新计算统计数据。"""
    global data_info
    if not hasattr(tree, "_report_paths"):
        return

    reordered = {}
    selected_load_keys = set()
    for load_item in tree.get_children():
        load_path = tree._report_paths.get(load_item)
        if not load_path or load_path[0] != "load":
            continue
        load_key = load_path[1]
        selected_load_keys.add(load_key)

        reordered_speeds = {}
        selected_speed_keys = set()
        for speed_item in tree.get_children(load_item):
            speed_path = tree._report_paths.get(speed_item)
            if not speed_path or speed_path[0] != "speed":
                continue
            speed_key = speed_path[2]
            selected_speed_keys.add((load_key, speed_key))

            reordered_times = {}
            selected_time_keys = set()
            for time_item in tree.get_children(speed_item):
                time_path = tree._report_paths.get(time_item)
                if not time_path or time_path[0] != "time":
                    continue
                time_key = time_path[3]
                selected_time_keys.add(time_key)
                value = data_info.get(load_key, {}).get(speed_key, {}).get(time_key)
                if value is not None:
                    reordered_times[time_key] = value

            for time_key, value in data_info.get(load_key, {}).get(speed_key, {}).items():
                if time_key not in selected_time_keys:
                    reordered_times[time_key] = value

            if reordered_times:
                reordered_speeds[speed_key] = reordered_times

        for speed_key, tests in data_info.get(load_key, {}).items():
            if (load_key, speed_key) not in selected_speed_keys:
                reordered_speeds[speed_key] = tests

        if reordered_speeds:
            reordered[load_key] = reordered_speeds

    for load_key, speed_groups in data_info.items():
        if load_key not in selected_load_keys:
            reordered[load_key] = speed_groups

    if reordered:
        data_info = reordered
        statis()


def rebuild_report_tree(tree):
    '''按主界面层级重建报告窗口中的选中数据树。'''
    if tree is None:
        return
    tree.delete(*tree.get_children())
    if not hasattr(tree, "_report_paths"):
        tree._report_paths = {}
    else:
        tree._report_paths = {}

    for load_key, speed_groups in data_info.items():
        if not any(
            len(value[4]) > 7 and value[4][7]
            for tests in speed_groups.values()
            for value in tests.values()
        ):
            continue
        load_item = tree.insert(
            "", "end",
            text=f'负荷点:{load_key[0]}MW({load_key[1]}%)',
            open=True,
        )
        tree._report_paths[load_item] = ("load", load_key)
        for speed_key, tests in speed_groups.items():
            if not any(
                len(value[4]) > 7 and value[4][7]
                for value in tests.values()
            ):
                continue
            speed_item = tree.insert(
                load_item, "end",
                text=f'实际转速:{speed_key[0]}rpm',
                open=True,
            )
            tree._report_paths[speed_item] = ("speed", load_key, speed_key)
            for time_key, value in tests.items():
                flags = value[4]
                if len(flags) <= 7 or not flags[7]:
                    continue
                before, after, measurements, results, _, extra = value
                test_time = time_key[0] if isinstance(time_key, (list, tuple)) else time_key
                if isinstance(test_time, datetime):
                    test_time = test_time.strftime('%Y-%m-%d %H:%M:%S')
                datavalue = (
                    results[0], results[1], results[2], results[3],
                    results[4], results[5], results[6], "",
                    int(bool(flags[7])), int(bool(flags[8])) if len(flags) > 8 else 0,
                    f'指令: {before[0]} MW; 负荷: {before[1]} MW',
                    f'指令: {after[0]} MW; 负荷: {after[1]} MW',
                    f'15s负荷: {measurements[0]} MW; 30s负荷: {measurements[1]} MW',
                    f'图号: {extra[0]}; 备注: {extra[1]}',
                )
                record_item = tree.insert(
                    speed_item, "end", text=str(test_time),
                    values=datavalue, tags=('selected_record',),
                )
                tree._report_paths[record_item] = (
                    "time", load_key, speed_key, time_key
                )


def btn_modifycyc(tree=None):
    '''修改报告试验周期排序和数量，真实落地到 data_info 和分类树。'''
    if tree is None:
        messagebox.showwarning("提示", "未绑定数据分类树，无法更新顺序。")
        return

    _sync_selected_report_order_from_tree(tree)
    rebuild_report_tree(tree)
    #messagebox.showinfo("提示", "已更新数据顺序并重新读取分类显示。")


def data_classify():
    '''对data_info进行分类，生成字典
    计算过程:
    1.从全局数据data_info中，按照key的整数分组形成字典：{1: [1.01, 1.02, ...], 2: [2.01, 2.02, ...], ...}
       并按照key排序, 形成列表：[[1.01, 1.02, ...], [2.01, 2.02, ...], ...]
    2.对列表中每个子分组，计算最大和最小负载，形成字典：{(max_load, min_load): [[1.01, 1.02, ...], [2.01, 2.02, ...], ...]}
       并按照负荷区段中的最高负荷升序排序，形成列表：sorted_groups并转换为字典sorted_dic{(50.0, 20.0): [[1.01, 1.02, ], [2.01, ], ...], (100.0, 20.0): [[4.01,...]]}
    3.根据负荷区段最高负荷，进行分拆，低于50%的划分为deeplist，高于52%划分为normallist
    4.在对deeplist和normallist调用函数statis, 对每个子列表中，按照降升形成字典deepdic={(最高负荷， 最低负荷,  降0/升1):[周期1,周期2,...]}, normaldic={(最高负荷， 最低负荷,  降0/升1):[周期1,周期2,...
    deepdic={(50.0, 40.0, 0): [1.01, 2.01, 3.01], (40.0, 30.0, 0): [1.02, 2.02, 3.02], (30.0, 20.0, 0): [1.03, 2.03, 3.03], 
    (20.0, 30.0, 1): [1.04, 2.04, 3.04], (30.0, 40.0, 1): [1.05, 2.05, 3.05], (40.0, 50.0, 1): [1.06, 2.06, 3.06]}
    '''
    # 1.按照周期整数分组
    global data_info, report_cycle_order
    if report_cycle_order:
        ordered_cycle_keys = [float(cyc) for cyc in report_cycle_order if float(cyc) in data_info]
    else:
        ordered_cycle_keys = [float(cyc) for cyc in data_info.keys()]
    for cyc in data_info.keys():
        cyc_float = float(cyc)
        if cyc_float not in ordered_cycle_keys:
            ordered_cycle_keys.append(cyc_float)

    grouped_dict = {}
    for key in ordered_cycle_keys:
        integer_part = int(key // 1)
        if integer_part not in grouped_dict:
            grouped_dict[integer_part] = []
        grouped_dict[integer_part].append(key)

    sorted_groups = [grouped_dict[key] for key in grouped_dict.keys()]

    # 2对列表中子列表，计算最大和最小负荷形成字典
    grouped_dict = {}
    for sublist in sorted_groups:
        max_load, min_load = 0, 100
        for item_key in sublist:
            tmax = max(data_info[item_key][18][0], data_info[item_key][18][1])
            tmin = min(data_info[item_key][18][0], data_info[item_key][18][1])
            if max_load < tmax:
                max_load = tmax
            if min_load > tmin:
                min_load = tmin

        key = (max_load, min_load)
        if key not in grouped_dict:
            grouped_dict[key] = []
        grouped_dict[key].append(sublist)

    if report_cycle_order:
        cycle_order_index = {float(c): idx for idx, c in enumerate(report_cycle_order)}
        ordered_group_items = sorted(
            grouped_dict.items(),
            key=lambda kv: min(cycle_order_index.get(float(c), 10**9) for sub in kv[1] for c in sub),
        )
        sorted_dic = dict(ordered_group_items)
    else:
        sorted_dic = dict(grouped_dict)
    
    # 3.根据负荷区段最高负荷，进行分拆，低于50%的划分为deeplist，高于52%划分为normallist
    # 注意：多个区段组须追加(extend)，不能覆盖，否则会丢失数据
    deeplist = []
    normallist = []
    for key, value in sorted_dic.items():
        if max(key) <= 52:
            deeplist.extend(value)
        else:
            normallist.extend(value)
    
    if deeplist:  
        deepdic = statis_report_groups(deeplist)
    else:
        deepdic = {}
 
    if normallist:  
        normaldic = statis_report_groups(normallist)
    else:
        normaldic = {}
   
    # 进一步处理全负荷工况的统计结果
    # 分成深调段、低负荷段、高负荷段
    normaldic_deep = {}
    normaldic_low = {}
    normaldic_high = {}
    if normaldic:
        for key, value in normaldic.items():
            if max(key[0], key[1]) >= 74:
                normaldic_high[key] = value
            elif max(key[0], key[1]) <= 50:
                normaldic_deep[key] = value
            else:
                normaldic_low[key] = value
    # print(deepdic,"\n")
    # print(normaldic_deep, normaldic_low, normaldic_high)
    return deepdic, normaldic, normaldic_deep, normaldic_low, normaldic_high


def btn_reportwin(x, y, btn_report):
    '''生成报告窗口
    '''
    if not data_info:
        messagebox.showerror("错误", "请先导入数据")
        return

#    deepdic, _, normaldic_deep, normaldic_low, normaldic_high = data_classify()

    report_window = tkinter.Toplevel()
    report_window.title("生成报告")
    report_window.geometry('{}x{}+{}+{}'.format(800, 600, x, y))
    report_window.resizable(width=False, height=False)
    # font = ('宋体', 14)
    # fg = 'blue'
    # 当前窗口置顶（等窗口可见后再 grab，防止window not viewable异常）
    try:
        report_window.wait_visibility()
        report_window.grab_set()
    except tkinter.TclError:
        pass  # grab 失败不影响窗口功能，仅失去模态性

    # 试验报告名称与类型
    test_type_frame = ttk.Frame(report_window)
    test_type_frame.pack(anchor=tkinter.W, padx=5, pady=5)
    ttk.Label(test_type_frame, text="试验类型：").pack(side=tkinter.LEFT)
    test_type_combobox = ttk.Combobox(
        test_type_frame,
        values=("一次调频试验", "深度调峰一次调频试验", "极限一次调频试验"),
        state="readonly",
        width=28,
    )
    test_type_combobox.current(0)
    test_type_combobox.pack(side=tkinter.LEFT)

    tree_frame = ttk.Frame(report_window, height=900, width=200)
    tree_frame.pack()  
    Label(tree_frame, text="数据分类：").pack(side=TOP, anchor=W)   

    xscroll = Scrollbar(tree_frame, orient=HORIZONTAL)
    yscroll = Scrollbar(tree_frame, orient=VERTICAL)
    columns = (
        '15s负荷(%)', '30s负荷(%)', '总变化量(%)',
        '滞后时间(s)', '上升时间(s)', '调节时间(s)',
        '不等率(%)', '不合格标志', '选中标志',
        '最大转差标志', '试验前数据', '试验后数据',
        '过程中数据', '其他数据',
    )

    tree = ttk.Treeview(
        tree_frame, 
        columns=columns, 
        show="tree headings", 
        selectmode="extended",
        xscrollcommand=xscroll.set,  # x轴滚动条
        yscrollcommand=yscroll.set,  # y轴滚动条
    )
    
    tree.column("#0", width=220, minwidth=180, anchor=tkinter.W, stretch=False)
    tree.heading("#0", text="负荷点-实际转速-试验开始时间", anchor=tkinter.W)
    for column in columns:
        tree.heading(column, text=column, anchor=tkinter.CENTER)
        tree.column(column, width=80, minwidth=70, anchor=tkinter.CENTER)
    tree.tag_configure('selected_record', foreground='black')
    xscroll.config(command=tree.xview)
    xscroll.pack(side=BOTTOM, fill=X)
    yscroll.config(command=tree.yview)
    yscroll.pack(side=RIGHT, fill=Y)
    tree.pack(side=tkinter.LEFT, fill=tkinter.BOTH, expand=True)
 
    failure_labels = (
        '15s负荷', '30s负荷', '总变化量',
        '滞后时间', '上升时间', '调节时间', '不等率',
    )

    tree._report_paths = {}

    for load_key, speed_groups in data_info.items():
        if not any(
            len(value[4]) > 7 and value[4][7]
            for tests in speed_groups.values()
            for value in tests.values()
        ):
            continue
        load_item = tree.insert(
            "", "end",
            text=f'负荷点:{load_key[0]}MW({load_key[1]}%)',
            open=True,
        )
        tree._report_paths[load_item] = ("load", load_key)

        for speed_key, tests in speed_groups.items():
            if not any(
                len(value[4]) > 7 and value[4][7]
                for value in tests.values()
            ):
                continue
            speed_item = tree.insert(
                load_item, "end",
                text=f'实际转速:{speed_key[0]}rpm',
                open=True,
            )
            tree._report_paths[speed_item] = ("speed", load_key, speed_key)

            for time_key, value in tests.items():
                flags = value[4]
                if len(flags) <= 7 or not flags[7]:
                    continue

                before, after, measurements, results, _, extra = value
                failures = [
                    label for label, failed in zip(failure_labels, flags[:7])
                    if failed
                ]
                test_time = time_key[0] if isinstance(time_key, (list, tuple)) else time_key
                if isinstance(test_time, datetime):
                    test_time = test_time.strftime('%Y-%m-%d %H:%M:%S')

                datavalue = (
                    results[0], results[1], results[2], results[3],
                    results[4], results[5], results[6],
                    '、'.join(failures) if failures else '无',
                    int(bool(flags[7])), int(bool(flags[8])) if len(flags) > 8 else 0,
                    f'指令: {before[0]} MW; 负荷: {before[1]} MW; 压力: {before[2]} MPa; 阀位: {before[3]}%',
                    f'指令: {after[0]} MW; 负荷: {after[1]} MW; 压力: {after[2]} MPa; 阀位: {after[3]}%',
                    f'15s负荷: {measurements[0]} MW; 30s负荷: {measurements[1]} MW; 总变化量: {measurements[2]} MW',
                    f'图号: {extra[0]}; 备注: {extra[1]}',
                )
                record_item = tree.insert(
                    speed_item, "end",
                    text=str(test_time),
                    values=datavalue,
                    tags=('selected_record',),
                )
                tree._report_paths[record_item] = ("time", load_key, speed_key, time_key)

    def on_press(event):
        tree._drag_item = tree.identify_row(event.y)

    def on_motion(event):
        drag_item = getattr(tree, '_drag_item', None)
        if not drag_item:
            return
        target_item = tree.identify_row(event.y)
        if not target_item or target_item == drag_item:
            return

        drag_parent = tree.parent(drag_item)
        target_parent = tree.parent(target_item)

        # 负荷点、实际转速、试验时间各自只能在同一父节点范围内排序。
        if not drag_parent:
            if target_parent:
                return
        elif tree.parent(drag_parent) == "":
            if target_parent != drag_parent:
                return
        else:
            if target_parent != drag_parent:
                return

        try:
            target_index = tree.index(target_item)
        except tkinter.TclError:
            return
        tree.move(drag_item, target_parent, target_index)
        tree._drag_item = None
        _sync_selected_report_order_from_tree(tree)

    def on_release(event):
        tree._drag_item = None
        _sync_selected_report_order_from_tree(tree)

    tree.bind('<ButtonPress-1>', on_press)
    tree.bind('<B1-Motion>', on_motion)
    tree.bind('<ButtonRelease-1>', on_release)

    # 展开所有tree中的节点
    tree_expand_all(tree)

    # separator = ttk.Separator(tree_frame, orient="horizontal")
    # separator.pack(fill=X, pady=10)

    preface_frame = tkinter.Frame(report_window)
    preface_frame.pack()
    Label(preface_frame, text="描述：").pack(side=TOP, anchor=W)

    preface_xscroll = Scrollbar(preface_frame, orient=HORIZONTAL)
    preface_yscroll = Scrollbar(preface_frame, orient=VERTICAL)
    text_preface = Text(preface_frame, height=10, width=96,wrap="none")
    preface_xscroll.pack(side=BOTTOM, fill=X)
    preface_yscroll.pack(side=RIGHT, fill=Y)
    text_preface.pack()
    preface_xscroll.config(command=text_preface.xview)
    preface_yscroll.config(command=text_preface.yview)

    # separator = ttk.Separator(report_window, orient="horizontal")
    # separator.grid(row=0, column=0, columnspan=10, sticky="ew", padx=5, pady=10)
    # 按钮frame
    btn_frame = tkinter.Frame(report_window)
    btn_frame.pack()

    btn1 = Button(
        btn_frame,
        text="生成报告",
        command=lambda: btn_creatreport_safe(
            report_window, btn1, test_type_combobox.get(), text_preface
        ),
    )
    btn1.grid(row=0, column=1, columnspan=1, padx=10, pady=5)
    # btn2 = Button(btn_frame, text="修改周期", command=lambda: btn_modifycyc(tree))
    # btn2.grid(row=0, column=3, columnspan=1, padx=10, pady=5)
    btn3 = Button(btn_frame, text="退出", command=lambda: btn_reportwin_close(report_window, btn_report))
    btn3.grid(row=0, column=5, columnspan=1, padx=10, pady=5)    

    btn_report['state'] = 'disabled'

    report_window.protocol("WM_DELETE_WINDOW", lambda:btn_reportwin_close(report_window, btn_report))
    # 注意：Toplevel 不调用 mainloop()，事件由主窗口的 mainloop 处理；
    # 嵌套 mainloop 会在关闭报告窗口后仍不返回，多次开关导致事件循环堆积、窗口异常


def btn_reportwin_close(report_window, btn_report):
    '''生成报告窗口关闭事件'''
    try:
        report_window.grab_release()
        report_window.destroy()
    except tkinter.TclError:
        pass  # 窗口已销毁等异常，保证按钮状态仍能恢复
    btn_report['state'] = 'normal'


# 定义退出按钮的函数
def btn_quit():
    # 如果data_info存在
    if data_info:
        # 弹出确认框，询问是否退出
        response = tkinter.messagebox.askokcancel("退出", "确定要退出吗？")
        # 如果用户点击了确认
        if response:
            # 关闭主窗口
            save_temp_state()
            win_main.destroy()
        # 如果用户点击了取消
        else:
            # 返回
            return
    # 如果data_info不存在
    else:
        save_temp_state()
        win_main.destroy()


# 展开所有父节点
def tree_expand_all(tree, parent=""):
    """递归展开所有父节点"""
    # 获取当前节点的所有子节点
    children = tree.get_children(parent)
    # 遍历所有子节点
    for child in children:
        tree.item(child, open=True)  # 展开当前节点
        tree_expand_all(tree, child)     # 递归展开子节点


def tree_expand_to_level(tree, max_open_depth, parent="", depth=0):
    """展开到指定层级，保留更深层节点折叠。"""
    for child in tree.get_children(parent):
        tree.item(child, open=depth < max_open_depth)
        tree_expand_to_level(tree, max_open_depth, child, depth + 1)


##########标准相关功能函数开始#############
def btn_standardwin(x, y):
    '''数据标准窗口'''
    standard_window = tkinter.Toplevel()
    standard_window.title("数据标准")
    standard_window.geometry('{}x{}+{}+{}'.format(760, 420, x, y))
    standard_window.resizable(width=False, height=False)
    standard_window.grab_set()

    global data_standard, standard_ini_path

    columns = ("type", "value")
    tree = ttk.Treeview(
        standard_window,
        columns=columns,
        show="tree headings",
    )
    tree.heading("type", text="类型")
    tree.heading("value", text="标准值")
    tree.column("#0", width=200, anchor="w")
    tree.column("type", width=200, anchor="w")
    tree.column("value", width=220, anchor="center")

    def format_capacity_range(capacity_range):
        return f"{capacity_range[0]:g}MW<Pe≤{capacity_range[1]:g}MW"

    def format_load_range(load_range):
        return f"{load_range[0]:g}%<Pe≤{load_range[1]:g}%"

    row_config = {}
    for system_type, standard in data_standard.items():
        parent = tree.insert(
            "",
            "end",
            text="",
            values=(system_type, ""),
        )
        if not isinstance(standard, dict):
            for item in standard if isinstance(standard, list) else []:
                if not isinstance(item, dict) or "负荷范围" not in item:
                    continue
                item_id = tree.insert(
                    parent,
                    "end",
                    text="负荷区间标准",
                    values=(
                        "",
                        f"负荷速率≥{item.get('负荷速率%Pe/min', '')}",
                    ),
                )
                row_config[item_id] = ("item", item)
            continue

        for key in (
            "转速不等率",
            "15s响应幅值",
            "30s响应幅值",
            "滞后时间",
            "上升时间",
            "调节时间",
        ):
            if key not in standard:
                continue
            item_id = tree.insert(
                parent,
                "end",
                text=key,
                values=("", standard[key]),
            )
            row_config[item_id] = ("common", standard, key)

        if "最大幅值" not in standard:
            continue
        amplitude_parent = tree.insert(
            parent,
            "end",
            text="最大幅值",
            values=("", ""),
        )
        for capacity_item in standard["最大幅值"]:
            capacity_parent = tree.insert(
                amplitude_parent,
                "end",
                text=format_capacity_range(capacity_item["机组容量"]),
                values=("", ""),
            )
            row_config[capacity_parent] = (
                "capacity",
                capacity_item,
            )
            for load_item in capacity_item["负荷分段"]:
                if isinstance(load_item, dict):
                    load_range, maximum_amplitude = next(iter(load_item.items()))
                    if isinstance(load_range, str):
                        parts = load_range.split("-")
                        if len(parts) == 2:
                            load_range = (float(parts[0]), float(parts[1]))
                else:
                    continue
                item_id = tree.insert(
                    capacity_parent,
                    "end",
                    text=format_load_range(load_range),
                    values=(
                        "",
                        maximum_amplitude,
                    ),
                )
                row_config[item_id] = ("load", load_item, load_range)

    def verify_standard_password(parent):
        '''修改数据标准前的密码校验，密码保存在config/ini/pass文件中'''
        pass_path = os.path.join(os.path.dirname(standard_ini_path), "pass")
        if not os.path.isfile(pass_path):
            messagebox.showerror("错误", f"未找到密码文件：\n{pass_path}")
            return False
        try:
            with open(pass_path, encoding="utf-8") as f:
                saved_pwd = f.read().strip()
        except OSError as e:
            messagebox.showerror("错误", f"读取密码文件失败：{e}")
            return False
        if not saved_pwd:
            messagebox.showerror("错误", "密码文件为空，请先在pass文件中设置密码！")
            return False

        for _ in range(3):  # 最多3次机会
            input_pwd = simpledialog.askstring(
                "密码验证", "修改数据标准需要密码，请输入：",
                parent=parent, show="*"
            )
            if input_pwd is None:  # 用户取消
                return False
            if input_pwd == saved_pwd:
                return True
            messagebox.showerror("错误", "密码错误！")
        return False
    def edit_standard_row(event):
        item_id = tree.identify_row(event.y)
        if item_id not in row_config:
            return
        # 密码校验，通过后才允许修改
        if not verify_standard_password(standard_window):
            return
        row_type = row_config[item_id][0]
        edit_window = tkinter.Toplevel(standard_window)
        edit_window.title("修改数据标准")
        edit_window.resizable(width=False, height=False)
        edit_window.grab_set()

        if row_type == "common":
            _, standard, key = row_config[item_id]
            current_value = standard[key]
            if key == "转速不等率":
                fields = [
                    ("转速不等率下限(%)", current_value[0]),
                    ("转速不等率上限(%)", current_value[1]),
                ]
            else:
                fields = [(key, current_value)]
        elif row_type == "capacity":
            _, capacity_item = row_config[item_id]
            fields = [
                ("机组容量下限(MW)", capacity_item["机组容量"][0]),
                ("机组容量上限(MW)", capacity_item["机组容量"][1]),
            ]
        elif row_type == "load":
            _, load_item, load_range = row_config[item_id]
            _, maximum_amplitude = next(iter(load_item.items()))
            fields = [
                ("负荷下限(%)", load_range[0]),
                ("负荷上限(%)", load_range[1]),
                ("最大幅值(%)", maximum_amplitude),
            ]
        else:
            _, item = row_config[item_id]
            fields = [
                ("负荷下限(%)", item["负荷范围"][0]),
                ("负荷上限(%)", item["负荷范围"][1]),
                ("负荷速率(%Pe/min)", item["负荷速率%Pe/min"]),
            ]

        entries = []
        for row, (label_text, value) in enumerate(fields, start=1):
            Label(edit_window, text=label_text).grid(
                row=row, column=0, padx=8, pady=4, sticky="e"
            )
            entry = Entry(edit_window, width=20)
            entry.insert(0, str(value))
            entry.grid(row=row, column=1, padx=8, pady=4)
            entries.append(entry)

        def save_standard_edit():
            try:
                if row_type == "common":
                    _, standard, key = row_config[item_id]
                    if key == "转速不等率":
                        values = [
                            float(entries[0].get()),
                            float(entries[1].get()),
                        ]
                        if values[0] > values[1]:
                            raise ValueError
                        standard[key] = values
                        tree.item(item_id, values=("", standard[key]))
                    else:
                        value = float(entries[0].get())
                        standard[key] = value
                        tree.item(item_id, values=("", value))
                elif row_type == "capacity":
                    _, capacity_item = row_config[item_id]
                    capacity_range = [
                        float(entries[0].get()),
                        float(entries[1].get()),
                    ]
                    if capacity_range[0] > capacity_range[1]:
                        raise ValueError
                    capacity_item["机组容量"] = capacity_range
                    tree.item(
                        item_id,
                        text=format_capacity_range(capacity_range),
                        values=("", ""),
                    )
                elif row_type == "load":
                    _, load_item, old_load_range = row_config[item_id]
                    load_range = [
                        float(entries[0].get()),
                        float(entries[1].get()),
                    ]
                    if load_range[0] > load_range[1]:
                        raise ValueError
                    maximum_amplitude = float(entries[2].get())
                    if old_load_range in load_item:
                        del load_item[old_load_range]
                    elif isinstance(next(iter(load_item), None), str):
                        del load_item[next(iter(load_item))]
                    load_item[(load_range[0], load_range[1])] = maximum_amplitude
                    row_config[item_id] = ("load", load_item, (load_range[0], load_range[1]))
                    tree.item(
                        item_id,
                        text=format_load_range(load_range),
                        values=("", maximum_amplitude),
                    )
                else:
                    _, item = row_config[item_id]
                    load_range = [
                        float(entries[0].get()),
                        float(entries[1].get()),
                    ]
                    if load_range[0] > load_range[1]:
                        raise ValueError
                    item["负荷范围"] = load_range
                    item["负荷速率%Pe/min"] = float(entries[2].get())
                    tree.item(
                        item_id,
                        text=format_load_range(load_range),
                        values=("", f'负荷速率≥{item["负荷速率%Pe/min"]}'),
                    )
            except ValueError:
                messagebox.showerror("输入错误", "请检查标准数据格式。")
                return
            if messagebox.askyesno("保存标准", "是否保存修改到 INI 文件？"):
                try:
                    save_standard_config(standard_ini_path)
                    messagebox.showinfo("保存成功", "数据标准已保存到 INI 文件。")
                except OSError as error:
                    messagebox.showerror("保存失败", f"无法保存 INI 文件：{error}")
            edit_window.destroy()

        Button(edit_window, text="确定", command=save_standard_edit).grid(
            row=len(fields) + 1, column=0, padx=8, pady=8
        )
        Button(edit_window, text="取消", command=edit_window.destroy).grid(
            row=len(fields) + 1, column=1, padx=8, pady=8
        )

    tree.bind("<Double-1>", edit_standard_row)

    xscroll = Scrollbar(standard_window, orient=HORIZONTAL)
    yscroll = Scrollbar(standard_window, orient=VERTICAL)
    
    
    xscroll.config(command=tree.xview)
    xscroll.pack(side=BOTTOM, fill=X)
    yscroll.config(command=tree.yview)
    yscroll.pack(side=RIGHT, fill=Y)
    tree.pack(fill=BOTH, expand=True)

    tree_expand_all(tree)

    # Toplevel 不调用 mainloop()，事件由主窗口 mainloop 处理，避免嵌套事件循环堆积
    
 # 程序启动默认调用，加载标准配置文件
def load_standard_config(ini_path):
    """解析标准配置文件"""
    cfg = configparser.ConfigParser()
    cfg.read(ini_path, encoding='utf-8')

    data_standard = {}
    exclude_sections = ["单位说明", "版本信息"]

    raw_pfr_standard = {}
    current_section = None
    section_lines = []
    with open(ini_path, "r", encoding="utf-8") as config_file:
        for line in config_file.read().splitlines():
            section_match = re.match(r"^\s*\[(.+)\]\s*$", line)
            if section_match:
                if current_section is not None:
                    section_text = "\n".join(section_lines)
                    match = re.search(r"(?m)^_pfr_standard\s*=\s*", section_text)
                    if match:
                        raw_pfr_standard[current_section] = section_text[
                            match.end():
                        ].strip()
                current_section = section_match.group(1).strip()
                section_lines = []
            elif current_section is not None:
                section_lines.append(line)
        if current_section is not None:
            section_text = "\n".join(section_lines)
            match = re.search(r"(?m)^_pfr_standard\s*=\s*", section_text)
            if match:
                raw_pfr_standard[current_section] = section_text[
                    match.end():
                ].strip()

    def restore_pfr_load_ranges(value):
        if isinstance(value, list):
            return [restore_pfr_load_ranges(item) for item in value]
        if isinstance(value, dict):
            return {
                key: restore_pfr_load_ranges(item)
                for key, item in value.items()
            }
        return value

    for section in cfg.sections():
        if section in exclude_sections:
            continue

        if section in raw_pfr_standard:
            try:
                data_standard[section] = restore_pfr_load_ranges(json.loads(
                    raw_pfr_standard[section]
                ))
            except (json.JSONDecodeError, configparser.Error) as error:
                raise ValueError(
                    f"标准配置格式错误：[{section}] _pfr_standard"
                ) from error
            continue

        params_list = []
        for key in cfg[section]:
            if "-" not in key:
                continue
            load_range = list(map(int, key.split("-")))
            values = cfg[section][key].split(",")
            param_dict = {
                ################有问题
                "_ini_key": key,
                "负荷速率%Pe/min": float(values[0].strip()),
                "响应时间s": int(values[1].strip()),
                "动态过调量%": float(values[2].strip()),
                "稳态偏差%": float(values[3].strip()),
                "负荷范围": load_range,
            }
            params_list.append(param_dict)

        data_standard[section] = sorted(
            params_list,
            key=lambda x: x['负荷范围'][0],
            reverse=True
        )

    return data_standard

def save_standard_config(ini_path):
    """将当前内存中的标准数据写回 INI 文件。"""
    if not ini_path:
        raise OSError("标准配置文件路径为空")
    cfg = configparser.ConfigParser()
    if os.path.isfile(ini_path):
        cfg.read(ini_path, encoding="utf-8")
    else:
        parent_dir = os.path.dirname(ini_path)
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)

    def encode_pfr_load_ranges(value):
        if isinstance(value, list):
            return [encode_pfr_load_ranges(item) for item in value]
        if isinstance(value, dict):
            encoded = {}
            for key, item in value.items():
                if isinstance(key, tuple) and len(key) == 2:
                    encoded_key = f"{key[0]:g}-{key[1]:g}"
                else:
                    encoded_key = str(key)
                encoded[encoded_key] = encode_pfr_load_ranges(item)
            return encoded
        return value

    for section, items in data_standard.items():
        if isinstance(items, dict):
            if cfg.has_section(section):
                cfg.remove_section(section)
            cfg.add_section(section)
            cfg.set(
                section,
                "_pfr_standard",
                json.dumps(
                    encode_pfr_load_ranges(items),
                    ensure_ascii=False,
                    indent="\t",
                ),
            )
            continue

        for item in items:
            load_range = item["负荷范围"]
            key = f"{load_range[0]}-{load_range[1]}"
            old_key = item.get("_ini_key", key)
            if old_key != key and cfg.has_option(section, old_key):
                cfg.remove_option(section, old_key)
            cfg.set(
                section,
                key,
                ", ".join(
                    str(value) for value in (
                        item["负荷速率%Pe/min"],
                        item["响应时间s"],
                        item["动态过调量%"],
                        item["稳态偏差%"],
                    )
                ),
            )
            item["_ini_key"] = key
    with open(ini_path, "w", encoding="utf-8") as config_file:
        cfg.write(config_file)

 # 根据标准检查数据是否合格
def group_to_standard(unit_type, unit_cap, loadpoint_per):
    '''根据机组类型、容量、负荷段，判定标准，
    参数：
    unit_type：机组类型
    unit_cap：机组容量
    loadpoint_per：负荷点（%）
    返回值：[转速不等率, 15s百分比, 30s百分比, 延时时间,
            上升时间, 调节时间, 对应负荷段的幅值要求]
    '''
    keydes = UNIT_TYPE_NAMES.get(unit_type)
    if keydes is None:
        raise ValueError(f"不支持的机组类型：{unit_type}")

    standard = data_standard.get(keydes)
    if not isinstance(standard, dict) or not standard:
        raise ValueError(f"未配置机组类型“{keydes}”的数据标准")

    try:
        unit_cap = float(unit_cap)
        loadpoint_per = float(loadpoint_per)
    except (TypeError, ValueError) as error:
        raise ValueError("机组容量和负荷点必须是数值") from error
    if not math.isfinite(unit_cap) or unit_cap <= 0:
        raise ValueError("机组容量必须是大于0的有限数值")
    if not math.isfinite(loadpoint_per) or loadpoint_per < 0:
        raise ValueError("负荷点必须是非负的有限数值")

    def parse_range(bounds):
        if isinstance(bounds, str):
            parts = bounds.split("-", 1)
            if len(parts) != 2:
                raise ValueError(f"无效的范围配置：{bounds}")
            lower, upper = parts
        elif isinstance(bounds, (list, tuple)) and len(bounds) == 2:
            lower, upper = bounds
        else:
            raise ValueError(f"无效的范围配置：{bounds}")
        try:
            return float(lower), float(upper)
        except (TypeError, ValueError) as error:
            raise ValueError(f"无效的范围配置：{bounds}") from error

    capacity_bands = standard.get("最大幅值")
    if not isinstance(capacity_bands, list):
        raise ValueError(f"机组类型“{keydes}”未配置容量对应的最大幅值")

    capacity_band = None
    for band in capacity_bands:
        if not isinstance(band, dict) or "机组容量" not in band:
            raise ValueError(f"机组类型“{keydes}”包含无效的容量标准")
        lower, upper = parse_range(band["机组容量"])
        if lower < unit_cap <= upper:
            capacity_band = band
            break
    if capacity_band is None:
        raise ValueError(f"机组容量 {unit_cap:g} MW 未匹配到最大幅值标准")

    load_segments = capacity_band.get("负荷分段")
    if not isinstance(load_segments, list):
        raise ValueError(f"容量段 {capacity_band['机组容量']} 未配置负荷幅值标准")

    loadpoint_per = min(loadpoint_per, 100)
    loadlimt = None
    for segment in load_segments:
        if not isinstance(segment, dict) or len(segment) != 1:
            raise ValueError(f"机组类型“{keydes}”包含无效的负荷幅值标准")
        bounds, amplitude = next(iter(segment.items()))
        lower, upper = parse_range(bounds)
        if lower < loadpoint_per <= upper:
            loadlimt = amplitude
            break
    if loadlimt is None:
        raise ValueError(f"负荷点 {loadpoint_per:g}% 未匹配到幅值标准")

    return [
        standard["转速不等率"],
        standard["15s响应幅值"],
        standard["30s响应幅值"],
        standard["滞后时间"],
        standard["上升时间"],
        standard["调节时间"],
        loadlimt,
    ]
##########标准相关功能函数结束#############

def resource_path(relative_path):
    """ 获取资源绝对路径 """
    if hasattr(sys, '_MEIPASS'):  # 判断是否处于打包环境
        base_path = sys._MEIPASS
    else:
        base_path = os.path.abspath(".")  # 获取当前文件所在目录的绝对路径
    return os.path.join(base_path, relative_path)  # 将当前文件所在目录的绝对路径与相对路径拼接，返回资源绝对路径


def start_splash():
    '''启动画面
    '''
    # 创建启动画面
    splash = tkinter.Tk()
    splash.overrideredirect(True)

    # 加载图片
    try:
        image_path = resource_path("001.jpg")
        image = Image.open(image_path)  # 替换为你的图片路径
        # photo = ImageTk.PhotoImage(image)
        
        # 设置窗口大小为图片大小
        width, height = image.size
        # splash.geometry(f"{width}x{height}+{(splash.winfo_screenwidth()-width)//2}+{(splash.winfo_screenheight()-height)//2}")
        max_width = int(splash.winfo_screenwidth() * 0.4)
        if width > max_width:
            ratio = max_width / width
            img = image.resize((max_width, int(height*ratio)), Image.LANCZOS)
        else:
            img = image
        photo = ImageTk.PhotoImage(img)
        # 显示图片
        label = tkinter.Label(splash, image=photo)
        label.pack()

        # 计算居中坐标
        screen_width = splash.winfo_screenwidth()
        screen_height = splash.winfo_screenheight()
        x = (screen_width - img.size[0]) // 2
        y = (screen_height - img.size[1]) // 2
            
        # 设置窗口位置
        splash.geometry(f"+{x}+{y}")

        # 显示进度或其他信息
        progress = tkinter.Label(splash, text="加载中...", bg='white', fg='black')
        progress.place(relx=0.5, rely=0.9, anchor='center')
        
        splash.update()
        
        # 模拟加载
        for i in range(1, 20):
            progress.config(text=f"加载中... {i*5}%")
            splash.update()
            systime.sleep(0.3)
        
        splash.destroy()
        
    except Exception as e:
        print(f"加载启动画面失败: {e}")
        splash.destroy()

# 文件打包
def btn_archive():
    '''文件归档按钮
    '''
    # 删除output文件夹的所有文件，并创建新的output文件夹
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    output_path = os.path.join(script_dir, "output")
    if os.path.exists(output_path):
        # 检查目录是否为空
        if not os.listdir(output_path):
            shutil.rmtree(output_path)
        else:
            response = messagebox.askyesno('提示', f'是否删除output文件夹下所有文件？')
            if response:
                shutil.rmtree(output_path)
                messagebox.showinfo('提示', '已删除output文件夹下所有文件')
            else:
                return
    os.makedirs(output_path, exist_ok=True)

    def copy_sources(sources, target_dir):
        """拷贝指定文件和目录到目标目录"""
        for src in sources:
            if not src or not os.path.exists(src):
                print(f"警告：路径 {src} 不存在，已跳过")
                return False
            try:
                if os.path.isfile(src):
                    shutil.copy2(src, target_dir)
                    print(f"已拷贝文件: {src}")
                else:
                    dir_name = os.path.basename(src)
                    dest_path = os.path.join(target_dir, dir_name)
                    shutil.copytree(src, dest_path)
                    print(f"已拷贝目录: {src}")
            except Exception as e:
                print(f"拷贝失败 [{src}]: {str(e)}")
                return False
        return True

    def pick_file_or_default(default_name, title, filetypes):
        """返回已存在文件；不存在则弹出选择器。"""
        if default_name:
            candidate = os.path.join(script_dir, default_name)
            if os.path.isfile(candidate):
                return candidate
        if not default_name:
            messagebox.showinfo("提示", f"未找到{title}，请选择文件")
        else:
            messagebox.showinfo("提示", f"未找到{default_name}，请选择{title}")
        file_path = askopenfilename(title=title, filetypes=filetypes)
        if not file_path:
            return ""
        return file_path

    # 数据文件
    excel_target = pick_file_or_default(
        excelfilename,
        "选择Excel数据文件",
        [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
    )
    if not excel_target:
        return False
    if not copy_sources([excel_target], output_path):
        return False

    # 报告文件
    report_target = pick_file_or_default(
        docfilename,
        "选择报告文件",
        [('Word文档', '*.docx'), ('所有文件', '*.*')]
    )
    if not report_target:
        return False
    if not copy_sources([report_target], output_path):
        return False

    # 拷贝图片
    pic_path = os.path.join(script_dir, 'pic')
    if os.path.isdir(pic_path):
        if not copy_sources([pic_path], output_path):
            return False
    else:
        messagebox.showwarning("提示", "未找到图片目录，已跳过")

    # 打包文件
    try:
        archive_path = shutil.make_archive(
            base_name=f"{unit_info.unit_name}{unit_info.unit_no}号机组PFR试验打包文件_{date.today().strftime('%Y%m%d')}",
            format='zip',
            root_dir=output_path
        )
        print(f"打包成功: {archive_path}")
        messagebox.showinfo("提示", "打包成功")
    except Exception as e:
        print(f"打包失败: {str(e)}")
        messagebox.showerror("错误", f"打包失败: {str(e)}")
        return False
    return True

##########################################自动保存、启动后恢复数据函数################################
def restore_temp_state_prompt(win_main, table, label):
    """启动时询问是否恢复最近一次保存的临时变量。"""
    temp_file = get_latest_temp_file()
    if temp_file is None:
        return

    try:
        saved_time = datetime.fromtimestamp(os.path.getmtime(temp_file))
        saved_text = saved_time.strftime("%Y-%m-%d %H:%M:%S")
    except (OSError, ValueError, OverflowError):
        saved_text = "未知时间"

    if not messagebox.askyesno(
        "恢复上次数据",
        f"检测到临时文件（保存于 {saved_text}）。\n是否恢复上次的数据及变量？",
    ):
        return

    if not restore_temp_state():
        return

    refresh_data_table(table)
    statis(table)
    save_temp_state()
    speed_type_text = {
        0: "实际-设定",
        1: "设定-实际",
    }.get(unit_info.speed_type, "***")
    label.config(
        text="电厂名称：" + unit_info.unit_name
        + "   机组编号：" + str(unit_info.unit_no) + "号"
        + "   机组容量：" + str(unit_info.unit_cap) + "MW"
        + "   运行工况：" + UNIT_CONDITION_NAMES.get(
            unit_info.unit_condition, "***"
        )
        + "   转差类型：" + speed_type_text
        + "   试验日期：" + unit_info.unit_date.strftime("%Y-%m-%d")
    )
    tree_expand_all(table)

def get_latest_temp_file():
    """获取临时目录中最近修改的变量快照文件。"""
    temp_dir = get_temp_dir()
    candidates = [
        os.path.join(temp_dir, name)
        for name in os.listdir(temp_dir)
        if name.lower().endswith((".pkl", ".pickle", ".tmp"))
        and os.path.isfile(os.path.join(temp_dir, name))
    ]
    if not candidates:
        return None
    return max(candidates, key=os.path.getmtime)

def get_temp_dir():
    """返回程序临时快照目录。"""
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    temp_dir = os.path.join(script_dir, "config", "temp")
    os.makedirs(temp_dir, exist_ok=True)
    return temp_dir

def save_temp_state():
    """保存需要恢复的全局变量到 config/temp 下。"""
    snapshot_path = os.path.join(get_temp_dir(), "pfr_auto_save.pkl")
    temporary_path = snapshot_path + ".tmp"
    unit_date = unit_info.unit_date
    if isinstance(unit_date, (datetime, date)):
        unit_date_value = unit_date.isoformat()
    else:
        unit_date_value = str(unit_date)
    snapshot = {
        "unit_info": {
            "unit_name": unit_info.unit_name,
            "unit_no": unit_info.unit_no,
            "unit_cap": unit_info.unit_cap,
            "unit_date": unit_date_value,
            "unit_condition": unit_info.unit_condition,
            "unit_type": unit_info.unit_type,
            "speed_type": unit_info.speed_type,
        },
        "data_info": deepcopy(data_info),
        "data_speedfun": deepcopy(data_speedfun),
        "statisic_data": deepcopy(statisic_data),
        "standard_droop": standard_droop,
        "LOAD_POINT_TOLERANCE_PERCENT": LOAD_POINT_TOLERANCE_PERCENT,
        "data_standard": deepcopy(data_standard),
        "report_cycle_order": deepcopy(report_cycle_order),
        "excelfilename": excelfilename,
        "docfilename": docfilename,
        "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    try:
        with open(temporary_path, "wb") as temp_file:
            pickle.dump(snapshot, temp_file, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(temporary_path, snapshot_path)
        return True
    except (OSError, pickle.PickleError, TypeError) as error:
        print(f"自动保存临时状态失败：{error}")
        return False

def restore_temp_state():
    """恢复最近的临时变量快照。"""
    global unit_info, data_info, data_speedfun, statisic_data
    global standard_droop, LOAD_POINT_TOLERANCE_PERCENT, data_standard
    global report_cycle_order, excelfilename, docfilename

    temp_file = get_latest_temp_file()
    if temp_file is None:
        return False

    try:
        with open(temp_file, "rb") as snapshot_file:
            snapshot = pickle.load(snapshot_file)
        if not isinstance(snapshot, dict):
            return False

        unit_info_snapshot = snapshot.get("unit_info", {})
        if isinstance(unit_info_snapshot, dict):
            unit_date_value = unit_info_snapshot.get("unit_date")
            if isinstance(unit_date_value, str):
                try:
                    unit_date_value = date.fromisoformat(unit_date_value)
                except ValueError:
                    unit_date_value = date.today()
            elif not isinstance(unit_date_value, date):
                unit_date_value = date.today()
            unit_info = UnitInfo(
                unit_name=unit_info_snapshot.get("unit_name", ""),
                unit_no=unit_info_snapshot.get("unit_no", 1),
                unit_cap=unit_info_snapshot.get("unit_cap", 1),
                unit_date=unit_date_value,
                unit_condition=unit_info_snapshot.get("unit_condition", 0),
                unit_type=unit_info_snapshot.get("unit_type", 0),
                speed_type=unit_info_snapshot.get("speed_type", 1),
            )
        data_info = deepcopy(snapshot.get("data_info", {}))
        data_speedfun = deepcopy(snapshot.get("data_speedfun", []))
        statisic_data = deepcopy(snapshot.get("statisic_data", {}))
        standard_droop = snapshot.get("standard_droop", standard_droop)
        LOAD_POINT_TOLERANCE_PERCENT = snapshot.get(
            "LOAD_POINT_TOLERANCE_PERCENT",
            LOAD_POINT_TOLERANCE_PERCENT,
        )
        data_standard = deepcopy(snapshot.get("data_standard", data_standard))
        report_cycle_order = deepcopy(snapshot.get("report_cycle_order", []))
        excelfilename = snapshot.get("excelfilename", "")
        docfilename = snapshot.get("docfilename", "")
        return True
    except (OSError, EOFError, pickle.PickleError, AttributeError, TypeError):
        messagebox.showwarning("恢复失败", "临时文件损坏，未能恢复上次数据。")
        return False
##########################################自动保存、启动后恢复数据函数完成

if __name__ == '__main__':
    '''
    主程序
    '''
    #  启动画面
    #start_splash()
    #  主窗口
    win_main = tkinter.Tk()  # 主窗口
    win_main.title('[PFR数据分析系统]')  # 窗口标题
    screenwidth = win_main.winfo_screenwidth()  # 屏幕宽度
    screenheight = win_main.winfo_screenheight()  # 屏幕高度
    width = 1300
    height = 550
    x = int((screenwidth - width) / 2)
    y = int((screenheight - height) / 2)
    win_main.geometry('{}x{}+{}+{}'.format(width, height, x, y))  # 设置窗口大小位置
    win_main.configure(bg='#d3fbfb')

    # frame1 ---标题frame
    title_frame = Frame(win_main, width=width, height=50, bg='#e3fbfb')
    title_frame.pack(ipady=5)
    lb_main = Label(title_frame, text='PFR数据分析系统', font=('宋体', 32), fg='blue')
    lb_main.pack(ipady=0)
    lb_main_info = Label(title_frame, text='****', font=('宋体', 13), fg='green')
    lb_main_info.pack(ipady=0)

    # frame2 ---tree数据frame
    tabel_frame = tkinter.Frame(win_main)
    tabel_frame.pack()

    xscroll = Scrollbar(tabel_frame, orient=HORIZONTAL)
    yscroll = Scrollbar(tabel_frame, orient=VERTICAL)
    
    columns = (
        '15s负荷(%)', '30s负荷(%)', '总变化量(%)',
        '滞后时间(s)', '上升时间(s)', '调节时间(s)',
        '不等率(%)', '不合格标志', '选中标志',
        '最大转差标志', '试验前数据', '试验后数据', '过程中数据','其他数据',
    )
    table = ttk.Treeview(
            master=tabel_frame,  # 父容器
            height=12,  # 表格显示行数
            columns=columns,  # 列定义
            show='tree headings',
            xscrollcommand=xscroll.set,  # x轴滚动条
            yscrollcommand=yscroll.set,  # y轴滚动条
            )
    table.heading('#0', text='负荷点-实际转速-试验开始时间', anchor=W)
    table.column('#0', width=200, minwidth=180, anchor=W)
    for column in columns:
        table.heading(column=column, text=column, anchor=CENTER,
                      command=lambda name=column:
                      messagebox.showinfo('', '{}信息'.format(name)))  # 表头点击提示
        table.column(column=column, width=80, minwidth=70, anchor=CENTER)

    xscroll.config(command=table.xview)
    xscroll.pack(side=BOTTOM, fill=X)
    yscroll.config(command=table.yview)
    yscroll.pack(side=RIGHT, fill=Y)
    table.pack(fill=BOTH, expand=True)
    table.tag_configure('fail', foreground='red')
    table.tag_configure('selected', background='#90EE90')
    # frame3 ---按钮frame
    btn_frame = tkinter.Frame(win_main)
    btn_frame.pack(fill=X, padx=10, pady=10)
    for column in range(6):
        btn_frame.grid_columnconfigure(
            column, weight=1, uniform='main_buttons'
        )
    # 基本信息按钮回调时传入lb_main_info用于更新显示
    font = ('宋体', 14)
    fg = 'black'
    btn1 = Button(btn_frame, text='1. 基本信息', font=font, fg=fg, command=lambda:  btn_infowin(lb_main_info,x,y))
    btn1.grid(row=0, column=0, padx=10, pady=10, sticky='ew')
    btn9 = Button(btn_frame, text='2. 数据标准', font=font, fg=fg, command=lambda: btn_standardwin(x, y))
    btn9.grid(row=1, column=0, padx=10, pady=10, sticky='ew')
     
    btn2 = Button(btn_frame, text='3. 增加数据', font=font, fg=fg, command=lambda:  btn_addwin(x,y,btn2,table))
    btn2.grid(row=0, column=1, padx=10, pady=10, sticky='ew')
    btn3 = Button(btn_frame, text='4. 删除数据', font=font, fg=fg, command=lambda:  btn_del(table))
    btn3.grid(row=1, column=1, padx=10, pady=10, sticky='ew')
    btn4 = Button(btn_frame, text='5. 修改数据', font=font, fg=fg, command=lambda:  btn_modifywin(table, x, y, btn4))
    btn4.grid(row=2, column=1, padx=10, pady=10, sticky='ew')

    btn41 = Button(btn_frame, text='6. 全部计算', font=font, fg=fg, command=lambda: btn_allcal(table))
    btn41.grid(row=0, column=2, padx=10, pady=10, sticky='ew')
    btn5 = Button(btn_frame, text='7. 数据排序', font=font, fg=fg, command=lambda:  btn_sort(table))
    btn5.grid(row=1, column=2, padx=10, pady=10, sticky='ew')
    btn51 = Button(btn_frame, text='8. 统计计算', font=font, fg=fg, command=lambda:  btn_statis(table))
    btn51.grid(row=2, column=2, padx=10, pady=10, sticky='ew')

    btn6 = Button(btn_frame, text='9. 数据导出', font=font, fg=fg, command=lambda:  btn_output_excel())
    btn6.grid(row=0, column=3, padx=10, pady=10, sticky='ew')
    btn7 = Button(btn_frame, text='10. 数据导入', font=font, fg=fg, command=lambda:  btn_input(table))
    btn7.grid(row=1, column=3, padx=10, pady=10, sticky='ew')

    btn8 = Button(btn_frame, text='11. 报告生成', font=font, fg=fg, command=lambda:  btn_reportwin(x,y,btn8))
    btn8.grid(row=0, column=4, padx=10, pady=10, sticky='ew')
    btn11 = Button(btn_frame, text='12. 文件打包', font=font, fg=fg, command=lambda: btn_archive())
    btn11.grid(row=1, column=4, padx=10, pady=10, sticky='ew')

    btn12 = Button(btn_frame, text='13. 系统退出', font=font, fg=fg, command=lambda: btn_quit())
    btn12.grid(row=0, column=5, padx=10, pady=10, sticky='ew')

    lb_author = Label(btn_frame, text='Developer: hotplane\nTest Engineer:  LLK', font=('宋体', 6), fg='blue')
    lb_author.grid(row=2, column=5, padx=10, pady=5, sticky='e')
    
    # lb_author.pack(ipady=10)
    # 调用标准数据文件
    script_dir = os.path.dirname(os.path.realpath(sys.argv[0]))
    standard_ini_path = os.path.join(
        script_dir, "config", "ini", "PFRstandard.ini"
    )
    if os.path.exists(standard_ini_path):
        data_standard = load_standard_config(standard_ini_path)
    else:
        messagebox.showwarning(
            "警告", f"{standard_ini_path}标准数据文件不存在！"
        )
        data_standard = {
            '常规燃煤机组': {
                '转速不等率': [4, 5],          # %
                '15s响应幅值': 75,             # %
                '30s响应幅值': 90,             # %
                '滞后时间': 2,                 # s
                '上升时间': 30,                # s
                '调节时间': 45,                # s
                '最大幅值': [                  # 按机组容量分档
                    {
                        '机组容量': [500, 1200],   # MW
                        '负荷分段': [
                            {(98, 100): 6},
                            {(50, 98): 6},
                            {(40, 50): 6},
                            {(30, 40): 4},
                            {(0, 30): 3},
                        ],
                    },
                    {
                        '机组容量': [350, 500],   # MW
                        '负荷分段': [
                            {(98, 100): 6},
                            {(50, 98): 6},
                            {(40, 50): 6},
                            {(30, 40): 5},
                            {(0, 30): 4},
                        ],
                    },
                    {
                        '机组容量': [0, 350],     # MW
                        '负荷分段': [
                            {(98, 100): 6},
                            {(50, 98): 6},
                            {(40, 50): 6},
                            {(30, 40): 5},
                            {(0, 30): 4},
                        ],
                    },
                ],
            },
            '燃机': {},
        }
    # print(data_standard)

    restore_temp_state_prompt(win_main, table, lb_main_info)

    def schedule_temp_autosave():
        save_temp_state()
        win_main.after(30000, schedule_temp_autosave)

    def close_main_window():
        save_temp_state()
        win_main.destroy()

    win_main.protocol("WM_DELETE_WINDOW", close_main_window)
    atexit.register(save_temp_state)
    win_main.after(30000, schedule_temp_autosave)

    win_main.mainloop()