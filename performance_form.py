#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
绩效考核表自动填写工具
从CSV绩效数据自动生成个人绩效考核表Excel文件
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
import os
import sys
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── 中文月份映射 ──────────────────────────────────────────────
MONTH_CN = {
    1: '一月', 2: '二月', 3: '三月', 4: '四月',
    5: '五月', 6: '六月', 7: '七月', 8: '八月',
    9: '九月', 10: '十月', 11: '十一月', 12: '十二月'
}

# ── 工具函数 ──────────────────────────────────────────────────

def simplify_dept(dept):
    """取部门名最后一段（用于显示）"""
    if not dept:
        return ''
    return dept.split('-')[-1].strip() if '-' in dept else dept.strip()


def is_coop_kpi(text):
    """判断是否为配合/协作/规章类KPI"""
    if not text:
        return False
    keywords = ['配合', '遵守', '规章', '工作汇报', '工作作风',
                '及时准确', '跨部门', '制度', '领导交付']
    return any(k in text for k in keywords)


def try_read_csv(csv_path):
    """尝试多种编码读取CSV，返回字典列表"""
    for encoding in ['utf-8-sig', 'utf-8', 'gbk', 'gb2312', 'gb18030', 'latin1']:
        try:
            with open(csv_path, 'r', encoding=encoding, errors='strict') as f:
                reader = csv.DictReader(f)
                rows = list(reader)
            if rows:
                return rows
        except (UnicodeDecodeError, csv.Error):
            continue
    return []


def extract_month(date_str):
    """从日期字符串中提取月份"""
    if not date_str:
        return None
    date_str = str(date_str).strip()
    for sep in ['/', '-']:
        if sep in date_str:
            parts = date_str.split(sep)
            try:
                return int(parts[1])
            except (IndexError, ValueError):
                continue
    return None


def get_available_months(data):
    """获取CSV中所有可用月份"""
    months = set()
    for row in data:
        m = extract_month(row.get('考核月份', ''))
        if m:
            months.add(m)
    return sorted(months)


def filter_by_month(data, month):
    """按月份筛选数据"""
    return [row for row in data if extract_month(row.get('考核月份', '')) == month]


def extract_kpis(person):
    """从一行数据中提取所有KPI项"""
    kpis = []
    for i in range(1, 8):
        # 第7项的占比列名没有数字后缀
        weight_key = f'占比{i}' if i < 7 else '占比'
        name = person.get(f'考核项{i}', '')
        if name is None:
            name = ''
        name = str(name).strip()
        if not name:
            continue

        weight = person.get(weight_key, '0')
        if weight is None:
            weight = '0'
        weight = str(weight).strip()

        kpis.append({
            'name': name,
            'weight': weight,
        })
    return kpis


# ── XLSX 生成 ─────────────────────────────────────────────────

def create_form(person, month_num, output_dir):
    """为一个人生成绩效考核表"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    month_cn = MONTH_CN.get(month_num, f'{month_num}月')
    name = person.get('人员', '未知').strip()
    dept_full = person.get('部门', '').strip()
    dept = simplify_dept(dept_full)
    total_completion = person.get('总完成度', '')

    # 提取KPI
    kpis = extract_kpis(person)
    if not kpis:
        kpis = [{'name': '(无考核项)', 'weight': '1'}]

    num_kpi = len(kpis)
    kpi_header_row = 4
    kpi_start_row = 5
    kpi_end_row = kpi_start_row + num_kpi - 1

    # ── 样式定义 ──
    font_title = Font(name='等线', size=11, bold=True)
    font_info = Font(name='等线', size=9)
    font_header = Font(name='等线', size=9, bold=True)
    font_normal = Font(name='等线', size=9)
    font_footer = Font(name='等线', size=9)

    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    align_left_top = Alignment(horizontal='left', vertical='top', wrap_text=True)

    thin = Side(style='thin')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── 列宽 ──
    col_widths = {'A': 10, 'B': 6, 'C': 15, 'D': 55, 'E': 8, 'F': 8, 'G': 10}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # ═══════════════════════════════════════════════════════════
    # 第1行: 标题
    # ═══════════════════════════════════════════════════════════
    ws.merge_cells('A1:G1')
    title_text = f'{dept}{month_cn}绩效考核表'
    cell = ws['A1']
    cell.value = title_text
    cell.font = font_title
    cell.alignment = align_center
    ws.row_dimensions[1].height = 30

    # ═══════════════════════════════════════════════════════════
    # 第2行: 员工信息
    # ═══════════════════════════════════════════════════════════
    ws.merge_cells('A2:G2')
    info_text = f'员工编号：________________        姓名：{name}       部门：{dept}'
    cell = ws['A2']
    cell.value = info_text
    cell.font = font_info
    cell.alignment = align_left
    ws.row_dimensions[2].height = 22

    # ═══════════════════════════════════════════════════════════
    # 第3行: 空行分隔
    # ═══════════════════════════════════════════════════════════
    ws.merge_cells('A3:G3')
    ws.row_dimensions[3].height = 6

    # ═══════════════════════════════════════════════════════════
    # 第4行 ~ KPI区域: 绩效评分表
    # ═══════════════════════════════════════════════════════════

    # A列: "绩效评分" 合并从第4行到KPI末尾
    ws.merge_cells(f'A{kpi_header_row}:A{kpi_end_row}')
    cell = ws[f'A{kpi_header_row}']
    cell.value = '绩效评分'
    cell.font = font_header
    cell.alignment = align_center

    # B列: 空白合并
    ws.merge_cells(f'B{kpi_header_row}:B{kpi_end_row}')

    # 表头 (C4 ~ G4)
    headers = {
        'C': '关键目标', 'D': '考核标准',
        'E': '权重', 'F': '评分', 'G': '评分说明'
    }
    for col, text in headers.items():
        cell = ws[f'{col}{kpi_header_row}']
        cell.value = text
        cell.font = font_header
        cell.alignment = align_center

    # KPI 数据行
    for idx, kpi in enumerate(kpis):
        row = kpi_start_row + idx

        # C列: 关键目标分类
        c_val = '配合完成其他工作' if is_coop_kpi(kpi['name']) else '完成既定目标'
        cell_c = ws[f'C{row}']
        cell_c.value = c_val
        cell_c.font = font_normal
        cell_c.alignment = align_center

        # D列: 考核标准（具体要求）
        cell_d = ws[f'D{row}']
        cell_d.value = kpi['name']
        cell_d.font = font_normal
        cell_d.alignment = align_left

        # E列: 权重
        cell_e = ws[f'E{row}']
        try:
            cell_e.value = float(kpi['weight'])
        except (ValueError, TypeError):
            cell_e.value = kpi['weight']
        cell_e.font = font_normal
        cell_e.alignment = align_center

        # F, G列留空（评分和评分说明由上级填写）

        # 自动行高（根据文字长度）
        text_len = len(kpi['name'])
        line_count = max(1, text_len // 40 + kpi['name'].count('\n') + 1)
        ws.row_dimensions[row].height = max(22, min(80, line_count * 18))

    # KPI区域边框
    for r in range(kpi_header_row, kpi_end_row + 1):
        for col in 'ABCDEFG':
            ws[f'{col}{r}'].border = border_all

    # ═══════════════════════════════════════════════════════════
    # 页脚区域
    # ═══════════════════════════════════════════════════════════
    r = kpi_end_row + 1

    # 评分标准
    ws.merge_cells(f'B{r}:G{r}')
    ws[f'B{r}'].value = '评分标准：单项满分均为100分，单项打分需为整数，结果保留到小数点后一位。'
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 22
    r += 1

    # 考核要求
    ws.merge_cells(f'B{r}:G{r}')
    ws[f'B{r}'].value = (
        '考核要求：在试用期内，需按照部门领导根据岗位职责及工作目标下达的月度绩效任务要求完成工作；'
        '若乙方当月绩效未达到试用期绩效标准，视为不符合试用期录用条件。\n'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 40
    r += 1

    # 本人认可
    ws.merge_cells(f'B{r}:G{r}')
    ws[f'B{r}'].value = (
        '本人认可并接受以上绩效目标及考核标准.\n\n'
        '签字：____________________                                         '
        '日期：_______________________'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 55
    r += 1

    # 绩效面谈标签开始 - 先计算总共有多少行页脚
    interview_start = r

    # 考核上级评语 (占2行)
    ws.merge_cells(f'B{r}:G{r + 1}')
    ws[f'B{r}'].value = (
        '考核上级评语：\n'
        '签字：____________________                                         '
        '日期：_______________________'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 40
    ws.row_dimensions[r + 1].height = 40
    r += 2

    # 员工意见 (占2行)
    ws.merge_cells(f'B{r}:G{r + 1}')
    ws[f'B{r}'].value = (
        '员工意见：\n'
        '签字：____________________                                         '
        '日期：_______________________'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 40
    ws.row_dimensions[r + 1].height = 40
    r += 2

    # 考核上级的主管领导评语 (占2行)
    ws.merge_cells(f'B{r}:G{r + 1}')
    ws[f'B{r}'].value = (
        '考核上级的主管领导评语：\n'
        '签字：____________________                                         '
        '日期：_______________________'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 40
    ws.row_dimensions[r + 1].height = 40
    r += 2

    # 面谈说明
    ws.merge_cells(f'B{r}:G{r}')
    ws[f'B{r}'].value = (
        '面谈说明：\n'
        '1.若员工与考核上级意见一致，双方签字确认后，由考核上级提交至人力资源部备案；\n'
        '2.若员工与考核上级意见不一致，由考核上级将结果反馈至人力资源部，'
        '由人力资源部提交考核上级的主管领导进行复议，最终由员工签字认可。'
    )
    ws[f'B{r}'].font = font_footer
    ws[f'B{r}'].alignment = align_left
    ws.row_dimensions[r].height = 55

    # 绩效面谈 A列标签 (合并从 interview_start 到最后的面谈区域)
    interview_end = r
    ws.merge_cells(f'A{interview_start}:A{interview_end}')
    cell = ws[f'A{interview_start}']
    cell.value = '绩效面谈'
    cell.font = font_header
    cell.alignment = align_center

    # ═══════════════════════════════════════════════════════════
    # 打印设置
    # ═══════════════════════════════════════════════════════════
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = 'portrait'
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    # ═══════════════════════════════════════════════════════════
    # 保存文件
    # ═══════════════════════════════════════════════════════════
    filename = f'{name}-{month_cn}绩效考核表.xlsx'
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    return filepath


# ── GUI ───────────────────────────────────────────────────────

class PerformanceApp:
    def __init__(self, root):
        self.root = root
        self.root.title('绩效考核表自动填写工具')
        self.root.geometry('620x480')
        self.root.resizable(False, False)

        self.csv_data = []
        self.available_months = []

        self._build_ui()

    def _build_ui(self):
        pad = {'padx': 12, 'pady': 4}

        # ── CSV 文件选择 ──
        frame_csv = ttk.LabelFrame(self.root, text='绩效数据文件 (CSV)')
        frame_csv.pack(fill='x', **pad)

        self.csv_var = tk.StringVar()
        ttk.Entry(frame_csv, textvariable=self.csv_var, width=58).pack(
            side='left', padx=8, pady=8)
        ttk.Button(frame_csv, text='浏览...', command=self._browse_csv).pack(
            side='left', padx=4, pady=8)
        ttk.Button(frame_csv, text='加载', command=self._load_csv).pack(
            side='left', padx=4, pady=8)

        # ── 月份选择 ──
        frame_month = ttk.LabelFrame(self.root, text='选择考核月份')
        frame_month.pack(fill='x', **pad)

        self.month_var = tk.StringVar(value='请先加载CSV文件')
        self.month_combo = ttk.Combobox(
            frame_month, textvariable=self.month_var,
            state='disabled', width=30)
        self.month_combo.pack(padx=8, pady=8)

        # ── 输出目录 ──
        frame_out = ttk.LabelFrame(self.root, text='输出目录')
        frame_out.pack(fill='x', **pad)

        out_inner = ttk.Frame(frame_out)
        out_inner.pack(fill='x', padx=8, pady=8)

        self.out_var = tk.StringVar(value=os.path.join(os.path.expanduser('~'), 'Downloads'))
        ttk.Entry(out_inner, textvariable=self.out_var, width=58).pack(side='left')
        ttk.Button(out_inner, text='浏览...', command=self._browse_out).pack(side='left', padx=4)

        # ── 状态信息 ──
        frame_status = ttk.LabelFrame(self.root, text='状态')
        frame_status.pack(fill='x', **pad)

        self.status_text = tk.Text(frame_status, height=6, wrap='word',
                                   font=('等线', 9), state='disabled')
        self.status_text.pack(fill='both', padx=8, pady=8)

        # ── 生成按钮 ──
        frame_btn = ttk.Frame(self.root)
        frame_btn.pack(fill='x', **pad)

        self.gen_btn = ttk.Button(
            frame_btn, text='生成绩效考核表', command=self._generate,
            state='disabled')
        self.gen_btn.pack(pady=8)

    # ── 事件处理 ──

    def _log(self, msg):
        self.status_text.config(state='normal')
        self.status_text.insert('end', msg + '\n')
        self.status_text.see('end')
        self.status_text.config(state='disabled')
        self.root.update()

    def _browse_csv(self):
        path = filedialog.askopenfilename(
            title='选择绩效数据CSV文件',
            filetypes=[('CSV文件', '*.csv'), ('所有文件', '*.*')])
        if path:
            self.csv_var.set(path)
            self._load_csv()

    def _browse_out(self):
        path = filedialog.askdirectory(title='选择输出目录')
        if path:
            self.out_var.set(path)

    def _load_csv(self):
        csv_path = self.csv_var.get().strip()
        if not csv_path or not os.path.isfile(csv_path):
            messagebox.showerror('错误', '请选择有效的CSV文件')
            return

        self._log(f'正在读取: {os.path.basename(csv_path)} ...')
        self.csv_data = try_read_csv(csv_path)

        if not self.csv_data:
            messagebox.showerror('错误', 'CSV文件为空或编码不支持')
            return

        self._log(f'成功读取 {len(self.csv_data)} 条记录')

        # 提取可用月份
        self.available_months = get_available_months(self.csv_data)
        if not self.available_months:
            messagebox.showwarning('警告', '未找到有效的考核月份')
            return

        # 更新月份下拉
        month_options = [f'{m}月 ({MONTH_CN.get(m, str(m))})' for m in self.available_months]
        self.month_combo.config(state='readonly', values=month_options)
        if month_options:
            self.month_combo.current(len(month_options) - 1)
            self.month_var.set(month_options[-1])

        self.gen_btn.config(state='normal')
        self._log(f'可用月份: {", ".join(MONTH_CN.get(m, str(m)) for m in self.available_months)}')

    def _generate(self):
        csv_path = self.csv_var.get().strip()
        output_dir = self.out_var.get().strip()

        if not csv_path:
            messagebox.showerror('错误', '请先加载CSV文件')
            return
        if not output_dir:
            messagebox.showerror('错误', '请选择输出目录')
            return
        if not self.available_months:
            messagebox.showerror('错误', '没有可用数据')
            return

        # 解析选择的月份
        month_str = self.month_var.get()
        try:
            month_num = int(month_str.split('月')[0])
        except (ValueError, IndexError):
            messagebox.showerror('错误', '请选择有效的月份')
            return

        # 按月份筛选
        filtered = filter_by_month(self.csv_data, month_num)
        if not filtered:
            messagebox.showwarning('警告', f'{month_num}月没有绩效数据')
            return

        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)

        self._log(f'\n开始生成 {MONTH_CN.get(month_num, str(month_num))} 绩效考核表...')
        self._log(f'共 {len(filtered)} 人')

        success = 0
        errors = []
        for person in filtered:
            name = person.get('人员', '未知').strip()
            try:
                filepath = create_form(person, month_num, output_dir)
                self._log(f'  OK: {os.path.basename(filepath)}')
                success += 1
            except Exception as e:
                err_msg = f'{name}: {str(e)}'
                self._log(f'  FAIL: {err_msg}')
                errors.append(err_msg)

        # 汇总
        self._log(f'\n完成！成功 {success} 个' +
                  (f'，失败 {len(errors)} 个' if errors else ''))

        if errors:
            self._log('失败详情:')
            for e in errors:
                self._log(f'  - {e}')

        messagebox.showinfo(
            '完成',
            f'成功生成 {success} 份绩效考核表\n'
            f'输出目录: {output_dir}' +
            (f'\n失败 {len(errors)} 个' if errors else ''))


# ── 入口 ──────────────────────────────────────────────────────

def main():
    root = tk.Tk()
    # 尝试设置中文字体（macOS/Windows）
    try:
        if sys.platform == 'darwin':
            root.tk.call('tk', 'scaling', 1.5)
    except Exception:
        pass

    app = PerformanceApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
