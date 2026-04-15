#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
绩效考核表自动填写工具 - Web UI 版
双击启动后自动打开浏览器界面
"""

import csv
import os
import sys
import json
import zipfile
import tempfile
import threading
import webbrowser
import platform
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse

# ── 中文月份 ──
MONTH_CN = {
    1: '一月', 2: '二月', 3: '三月', 4: '四月',
    5: '五月', 6: '六月', 7: '七月', 8: '八月',
    9: '九月', 10: '十月', 11: '十一月', 12: '十二月'
}


def simplify_dept(dept):
    if not dept:
        return ''
    return dept.split('-')[-1].strip() if '-' in dept else dept.strip()


def is_coop_kpi(text):
    if not text:
        return False
    keywords = ['配合', '遵守', '规章', '工作汇报', '工作作风',
                '及时准确', '跨部门', '制度', '领导交付']
    return any(k in text for k in keywords)


def try_read_csv(content_bytes):
    for encoding in ['utf-8-sig', 'utf-8', 'gbk', 'gb2312', 'gb18030', 'latin1']:
        try:
            text = content_bytes.decode(encoding)
            import io
            reader = csv.DictReader(io.StringIO(text))
            rows = list(reader)
            if rows:
                return rows
        except (UnicodeDecodeError, csv.Error):
            continue
    return []


def extract_year_month(date_str):
    if not date_str:
        return None
    date_str = str(date_str).strip()
    for sep in ['/', '-']:
        if sep in date_str:
            parts = date_str.split(sep)
            try:
                year = int(parts[0])
                month = int(parts[1])
                return (year, month)
            except (IndexError, ValueError):
                continue
    return None


def extract_kpis(person):
    kpis = []
    for i in range(1, 8):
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
        kpis.append({'name': name, 'weight': weight})
    return kpis


def create_form(person, month_num, year=None):
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    month_cn = MONTH_CN.get(month_num, f'{month_num}月')
    year_prefix = f'{year}年' if year else ''
    name = person.get('人员', '未知').strip()
    dept_full = person.get('部门', '').strip()
    dept = simplify_dept(dept_full)

    kpis = extract_kpis(person)
    if not kpis:
        kpis = [{'name': '(无考核项)', 'weight': '1'}]

    num_kpi = len(kpis)
    kpi_header_row = 4
    kpi_start_row = 5
    kpi_end_row = kpi_start_row + num_kpi - 1

    font_title = Font(name='等线', size=11, bold=True)
    font_info = Font(name='等线', size=9)
    font_header = Font(name='等线', size=9, bold=True)
    font_normal = Font(name='等线', size=9)
    font_footer = Font(name='等线', size=9)
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    thin = Side(style='thin')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    col_widths = {'A': 10, 'B': 6, 'C': 15, 'D': 55, 'E': 8, 'F': 8, 'G': 10}
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.merge_cells('A1:G1')
    ws['A1'].value = f'{dept}{year_prefix}{month_cn}绩效考核表'
    ws['A1'].font = font_title
    ws['A1'].alignment = align_center
    ws.row_dimensions[1].height = 30

    ws.merge_cells('A2:G2')
    ws['A2'].value = f'员工编号：________________        姓名：{name}       部门：{dept}'
    ws['A2'].font = font_info
    ws['A2'].alignment = align_left
    ws.row_dimensions[2].height = 22

    ws.merge_cells('A3:G3')
    ws.row_dimensions[3].height = 6

    ws.merge_cells(f'A{kpi_header_row}:A{kpi_end_row}')
    ws['A4'].value = '绩效评分'
    ws['A4'].font = font_header
    ws['A4'].alignment = align_center
    ws.merge_cells(f'B{kpi_header_row}:B{kpi_end_row}')

    for col_letter, header in zip(['C', 'D', 'E', 'F', 'G'],
                                   ['关键目标', '考核标准', '权重', '评分', '评分说明']):
        cell = ws[f'{col_letter}4']
        cell.value = header
        cell.font = font_header
        cell.alignment = align_center

    for idx, kpi in enumerate(kpis):
        row = kpi_start_row + idx
        ws[f'C{row}'].value = '配合完成其他工作' if is_coop_kpi(kpi['name']) else '完成既定目标'
        ws[f'C{row}'].font = font_normal
        ws[f'C{row}'].alignment = align_center
        ws[f'D{row}'].value = kpi['name']
        ws[f'D{row}'].font = font_normal
        ws[f'D{row}'].alignment = align_left
        try:
            ws[f'E{row}'].value = float(kpi['weight'])
        except (ValueError, TypeError):
            ws[f'E{row}'].value = kpi['weight']
        ws[f'E{row}'].font = font_normal
        ws[f'E{row}'].alignment = align_center
        text_len = len(kpi['name'])
        line_count = max(1, text_len // 40 + kpi['name'].count('\n') + 1)
        ws.row_dimensions[row].height = max(22, min(80, line_count * 18))

    for r in range(kpi_header_row, kpi_end_row + 1):
        for col in 'ABCDEFG':
            ws[f'{col}{r}'].border = border_all

    r = kpi_end_row + 1
    footers = [
        ('评分标准：单项满分均为100分，单项打分需为整数，结果保留到小数点后一位。', 1, 22),
        ('考核要求：在试用期内，需按照部门领导根据岗位职责及工作目标下达的月度绩效任务要求完成工作；若乙方当月绩效未达到试用期绩效标准，视为不符合试用期录用条件。\n', 1, 40),
        ('本人认可并接受以上绩效目标及考核标准.\n\n签字：____________________                                         日期：_______________________', 1, 55),
    ]
    for text, span, height in footers:
        ws.merge_cells(f'B{r}:G{r}')
        ws[f'B{r}'].value = text
        ws[f'B{r}'].font = font_footer
        ws[f'B{r}'].alignment = align_left
        ws.row_dimensions[r].height = height
        r += span

    interview_start = r
    interview_sections = [
        ('考核上级评语：\n签字：____________________                                         日期：_______________________', 2, 40),
        ('员工意见：\n签字：____________________                                         日期：_______________________', 2, 40),
        ('考核上级的主管领导评语：\n签字：____________________                                         日期：_______________________', 2, 40),
        ('面谈说明：\n1.若员工与考核上级意见一致，双方签字确认后，由考核上级提交至人力资源部备案；\n2.若员工与考核上级意见不一致，由考核上级将结果反馈至人力资源部，由人力资源部提交考核上级的主管领导进行复议，最终由员工签字认可。', 1, 55),
    ]
    for text, span, height in interview_sections:
        if span > 1:
            ws.merge_cells(f'B{r}:G{r + span - 1}')
            ws.row_dimensions[r + 1].height = height
        else:
            ws.merge_cells(f'B{r}:G{r}')
        ws[f'B{r}'].value = text
        ws[f'B{r}'].font = font_footer
        ws[f'B{r}'].alignment = align_left
        ws.row_dimensions[r].height = height
        r += span

    interview_end = r - 1
    ws.merge_cells(f'A{interview_start}:A{interview_end}')
    ws[f'A{interview_start}'].value = '绩效面谈'
    ws[f'A{interview_start}'].font = font_header
    ws[f'A{interview_start}'].alignment = align_center

    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = 'portrait'
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    buf = tempfile.SpooledTemporaryFile(max_size=1024 * 1024)
    wb.save(buf)
    buf.seek(0)
    return f'{name}-{month_cn}绩效考核表.xlsx', buf.read()


# ── HTML 页面 ──

HTML_PAGE = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>绩效考核表填写工具</title>
<style>
* { margin: 0; padding: 0; box-sizing: border-box; }
body { font-family: -apple-system, "PingFang SC", "Microsoft YaHei", sans-serif;
       background: #f0f2f5; min-height: 100vh; display: flex; align-items: center;
       justify-content: center; }
.card { background: #fff; border-radius: 12px; box-shadow: 0 2px 12px rgba(0,0,0,0.08);
        padding: 40px; max-width: 520px; width: 90%; }
h1 { font-size: 22px; color: #1a1a1a; margin-bottom: 8px; }
.desc { color: #888; font-size: 14px; margin-bottom: 28px; }
.step { margin-bottom: 24px; }
.step-label { font-size: 14px; font-weight: 600; color: #333; margin-bottom: 8px; }
.step-label span { background: #4f46e5; color: #fff; border-radius: 50%;
                   display: inline-block; width: 22px; height: 22px; text-align: center;
                   line-height: 22px; font-size: 12px; margin-right: 6px; }
.upload-area { border: 2px dashed #d9d9d9; border-radius: 8px; padding: 32px;
               text-align: center; cursor: pointer; transition: all 0.2s; }
.upload-area:hover { border-color: #4f46e5; background: #faf5ff; }
.upload-area.loaded { border-color: #52c41a; background: #f6ffed; }
.upload-area p { color: #999; font-size: 14px; }
.upload-area .filename { color: #333; font-weight: 600; font-size: 15px; margin-top: 4px; }
select { width: 100%; padding: 10px 12px; border: 1px solid #d9d9d9; border-radius: 8px;
         font-size: 15px; background: #fff; color: #333; appearance: none;
         background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'%3E%3Cpath fill='%23999' d='M6 8L1 3h10z'/%3E%3C/svg%3E");
         background-repeat: no-repeat; background-position: right 12px center; }
select:disabled { opacity: 0.4; cursor: not-allowed; }
.btn { width: 100%; padding: 12px; border: none; border-radius: 8px; font-size: 16px;
       font-weight: 600; cursor: pointer; transition: all 0.2s; margin-top: 8px; }
.btn-primary { background: #4f46e5; color: #fff; }
.btn-primary:hover { background: #4338ca; }
.btn-primary:disabled { background: #c7c7c7; cursor: not-allowed; }
.result { margin-top: 20px; padding: 16px; border-radius: 8px; background: #f6ffed;
          border: 1px solid #b7eb8f; display: none; }
.result h3 { color: #389e0d; font-size: 16px; margin-bottom: 8px; }
.result p { color: #555; font-size: 14px; line-height: 1.6; }
.loader { display: none; text-align: center; padding: 20px; }
.loader p { color: #666; margin-top: 8px; }
.spinner { width: 32px; height: 32px; border: 3px solid #e5e7eb; border-top-color: #4f46e5;
           border-radius: 50%; animation: spin 0.8s linear infinite; margin: 0 auto; }
@keyframes spin { to { transform: rotate(360deg); } }
</style>
</head>
<body>
<div class="card">
  <h1>绩效考核表自动填写</h1>
  <p class="desc">上传CSV绩效数据，选择月份，一键生成个人绩效考核表</p>

  <div class="step">
    <div class="step-label"><span>1</span> 上传CSV绩效数据文件</div>
    <div class="upload-area" id="dropZone" onclick="document.getElementById('csvFile').click()">
      <p id="uploadText">点击选择文件 或 拖拽文件到此处</p>
      <p id="fileName" class="filename"></p>
    </div>
    <input type="file" id="csvFile" accept=".csv" style="display:none">
  </div>

  <div class="step">
    <div class="step-label"><span>2</span> 选择考核月份</div>
    <select id="monthSelect" disabled>
      <option>请先上传CSV文件</option>
    </select>
    <p id="monthInfo" style="color:#888;font-size:13px;margin-top:4px;"></p>
  </div>

  <button class="btn btn-primary" id="genBtn" disabled onclick="generate()">生成绩效考核表</button>

  <div class="loader" id="loader">
    <div class="spinner"></div>
    <p id="loaderText">正在生成...</p>
  </div>

  <div class="result" id="result">
    <h3>生成完成！</h3>
    <p id="resultInfo"></p>
  </div>
</div>

<script>
const dropZone = document.getElementById('dropZone');
const csvFile = document.getElementById('csvFile');
const monthSelect = document.getElementById('monthSelect');
const monthInfo = document.getElementById('monthInfo');
const genBtn = document.getElementById('genBtn');
const loader = document.getElementById('loader');
const result = document.getElementById('result');

dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.style.borderColor = '#4f46e5'; });
dropZone.addEventListener('dragleave', () => { dropZone.style.borderColor = '#d9d9d9'; });
dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.style.borderColor = '#d9d9d9';
    if (e.dataTransfer.files.length) uploadFile(e.dataTransfer.files[0]);
});

csvFile.addEventListener('change', () => { if (csvFile.files.length) uploadFile(csvFile.files[0]); });

function uploadFile(file) {
    const formData = new FormData();
    formData.append('file', file);
    result.style.display = 'none';

    fetch('/upload', { method: 'POST', body: formData })
        .then(r => r.json())
        .then(data => {
            if (data.error) { alert(data.error); return; }
            document.getElementById('uploadText').textContent = '文件已加载';
            document.getElementById('fileName').textContent = file.name + ' (' + data.total + ' 条记录)';
            dropZone.classList.add('loaded');

            monthSelect.innerHTML = '';
            data.months.forEach(m => {
                const opt = document.createElement('option');
                opt.value = m.key;
                opt.textContent = m.name + ' (' + m.count + ' 人)';
                monthSelect.appendChild(opt);
            });
            monthSelect.disabled = false;
            genBtn.disabled = false;
            monthInfo.textContent = '';
        })
        .catch(() => alert('上传失败'));
}

function generate() {
    const month = monthSelect.value;
    if (!month) return;

    genBtn.disabled = true;
    loader.style.display = 'block';
    result.style.display = 'none';

    fetch('/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ key: month })
    })
    .then(r => {
        if (!r.ok) throw new Error('生成失败');
        return r.blob();
    })
    .then(blob => {
        loader.style.display = 'none';
        genBtn.disabled = false;
        result.style.display = 'block';

        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const monthText = monthSelect.options[monthSelect.selectedIndex].textContent.split(' ')[0];
        a.href = url;
        a.download = monthText + '绩效考核表.zip';
        a.click();
        URL.revokeObjectURL(url);

        const size = (blob.size / 1024).toFixed(1);
        document.getElementById('resultInfo').textContent = '已自动下载 ZIP 文件 (' + size + ' KB)，请解压后查看。';
    })
    .catch(err => {
        loader.style.display = 'none';
        genBtn.disabled = false;
        alert('生成失败: ' + err.message);
    });
}
</script>
</body>
</html>'''


# ── Web 服务器 ──

csv_storage = {'data': None}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass  # 静默日志

    def do_GET(self):
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.end_headers()
        self.wfile.write(HTML_PAGE.encode('utf-8'))

    def do_POST(self):
        parsed = urlparse(self.path)

        if parsed.path == '/upload':
            content_type = self.headers.get('Content-Type', '')
            boundary = content_type.split('boundary=')[-1].encode()
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length)

            # 简单解析 multipart，提取文件内容
            parts = body.split(b'--' + boundary)
            file_content = None
            for part in parts:
                if b'filename=' in part:
                    header_end = part.find(b'\r\n\r\n')
                    if header_end > 0:
                        file_content = part[header_end + 4:]
                        if file_content.endswith(b'\r\n'):
                            file_content = file_content[:-2]
                    break

            if not file_content:
                self._json({'error': '未找到文件'})
                return

            data = try_read_csv(file_content)
            if not data:
                self._json({'error': 'CSV文件为空或编码不支持'})
                return

            csv_storage['data'] = data

            # 统计每月人数（带年份）
            month_counts = {}
            for row in data:
                ym = extract_year_month(row.get('考核月份', ''))
                if ym:
                    month_counts[ym] = month_counts.get(ym, 0) + 1

            months = []
            for (year, month) in sorted(month_counts.keys(), reverse=True):
                months.append({
                    'year': year,
                    'month': month,
                    'key': f'{year}-{month}',
                    'name': f'{year}年{MONTH_CN.get(month, str(month) + "月")}',
                    'count': month_counts[(year, month)]
                })

            self._json({'total': len(data), 'months': months})

        elif parsed.path == '/generate':
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length)
            params = json.loads(body)
            key = params.get('key', '')
            try:
                year, month = int(key.split('-')[0]), int(key.split('-')[1])
            except (ValueError, IndexError):
                self._json({'error': '参数错误'})
                return

            data = csv_storage.get('data', [])
            filtered = [row for row in data if extract_year_month(row.get('考核月份', '')) == (year, month)]

            if not filtered:
                self._json({'error': '该月没有数据'})
                return

            # 生成 zip
            zip_buf = tempfile.SpooledTemporaryFile(max_size=10 * 1024 * 1024)
            with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
                for person in filtered:
                    filename, content = create_form(person, month, year)
                    zf.writestr(filename, content)

            zip_buf.seek(0)
            zip_data = zip_buf.read()

            self.send_response(200)
            self.send_header('Content-Type', 'application/zip')
            self.send_header('Content-Disposition', 'attachment; filename="performance.zip"')
            self.send_header('Content-Length', str(len(zip_data)))
            self.end_headers()
            self.wfile.write(zip_data)

    def _json(self, obj):
        self.send_response(200)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.end_headers()
        self.wfile.write(json.dumps(obj, ensure_ascii=False).encode('utf-8'))


def main():
    port = 18239
    server = HTTPServer(('127.0.0.1', port), Handler)

    url = f'http://127.0.0.1:{port}'
    print(f'绩效考核表填写工具已启动')
    print(f'浏览器将自动打开: {url}')
    print(f'关闭此窗口即可退出')

    # 1秒后自动打开浏览器
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    server.server_close()


if __name__ == '__main__':
    main()
