"""
股票选股策略回测工具 V1
Flask 后端 API
"""

import re
import os
import io
import tempfile
import traceback
from datetime import datetime

import pandas as pd
import akshare as ak
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, request, jsonify, send_file, render_template
from flask_cors import CORS

app = Flask(__name__)
CORS(app)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB

# ─────────────────────────────────────────────
# 股票代码识别
# ─────────────────────────────────────────────

STOCK_CODE_RE = re.compile(r'\b(?:SH|SZ|sh|sz)?([036]\d{5}|6\d{5})\b')


def _normalize(raw: str) -> str:
    return re.sub(r'\D', '', raw)[-6:]


def codes_from_text(text: str) -> list[str]:
    seen, result = set(), []
    for m in STOCK_CODE_RE.finditer(text):
        c = _normalize(m.group())
        if c not in seen:
            seen.add(c)
            result.append(c)
    return result


def codes_from_excel_bytes(data: bytes, filename: str) -> list[str]:
    ext = os.path.splitext(filename)[1].lower()
    buf = io.BytesIO(data)
    if ext == '.csv':
        dfs = [pd.read_csv(buf, dtype=str, header=None)]
    else:
        xl = pd.ExcelFile(buf)
        dfs = [xl.parse(s, dtype=str, header=None) for s in xl.sheet_names]

    seen, result = set(), []
    for df in dfs:
        for col in df.columns:
            for val in df[col].dropna():
                for m in STOCK_CODE_RE.finditer(str(val)):
                    c = _normalize(m.group())
                    if c not in seen:
                        seen.add(c)
                        result.append(c)
    return result


def codes_from_image_bytes(data: bytes) -> list[str]:
    from PIL import Image
    import pytesseract
    img = Image.open(io.BytesIO(data))
    img = img.resize((img.width * 2, img.height * 2))
    text = pytesseract.image_to_string(img, lang='chi_sim+eng')
    return codes_from_text(text)


# ─────────────────────────────────────────────
# 股票名称查询
# ─────────────────────────────────────────────

_stock_info_cache: dict[str, str] = {}


def get_stock_name(code: str) -> str:
    if code in _stock_info_cache:
        return _stock_info_cache[code]
    try:
        df = ak.stock_individual_info_em(symbol=code)
        name_row = df[df['item'] == '股票简称']
        if not name_row.empty:
            name = str(name_row.iloc[0]['value'])
            _stock_info_cache[code] = name
            return name
    except Exception:
        pass
    # 备用：从A股列表查询
    try:
        info = ak.stock_info_a_code_name()
        row = info[info['code'] == code]
        if not row.empty:
            name = str(row.iloc[0]['name'])
            _stock_info_cache[code] = name
            return name
    except Exception:
        pass
    return code  # 查不到则返回代码本身


# ─────────────────────────────────────────────
# 交易日历 & K线
# ─────────────────────────────────────────────

def get_trading_days(start_date: str, n: int) -> list[str]:
    """返回 start_date 之后 n 个交易日（格式 YYYY-MM-DD）"""
    cal = ak.tool_trade_date_hist_sina()
    dates = pd.to_datetime(cal['trade_date']).dt.strftime('%Y%m%d').tolist()
    future = [d for d in dates if d > start_date]
    if len(future) < n:
        raise ValueError(f"交易日历数据不足，仅有 {len(future)} 个交易日")
    selected = future[:n]
    return [f"{d[:4]}-{d[4:6]}-{d[6:]}" for d in selected]


def fetch_kline(code: str, begin: str, end: str) -> pd.DataFrame | None:
    """返回 [date, open, close, change_pct] DataFrame，change_pct 单位 %"""
    begin_s = begin.replace('-', '')
    end_s = end.replace('-', '')
    try:
        df = ak.stock_zh_a_hist(
            symbol=code, period='daily',
            start_date=begin_s, end_date=end_s, adjust='qfq'
        )
        if df is None or df.empty:
            return None
        df = df[['日期', '开盘', '收盘', '涨跌幅']].copy()
        df.columns = ['date', 'open', 'close', 'change_pct']
        df['date'] = pd.to_datetime(df['date']).dt.strftime('%Y-%m-%d')
        df['change_pct'] = pd.to_numeric(df['change_pct'], errors='coerce')
        return df
    except Exception as e:
        print(f"  [WARN] {code} fetch failed: {e}")
        return None


# ─────────────────────────────────────────────
# Excel 生成
# ─────────────────────────────────────────────

C_RED    = "FFEF5350"
C_GREEN  = "FF26A69A"
C_GRAY   = "FFB0BEC5"
C_HEADER = "FF0D2137"
C_SUMROW = "FF162840"
C_WHITE  = "FFFFFFFF"
C_LIGHT  = "FFF0F4F8"

_thin = Side(style='thin', color="FFD0D9E3")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _color(val) -> str | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    return C_RED if val > 0 else (C_GREEN if val < 0 else C_GRAY)


def build_excel(
    data: dict[str, pd.DataFrame],
    names: dict[str, str],
    trading_days: list[str],
    start_date: str,
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "每日涨跌汇总"

    codes = list(data.keys())
    # 列标题：代码+名字
    col_labels = [f"{c}\n{names.get(c, c)}" for c in codes]
    headers = ['交易日期', '序号'] + col_labels + ['涨跌家数\n(涨-跌)', '日均涨跌幅']

    # 首行标题
    total_cols = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws['A1'] = f"选股回测 · 起始日期 {start_date} · 后续 {len(trading_days)} 个交易日"
    ws['A1'].font = Font(name='Microsoft YaHei', bold=True, size=12, color=C_WHITE)
    ws['A1'].fill = PatternFill('solid', fgColor=C_HEADER)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    # 表头行
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=ci, value=h)
        cell.font = Font(name='Microsoft YaHei', bold=True, size=9, color=C_WHITE)
        cell.fill = PatternFill('solid', fgColor=C_HEADER)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[2].height = 42

    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    for ri, day in enumerate(trading_days, 3):
        bg = C_LIGHT if (ri % 2 == 0) else C_WHITE
        # 日期
        c = ws.cell(row=ri, column=1, value=day)
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.fill = PatternFill('solid', fgColor=bg)
        c.border = BORDER
        c.font = Font(name='Microsoft YaHei', size=9)
        # 序号
        c2 = ws.cell(row=ri, column=2, value=ri - 2)
        c2.alignment = Alignment(horizontal='center', vertical='center')
        c2.fill = PatternFill('solid', fgColor=bg)
        c2.border = BORDER
        c2.font = Font(name='Microsoft YaHei', size=9)

        day_vals = []
        for idx, code in enumerate(codes):
            df = data.get(code)
            val = None
            if df is not None:
                row = df[df['date'] == day]
                if not row.empty:
                    val = row.iloc[0]['change_pct']
            day_vals.append(val)

            ci = 3 + idx
            cell = ws.cell(row=ri, column=ci)
            if val is not None and not pd.isna(val):
                cell.value = val / 100
                cell.number_format = '+0.00%;-0.00%;0.00%'
                clr = _color(val)
                if clr:
                    cell.fill = PatternFill('solid', fgColor=clr)
                    cell.font = Font(name='Microsoft YaHei', size=9, bold=True, color=C_WHITE)
                else:
                    cell.fill = PatternFill('solid', fgColor=C_GRAY)
                    cell.font = Font(name='Microsoft YaHei', size=9, color=C_WHITE)
            else:
                cell.value = '-'
                cell.fill = PatternFill('solid', fgColor=bg)
                cell.font = Font(name='Microsoft YaHei', size=9, color="FF999999")
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER

        # 涨跌家数
        valid = [v for v in day_vals if v is not None and not pd.isna(v)]
        up, dn = sum(1 for v in valid if v > 0), sum(1 for v in valid if v < 0)
        score = up - dn
        sc = ws.cell(row=ri, column=3 + len(codes), value=f"+{score}" if score > 0 else str(score))
        sc.alignment = Alignment(horizontal='center', vertical='center')
        sc.border = BORDER
        clr = _color(score)
        sc.fill = PatternFill('solid', fgColor=clr) if clr else PatternFill('solid', fgColor=C_GRAY)
        sc.font = Font(name='Microsoft YaHei', size=9, bold=True, color=C_WHITE)

        # 日均涨跌幅
        avg_val = (sum(valid) / len(valid)) if valid else None
        ac = ws.cell(row=ri, column=4 + len(codes))
        if avg_val is not None:
            ac.value = avg_val / 100
            ac.number_format = '+0.00%;-0.00%;0.00%'
            clr = _color(avg_val)
            ac.fill = PatternFill('solid', fgColor=clr) if clr else PatternFill('solid', fgColor=C_GRAY)
            ac.font = Font(name='Microsoft YaHei', size=9, bold=True, color=C_WHITE)
        else:
            ac.value = '-'
            ac.fill = PatternFill('solid', fgColor=bg)
            ac.font = Font(name='Microsoft YaHei', size=9, color="FF999999")
        ac.alignment = Alignment(horizontal='center', vertical='center')
        ac.border = BORDER

    # 汇总行
    sr = len(trading_days) + 3
    ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=2)
    ws.cell(row=sr, column=1, value='区间累计').font = Font(name='Microsoft YaHei', bold=True, color=C_WHITE, size=10)
    ws.cell(row=sr, column=1).fill = PatternFill('solid', fgColor=C_SUMROW)
    ws.cell(row=sr, column=1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=sr, column=1).border = BORDER
    ws.row_dimensions[sr].height = 24

    for idx, code in enumerate(codes):
        ci = 3 + idx
        col_letter = get_column_letter(ci)
        cell = ws.cell(row=sr, column=ci, value=f'=SUM({col_letter}3:{col_letter}{sr-1})')
        cell.number_format = '+0.00%;-0.00%;0.00%'
        cell.font = Font(name='Microsoft YaHei', bold=True, color=C_WHITE, size=10)
        cell.fill = PatternFill('solid', fgColor=C_SUMROW)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDER

    for extra_ci in [3 + len(codes), 4 + len(codes)]:
        col_letter = get_column_letter(extra_ci)
        cell = ws.cell(row=sr, column=extra_ci, value=f'=SUM({col_letter}3:{col_letter}{sr-1})')
        cell.number_format = '+0.00%;-0.00%;0.00%'
        cell.font = Font(name='Microsoft YaHei', bold=True, color=C_WHITE, size=10)
        cell.fill = PatternFill('solid', fgColor=C_SUMROW)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDER

    # 列宽
    ws.column_dimensions['A'].width = 13
    ws.column_dimensions['B'].width = 7
    for i in range(len(codes)):
        ws.column_dimensions[get_column_letter(3 + i)].width = 13
    ws.column_dimensions[get_column_letter(3 + len(codes))].width = 14
    ws.column_dimensions[get_column_letter(4 + len(codes))].width = 13
    ws.freeze_panes = 'C3'

    # 个股详情 Sheet
    for code in codes:
        df = data.get(code)
        name = names.get(code, code)
        sheet_title = f"{code}_{name}"[:31]
        ws2 = wb.create_sheet(title=sheet_title)
        detail_hdrs = ['交易日期', '开盘价', '收盘价', '涨跌幅']
        for ci, h in enumerate(detail_hdrs, 1):
            cell = ws2.cell(row=1, column=ci, value=h)
            cell.font = Font(name='Microsoft YaHei', bold=True, color=C_WHITE, size=9)
            cell.fill = PatternFill('solid', fgColor=C_HEADER)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER
        ws2.row_dimensions[1].height = 22
        ws2.column_dimensions['A'].width = 13
        ws2.column_dimensions['B'].width = 10
        ws2.column_dimensions['C'].width = 10
        ws2.column_dimensions['D'].width = 12

        if df is not None:
            for ri, row in enumerate(df.itertuples(index=False), 2):
                bg = C_LIGHT if ri % 2 == 0 else C_WHITE
                for ci, val in enumerate([row.date, row.open, row.close], 1):
                    c = ws2.cell(row=ri, column=ci, value=val)
                    c.border = BORDER
                    c.fill = PatternFill('solid', fgColor=bg)
                    c.font = Font(name='Microsoft YaHei', size=9)
                    c.alignment = Alignment(horizontal='center', vertical='center')
                pct_cell = ws2.cell(row=ri, column=4)
                if row.change_pct is not None and not pd.isna(row.change_pct):
                    pct_cell.value = row.change_pct / 100
                    pct_cell.number_format = '+0.00%;-0.00%;0.00%'
                    clr = _color(row.change_pct)
                    if clr:
                        pct_cell.fill = PatternFill('solid', fgColor=clr)
                        pct_cell.font = Font(name='Microsoft YaHei', size=9, bold=True, color=C_WHITE)
                else:
                    pct_cell.value = '-'
                    pct_cell.fill = PatternFill('solid', fgColor=bg)
                    pct_cell.font = Font(name='Microsoft YaHei', size=9)
                pct_cell.border = BORDER
                pct_cell.alignment = Alignment(horizontal='center', vertical='center')

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────
# API 路由
# ─────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/parse-codes', methods=['POST'])
def parse_codes():
    """解析上传文件或文本中的股票代码"""
    codes = []
    try:
        if 'file' in request.files:
            f = request.files['file']
            data = f.read()
            fname = f.filename.lower()
            if fname.endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.webp')):
                codes = codes_from_image_bytes(data)
            else:
                codes = codes_from_excel_bytes(data, fname)
        elif request.json and 'text' in request.json:
            codes = codes_from_text(request.json['text'])
        else:
            return jsonify({'error': '无效请求'}), 400

        # 同时查询股票名称
        names = {}
        for c in codes:
            names[c] = get_stock_name(c)

        return jsonify({'codes': codes, 'names': names})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/backtest', methods=['POST'])
def backtest():
    """执行回测并返回 Excel 文件"""
    try:
        codes = request.form.getlist('codes')
        start_date = request.form.get('start_date', '').replace('-', '')
        n_days = int(request.form.get('n_days', 20))

        if not codes:
            return jsonify({'error': '请提供股票代码'}), 400
        if not start_date:
            return jsonify({'error': '请提供起始日期'}), 400

        datetime.strptime(start_date, '%Y%m%d')

        trading_days = get_trading_days(start_date, n_days)
        begin = trading_days[0]
        end = trading_days[-1]

        # 查股票名称
        names = {c: get_stock_name(c) for c in codes}

        # 拉 K 线
        data = {}
        for code in codes:
            data[code] = fetch_kline(code, begin, end)

        excel_bytes = build_excel(data, names, trading_days, start_date)

        fname = f"回测结果_{start_date}_{n_days}日_{len(codes)}只.xlsx"
        return send_file(
            io.BytesIO(excel_bytes),
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=fname
        )

    except Exception as e:
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/api/stock-name/<code>')
def stock_name(code):
    return jsonify({'code': code, 'name': get_stock_name(code)})


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
