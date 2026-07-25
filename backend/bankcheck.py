# -*- coding: utf-8 -*-
"""
银行流水检验工具 - bankcheck.py
功能：
  1. 用户选择一个文件夹
  2. 在同路径下复制一份，命名为"原名＋检验版"（重复执行时安全处理）
  3. 对复制后的文件夹递归扫描所有 Excel 文件（.xlsx 和 .xls），排除无关文件
  4. 根据文件名前缀判断银行类型，提取指定列
  5. 生成唯一ID，去重后合并输出总表
  6. 输出异常清单
  7. 仅删除完全成功处理的 Excel 文件，保留所有异常文件

当前支持的银行：北京银行、东亚银行
"""

import os
import sys
import re
import shutil
import uuid
import logging
import tempfile
from datetime import datetime, date
from collections import defaultdict

import openpyxl
import pandas as pd

# ──────────────────────────────────────────────
# tkinter 兼容：尝试导入并安全测试，失败则回退命令行模式
# ──────────────────────────────────────────────

def _verify_tkinter():
    import subprocess
    import sys
    try:
        code = "import tkinter; tkinter.Tk().destroy()"
        result = subprocess.run([sys.executable, '-c', code], capture_output=True, text=True, timeout=5)
        return result.returncode == 0
    except Exception:
        return False

HAS_TKINTER = False
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    if _verify_tkinter():
        HAS_TKINTER = True
    else:
        tk = None
except (ImportError, ModuleNotFoundError):
    tk = None


def cli_askdirectory(title='请选择文件夹'):
    print(f'\n{title}')
    path = input('请输入文件夹路径: ').strip().strip('"').strip("'")
    if path and os.path.isdir(path):
        return path
    return ''


def cli_showinfo(title, message):
    print(f'\n[{title}] {message}')


def cli_showwarning(title, message):
    print(f'\n[警告 - {title}] {message}')


def gui_askdirectory(title='请选择银行流水文件夹'):
    root = tk.Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title=title)
    if not folder:
        messagebox.showinfo('提示', '未选择文件夹，程序退出。')
    root.destroy()
    return folder


def gui_showinfo(title, message):
    root = tk.Tk()
    root.withdraw()
    messagebox.showinfo(title, message)
    root.destroy()


def gui_showwarning(title, message):
    root = tk.Tk()
    root.withdraw()
    messagebox.showwarning(title, message)
    root.destroy()


if HAS_TKINTER:
    ask_directory = gui_askdirectory
    show_info = gui_showinfo
    show_warning = gui_showwarning
else:
    ask_directory = cli_askdirectory
    show_info = cli_showinfo
    show_warning = cli_showwarning


# ──────────────────────────────────────────────
# 日志配置
# ──────────────────────────────────────────────

def get_script_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def setup_logging():
    log_dir = get_script_dir()
    log_file = os.path.join(log_dir, 'bankcheck.log')

    logger = logging.getLogger('bankcheck')
    logger.setLevel(logging.DEBUG)

    if logger.handlers:
        return logger

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_fmt = logging.Formatter(
        '[%(asctime)s] %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )
    console_handler.setFormatter(console_fmt)

    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.DEBUG)
    file_fmt = logging.Formatter(
        '[%(asctime)s] %(levelname)s [%(funcName)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )
    file_handler.setFormatter(file_fmt)

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)

    logger.info('日志系统初始化完成，日志文件: %s', log_file)
    if not HAS_TKINTER:
        logger.info('未检测到 tkinter，将使用命令行交互模式')
    return logger


def get_logger():
    return logging.getLogger('bankcheck')


# ──────────────────────────────────────────────
# 工具函数：字符串/数值清洗
# ──────────────────────────────────────────────

def normalize_fullwidth_to_halfwidth(text):
    """全角字符转半角"""
    if not isinstance(text, str):
        return text
    result = []
    for char in text:
        code = ord(char)
        if code == 0x3000:
            code = 0x0020
        elif 0xFF01 <= code <= 0xFF5E:
            code -= 0xFEE0
        result.append(chr(code))
    return ''.join(result)


def clean_account(account_str):
    """
    清洗银行账号：
    - 转字符串
    - 全角转半角
    - 去除前后空白、制表符、换行
    - 去除内部空格
    - 如果是纯数字浮点数（如 1234567890.0），转为整数再转字符串
    """
    if account_str is None:
        return ''
    s = str(account_str)
    s = normalize_fullwidth_to_halfwidth(s)
    s = s.strip().strip('\t').strip('\n').strip('\r')
    s = re.sub(r'\s+', '', s)
    if not s:
        return ''
    if re.match(r'^\d+\.0+$', s):
        s = s.split('.')[0]
    return s


def clean_amount(value):
    """
    清洗金额值：
    - 处理千分位逗号、空格、人民币符号¥/￥/$
    - 处理括号表示负数 (123) -> -123
    - 返回 float 或 None
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        if pd.isna(value):
            return None
        return float(value)
    s = str(value).strip()
    if not s:
        return None
    s = normalize_fullwidth_to_halfwidth(s)
    s = s.replace(',', '').replace(' ', '').replace('¥', '').replace('￥', '').replace('$', '')
    negative = False
    if s.startswith('(') and s.endswith(')'):
        negative = True
        s = s[1:-1]
    if s.startswith('-'):
        negative = True
        s = s[1:]
    if s.startswith('+'):
        s = s[1:]
    try:
        num = float(s)
        return -num if negative else num
    except (ValueError, TypeError):
        return None


def normalize_date(value):
    """
    统一日期格式为 'YYYY-MM-DD' 字符串。
    支持：datetime对象、date对象、Excel序列号数字、字符串。
    解析失败返回 None（调用方应将该行视为数据异常行）。
    """
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, date):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, (int, float)):
        if pd.isna(value):
            return None
        try:
            from openpyxl.utils.datetime import from_excel
            dt = from_excel(value)
            return dt.strftime('%Y-%m-%d')
        except Exception:
            try:
                dt = datetime(1899, 12, 30) + pd.Timedelta(days=float(value))
                return dt.strftime('%Y-%m-%d')
            except Exception:
                return None
    s = str(value).strip()
    if not s:
        return None
    s = normalize_fullwidth_to_halfwidth(s)
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%Y.%m.%d', '%Y年%m月%d日', '%Y%m%d'):
        try:
            return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
        except ValueError:
            continue
    return None


def is_empty_row(cells):
    """判断一行是否全为空"""
    for cell in cells:
        v = cell.value
        if v is not None and str(v).strip() != '':
            return False
    return True


def is_summary_or_header_row(row_values):
    """判断是否是合计行、期初行、页脚说明行等非交易行"""
    text_cells = [str(v).strip() for v in row_values if v is not None]
    all_text = ' '.join(text_cells)
    keywords = ['合计', '小计', '期初', '期初余额', '承前页', '过次页',
                '页脚', '本页合计', '累计', '总计', '余额结转', '结转下页',
                '上期结转', '结转', '备注', '说明', '打印日期', '页码']
    for kw in keywords:
        if kw in all_text:
            has_amount = False
            for v in row_values:
                if clean_amount(v) is not None:
                    has_amount = True
                    break
            if not has_amount and len(text_cells) <= 3:
                return True
    return False


def is_valid_transaction_row(trade_date, payment, receipt, balance):
    """判断是否是有效交易行：至少有日期和金额字段中的一个"""
    has_date = trade_date is not None and str(trade_date).strip() != ''
    has_payment = payment is not None
    has_receipt = receipt is not None
    has_balance = balance is not None
    return has_date and (has_payment or has_receipt or has_balance)


# ──────────────────────────────────────────────
# .xls 兼容
# ──────────────────────────────────────────────

def convert_xls_to_xlsx(xls_path):
    logger = get_logger()
    try:
        import xlrd
    except ImportError:
        logger.error('处理 .xls 文件需要 xlrd 库，请运行: pip install xlrd')
        raise ImportError('缺少 xlrd 库，无法处理 .xls 文件。请运行: pip install xlrd')

    logger.info('正在将 .xls 文件转换为 .xlsx: %s', xls_path)

    xls_book = xlrd.open_workbook(xls_path)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for sheet_name in xls_book.sheet_names():
        xls_sheet = xls_book.sheet_by_name(sheet_name)
        ws = wb.create_sheet(title=sheet_name)
        for row_idx in range(xls_sheet.nrows):
            for col_idx in range(xls_sheet.ncols):
                cell_value = xls_sheet.cell_value(row_idx, col_idx)
                cell_type = xls_sheet.cell_type(row_idx, col_idx)
                if cell_type == xlrd.XL_CELL_DATE:
                    try:
                        date_tuple = xlrd.xldate_as_tuple(cell_value, xls_book.datemode)
                        cell_value = datetime(*date_tuple)
                    except Exception:
                        pass
                ws.cell(row=row_idx + 1, column=col_idx + 1, value=cell_value)

    tmp_dir = tempfile.gettempdir()
    base_name = os.path.splitext(os.path.basename(xls_path))[0]
    tmp_path = os.path.join(tmp_dir, f'{base_name}_converted.xlsx')
    wb.save(tmp_path)
    wb.close()
    xls_book.release_resources()

    logger.info('.xls 转换完成: %s -> %s', xls_path, tmp_path)
    return tmp_path


def open_workbook_compat(filepath):
    tmp_path = None
    if filepath.lower().endswith('.xls') and not filepath.lower().endswith('.xlsx'):
        tmp_path = convert_xls_to_xlsx(filepath)
        wb = openpyxl.load_workbook(tmp_path, data_only=True)
    else:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    return wb, tmp_path


def cleanup_temp_file(tmp_path):
    if tmp_path and os.path.exists(tmp_path):
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ──────────────────────────────────────────────
# 文件扫描与排除规则
# ──────────────────────────────────────────────

EXCLUDE_PATTERNS = [
    '~$',
    '.DS_Store',
    'Thumbs.db',
    'desktop.ini',
    '.tmp',
    '.temp',
]

EXCEL_EXTS = ('.xlsx', '.xls')

PROGRAM_OUTPUT_NAMES = {
    '银行流水总表.xlsx', '银行流水总表.xls',
    '异常结果清单.xlsx', '异常结果清单.xls',
    'bankcheck.log',
}

PROGRAM_OUTPUT_PREFIXES = [
    '银行流水总表',
    '异常结果清单',
]

RESIDUAL_PATTERNS = [
    r'^~?\$',
]


def should_exclude_file(filepath):
    """判断文件是否应该被排除（不作为流水文件处理）"""
    basename = os.path.basename(filepath)
    name_lower = basename.lower()

    if basename.startswith('.'):
        return True
    if basename in PROGRAM_OUTPUT_NAMES:
        return True
    for prefix in PROGRAM_OUTPUT_PREFIXES:
        if basename.startswith(prefix):
            return True
    if '主体查找表' in basename:
        return True
    if basename.startswith('~$'):
        return True
    for pat in EXCLUDE_PATTERNS:
        if name_lower.endswith(pat.lower()) or basename == pat:
            return True
    if not name_lower.endswith(EXCEL_EXTS):
        return True
    return False


def scan_excel_files(folder):
    """递归扫描文件夹中的 Excel 文件，排除无关文件"""
    logger = get_logger()
    excel_files = []
    excluded_files = []
    for root, _dirs, files in os.walk(folder):
        for f in files:
            full_path = os.path.join(root, f)
            if should_exclude_file(full_path):
                excluded_files.append(full_path)
                logger.debug('排除文件: %s', full_path)
                continue
            excel_files.append(full_path)
            logger.debug('发现待处理 Excel 文件: %s', full_path)
    logger.info('共扫描到 %d 个待处理 Excel 文件，排除 %d 个无关文件',
                len(excel_files), len(excluded_files))
    return excel_files


# ──────────────────────────────────────────────
# 银行识别
# ──────────────────────────────────────────────

BANK_PREFIXES = ['北京银行', '东亚银行']


def identify_bank(filepath):
    """
    根据文件名开头判断银行，返回银行名称或 None。
    支持文件名中包含日期、账号后四位、补打标记、作废重导等后缀。
    只要文件名最前面有明确的银行标识即可识别。
    """
    logger = get_logger()
    basename = os.path.basename(filepath)
    name_no_ext = os.path.splitext(basename)[0]
    name_clean = normalize_fullwidth_to_halfwidth(name_no_ext)

    for prefix in BANK_PREFIXES:
        if name_clean.startswith(prefix):
            logger.info('文件「%s」识别为: %s', basename, prefix)
            return prefix
    logger.warning('文件「%s」无法识别银行类型（前缀不匹配）', basename)
    return None


# ──────────────────────────────────────────────
# 主体查找（带缓存和重复检测）
# ──────────────────────────────────────────────

LOOKUP_FILE_NAMES = ['主体查找表.xlsx', '主体查找表.xls']

_lookup_cache = {}
_lookup_loaded = False
_lookup_map = {}
_lookup_duplicates = set()
_lookup_available = False


def find_lookup_file(script_dir):
    logger = get_logger()

    for name in LOOKUP_FILE_NAMES:
        candidate = os.path.join(script_dir, name)
        if os.path.isfile(candidate):
            logger.info('精确匹配到主体查找表: %s', candidate)
            return candidate

    excel_exts = ('.xlsx', '.xls')
    exclude_names = {'银行流水总表.xlsx', '银行流水总表.xls',
                     '异常结果清单.xlsx', '异常结果清单.xls'}
    excel_files = []
    for f in os.listdir(script_dir):
        if f.startswith('~$') or f.startswith('.'):
            continue
        if f in exclude_names:
            continue
        if '主体查找表' in f:
            continue
        if f.lower().endswith(excel_exts):
            excel_files.append(os.path.join(script_dir, f))

    if len(excel_files) == 1:
        logger.info('找到主体查找表（唯一 Excel 文件）: %s', excel_files[0])
        return excel_files[0]
    elif len(excel_files) == 0:
        logger.warning('程序目录下未找到任何 Excel 文件作为主体查找表')
    else:
        logger.warning(
            '程序目录下存在 %d 个 Excel 文件，无法确定唯一查找表: %s。'
            '建议将查找表文件命名为 "主体查找表.xlsx"',
            len(excel_files),
            [os.path.basename(f) for f in excel_files],
        )
    return None


def load_lookup_table(lookup_file):
    """
    加载主体查找表到内存，返回 (账号->主体 映射, 重复账号集合)。
    结果会缓存，避免重复读取。
    """
    global _lookup_loaded, _lookup_map, _lookup_duplicates, _lookup_available
    logger = get_logger()

    if _lookup_loaded:
        return _lookup_map, _lookup_duplicates

    _lookup_map = {}
    _lookup_duplicates = set()
    _lookup_available = False
    account_counts = defaultdict(list)

    if not lookup_file or not os.path.exists(lookup_file):
        logger.warning('主体查找表不存在或未指定')
        _lookup_loaded = True
        _lookup_available = False
        return _lookup_map, _lookup_duplicates

    tmp_path = None
    try:
        wb, tmp_path = open_workbook_compat(lookup_file)
        ws = wb.active
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=2):
            account_cell = row[1] if len(row) > 1 else None
            subject_cell = row[0] if len(row) > 0 else None
            if account_cell is None or account_cell.value is None:
                continue
            raw_account = str(account_cell.value)
            cleaned = clean_account(raw_account)
            if not cleaned:
                continue
            subject = subject_cell.value if subject_cell else ''
            subject = str(subject).strip() if subject else ''
            account_counts[cleaned].append(subject)

        wb.close()
    except Exception as e:
        logger.error('读取主体查找表「%s」时发生错误: %s', lookup_file, e, exc_info=True)
    finally:
        cleanup_temp_file(tmp_path)

    for account, subjects in account_counts.items():
        if len(subjects) > 1:
            _lookup_duplicates.add(account)
            logger.warning('查找表中账号「%s」重复出现 %d 次: %s',
                           account, len(subjects), subjects)
        _lookup_map[account] = subjects[0] if subjects else ''

    logger.info('主体查找表加载完成，共 %d 条映射，%d 个重复账号',
                len(_lookup_map), len(_lookup_duplicates))
    _lookup_loaded = True
    _lookup_available = len(_lookup_map) > 0
    return _lookup_map, _lookup_duplicates


def reset_lookup_cache():
    global _lookup_loaded, _lookup_map, _lookup_duplicates, _lookup_available
    _lookup_loaded = False
    _lookup_map = {}
    _lookup_duplicates = set()
    _lookup_available = False


def get_subject(bank_account, lookup_file):
    """
    根据银行账号在查找表中找到对应的主体。
    返回 (主体名称, 状态码)
    状态码: 'ok' 正常, 'empty' 账号为空, 'duplicate' 重复, 'not_found' 未找到, 'no_lookup' 查找表不可用
    """
    logger = get_logger()
    lookup_map, duplicates = load_lookup_table(lookup_file)

    if not _lookup_available:
        if bank_account is not None:
            logger.debug('主体查找表不可用，银行账号「%s」的主体将为空', bank_account)
        return '', 'no_lookup'

    if bank_account is None:
        return '', 'empty'

    cleaned_account = clean_account(bank_account)
    if not cleaned_account:
        logger.warning('银行账号清洗后为空，原始值: %s', bank_account)
        return '', 'empty'

    if cleaned_account in duplicates:
        logger.warning('银行账号「%s」在查找表中重复，使用第一个匹配主体', cleaned_account)
        subject = lookup_map.get(cleaned_account, '')
        return subject, 'duplicate'

    subject = lookup_map.get(cleaned_account, '')
    if subject:
        logger.debug('银行账号「%s」匹配到主体: %s', cleaned_account, subject)
        return subject, 'ok'
    else:
        logger.warning('银行账号「%s」(原始: %s) 在查找表中未找到对应主体',
                       cleaned_account, bank_account)
        return '', 'not_found'


# ──────────────────────────────────────────────
# 唯一 ID
# ──────────────────────────────────────────────

def generate_unique_id():
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S%f')
    uid = uuid.uuid4().hex
    return f"{timestamp}{uid}"


# ──────────────────────────────────────────────
# 银行处理器
# ──────────────────────────────────────────────

def _has_content(value):
    """判断单元格原始值是否包含有意义的内容（非None、非空字符串、非纯空白）"""
    if value is None:
        return False
    if isinstance(value, (int, float)):
        return not pd.isna(value)
    return bool(str(value).strip())


class FileProcessResult:
    """
    单个文件的处理结果。
    status 三级分类：
      'full_success'  — 完全成功，记录写入总表，文件可删除
      'partial'       — 部分成功（记录写入总表但文件需保留，如重复账号、查找表缺失、部分行数据异常）
      'failed'        — 失败，记录不写入总表，文件保留
    """
    STATUS_FULL_SUCCESS = 'full_success'
    STATUS_PARTIAL = 'partial'
    STATUS_FAILED = 'failed'

    def __init__(self, filepath, bank):
        self.filepath = filepath
        self.basename = os.path.basename(filepath)
        self.bank = bank
        self.rows = []
        self.status = self.STATUS_FAILED
        self.reason = ''
        self.remark = ''
        self.error_detail = ''
        self.account_status = 'ok'
        self.subject = ''
        self.read_error = False
        self.data_issue_rows = 0
        self.skipped_empty = 0
        self.skipped_summary = 0

    @property
    def in_summary(self):
        return self.status in (self.STATUS_FULL_SUCCESS, self.STATUS_PARTIAL)

    @property
    def can_delete(self):
        return self.status == self.STATUS_FULL_SUCCESS


def process_beijing_bank(filepath, lookup_file):
    """
    处理北京银行流水 Excel 文件
    银行账号：B2
    交易日期：B 列，第 4 行起
    付款：D 列第 4 行起，有数字则取负
    收款：E 列第 4 行起，有数字则直接填入
    摘要：L 列第 4 行起
    对方户名：G 列第 4 行起
    余额：F 列第 4 行起
    交易流水号：P 列第 4 行起
    """
    logger = get_logger()
    result = FileProcessResult(filepath, '北京银行')
    logger.info('开始处理北京银行文件: %s', filepath)

    wb, tmp_path = open_workbook_compat(filepath)
    try:
        ws = wb.active

        bank_account_raw = ws['B2'].value
        bank_account = clean_account(bank_account_raw)
        if not bank_account:
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号缺失或为空'
            result.remark = f'B2单元格原始值: {bank_account_raw}'
            logger.warning('文件「%s」B2 单元格为空或无效', filepath)
            wb.close()
            return result

        subject, acc_status = get_subject(bank_account_raw, lookup_file)
        result.subject = subject
        result.account_status = acc_status

        if acc_status == 'not_found':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号在主体查找表中未找到'
            result.remark = f'账号: {bank_account}'
            wb.close()
            return result
        if acc_status == 'empty':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号清洗后为空'
            result.remark = f'B2单元格原始值: {bank_account_raw}'
            wb.close()
            return result
        if acc_status == 'duplicate':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号在主体查找表中重复'
            result.remark = f'账号: {bank_account}，请人工核对查找表后重试'
            wb.close()
            return result
        if acc_status == 'no_lookup':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '主体查找表不可用'
            result.remark = '未找到主体查找表或查找表为空，主体字段无法匹配'
            wb.close()
            return result

        rows = []
        start_row = 4
        for row_idx in range(start_row, ws.max_row + 1):
            row_cells = [ws.cell(row=row_idx, column=c) for c in range(1, ws.max_column + 1)]
            row_values = [c.value for c in row_cells]

            if is_empty_row(row_cells):
                result.skipped_empty += 1
                continue

            if is_summary_or_header_row(row_values):
                result.skipped_summary += 1
                continue

            trade_date_raw = ws.cell(row=row_idx, column=2).value
            trade_date = normalize_date(trade_date_raw)

            payment_raw = ws.cell(row=row_idx, column=4).value
            payment_amount = clean_amount(payment_raw)
            payment = -abs(payment_amount) if payment_amount is not None else None

            receipt_raw = ws.cell(row=row_idx, column=5).value
            receipt = clean_amount(receipt_raw)

            summary = ws.cell(row=row_idx, column=12).value
            counterpart = ws.cell(row=row_idx, column=7).value
            balance_raw = ws.cell(row=row_idx, column=6).value
            balance = clean_amount(balance_raw)
            transaction_id = ws.cell(row=row_idx, column=16).value

            if transaction_id is not None:
                tid_str = str(transaction_id).strip()
                if tid_str.endswith('.0') and re.match(r'^\d+\.0$', tid_str):
                    tid_str = tid_str[:-2]
                transaction_id = tid_str if tid_str else None
            else:
                transaction_id = None

            row_has_content = (_has_content(trade_date_raw) or _has_content(payment_raw) or
                               _has_content(receipt_raw) or _has_content(balance_raw))

            if trade_date is None or not is_valid_transaction_row(trade_date, payment, receipt, balance):
                if row_has_content:
                    result.data_issue_rows += 1
                continue

            summary_str = str(summary).strip() if summary is not None else ''
            counterpart_str = str(counterpart).strip() if counterpart is not None else ''

            rows.append({
                '唯一id': generate_unique_id(),
                '银行': '北京银行',
                '银行账号': bank_account,
                '主体': subject,
                '交易日期': trade_date,
                '付款': payment,
                '收款': receipt,
                '摘要': summary_str,
                '对方户名': counterpart_str,
                '余额': balance,
                '交易流水号': transaction_id,
            })

        wb.close()

        result.rows = rows

        if len(rows) == 0:
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '未提取到有效交易明细'
            parts = []
            if result.data_issue_rows > 0:
                parts.append(f'{result.data_issue_rows}行日期或金额解析失败')
            if result.skipped_empty > 0 or result.skipped_summary > 0:
                parts.append(f'跳过{result.skipped_empty}个空行，{result.skipped_summary}个合计/页脚行')
            result.remark = '；'.join(parts) if parts else ''
        else:
            if result.data_issue_rows == 0:
                result.status = FileProcessResult.STATUS_FULL_SUCCESS
                result.reason = ''
            else:
                result.status = FileProcessResult.STATUS_PARTIAL
                result.reason = f'{result.data_issue_rows}行数据解析异常被跳过，需人工复核'
            remark_parts = []
            if result.skipped_empty > 0 or result.skipped_summary > 0:
                remark_parts.append(f'跳过{result.skipped_empty}个空行，{result.skipped_summary}个合计/页脚行')
            result.remark = '；'.join(remark_parts)
            logger.info('北京银行文件处理完成，提取 %d 条有效记录，%d 行数据异常',
                        len(rows), result.data_issue_rows)
        return result
    except Exception as e:
        try:
            wb.close()
        except Exception:
            pass
        result.status = FileProcessResult.STATUS_FAILED
        result.read_error = True
        result.reason = '文件读取或解析出错'
        result.error_detail = str(e)
        logger.error('处理文件「%s」时发生错误: %s', filepath, e, exc_info=True)
        return result
    finally:
        cleanup_temp_file(tmp_path)


def process_east_asia_bank(filepath, lookup_file):
    """
    处理东亚银行流水 Excel 文件
    银行账号：B1
    交易日期：A 列，第 5 行起
    付款：D 列第 5 行起，有数字则取负
    收款：E 列第 5 行起，有数字则直接填入
    摘要：L 列第 5 行起
    对方户名：L 列第 5 行起（同摘要）
    余额：I 列第 5 行起
    交易流水号：K 列第 5 行起
    """
    logger = get_logger()
    result = FileProcessResult(filepath, '东亚银行')
    logger.info('开始处理东亚银行文件: %s', filepath)

    wb, tmp_path = open_workbook_compat(filepath)
    try:
        ws = wb.active

        bank_account_raw = ws['B1'].value
        bank_account = clean_account(bank_account_raw)
        if not bank_account:
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号缺失或为空'
            result.remark = f'B1单元格原始值: {bank_account_raw}'
            logger.warning('文件「%s」B1 单元格为空或无效', filepath)
            wb.close()
            return result

        subject, acc_status = get_subject(bank_account_raw, lookup_file)
        result.subject = subject
        result.account_status = acc_status

        if acc_status == 'not_found':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号在主体查找表中未找到'
            result.remark = f'账号: {bank_account}'
            wb.close()
            return result
        if acc_status == 'empty':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号清洗后为空'
            result.remark = f'B1单元格原始值: {bank_account_raw}'
            wb.close()
            return result
        if acc_status == 'duplicate':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '银行账号在主体查找表中重复'
            result.remark = f'账号: {bank_account}，请人工核对查找表后重试'
            wb.close()
            return result
        if acc_status == 'no_lookup':
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '主体查找表不可用'
            result.remark = '未找到主体查找表或查找表为空，主体字段无法匹配'
            wb.close()
            return result

        rows = []
        start_row = 5
        for row_idx in range(start_row, ws.max_row + 1):
            row_cells = [ws.cell(row=row_idx, column=c) for c in range(1, ws.max_column + 1)]
            row_values = [c.value for c in row_cells]

            if is_empty_row(row_cells):
                result.skipped_empty += 1
                continue

            if is_summary_or_header_row(row_values):
                result.skipped_summary += 1
                continue

            trade_date_raw = ws.cell(row=row_idx, column=1).value
            trade_date = normalize_date(trade_date_raw)

            payment_raw = ws.cell(row=row_idx, column=4).value
            payment_amount = clean_amount(payment_raw)
            payment = -abs(payment_amount) if payment_amount is not None else None

            receipt_raw = ws.cell(row=row_idx, column=5).value
            receipt = clean_amount(receipt_raw)

            summary = ws.cell(row=row_idx, column=12).value
            counterpart_raw = ws.cell(row=row_idx, column=12).value
            balance_raw = ws.cell(row=row_idx, column=9).value
            balance = clean_amount(balance_raw)
            transaction_id = ws.cell(row=row_idx, column=11).value

            if transaction_id is not None:
                tid_str = str(transaction_id).strip()
                if tid_str.endswith('.0') and re.match(r'^\d+\.0$', tid_str):
                    tid_str = tid_str[:-2]
                transaction_id = tid_str if tid_str else None
            else:
                transaction_id = None

            row_has_content = (_has_content(trade_date_raw) or _has_content(payment_raw) or
                               _has_content(receipt_raw) or _has_content(balance_raw))

            if trade_date is None or not is_valid_transaction_row(trade_date, payment, receipt, balance):
                if row_has_content:
                    result.data_issue_rows += 1
                continue

            summary_str = str(summary).strip() if summary is not None else ''
            counterpart_str = str(counterpart_raw).strip() if counterpart_raw is not None else ''

            rows.append({
                '唯一id': generate_unique_id(),
                '银行': '东亚银行',
                '银行账号': bank_account,
                '主体': subject,
                '交易日期': trade_date,
                '付款': payment,
                '收款': receipt,
                '摘要': summary_str,
                '对方户名': counterpart_str,
                '余额': balance,
                '交易流水号': transaction_id,
            })

        wb.close()

        result.rows = rows

        if len(rows) == 0:
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '未提取到有效交易明细'
            parts = []
            if result.data_issue_rows > 0:
                parts.append(f'{result.data_issue_rows}行日期或金额解析失败')
            if result.skipped_empty > 0 or result.skipped_summary > 0:
                parts.append(f'跳过{result.skipped_empty}个空行，{result.skipped_summary}个合计/页脚行')
            result.remark = '；'.join(parts) if parts else ''
        else:
            if result.data_issue_rows == 0:
                result.status = FileProcessResult.STATUS_FULL_SUCCESS
                result.reason = ''
            else:
                result.status = FileProcessResult.STATUS_PARTIAL
                result.reason = f'{result.data_issue_rows}行数据解析异常被跳过，需人工复核'
            remark_parts = []
            if result.skipped_empty > 0 or result.skipped_summary > 0:
                remark_parts.append(f'跳过{result.skipped_empty}个空行，{result.skipped_summary}个合计/页脚行')
            result.remark = '；'.join(remark_parts)
            logger.info('东亚银行文件处理完成，提取 %d 条有效记录，%d 行数据异常',
                        len(rows), result.data_issue_rows)
        return result
    except Exception as e:
        try:
            wb.close()
        except Exception:
            pass
        result.status = FileProcessResult.STATUS_FAILED
        result.read_error = True
        result.reason = '文件读取或解析出错'
        result.error_detail = str(e)
        logger.error('处理文件「%s」时发生错误: %s', filepath, e, exc_info=True)
        return result
    finally:
        cleanup_temp_file(tmp_path)


BANK_PROCESSORS = {
    '北京银行': process_beijing_bank,
    '东亚银行': process_east_asia_bank,
}


# ──────────────────────────────────────────────
# 去重逻辑
# ──────────────────────────────────────────────

def deduplicate_rows(rows):
    """
    对提取的记录进行去重。
    规则：
    - 如果交易流水号非空：银行 + 银行账号 + 交易日期 + 交易流水号 + 付款 + 收款 + 余额 完全一致视为重复
    - 如果交易流水号为空：银行 + 银行账号 + 交易日期 + 摘要 + 付款 + 收款 + 余额 完全一致视为重复
    返回 (去重后的行列表, 原始条数, 去重后条数, 重复条数)
    """
    logger = get_logger()
    seen = {}
    unique_rows = []
    dup_count = 0

    for row in rows:
        tid = row.get('交易流水号')
        bank = row.get('银行', '')
        account = row.get('银行账号', '')
        date = row.get('交易日期', '')
        payment = row.get('付款')
        receipt = row.get('收款')
        balance = row.get('余额')
        summary = row.get('摘要', '')

        if tid is not None and str(tid).strip() != '':
            key = (bank, account, date, str(tid).strip(),
                   str(payment) if payment is not None else '',
                   str(receipt) if receipt is not None else '',
                   str(balance) if balance is not None else '')
        else:
            key = (bank, account, date, summary,
                   str(payment) if payment is not None else '',
                   str(receipt) if receipt is not None else '',
                   str(balance) if balance is not None else '')

        if key in seen:
            dup_count += 1
            logger.debug('发现重复记录，跳过: %s', key)
        else:
            seen[key] = True
            unique_rows.append(row)

    logger.info('去重完成: 原始 %d 条，去重后 %d 条，移除重复 %d 条',
                len(rows), len(unique_rows), dup_count)
    return unique_rows, len(rows), len(unique_rows), dup_count


# ──────────────────────────────────────────────
# 异常清单输出
# ──────────────────────────────────────────────

def write_exception_report(results, output_dir):
    """
    输出异常结果清单 Excel。
    列：原文件名、所属银行、处理结论、是否进入总表、是否删除原文件、备注
    """
    logger = get_logger()
    report_rows = []
    for r in results:
        if r.status == FileProcessResult.STATUS_FULL_SUCCESS:
            conclusion = '处理成功'
            in_summary = '是'
            deleted = '是'
        elif r.status == FileProcessResult.STATUS_PARTIAL:
            conclusion = r.reason if r.reason else '部分成功（需人工复核）'
            in_summary = '是'
            deleted = '否'
        else:
            conclusion = r.reason if r.reason else '处理失败'
            in_summary = '否'
            deleted = '否'

        remark_parts = []
        if r.remark:
            remark_parts.append(r.remark)
        if r.error_detail:
            remark_parts.append(f'错误详情: {r.error_detail}')
        if r.rows and (r.status != FileProcessResult.STATUS_FAILED):
            remark_parts.append(f'提取{len(r.rows)}条记录')
        remark = '；'.join(remark_parts)

        report_rows.append({
            '原文件名': r.basename,
            '所属银行': r.bank if r.bank else '（未识别）',
            '处理结论': conclusion,
            '是否进入总表': in_summary,
            '是否删除原文件': deleted,
            '备注': remark,
        })

    df = pd.DataFrame(report_rows, columns=['原文件名', '所属银行', '处理结论', '是否进入总表', '是否删除原文件', '备注'])
    report_path = os.path.join(output_dir, '异常结果清单.xlsx')
    df.to_excel(report_path, index=False, engine='openpyxl')
    logger.info('异常结果清单输出完成: %s（共 %d 条记录）', report_path, len(report_rows))
    return report_path


# ──────────────────────────────────────────────
# 主流程
# ──────────────────────────────────────────────

def prepare_working_folder(original_folder):
    """
    准备检验版工作文件夹。
    - 如果已存在同名检验版，将其重命名为带时间戳的备份，避免覆盖丢失异常文件
    - 复制原始文件夹到检验版
    返回检验版路径
    """
    logger = get_logger()
    folder_name = os.path.basename(original_folder.rstrip('/\\'))
    parent_dir = os.path.dirname(original_folder.rstrip('/\\'))
    new_folder = os.path.join(parent_dir, f"{folder_name}＋检验版")

    if os.path.exists(new_folder):
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup_folder = os.path.join(parent_dir, f"{folder_name}＋检验版_备份_{timestamp}")
        logger.info('＋检验版文件夹已存在，将旧文件夹重命名为备份: %s -> %s',
                    new_folder, backup_folder)
        try:
            os.rename(new_folder, backup_folder)
        except OSError as e:
            logger.error('重命名旧检验版文件夹失败: %s', e)
            raise RuntimeError(f'无法备份旧的检验版文件夹: {e}')

    shutil.copytree(original_folder, new_folder)
    logger.info('已复制文件夹为＋检验版: %s', new_folder)
    return new_folder


def main():
    setup_logging()
    logger = get_logger()
    logger.info('========== 银行流水检验工具启动 ==========')

    folder = ask_directory('请选择银行流水文件夹')
    if not folder:
        show_info('提示', '未选择文件夹，程序退出。')
        logger.info('用户未选择文件夹，程序退出')
        return

    logger.info('用户选择文件夹: %s', folder)
    script_dir = get_script_dir()

    reset_lookup_cache()

    lookup_file = find_lookup_file(script_dir)
    if not lookup_file:
        show_warning(
            '警告',
            '在程序所在目录下未找到主体查找表文件，\n"主体"列将为空，且所有文件将保留在检验版目录中供人工复核。\n'
            '建议将查找表文件命名为"主体查找表.xlsx"并放在程序所在目录下。'
        )
        logger.warning('未找到主体查找表，所有文件将保留并标记为需复核')

    try:
        new_folder = prepare_working_folder(folder)
    except Exception as e:
        show_warning('错误', f'准备检验版文件夹失败: {e}')
        logger.error('准备检验版文件夹失败: %s', e)
        return

    excel_files = scan_excel_files(new_folder)
    if not excel_files:
        show_info('提示', '文件夹中未发现任何待处理的 Excel 文件。')
        logger.warning('检验版文件夹中未发现任何待处理 Excel 文件')
        return

    all_rows = []
    file_results = []
    files_to_delete = []

    for filepath in excel_files:
        bank = identify_bank(filepath)
        if bank and bank in BANK_PROCESSORS:
            processor = BANK_PROCESSORS[bank]
            result = processor(filepath, lookup_file)
            file_results.append(result)
            if result.in_summary and result.rows:
                all_rows.extend(result.rows)
            if result.can_delete:
                files_to_delete.append(filepath)
                logger.info('文件「%s」完全成功，%d 条记录写入总表，文件将被删除',
                            result.basename, len(result.rows))
            elif result.status == FileProcessResult.STATUS_PARTIAL:
                logger.info('文件「%s」部分成功（%s），%d 条记录写入总表，文件保留供复核',
                            result.basename, result.reason, len(result.rows))
            else:
                logger.info('文件「%s」处理失败，文件保留，原因: %s',
                            result.basename, result.reason)
        else:
            result = FileProcessResult(filepath, None)
            result.status = FileProcessResult.STATUS_FAILED
            result.reason = '无法识别银行类型'
            file_results.append(result)
            logger.info('文件「%s」无法识别银行，将保留', result.basename)

    total_original = len(all_rows)
    all_rows_deduped, orig_count, deduped_count, dup_count = deduplicate_rows(all_rows)

    output_dir = script_dir
    columns = [
        '唯一id', '银行', '银行账号', '主体', '交易日期',
        '付款', '收款', '摘要', '对方户名', '余额', '交易流水号',
    ]

    summary_path = None
    report_path = None

    if all_rows_deduped:
        df = pd.DataFrame(all_rows_deduped, columns=columns)
        summary_path = os.path.join(output_dir, '银行流水总表.xlsx')
        df.to_excel(summary_path, index=False, engine='openpyxl')
        logger.info('总表输出完成: %s（去重后共 %d 条记录）', summary_path, deduped_count)

    report_path = write_exception_report(file_results, output_dir)

    for filepath in files_to_delete:
        try:
            os.remove(filepath)
            logger.debug('已删除成功处理的文件: %s', filepath)
        except OSError as e:
            logger.error('删除文件「%s」失败: %s', filepath, e)

    success_count = sum(1 for r in file_results if r.status == FileProcessResult.STATUS_FULL_SUCCESS)
    partial_count = sum(1 for r in file_results if r.status == FileProcessResult.STATUS_PARTIAL)
    fail_count = sum(1 for r in file_results if r.status == FileProcessResult.STATUS_FAILED)
    no_detail_count = sum(1 for r in file_results if r.reason == '未提取到有效交易明细')

    msg = '处理完成！\n\n'
    msg += f'扫描文件数：{len(file_results)}\n'
    msg += f'完全成功（文件已删除）：{success_count}\n'
    if partial_count > 0:
        msg += f'部分成功（文件保留，需复核）：{partial_count}\n'
    msg += f'处理失败（文件保留）：{fail_count}\n'
    if no_detail_count > 0:
        msg += f'  其中无有效明细文件数：{no_detail_count}\n'
    msg += f'原始提取记录数：{orig_count}\n'
    msg += f'去重后记录数：{deduped_count}\n'
    msg += f'移除重复记录数：{dup_count}\n'
    if summary_path:
        msg += f'\n总表路径：{summary_path}\n'
    msg += f'异常清单路径：{report_path}\n'
    msg += f'检验版文件夹：{new_folder}\n'

    retained_files = [r for r in file_results if not r.can_delete]
    if retained_files:
        msg += '\n保留文件明细：\n'
        for r in retained_files:
            bank_str = r.bank if r.bank else '未识别'
            status_label = '部分成功' if r.status == FileProcessResult.STATUS_PARTIAL else '失败'
            reason_str = r.reason if r.reason else ''
            msg += f'  [{status_label}][{bank_str}] {r.basename}'
            if reason_str:
                msg += f' - {reason_str}'
            msg += '\n'

    show_info('完成', msg)
    logger.info('========== 银行流水检验工具运行结束 ==========')


if __name__ == '__main__':
    main()
