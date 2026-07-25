# -*- coding: utf-8 -*-
"""
银行流水检验工具 - bankcheck.py
功能：
  1. 用户选择一个文件夹
  2. 在同路径下复制一份，命名为"原名＋检验版"（若已存在则备份旧副本，绝不删除）
  3. 对复制后的文件夹递归扫描所有 Excel 文件（.xlsx 和 .xls），
     排除输出总表、异常清单、日志、主体查找表、临时/隐藏/系统文件、
     以及上一次处理后遗留的中间文件和嵌套的 ＋检验版 目录
  4. 根据文件名前缀判断银行类型（支持文件名中附加日期、账号后四位、
     补打/作废标记等后缀），提取指定列
  5. 银行账号统一清洗后匹配主体查找表，处理账号格式差异和重复条目
  6. 日期、金额做统一格式归一化；每行由统一函数分类为 valid/non_data/anomaly
  7. 合并总表前去重，支持有流水号和无流水号两种去重口径
  8. 输出总表和异常结果清单到同一目录
  9. 统一判定原则：任何需要人工复核的文件一律保留原文件并在异常清单写"需人工复核"
  10. GUI 可用时优先文件夹选择框，无 GUI 时回退命令行输入

当前支持的银行：北京银行、东亚银行

统一判定口径（所有分支共同遵守）：
  - 原始目录绝对不动，只处理"原名＋检验版"副本
  - 文件存在以下任一情况即标记为"需人工复核"并保留原文件、不写入总表：
    银行无法识别、主体不唯一(含同账号重复)、主体未匹配、账号单元格缺失、
    关键列不完整、部分行解析异常(含日期解析失败)、无有效明细、读取报错
  - 只有"银行识别成功 + 主体唯一匹配 + 所有数据行解析正常 + 至少一条有效明细"的文件
    才算纯成功，其记录写入总表并删除副本中对应文件
  - 总表、异常清单、日志三处对同一文件的结论完全一致，由统一 verdict 驱动
"""

import os
import sys
import re
import shutil
import uuid
import logging
import tempfile
from datetime import datetime, timedelta
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple

import openpyxl
import pandas as pd

# ──────────────────────────────────────────────
# tkinter 兼容
# ──────────────────────────────────────────────

def _verify_tkinter():
    import subprocess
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
# 常量
# ──────────────────────────────────────────────

BANK_PREFIXES = ['北京银行', '东亚银行']

OUTPUT_BASENAME = '银行流水总表'
EXCEPTION_BASENAME = '异常结果清单'
LOG_BASENAME = 'bankcheck'

LOOKUP_FILE_NAMES = ['主体查找表.xlsx', '主体查找表.xls']

_EXCLUDED_EXACT = {
    '银行流水总表.xlsx', '银行流水总表.xls',
    '异常结果清单.xlsx', '异常结果清单.xls',
    '.DS_Store', 'Thumbs.db', 'desktop.ini',
}
_EXCLUDED_PREFIXES = ('~$',)
_EXCLUDED_SUFFIXES = ('_converted.xlsx',)

# 非数据行关键词（出现在摘要/描述列时跳过，不计为异常）
_NON_DATA_KEYWORDS = ['合计', '小计', '总计', '期初', '上期结转', '承前页', '过次页', '本页合计']

SUMMARY_COLUMNS = [
    '唯一id', '银行', '银行账号', '主体', '交易日期',
    '付款', '收款', '摘要', '对方户名', '余额', '交易流水号',
]

EXCEPTION_COLUMNS = ['原文件名', '所属银行', '处理结论', '进入总表条数', '保留/异常原因', '备注']

# 统一判定结论
VERDICT_CLEAN = 'clean'      # 纯成功：写入总表 + 删除副本文件
VERDICT_REVIEW = 'review'    # 需人工复核：保留文件 + 不写入总表

# 记录内部字段名（用于去重回写，不输出到总表）
_INTERNAL_SOURCE_KEY = '_source_filepath'


# ──────────────────────────────────────────────
# 日志配置
# ──────────────────────────────────────────────

def get_script_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def setup_logging():
    log_dir = get_script_dir()
    log_file = os.path.join(log_dir, f'{LOG_BASENAME}.log')
    logger = logging.getLogger('bankcheck')
    logger.setLevel(logging.DEBUG)
    if logger.handlers:
        return logger
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(logging.Formatter(
        '[%(asctime)s] %(levelname)s - %(message)s', datefmt='%Y-%m-%d %H:%M:%S'))
    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(logging.Formatter(
        '[%(asctime)s] %(levelname)s [%(funcName)s] %(message)s', datefmt='%Y-%m-%d %H:%M:%S'))
    logger.addHandler(console_handler)
    logger.addHandler(file_handler)
    logger.info('日志系统初始化完成，日志文件: %s', log_file)
    if not HAS_TKINTER:
        logger.info('未检测到 tkinter，将使用命令行交互模式')
    return logger


def get_logger():
    return logging.getLogger('bankcheck')


# ──────────────────────────────────────────────
# .xls 兼容
# ──────────────────────────────────────────────

def convert_xls_to_xlsx(xls_path):
    logger = get_logger()
    try:
        import xlrd
    except ImportError:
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
# 文件扫描与排除
# ──────────────────────────────────────────────

def _is_excluded_filename(filename):
    for prefix in _EXCLUDED_PREFIXES:
        if filename.startswith(prefix):
            return True
    if filename in _EXCLUDED_EXACT:
        return True
    if filename.startswith(LOG_BASENAME) and filename.endswith('.log'):
        return True
    if filename in LOOKUP_FILE_NAMES:
        return True
    if filename.startswith(OUTPUT_BASENAME) and filename.lower().endswith(('.xlsx', '.xls')):
        return True
    if filename.startswith(EXCEPTION_BASENAME) and filename.lower().endswith(('.xlsx', '.xls')):
        return True
    for suffix in _EXCLUDED_SUFFIXES:
        if filename.endswith(suffix):
            return True
    return False


def _is_excluded_dir(dirname):
    if '＋检验版' in dirname:
        return True
    if dirname == '__MACOSX':
        return True
    return False


def scan_excel_files(folder):
    logger = get_logger()
    excel_files = []
    for root, dirs, files in os.walk(folder):
        dirs[:] = [d for d in dirs if not _is_excluded_dir(d)]
        for f in files:
            if _is_excluded_filename(f):
                logger.debug('排除非数据文件: %s', os.path.join(root, f))
                continue
            if f.lower().endswith(('.xlsx', '.xls')):
                full_path = os.path.join(root, f)
                excel_files.append(full_path)
                logger.debug('发现 Excel 文件: %s', full_path)
    logger.info('共扫描到 %d 个 Excel 文件（已排除非数据文件）', len(excel_files))
    return excel_files


# ──────────────────────────────────────────────
# 安全复制文件夹（绝不删除旧数据）
# ──────────────────────────────────────────────

def safe_copy_folder(src, dst):
    """
    将 src 复制为 dst。
    若 dst 已存在，尝试将其重命名为带时间戳的备份目录；
    若重命名也失败（跨盘、权限等），则在 dst 后追加时间戳生成新目录名，
    绝不删除旧目录，确保上次尚未人工检查的异常文件不被清掉。
    返回实际使用的目标目录路径。
    """
    logger = get_logger()
    if not os.path.exists(dst):
        shutil.copytree(src, dst)
        logger.info('已复制文件夹为＋检验版: %s', dst)
        return dst

    ts = datetime.now().strftime('%Y%m%d%H%M%S')
    backup = f"{dst}_备份_{ts}"
    logger.info('＋检验版文件夹已存在，尝试将旧目录重命名为: %s', backup)
    try:
        os.rename(dst, backup)
        logger.info('旧副本已重命名为: %s', backup)
    except OSError as e:
        logger.warning('重命名旧副本失败（%s），改为创建带时间戳的新副本目录', e)
        dst = f"{dst}_{ts}"
        logger.info('将使用新目录名: %s', dst)

    shutil.copytree(src, dst)
    logger.info('已复制文件夹为＋检验版: %s', dst)
    return dst


# ──────────────────────────────────────────────
# 银行识别
# ──────────────────────────────────────────────

def identify_bank(filepath):
    logger = get_logger()
    basename = os.path.basename(filepath)
    name_no_ext = os.path.splitext(basename)[0]
    stripped = name_no_ext.lstrip(' 　\t_-【】[]()（）.')
    for prefix in BANK_PREFIXES:
        if stripped.startswith(prefix):
            logger.info('文件「%s」识别为: %s', basename, prefix)
            return prefix
    logger.warning('文件「%s」无法识别银行类型', basename)
    return None


# ──────────────────────────────────────────────
# 银行账号清洗
# ──────────────────────────────────────────────

_FULLWIDTH_DIGITS = str.maketrans('０１２３４５６７８９', '0123456789')
_WHITESPACE_RE = re.compile(r'[\s\u3000]+')


def clean_account_number(value):
    if value is None:
        return ''
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        return str(value)
    s = str(value)
    s = s.translate(_FULLWIDTH_DIGITS)
    s = s.replace('．', '.')
    s = _WHITESPACE_RE.sub('', s)
    if s == '':
        return ''
    if s.endswith('.0'):
        s = s[:-2]
    return s


def _account_match_key(cleaned_account):
    """纯数字账号去前导零，兼容文本格式带前导零 vs 数字格式无前导零。"""
    if cleaned_account and cleaned_account.isdigit():
        return cleaned_account.lstrip('0') or '0'
    return cleaned_account


# ──────────────────────────────────────────────
# 主体查找表
# ──────────────────────────────────────────────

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
        if f.startswith('~$') or f in exclude_names:
            continue
        if f.lower().endswith(excel_exts):
            excel_files.append(os.path.join(script_dir, f))
    if len(excel_files) == 1:
        logger.info('找到主体查找表（唯一 Excel 文件）: %s', excel_files[0])
        return excel_files[0]
    elif len(excel_files) == 0:
        logger.warning('程序目录下未找到任何 Excel 文件作为主体查找表')
    else:
        logger.warning('程序目录下存在 %d 个 Excel 文件，无法确定查找表，建议命名为"主体查找表.xlsx"',
                       len(excel_files))
    return None


def load_lookup_table(lookup_file):
    """
    加载主体查找表，返回 (account_map, review_accounts, error_msg)：
    - account_map: {匹配键: 主体名称}
    - review_accounts: set，在表中重复出现的账号（无论主体相同还是不同，
      一律标记为需人工复核，不再直接放入成功总表）
    - error_msg: 读取失败时的错误信息
    """
    logger = get_logger()
    if not lookup_file or not os.path.exists(lookup_file):
        return {}, set(), '主体查找表不存在'

    _HEADER_SUBJECTS = {'主体名称', '主体', '公司名称', '户名', '名称'}
    _HEADER_ACCOUNTS = {'银行账号', '账号', '账户号', '银行账户'}

    tmp_path = None
    try:
        wb, tmp_path = open_workbook_compat(lookup_file)
        ws = wb.active

        raw_map = {}
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=2):
            subject_cell = row[0]
            account_cell = row[1]
            if account_cell.value is None:
                continue
            acc = clean_account_number(account_cell.value)
            if acc == '' or acc in _HEADER_ACCOUNTS:
                continue
            subj_raw = subject_cell.value
            subj = str(subj_raw).strip() if subj_raw is not None else ''
            if subj in _HEADER_SUBJECTS:
                continue
            key = _account_match_key(acc)
            raw_map.setdefault(key, []).append(subj)
        wb.close()

        account_map = {}
        review_accounts = set()
        for key, subjects in raw_map.items():
            unique_subjects = set(subjects)
            if len(subjects) > 1 or len(unique_subjects) > 1:
                # 账号重复出现（无论主体相同或不同），一律标记需人工复核
                review_accounts.add(key)
                logger.warning('账号匹配键「%s」在查找表中出现 %d 次（主体集合: %s），需人工复核',
                               key, len(subjects), unique_subjects)
                # 仍然填入一个候选主体供参考，但文件不会被当作纯成功
                account_map[key] = next(iter(unique_subjects))
            else:
                account_map[key] = subjects[0]

        logger.info('主体查找表加载完成：共 %d 个账号，其中 %d 个需人工复核（重复）',
                     len(account_map), len(review_accounts))
        return account_map, review_accounts, None
    except Exception as e:
        logger.error('读取主体查找表「%s」时发生错误: %s', lookup_file, e, exc_info=True)
        return {}, set(), str(e)
    finally:
        cleanup_temp_file(tmp_path)


def match_subject(bank_account, account_map, review_accounts):
    """
    返回 (subject, match_status, reason)：
    - match_status: 'ok' | 'review' | 'not_found' | 'empty'
    """
    acc = clean_account_number(bank_account)
    if acc == '':
        return '', 'empty', '银行账号为空'
    key = _account_match_key(acc)
    if key in review_accounts:
        subj = account_map.get(key, '')
        return subj, 'review', f'账号「{acc}」在查找表中重复出现，需人工复核'
    if key in account_map:
        return account_map[key], 'ok', ''
    return '', 'not_found', f'账号「{acc}」在查找表中未找到对应主体'


# ──────────────────────────────────────────────
# 唯一 ID
# ──────────────────────────────────────────────

def generate_unique_id():
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S%f')
    uid = uuid.uuid4().hex
    return f"{timestamp}{uid}"


# ──────────────────────────────────────────────
# 日期归一化
# ──────────────────────────────────────────────

_EXCEL_EPOCH = datetime(1899, 12, 30)
_DATE_PATTERNS = [
    (re.compile(r'^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$'),),
    (re.compile(r'^(\d{4})(\d{2})(\d{2})$'),),
]


def normalize_date(value):
    """
    将日期值归一化为 'YYYY-MM-DD' 字符串。
    支持 datetime、Excel 序列号、常见字符串格式。
    无法解析返回 None。
    """
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, (int, float)):
        try:
            if 1 <= value <= 80000:
                d = _EXCEL_EPOCH + timedelta(days=float(value))
                return d.strftime('%Y-%m-%d')
            s = str(int(value))
            if len(s) == 8:
                return normalize_date(s)
        except (ValueError, OverflowError):
            pass
        return None
    s = str(value).strip().translate(_FULLWIDTH_DIGITS).replace('．', '.')
    if s == '':
        return None
    for (pat,) in _DATE_PATTERNS:
        m = pat.match(s)
        if m:
            try:
                y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                return datetime(y, mo, d).strftime('%Y-%m-%d')
            except (ValueError, IndexError):
                continue
    try:
        ts = pd.to_datetime(s, errors='coerce')
        if pd.notna(ts):
            return ts.strftime('%Y-%m-%d')
    except Exception:
        pass
    return None


# ──────────────────────────────────────────────
# 金额解析
# ──────────────────────────────────────────────

def parse_amount(value):
    """
    解析金额值，返回 float 或 None。
    处理千分位、空格、¥/￥/RMB、括号负数、全角字符。
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if s == '':
        return None
    s = s.translate(_FULLWIDTH_DIGITS)
    s = s.replace('．', '.').replace('，', ',').replace('（', '(').replace('）', ')')
    s = _WHITESPACE_RE.sub('', s)
    s = s.replace('¥', '').replace('￥', '').replace('RMB', '').replace('rmb', '')
    s = s.replace(',', '')
    negative = False
    if s.startswith('(') and s.endswith(')'):
        negative = True
        s = s[1:-1]
    elif s.startswith('-'):
        negative = True
        s = s[1:]
    if s == '':
        return None
    try:
        result = float(s)
        return -result if negative else result
    except (ValueError, TypeError):
        return None


# ──────────────────────────────────────────────
# 统一行分类函数（核心）
# ──────────────────────────────────────────────

def classify_row(date_raw, date_norm, summary_raw, payment_raw, payment_val,
                 receipt_raw, receipt_val, balance_raw, balance_val):
    """
    统一行分类：所有银行处理器共用此函数判定每一行的性质。

    返回 (row_type, reason)：
    - ('valid', '')         ：有效交易行
    - ('non_data', reason)  ：非数据行（空白/合计/期初/页脚），静默跳过
    - ('anomaly', reason)   ：疑似数据行但解析异常，计入文件异常

    判定逻辑：
    1. 三列金额全空且摘要无实质内容 → non_data（空白行）
    2. 摘要含非数据关键词 → non_data
    3. 日期解析失败但该行有其他数据 → anomaly（日期解析失败但像交易行）
    4. 日期有效，三列金额全空 → non_data（页脚说明行）
    5. 日期有效，金额有值但无法解析 → anomaly（金额格式异常）
    6. 日期有效，余额也无法解析 → anomaly
    7. 否则 → valid
    """
    summary_str = str(summary_raw).strip() if summary_raw is not None else ''

    has_payment_raw = payment_raw is not None and str(payment_raw).strip() != ''
    has_receipt_raw = receipt_raw is not None and str(receipt_raw).strip() != ''
    has_balance_raw = balance_raw is not None and str(balance_raw).strip() != ''
    has_date_raw = date_raw is not None and str(date_raw).strip() != ''
    has_any_money_raw = has_payment_raw or has_receipt_raw or has_balance_raw

    # 1. 完全空白行：日期空、金额全空、摘要空
    if not has_date_raw and not has_any_money_raw and summary_str == '':
        return ('non_data', '空白行')

    # 2. 摘要含非数据关键词
    if summary_str:
        for kw in _NON_DATA_KEYWORDS:
            if kw in summary_str:
                return ('non_data', f'非数据关键词「{kw}」')

    # 3. 日期有原始值但解析失败
    if has_date_raw and date_norm is None:
        # 有金额或摘要说明是疑似交易行 → anomaly
        if has_any_money_raw or summary_str:
            return ('anomaly', f'日期解析失败，原始值: {repr(date_raw)}')
        # 没有金额也没有摘要 → 垃圾行/页脚碎片，非数据
        return ('non_data', f'日期无法解析且无金额/摘要: {repr(date_raw)}')

    # 4. 日期有效但三列金额全空（无原始值也无解析值）
    if date_norm is not None and not has_any_money_raw:
        return ('non_data', '无金额列数据')

    # 5. 日期缺失（无原始值）但存在金额数据 → anomaly（疑似漏填日期的交易行）
    if date_norm is None and has_any_money_raw:
        return ('anomaly', '日期缺失但存在金额数据')

    # 6. 有金额原始值但解析全部失败
    if has_any_money_raw and payment_val is None and receipt_val is None and balance_val is None:
        return ('anomaly', '金额字段存在但无法解析为数字')

    # 7. 付款或收款有原始值但解析失败（余额可能正常）
    if has_payment_raw and payment_val is None:
        return ('anomaly', f'付款金额无法解析: {repr(payment_raw)}')
    if has_receipt_raw and receipt_val is None:
        return ('anomaly', f'收款金额无法解析: {repr(receipt_raw)}')
    if has_balance_raw and balance_val is None:
        return ('anomaly', f'余额无法解析: {repr(balance_raw)}')

    # 8. 有效行
    return ('valid', '')


# ──────────────────────────────────────────────
# 统一 FileVerdict 数据结构
# ──────────────────────────────────────────────

@dataclass
class FileVerdict:
    """单个文件的统一判定结果，总表/异常清单/日志全部以此为准。"""
    filepath: str
    basename: str
    bank: str                           # 识别出的银行，未识别为 ''
    verdict: str                        # VERDICT_CLEAN 或 VERDICT_REVIEW
    reason: str                         # 结论原因（异常清单"保留/异常原因"列）
    records: List[Dict] = field(default_factory=list)  # 有效记录（仅 CLEAN 时进入总表）
    total_count: int = 0                # 去重后实际进入总表条数
    pre_dedup_count: int = 0            # 去重前提取条数
    anomaly_count: int = 0              # 异常行数
    remark: str = ''                    # 备注
    dedup_finalized: bool = False       # 是否已执行去重回写

    @property
    def delete_copy(self) -> bool:
        """只有去重后仍有记录进入总表的纯成功文件才删除副本。"""
        return self.verdict == VERDICT_CLEAN and self.total_count > 0

    @property
    def conclusion_text(self) -> str:
        if self.verdict == VERDICT_CLEAN and self.total_count > 0:
            return '成功'
        return '需人工复核'

    def assign_pre_dedup(self, count):
        """记录去重前的条数，由 compute_file_verdict 调用。"""
        self.pre_dedup_count = count

    def finalize_after_dedup(self, surviving_count):
        """
        去重完成后回写实际存活条数。
        - surviving_count > 0：保持 CLEAN，total_count 更新为实际存活数
        - surviving_count == 0：降级为 REVIEW，原因说明所有记录均被去重
        此方法只能调用一次。
        """
        assert not self.dedup_finalized, 'finalize_after_dedup 不可重复调用'
        self.dedup_finalized = True
        self.total_count = surviving_count
        if self.verdict == VERDICT_CLEAN and surviving_count == 0:
            self.verdict = VERDICT_REVIEW
            self.reason = f'提取的{self.pre_dedup_count}条记录全部与其他文件重复，去重后无新记录进入总表'
            self.remark = '重复导出文件，保留待人工确认'
        elif self.verdict == VERDICT_CLEAN and surviving_count < self.pre_dedup_count:
            dup_removed = self.pre_dedup_count - surviving_count
            self.remark = (self.remark + '；' if self.remark else '') + \
                          f'去重去掉{dup_removed}条重复记录'

    def log_summary(self, logger):
        """输出一致的日志。"""
        if self.verdict == VERDICT_CLEAN and self.total_count > 0:
            logger.info('文件「%s」结论: 成功，%d 条记录写入总表，将删除副本',
                        self.basename, self.total_count)
        else:
            logger.info('文件「%s」结论: 需人工复核，保留原文件，不写入总表。原因: %s',
                        self.basename, self.reason)


# ──────────────────────────────────────────────
# 银行处理器（共用统一行分类）
# ──────────────────────────────────────────────

def _extract_rows(ws, bank_name, cleaned_account, subject, start_row, col_map, source_filepath):
    """
    从 worksheet 逐行提取，使用 classify_row 统一分类。
    返回 (valid_records, anomalies)：
    - valid_records: list of dict（每条记录带内部字段 _source_filepath，用于去重回写）
    - anomalies: list of (row_number, reason)
    """
    valid_records = []
    anomalies = []

    for row_idx in range(start_row, ws.max_row + 1):
        date_raw = ws.cell(row=row_idx, column=col_map['date']).value
        date_norm = normalize_date(date_raw)

        payment_raw = ws.cell(row=row_idx, column=col_map['payment']).value
        payment_val = parse_amount(payment_raw)

        receipt_raw = ws.cell(row=row_idx, column=col_map['receipt']).value
        receipt_val = parse_amount(receipt_raw)

        summary_raw = ws.cell(row=row_idx, column=col_map['summary']).value
        counterpart_raw = ws.cell(row=row_idx, column=col_map['counterpart']).value

        balance_raw = ws.cell(row=row_idx, column=col_map['balance']).value
        balance_val = parse_amount(balance_raw)

        txn_id_raw = ws.cell(row=row_idx, column=col_map['transaction_id']).value
        txn_id = str(txn_id_raw).strip() if txn_id_raw is not None else ''

        row_type, reason = classify_row(
            date_raw, date_norm, summary_raw,
            payment_raw, payment_val, receipt_raw, receipt_val,
            balance_raw, balance_val,
        )

        if row_type == 'non_data':
            continue
        if row_type == 'anomaly':
            anomalies.append((row_idx, reason))
            continue

        # valid
        payment_out = -abs(payment_val) if payment_val is not None else None
        receipt_in = abs(receipt_val) if receipt_val is not None else None
        summary_clean = str(summary_raw).strip() if summary_raw is not None else ''
        counterpart_clean = str(counterpart_raw).strip() if counterpart_raw is not None else ''

        valid_records.append({
            '唯一id': generate_unique_id(),
            '银行': bank_name,
            '银行账号': cleaned_account,
            '主体': subject,
            '交易日期': date_norm,
            '付款': payment_out,
            '收款': receipt_in,
            '摘要': summary_clean,
            '对方户名': counterpart_clean,
            '余额': balance_val,
            '交易流水号': txn_id,
            '_source_filepath': source_filepath,
        })

    return valid_records, anomalies


def _process_bank_file(filepath, bank_name, account_map, review_accounts,
                       account_cell_ref, start_row, col_map):
    """
    通用银行流水处理。
    返回 (valid_records, anomalies, subject, status, status_reason)：
    - status: 'ok' | 'review' | 'not_found' | 'empty'
    """
    logger = get_logger()
    logger.info('开始处理%s文件: %s', bank_name, filepath)

    wb, tmp_path = open_workbook_compat(filepath)
    try:
        ws = wb.active
        bank_account_raw = ws[account_cell_ref].value
        if bank_account_raw is None or str(bank_account_raw).strip() == '':
            wb.close()
            return [], [], '', 'empty', f'银行账号单元格 {account_cell_ref} 为空'

        subject, match_status, match_reason = match_subject(
            bank_account_raw, account_map, review_accounts
        )
        cleaned_account = clean_account_number(bank_account_raw)

        if match_status in ('not_found', 'empty'):
            wb.close()
            return [], [], subject, match_status, match_reason

        if match_status == 'review':
            # 主体重复：按统一口径需人工复核，不再继续提取
            wb.close()
            return [], [], subject, 'review', match_reason

        valid_records, anomalies = _extract_rows(
            ws, bank_name, cleaned_account, subject, start_row, col_map, filepath
        )
        wb.close()
        logger.info('%s文件处理完成：有效行 %d，异常行 %d',
                     bank_name, len(valid_records), len(anomalies))
        return valid_records, anomalies, subject, 'ok', ''
    finally:
        cleanup_temp_file(tmp_path)


def process_beijing_bank(filepath, account_map, review_accounts):
    col_map = {
        'date': 2, 'payment': 4, 'receipt': 5,
        'summary': 12, 'counterpart': 7, 'balance': 6,
        'transaction_id': 16,
    }
    return _process_bank_file(
        filepath, '北京银行', account_map, review_accounts,
        'B2', 4, col_map,
    )


def process_east_asia_bank(filepath, account_map, review_accounts):
    col_map = {
        'date': 1, 'payment': 4, 'receipt': 5,
        'summary': 12, 'counterpart': 12, 'balance': 9,
        'transaction_id': 11,
    }
    return _process_bank_file(
        filepath, '东亚银行', account_map, review_accounts,
        'B1', 5, col_map,
    )


BANK_PROCESSORS = {
    '北京银行': process_beijing_bank,
    '东亚银行': process_east_asia_bank,
}


# ──────────────────────────────────────────────
# 统一判定函数（核心决策点）
# ──────────────────────────────────────────────

def compute_file_verdict(filepath, bank, account_map, review_accounts) -> FileVerdict:
    """
    对单个 Excel 文件执行完整处理并返回统一 FileVerdict。
    这是唯一决定文件"成功/需复核"的函数，所有输出口径均以此为准。
    """
    logger = get_logger()
    basename = os.path.basename(filepath)

    # ── 1. 银行未识别 → REVIEW ──
    if not bank or bank not in BANK_PROCESSORS:
        return FileVerdict(
            filepath=filepath, basename=basename, bank='',
            verdict=VERDICT_REVIEW,
            reason='文件名前缀无法识别为已知银行（北京银行/东亚银行）',
        )

    # ── 2. 调用处理器 ──
    try:
        processor = BANK_PROCESSORS[bank]
        valid_records, anomalies, subject, status, status_reason = processor(
            filepath, account_map, review_accounts
        )
    except Exception as e:
        logger.error('处理文件「%s」时发生异常: %s', basename, e, exc_info=True)
        return FileVerdict(
            filepath=filepath, basename=basename, bank=bank,
            verdict=VERDICT_REVIEW,
            reason=f'文件读取/处理报错：{e}',
        )

    # ── 3. 主体匹配失败/为空 → REVIEW ──
    if status in ('not_found', 'empty'):
        return FileVerdict(
            filepath=filepath, basename=basename, bank=bank,
            verdict=VERDICT_REVIEW,
            reason=f'主体匹配失败：{status_reason}',
        )

    # ── 4. 主体重复 → REVIEW（统一口径：任何重复都需人工复核）──
    if status == 'review':
        return FileVerdict(
            filepath=filepath, basename=basename, bank=bank,
            verdict=VERDICT_REVIEW,
            reason=f'需人工复核：{status_reason}',
            remark=f'候选主体：{subject}' if subject else '',
        )

    # ── 5. 存在行级异常 → REVIEW（部分行成功但有异常，不算纯成功）──
    if anomalies:
        anomaly_details = '; '.join(f'第{r}行: {rsn}' for r, rsn in anomalies[:5])
        if len(anomalies) > 5:
            anomaly_details += f' 等共{len(anomalies)}处异常'
        return FileVerdict(
            filepath=filepath, basename=basename, bank=bank,
            verdict=VERDICT_REVIEW,
            reason=f'部分行解析异常，需人工复核（{anomaly_details}）',
            records=valid_records,
            anomaly_count=len(anomalies),
            remark=f'有效提取 {len(valid_records)} 条，异常 {len(anomalies)} 条',
        )

    # ── 6. 无有效明细 → REVIEW ──
    if len(valid_records) == 0:
        return FileVerdict(
            filepath=filepath, basename=basename, bank=bank,
            verdict=VERDICT_REVIEW,
            reason='成功识别银行和主体，但未提取到有效交易明细',
            remark=f'主体：{subject}' if subject else '',
        )

    # ── 7. 纯成功（pre_dedup_count 记录去重前条数，去重回写后更新 total_count）──
    return FileVerdict(
        filepath=filepath, basename=basename, bank=bank,
        verdict=VERDICT_CLEAN,
        reason='成功提取并写入总表',
        records=valid_records,
        total_count=len(valid_records),
        pre_dedup_count=len(valid_records),
    )


# ──────────────────────────────────────────────
# 去重
# ──────────────────────────────────────────────

def _make_dedup_key(record):
    has_txn_id = bool(record.get('交易流水号'))
    acc_key = _account_match_key(str(record.get('银行账号', '')))
    parts = [
        str(record.get('银行', '')),
        acc_key,
        str(record.get('交易日期', '')),
    ]
    if has_txn_id:
        parts.append(str(record.get('交易流水号', '')))
    else:
        parts.append(str(record.get('摘要', '')))
    parts.append(str(record.get('付款', '')))
    parts.append(str(record.get('收款', '')))
    parts.append(str(record.get('余额', '')))
    return '|'.join(parts)


def deduplicate_records(records):
    """
    全局去重。返回 (deduped_records, dup_count, survival_by_file)：
    - deduped_records: 去重后的记录列表
    - dup_count: 被去掉的重复条数
    - survival_by_file: {filepath: 存活条数}，用于回写到各文件的 FileVerdict
    """
    seen = set()
    deduped = []
    dup_count = 0
    survival_by_file = {}
    for rec in records:
        key = _make_dedup_key(rec)
        src = rec.get(_INTERNAL_SOURCE_KEY, '')
        if key in seen:
            dup_count += 1
            continue
        seen.add(key)
        deduped.append(rec)
        if src:
            survival_by_file[src] = survival_by_file.get(src, 0) + 1
    return deduped, dup_count, survival_by_file


# ──────────────────────────────────────────────
# 输出
# ──────────────────────────────────────────────

def write_summary_table(records, output_dir):
    logger = get_logger()
    output_path = os.path.join(output_dir, f'{OUTPUT_BASENAME}.xlsx')
    # 去掉内部字段后再写总表
    clean_records = []
    for rec in records:
        clean_records.append({k: v for k, v in rec.items() if not k.startswith('_')})
    df = pd.DataFrame(clean_records, columns=SUMMARY_COLUMNS)
    for col in ['付款', '收款', '余额']:
        df[col] = pd.to_numeric(df[col], errors='coerce')
    df.to_excel(output_path, index=False, engine='openpyxl')
    logger.info('总表输出完成: %s（共 %d 条记录）', output_path, len(clean_records))
    return output_path


def write_exception_list(verdicts: List[FileVerdict], output_dir):
    logger = get_logger()
    items = []
    for v in verdicts:
        items.append({
            '原文件名': v.basename,
            '所属银行': v.bank,
            '处理结论': v.conclusion_text,
            '进入总表条数': v.total_count if v.verdict == VERDICT_CLEAN else 0,
            '保留/异常原因': v.reason,
            '备注': v.remark,
        })
    df = pd.DataFrame(items, columns=EXCEPTION_COLUMNS)
    output_path = os.path.join(output_dir, f'{EXCEPTION_BASENAME}.xlsx')
    df.to_excel(output_path, index=False, engine='openpyxl')
    logger.info('异常结果清单输出完成: %s（共 %d 条）', output_path, len(items))
    return output_path


# ──────────────────────────────────────────────
# 主流程
# ──────────────────────────────────────────────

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

    # ── 加载主体查找表 ──
    lookup_file = find_lookup_file(script_dir)
    if not lookup_file:
        show_warning('警告',
            '在程序所在目录下未找到主体查找表文件，\n'
            '所有流水文件将因主体无法匹配而进入需人工复核。\n'
            '建议将查找表命名为"主体查找表.xlsx"放在程序目录下。')
        logger.warning('未找到主体查找表')

    account_map, review_accounts, lookup_error = (
        load_lookup_table(lookup_file) if lookup_file else ({}, set(), '未找到主体查找表')
    )
    if lookup_error and lookup_file:
        show_warning('警告', f'读取主体查找表时出错：{lookup_error}')
        logger.warning('主体查找表读取异常: %s', lookup_error)

    # ── 安全复制文件夹（原目录绝对不动）──
    folder_name = os.path.basename(folder.rstrip('/\\'))
    parent_dir = os.path.dirname(folder.rstrip('/\\'))
    new_folder = os.path.join(parent_dir, f"{folder_name}＋检验版")

    new_folder = safe_copy_folder(folder, new_folder)
    logger.info('将对副本目录进行处理: %s（原始目录不受影响）', new_folder)

    # ── 扫描 ──
    excel_files = scan_excel_files(new_folder)
    if not excel_files:
        show_info('提示', '文件夹中未发现任何待处理的 Excel 文件。')
        logger.warning('检验版文件夹中未发现 Excel 文件')
        return

    # ── 逐文件判定（统一 verdict，此处为去重前结论）──
    verdicts: List[FileVerdict] = []
    all_records = []

    for filepath in excel_files:
        bank = identify_bank(filepath)
        v = compute_file_verdict(filepath, bank, account_map, review_accounts)
        verdicts.append(v)
        if v.verdict == VERDICT_CLEAN:
            all_records.extend(v.records)

    # ── 全局去重 ──
    original_count = len(all_records)
    all_records, dup_count, survival_by_file = deduplicate_records(all_records)
    deduped_count = len(all_records)
    logger.info('去重完成：原始 %d 条，去重后 %d 条（去掉 %d 条重复）',
                original_count, deduped_count, dup_count)

    # ── 去重回写：将存活条数回写到每个 FileVerdict ──
    # 只有去重后仍有记录存活的 CLEAN 文件才算成功；
    # 所有记录都被去重的文件降级为 REVIEW（保留文件，异常清单明确标注）。
    for v in verdicts:
        if v.verdict == VERDICT_CLEAN:
            surviving = survival_by_file.get(v.filepath, 0)
            v.finalize_after_dedup(surviving)
        else:
            # REVIEW 文件去重后始终为 0 条进入总表
            v.finalize_after_dedup(0)

    # 回写后重新输出日志（覆盖去重前的初步日志）
    for v in verdicts:
        v.log_summary(logger)

    # ── 删除副本文件：仅去重后仍有记录进入总表的纯成功文件才删除 ──
    for v in verdicts:
        if v.delete_copy:
            try:
                os.remove(v.filepath)
                logger.debug('已删除成功处理文件: %s', v.basename)
            except OSError as e:
                logger.error('删除文件「%s」失败: %s', v.basename, e)
                v.verdict = VERDICT_REVIEW
                v.total_count = 0
                v.reason = f'去重通过但副本文件删除失败：{e}'
                v.remark = (v.remark + '；' if v.remark else '') + '文件删除失败，需人工确认'

    # ── 输出总表 ──
    summary_path = write_summary_table(all_records, script_dir)

    # ── 输出异常清单（结论以去重回写后的最终 verdict 为准）──
    exception_path = write_exception_list(verdicts, script_dir)

    # ── 统计（基于统一 verdict，三处口径一致）──
    clean_files = [v for v in verdicts if v.verdict == VERDICT_CLEAN]
    review_files = [v for v in verdicts if v.verdict == VERDICT_REVIEW]

    review_by_reason = {}
    for v in review_files:
        key = v.reason.split('：')[0].split('，')[0]
        review_by_reason[key] = review_by_reason.get(key, 0) + 1

    msg = (
        f'处理完成！\n\n'
        f'扫描文件总数：{len(verdicts)}\n'
        f'纯成功（写入总表+删除副本）：{len(clean_files)} 个文件\n'
        f'需人工复核（保留原文件）：{len(review_files)} 个文件\n\n'
        f'总表记录：原始 {original_count} 条 → 去重后 {deduped_count} 条'
        f'（重复 {dup_count} 条）\n\n'
    )
    if review_files:
        msg += '需人工复核文件分类：\n'
        for reason, cnt in sorted(review_by_reason.items(), key=lambda x: -x[1]):
            msg += f'  - {reason}：{cnt} 个\n'
        msg += '\n'

    msg += (
        f'总表路径：{summary_path}\n'
        f'异常清单路径：{exception_path}\n'
        f'\n注：原始目录未做任何修改，所有操作均在副本目录中进行。'
    )

    show_info('完成', msg)
    logger.info('========== 银行流水检验工具运行结束 ==========')


if __name__ == '__main__':
    main()
