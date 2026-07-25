# -*- coding: utf-8 -*-
"""
银行流水检验工具 - bankcheck.py

主流程（保持不变）：
  1. 用户选择一个待处理文件夹
  2. 在同路径下复制一份"原名＋检验版"副本，只对副本处理，原文件夹绝不改动
  3. 对副本递归扫描所有银行流水 Excel 文件（.xlsx / .xls）
  4. 根据文件名前缀判断银行类型，按对应规则提取指定列
  5. 生成唯一 ID，去重后合并输出总表
  6. 只删除"成功识别 + 成功提取 + 成功写入总表"的文件，其余一律保留

当前支持的银行：北京银行、东亚银行

本版本针对真实季度归档目录的复杂场景做了加固，但没有改动上述主流程，
也没有改动北京银行 / 东亚银行的原始列规则。
"""

import os
import re
import sys
import shutil
import uuid
import logging
import tempfile
from datetime import datetime, date

import openpyxl
from openpyxl.utils.datetime import from_excel as excel_serial_to_datetime
import pandas as pd

# ──────────────────────────────────────────────
# tkinter 兼容：尝试导入并安全测试，失败则回退命令行模式
# ──────────────────────────────────────────────

def _verify_tkinter():
    import subprocess
    import sys
    try:
        # 在子进程中测试 tk.Tk()。这样如果底层动态库版本不匹配发生 Abort trap: 6 崩溃，
        # 只会使子进程报错退出（返回非 0 状态码），不会导致主程序崩溃。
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
    # 在无桌面或缺少 tk 的环境中，回退到命令行模式
    tk = None


def cli_askdirectory(title='请选择文件夹'):
    """命令行模式下让用户输入文件夹路径"""
    print(f'\n{title}')
    path = input('请输入文件夹路径: ').strip().strip('"').strip("'")
    if path and os.path.isdir(path):
        return path
    return ''


def cli_showinfo(title, message):
    """命令行模式下打印信息"""
    print(f'\n[{title}] {message}')


def cli_showwarning(title, message):
    """命令行模式下打印警告"""
    print(f'\n[警告 - {title}] {message}')


def gui_askdirectory(title='请选择银行流水文件夹'):
    """GUI 模式选择文件夹"""
    root = tk.Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title=title)
    if not folder:
        messagebox.showinfo('提示', '未选择文件夹，程序退出。')
    root.destroy()
    return folder


def gui_showinfo(title, message):
    """GUI 模式弹出信息"""
    root = tk.Tk()
    root.withdraw()
    messagebox.showinfo(title, message)
    root.destroy()


def gui_showwarning(title, message):
    """GUI 模式弹出警告"""
    root = tk.Tk()
    root.withdraw()
    messagebox.showwarning(title, message)
    root.destroy()


# 根据 tkinter 是否可用，选择交互方式
if HAS_TKINTER:
    ask_directory = gui_askdirectory
    show_info = gui_showinfo
    show_warning = gui_showwarning
else:
    ask_directory = cli_askdirectory
    show_info = cli_showinfo
    show_warning = cli_showwarning


# ──────────────────────────────────────────────
# 目录 / 日志
# ──────────────────────────────────────────────

def get_script_dir():
    """获取脚本（或打包后的 exe）所在目录"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


# 程序自身产出的文件名（总表、异常清单、日志、查找表），扫描时一律排除
OUTPUT_SUMMARY_NAME = '银行流水总表.xlsx'
OUTPUT_EXCEPTION_NAME = '异常结果清单.xlsx'
LOG_FILE_NAME = 'bankcheck.log'
LOOKUP_FILE_NAMES = ['主体查找表.xlsx', '主体查找表.xls']


def setup_logging():
    """
    初始化日志系统。
    - 控制台输出 INFO 级别及以上日志
    - 日志文件（bankcheck.log）记录 DEBUG 级别及以上日志，
      文件保存在脚本/exe 所在目录下
    """
    log_dir = get_script_dir()
    log_file = os.path.join(log_dir, LOG_FILE_NAME)

    logger = logging.getLogger('bankcheck')
    logger.setLevel(logging.DEBUG)

    # 避免重复添加 handler
    if logger.handlers:
        return logger

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(logging.Formatter(
        '[%(asctime)s] %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    ))

    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(logging.Formatter(
        '[%(asctime)s] %(levelname)s [%(funcName)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    ))

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)

    logger.info('日志系统初始化完成，日志文件: %s', log_file)
    if not HAS_TKINTER:
        logger.info('未检测到 tkinter，将使用命令行交互模式')
    return logger


def get_logger():
    """获取名为 'bankcheck' 的全局 logger"""
    return logging.getLogger('bankcheck')


# ──────────────────────────────────────────────
# 通用清洗工具
# ──────────────────────────────────────────────

def fullwidth_to_halfwidth(text):
    """把全角字符（含全角空格）转换为半角，便于统一比较与解析"""
    result = []
    for ch in text:
        code = ord(ch)
        if code == 0x3000:            # 全角空格
            code = 0x20
        elif 0xFF01 <= code <= 0xFF5E:  # 全角 ASCII
            code -= 0xFEE0
        result.append(chr(code))
    return ''.join(result)


def normalize_account(value):
    """
    统一银行账号清洗口径：
      - 去除首尾及内部的空格、制表符
      - 全角转半角
      - 文本格式与数字格式统一（例如流水里读成数字 1090312345678901.0
        与查找表里的文本 "1090312345678901" 能对上）
    返回规范化后的字符串（可能为空字符串）。
    """
    if value is None:
        return ''
    if isinstance(value, float):
        # openpyxl 常把纯数字账号读成 float；整数值去掉多余的 .0，并避免科学计数法
        if value.is_integer():
            s = format(int(value), 'd')
        else:
            s = repr(value)
    elif isinstance(value, int):
        s = format(value, 'd')
    else:
        s = str(value)
    s = fullwidth_to_halfwidth(s)
    # 去掉所有空白字符（空格、制表符、换行等）
    s = re.sub(r'\s+', '', s)
    return s.strip()


def is_blank_cell(value):
    """判断单元格是否视为空（None 或纯空白字符串）"""
    if value is None:
        return True
    if isinstance(value, str) and value.strip() == '':
        return True
    return False


def clean_amount(value):
    """
    清洗金额：兼容千分位、空格、括号（会计负数）、人民币符号等。
    返回 float 或 None（无有效数字时为 None）。
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)

    s = fullwidth_to_halfwidth(str(value)).strip()
    if s == '':
        return None

    negative = False
    # 会计写法：括号表示负数
    if s.startswith('(') and s.endswith(')'):
        negative = True
        s = s[1:-1].strip()

    # 去掉货币符号、千分位、空白
    for token in ('¥', '￥', '$', 'CNY', 'RMB', '人民币', ',', ' ', '\t'):
        s = s.replace(token, '')

    if s in ('', '-', '--', '—'):
        return None

    try:
        num = float(s)
    except ValueError:
        return None
    return -num if negative else num


def amount_state(value):
    """
    在 clean_amount 的基础上区分三种状态，避免"金额列写坏了"被静默当成空值吞掉。
    返回 (state, number)：
      state='empty' -> 单元格为空或仅是占位符（-、--、—），number=None
      state='ok'    -> 成功解析出数字，number=float
      state='bad'   -> 单元格非空但无法解析成数字（如 "壹万"、"5O,000"），number=None
    """
    if is_blank_cell(value):
        return 'empty', None
    if isinstance(value, bool):
        # 布尔值出现在金额列属于异常写法
        return 'bad', None
    if isinstance(value, (int, float)):
        return 'ok', float(value)

    s = fullwidth_to_halfwidth(str(value)).strip()
    if s == '':
        return 'empty', None
    # 常见"无金额"占位符，视为空而非写坏
    probe = s
    if probe.startswith('(') and probe.endswith(')'):
        probe = probe[1:-1].strip()
    for token in ('¥', '￥', '$', 'CNY', 'RMB', '人民币', ',', ' ', '\t'):
        probe = probe.replace(token, '')
    if probe in ('', '-', '--', '—'):
        return 'empty', None

    num = clean_amount(value)
    if num is None:
        return 'bad', None
    return 'ok', num


def _parse_compact_date(n):
    """
    尝试把 8 位整数按 YYYYMMDD 解析（如 20240105 -> '2024-01-05'）。
    只接受合理的年份范围，解析失败返回 None。
    """
    if n < 19000101 or n > 99991231:
        return None
    y, md = divmod(n, 10000)
    m, d = divmod(md, 100)
    try:
        return datetime(y, m, d).strftime('%Y-%m-%d')
    except ValueError:
        return None


def normalize_date(value):
    """
    统一交易日期口径，兼容：Excel 日期对象、字符串、纯数字序列值。
    返回 (date_str 或 None, status)。
      status: 'ok'   -> 成功解析出日期
              'empty' -> 单元格为空
              'bad'   -> 有内容但无法解析成日期
    输出统一为 'YYYY-MM-DD' 字符串，保证总表日期列格式稳定。
    """
    if value is None:
        return None, 'empty'

    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d'), 'ok'
    if isinstance(value, date):
        return value.strftime('%Y-%m-%d'), 'ok'

    # 纯数字：可能是 YYYYMMDD 数值日期（如 20240105），也可能是 Excel 日期序列值
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        fval = float(value)
        # 1) 优先按 8 位 YYYYMMDD 数值日期解析（如 20240105 -> 2024-01-05）
        if fval.is_integer():
            compact = _parse_compact_date(int(fval))
            if compact:
                return compact, 'ok'
        # 2) 再按 Excel 日期序列值解析（较小范围，避免与 YYYYMMDD 混淆）
        if 1 <= fval <= 80000:
            try:
                dt = excel_serial_to_datetime(fval)
                if isinstance(dt, (datetime, date)):
                    return dt.strftime('%Y-%m-%d'), 'ok'
            except Exception:
                pass
        return None, 'bad'

    s = fullwidth_to_halfwidth(str(value)).strip()
    if s == '':
        return None, 'empty'

    # 纯数字字符串形态的 YYYYMMDD（如 "20240105"、"20240105.0"）
    digits = s[:-2] if s.endswith('.0') else s
    if digits.isdigit() and len(digits) == 8:
        compact = _parse_compact_date(int(digits))
        if compact:
            return compact, 'ok'

    # 常见字符串日期格式
    fmts = (
        '%Y-%m-%d', '%Y/%m/%d', '%Y.%m.%d', '%Y年%m月%d日',
        '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M:%S', '%Y%m%d',
    )
    for fmt in fmts:
        try:
            return datetime.strptime(s, fmt).strftime('%Y-%m-%d'), 'ok'
        except ValueError:
            continue

    # 兜底用 pandas 解析
    try:
        dt = pd.to_datetime(s, errors='raise')
        if pd.notna(dt):
            return dt.strftime('%Y-%m-%d'), 'ok'
    except Exception:
        pass

    return None, 'bad'


def clean_text(value):
    """清洗文本列：去首尾空白；空则返回空字符串"""
    if value is None:
        return ''
    s = str(value).strip()
    return s


# 合计 / 期初 / 页脚等非交易明细行的关键词
NON_DATA_KEYWORDS = (
    '合计', '小计', '总计', '本页', '本月', '累计',
    '期初', '期末', '余额上', '上年结转', '承前', '转次页', '接上页',
    '以下空白', '以下为空', '打印', '页次', '第\u00a0页', '制表', '复核',
    '温馨提示', '注：', '说明：', '备注：',
)


def looks_like_non_data_row(row_values):
    """
    判断整行是否属于空白行 / 合计行 / 期初余额行 / 页脚说明等非交易明细行。
    row_values: 该行相关单元格值的列表。
    """
    non_empty = [v for v in row_values if not is_blank_cell(v)]
    if not non_empty:
        return True  # 完全空白行

    joined = ''.join(str(v) for v in non_empty)
    for kw in NON_DATA_KEYWORDS:
        if kw in joined:
            return True
    return False


# ──────────────────────────────────────────────
# .xls 兼容：将 .xls 转换为 .xlsx
# ──────────────────────────────────────────────

def convert_xls_to_xlsx(xls_path):
    """将 .xls 文件转换为临时 .xlsx 文件，返回临时路径。"""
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
    """
    兼容打开 .xlsx 和 .xls 文件，统一返回 (openpyxl.Workbook, 临时文件路径或None)。
    调用方负责在使用完毕后清理临时文件。
    """
    tmp_path = None
    if filepath.lower().endswith('.xls') and not filepath.lower().endswith('.xlsx'):
        tmp_path = convert_xls_to_xlsx(filepath)
        wb = openpyxl.load_workbook(tmp_path, data_only=True)
    else:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    return wb, tmp_path


def cleanup_temp_file(tmp_path):
    """清理临时转换的 .xlsx 文件"""
    if tmp_path and os.path.exists(tmp_path):
        try:
            os.remove(tmp_path)
        except OSError:
            pass


# ──────────────────────────────────────────────
# 文件扫描（明确排除程序自身产物与噪声文件）
# ──────────────────────────────────────────────

# 需要按名称精确排除的程序自身产物
EXCLUDE_EXACT_NAMES = {
    OUTPUT_SUMMARY_NAME, '银行流水总表.xls',
    OUTPUT_EXCEPTION_NAME, '异常结果清单.xls',
    LOG_FILE_NAME,
    '主体查找表.xlsx', '主体查找表.xls',
}

# 系统 / 缓存 / 隐藏文件
EXCLUDE_SYSTEM_NAMES = {'.ds_store', 'thumbs.db', 'desktop.ini', '.localized'}


def should_exclude_file(filename):
    """判断某个文件名是否应从待处理流水中排除。"""
    lower = filename.lower()

    # 临时文件（Office 锁文件）
    if filename.startswith('~$'):
        return True
    # 隐藏文件（以点开头）
    if filename.startswith('.'):
        return True
    # 系统 / 缓存文件
    if lower in EXCLUDE_SYSTEM_NAMES:
        return True
    # 程序自身产物：总表、异常清单、查找表（按精确名）
    if filename in EXCLUDE_EXACT_NAMES:
        return True
    # 日志文件
    if lower.endswith('.log'):
        return True
    # 上一轮 .xls 转换残留的中间文件
    if lower.endswith('_converted.xlsx'):
        return True
    # 带"检验版"字样的、疑似之前生成的总表/异常清单副本
    if ('银行流水总表' in filename or '异常结果清单' in filename):
        return True
    return False


def scan_excel_files(folder):
    """递归扫描文件夹中的所有待处理 Excel 文件（.xlsx / .xls），排除程序产物与噪声。"""
    logger = get_logger()
    excel_files = []
    for root, _dirs, files in os.walk(folder):
        for f in files:
            if not f.lower().endswith(('.xlsx', '.xls')):
                continue
            if should_exclude_file(f):
                logger.debug('扫描时排除文件: %s', os.path.join(root, f))
                continue
            full_path = os.path.join(root, f)
            excel_files.append(full_path)
            logger.debug('发现待处理 Excel 文件: %s', full_path)
    logger.info('共扫描到 %d 个待处理 Excel 文件', len(excel_files))
    return excel_files


# ──────────────────────────────────────────────
# 银行识别（容忍文件名后缀的日期 / 账号 / 补打 / 作废等信息）
# ──────────────────────────────────────────────

BANK_PREFIXES = ['北京银行', '东亚银行']


def identify_bank(filepath):
    """
    根据文件名最前面的银行标识判断银行。
    只要文件名去掉前导空白 / 括号后，最前面能明确匹配到某个银行前缀，
    就按对应银行处理；否则返回 None（保留原文件、不硬猜）。
    """
    logger = get_logger()
    basename = os.path.basename(filepath)
    name_no_ext = os.path.splitext(basename)[0]

    # 去掉前导空白与常见前导修饰符号
    head = fullwidth_to_halfwidth(name_no_ext).lstrip(' \t【[（(<《')

    for prefix in BANK_PREFIXES:
        if head.startswith(prefix):
            logger.info('文件「%s」识别为: %s', basename, prefix)
            return prefix

    logger.warning('文件「%s」无法明确识别银行类型，保留原文件', basename)
    return None


# ──────────────────────────────────────────────
# 主体查找表：一次性载入，按统一清洗口径匹配
# ──────────────────────────────────────────────

def find_lookup_file(script_dir):
    """
    在脚本所在目录下查找主体查找表 Excel 文件。
    1. 优先精确匹配 "主体查找表.xlsx" / "主体查找表.xls"
    2. 否则回退到目录下唯一的 Excel 文件（排除程序产物）
    """
    logger = get_logger()

    for name in LOOKUP_FILE_NAMES:
        candidate = os.path.join(script_dir, name)
        if os.path.isfile(candidate):
            logger.info('精确匹配到主体查找表: %s', candidate)
            return candidate

    excel_files = []
    for f in os.listdir(script_dir):
        if should_exclude_file(f):
            continue
        if f.lower().endswith(('.xlsx', '.xls')):
            excel_files.append(os.path.join(script_dir, f))

    if len(excel_files) == 1:
        logger.info('找到主体查找表（唯一 Excel 文件）: %s', excel_files[0])
        return excel_files[0]
    elif len(excel_files) == 0:
        logger.warning('程序目录下未找到任何 Excel 文件作为主体查找表')
    else:
        logger.warning(
            '程序目录下存在 %d 个 Excel 文件，无法确定唯一查找表: %s。'
            '建议将查找表命名为 "主体查找表.xlsx"',
            len(excel_files), [os.path.basename(f) for f in excel_files],
        )
    return None


def load_lookup_map(lookup_file):
    """
    载入主体查找表，返回结构：
      {
        'exact':   {规范化账号: [主体1, 主体2, ...]},
        'stripped':{去前导零账号: set(规范化账号, ...)},
      }
    A 列为主体名称，B 列为银行账号。同一账号重复出现会被完整记录，供重复检测用。
    """
    logger = get_logger()
    result = {'exact': {}, 'stripped': {}}
    if not lookup_file or not os.path.exists(lookup_file):
        return result

    tmp_path = None
    try:
        wb, tmp_path = open_workbook_compat(lookup_file)
        ws = wb.active
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=2):
            subject_cell = row[0].value if len(row) > 0 else None
            account_cell = row[1].value if len(row) > 1 else None
            key = normalize_account(account_cell)
            if not key or key == '银行账号':   # 跳过空行与表头
                continue
            subject = clean_text(subject_cell)
            result['exact'].setdefault(key, []).append(subject)
            stripped = key.lstrip('0') or key
            result['stripped'].setdefault(stripped, set()).add(key)
        wb.close()
        logger.info('主体查找表载入完成，共 %d 个不同账号', len(result['exact']))
    except Exception as e:
        logger.error('读取主体查找表「%s」失败: %s', lookup_file, e, exc_info=True)
    finally:
        cleanup_temp_file(tmp_path)
    return result


def match_subject(account, lookup_map):
    """
    按统一清洗口径匹配主体。
    返回 (status, subject)。
      status: 'ok'        -> 唯一匹配成功
              'empty'     -> 账号为空
              'not_found' -> 查找表中找不到
              'duplicate' -> 查找表中账号重复出现
    """
    key = normalize_account(account)
    if not key:
        return 'empty', ''

    exact = lookup_map.get('exact', {})
    if key in exact:
        subjects = exact[key]
        distinct = {s for s in subjects}
        if len(subjects) > 1 or len(distinct) > 1:
            return 'duplicate', ''
        return 'ok', subjects[0]

    # 兜底：去前导零后再比对（应对文本账号带前导零、流水读成数字丢零的情况）
    stripped = key.lstrip('0') or key
    candidates = lookup_map.get('stripped', {}).get(stripped)
    if candidates:
        if len(candidates) > 1:
            return 'duplicate', ''
        only_key = next(iter(candidates))
        subjects = exact.get(only_key, [])
        distinct = {s for s in subjects}
        if len(subjects) > 1 or len(distinct) > 1:
            return 'duplicate', ''
        return 'ok', subjects[0] if subjects else ''

    return 'not_found', ''


# ──────────────────────────────────────────────
# 唯一 ID
# ──────────────────────────────────────────────

def generate_unique_id():
    """生成唯一 ID：当前时间戳 + UUID"""
    timestamp = datetime.now().strftime('%Y%m%d%H%M%S%f')
    uid = uuid.uuid4().hex
    return f"{timestamp}{uid}"


# ──────────────────────────────────────────────
# 银行提取规则（原始列规则保持不变，只加固边界处理）
# ──────────────────────────────────────────────

# 每个银行的列配置，列号为 1-based。
# 注意：北京银行与东亚银行"对方户名"与"摘要"来源不同，此处严格区分，切勿串列。
BANK_CONFIG = {
    '北京银行': {
        'account_cell': 'B2',
        'start_row': 4,
        'date_col': 2,          # B
        'payment_col': 4,       # D（取负）
        'receipt_col': 5,       # E
        'summary_col': 12,      # L
        'counterpart_col': 7,   # G
        'balance_col': 6,       # F
        'txid_col': 16,         # P
    },
    '东亚银行': {
        'account_cell': 'B1',
        'start_row': 5,
        'date_col': 1,          # A
        'payment_col': 4,       # D（取负）
        'receipt_col': 5,       # E
        'summary_col': 12,      # L
        'counterpart_col': 12,  # L（东亚银行对方户名与摘要同源自 L 列）
        'balance_col': 9,       # I
        'txid_col': 11,         # K
    },
}


def process_bank_file(bank, filepath, lookup_map):
    """
    统一的银行流水提取器。按 BANK_CONFIG 中对应银行的规则提取。
    返回 dict：
      {
        'bank': 银行名,
        'account': 规范化账号,
        'account_missing': bool,     # 关键列（银行账号）是否缺失
        'subject_status': str,       # ok / empty / not_found / duplicate
        'subject': 主体,
        'rows': [记录, ...],          # 干净、可信、可进总表的交易明细
        'problem_rows': [问题行, ...],# 有交易痕迹但字段写坏的行（日期/金额），逐行留证，不静默吞掉
        'data_row_seen': int,        # 识别到的交易明细行数（含问题行）
      }
    问题行结构：{'row': 行号(1-based), 'reasons': [原因串, ...]}
    """
    logger = get_logger()
    cfg = BANK_CONFIG[bank]
    logger.info('开始处理%s文件: %s', bank, filepath)

    wb, tmp_path = open_workbook_compat(filepath)
    try:
        ws = wb.active

        account_raw = ws[cfg['account_cell']].value
        account = normalize_account(account_raw)
        account_missing = (account == '')
        if account_missing:
            logger.warning('文件「%s」%s 单元格为空，银行账号缺失', filepath, cfg['account_cell'])

        subject_status, subject = match_subject(account_raw, lookup_map)

        rows = []
        problem_rows = []
        data_row_seen = 0

        for row_idx in range(cfg['start_row'], ws.max_row + 1):
            date_raw = ws.cell(row=row_idx, column=cfg['date_col']).value
            payment_raw = ws.cell(row=row_idx, column=cfg['payment_col']).value
            receipt_raw = ws.cell(row=row_idx, column=cfg['receipt_col']).value
            summary_raw = ws.cell(row=row_idx, column=cfg['summary_col']).value
            counterpart_raw = ws.cell(row=row_idx, column=cfg['counterpart_col']).value
            balance_raw = ws.cell(row=row_idx, column=cfg['balance_col']).value
            txid_raw = ws.cell(row=row_idx, column=cfg['txid_col']).value

            row_scan = [date_raw, payment_raw, receipt_raw, summary_raw,
                        counterpart_raw, balance_raw, txid_raw]

            # 跳过空白行 / 合计行 / 期初余额行 / 页脚说明行
            if looks_like_non_data_row(row_scan):
                continue

            date_str, date_status = normalize_date(date_raw)
            pay_state, payment_num = amount_state(payment_raw)
            rec_state, receipt_num = amount_state(receipt_raw)
            bal_state, balance_num = amount_state(balance_raw)

            # 该行是否带有"交易痕迹"：任一金额有值、或流水号/摘要非空
            has_trace = (
                pay_state != 'empty' or rec_state != 'empty'
                or not is_blank_cell(txid_raw) or not is_blank_cell(summary_raw)
            )

            # 逐项判断"写坏了"：日期解析失败、金额列非空却解析不出数字
            reasons = []
            if date_status == 'bad':
                reasons.append(f'交易日期无法解析(原值: {date_raw!r})')
            elif date_status == 'empty' and has_trace:
                reasons.append('交易日期缺失但整行有交易痕迹')
            if pay_state == 'bad':
                reasons.append(f'付款金额写坏(原值: {payment_raw!r})')
            if rec_state == 'bad':
                reasons.append(f'收款金额写坏(原值: {receipt_raw!r})')
            if bal_state == 'bad':
                reasons.append(f'余额写坏(原值: {balance_raw!r})')

            # 日期为空且整行也没有交易痕迹：视为表尾空白行，正常跳过
            if date_status == 'empty' and not has_trace:
                continue

            data_row_seen += 1

            if reasons:
                # 有交易痕迹却字段写坏：逐行留证，既不写进总表冒充干净记录，也不静默丢弃
                problem_rows.append({'row': row_idx, 'reasons': reasons})
                logger.warning('文件「%s」第 %d 行存在数据问题：%s（保留原文件待人工核对）',
                               filepath, row_idx, '；'.join(reasons))
                continue

            # 付款恒为负、收款恒为正，保持正负逻辑一致
            payment = -abs(payment_num) if payment_num is not None else None
            receipt = abs(receipt_num) if receipt_num is not None else None

            rows.append({
                '唯一id': generate_unique_id(),
                '银行': bank,
                '银行账号': account,
                '主体': subject,
                '交易日期': date_str,
                '付款': payment,
                '收款': receipt,
                '摘要': clean_text(summary_raw),
                '对方户名': clean_text(counterpart_raw),
                '余额': balance_num,
                '交易流水号': clean_text(txid_raw),
            })

        wb.close()
        logger.info('%s文件处理完成：干净记录 %d 条，问题行 %d 条',
                    bank, len(rows), len(problem_rows))
        return {
            'bank': bank,
            'account': account,
            'account_missing': account_missing,
            'subject_status': subject_status,
            'subject': subject,
            'rows': rows,
            'problem_rows': problem_rows,
            'data_row_seen': data_row_seen,
        }
    finally:
        cleanup_temp_file(tmp_path)


# ──────────────────────────────────────────────
# 去重（只影响总表结果，不改动任何原始文件）
# ──────────────────────────────────────────────

def _amount_key(value):
    """把金额规范化为去重用的键（None 与数值统一表达）"""
    if value is None:
        return ''
    return format(float(value), '.2f')


def dedup_rows(all_rows):
    """
    合并总表前做一次重复判断：
      - 若 银行+账号+日期+流水号+付款+收款+余额 完全一致 -> 视为重复，仅保留一条
      - 若流水号为空，则退化用 银行+账号+日期+摘要+付款+收款+余额 判断
    返回 (deduped_rows, original_count, deduped_count)。
    """
    logger = get_logger()
    seen = set()
    deduped = []
    for row in all_rows:
        txid = (row.get('交易流水号') or '').strip()
        if txid:
            key = (
                row['银行'], row['银行账号'], row['交易日期'], txid,
                _amount_key(row['付款']), _amount_key(row['收款']),
                _amount_key(row['余额']),
            )
        else:
            key = (
                row['银行'], row['银行账号'], row['交易日期'],
                (row.get('摘要') or '').strip(),
                _amount_key(row['付款']), _amount_key(row['收款']),
                _amount_key(row['余额']),
            )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(row)

    original_count = len(all_rows)
    deduped_count = len(deduped)
    logger.info('去重完成：原始提取 %d 条，去重后 %d 条（移除 %d 条重复）',
                original_count, deduped_count, original_count - deduped_count)
    return deduped, original_count, deduped_count


# ──────────────────────────────────────────────
# 副本创建（重复执行时不覆盖已有副本，避免误删未核对的异常文件）
# ──────────────────────────────────────────────

def make_check_copy(folder):
    """
    在原文件夹同级目录创建"原名＋检验版"副本，原文件夹绝不改动。
    若目标已存在（用户对同一目录重复执行），不覆盖旧副本，
    而是追加时间戳生成一个新的副本目录，避免误删上一轮尚未人工核对的异常文件。
    返回新副本目录路径。
    """
    logger = get_logger()
    folder = folder.rstrip('/\\')
    folder_name = os.path.basename(folder)
    parent_dir = os.path.dirname(folder)

    base_target = os.path.join(parent_dir, f"{folder_name}＋检验版")
    target = base_target
    if os.path.exists(target):
        stamp = datetime.now().strftime('%Y%m%d%H%M%S')
        target = f"{base_target}_{stamp}"
        # 极端情况下同秒重复，继续加序号兜底
        seq = 1
        while os.path.exists(target):
            target = f"{base_target}_{stamp}_{seq}"
            seq += 1
        logger.info('检验版副本已存在，改用新目录以免覆盖未核对文件: %s', target)

    shutil.copytree(folder, target)
    logger.info('已复制文件夹为检验版副本: %s', target)
    return target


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

    # ── 查找并载入主体映射表 ──
    lookup_file = find_lookup_file(script_dir)
    if not lookup_file:
        show_warning(
            '警告',
            '在程序所在目录下未找到主体查找表文件，\n"主体"列将为空。\n'
            '建议将查找表文件命名为"主体查找表.xlsx"并放在程序所在目录下。'
        )
        logger.warning('未找到主体查找表，"主体"列将为空')
    lookup_map = load_lookup_map(lookup_file)

    # ── 复制文件夹（只处理副本，原目录不动；重复执行不覆盖旧副本） ──
    try:
        new_folder = make_check_copy(folder)
    except Exception as e:
        show_warning('错误', f'复制文件夹失败：{e}')
        logger.error('复制文件夹失败: %s', e, exc_info=True)
        return

    # ── 扫描待处理 Excel 文件 ──
    excel_files = scan_excel_files(new_folder)
    if not excel_files:
        show_info('提示', '文件夹中未发现任何待处理的银行流水 Excel 文件。')
        logger.warning('检验版文件夹中未发现任何待处理 Excel 文件')
        return

    # ── 逐文件处理与结果分流 ──
    all_rows = []
    exception_records = []    # 异常结果清单条目（已定案的部分）
    summary_candidates = []   # 产出了明细、待去重后再定案的文件

    def add_exception(filepath, bank, reason, in_summary, note=''):
        exception_records.append({
            '原文件名': os.path.basename(filepath),
            '所属银行': bank or '无法识别',
            '失败或保留原因': reason,
            '是否进入总表': in_summary,
            '备注': note,
        })

    for filepath in excel_files:
        bank = identify_bank(filepath)

        # 1) 银行无法识别 → 保留
        if not bank or bank not in BANK_CONFIG:
            add_exception(filepath, None, '文件名前缀无法明确识别银行', '否',
                          '保留原文件，请人工确认银行类型')
            continue

        # 2) 读取 / 解析（损坏、格式异常等）
        try:
            result = process_bank_file(bank, filepath, lookup_map)
        except Exception as e:
            add_exception(filepath, bank, f'读取或格式异常：{e}', '否',
                          '文件可能损坏或格式不符，已保留')
            logger.error('处理文件「%s」时发生错误: %s', filepath, e, exc_info=True)
            continue

        # 3) 关键列缺失：银行账号
        if result['account_missing']:
            add_exception(filepath, bank, '关键列缺失：银行账号（B 列）为空', '否',
                          '保留原文件')
            continue

        # 4) 主体匹配失败 / 重复 → 保留，不写入总表
        sub_status = result['subject_status']
        if sub_status == 'not_found':
            add_exception(filepath, bank, '主体匹配失败：查找表中未找到该账号', '否',
                          f'账号={result["account"]}，保留原文件')
            continue
        if sub_status == 'duplicate':
            add_exception(filepath, bank, '主体匹配失败：账号在查找表中重复出现', '否',
                          f'账号={result["account"]}，保留原文件')
            continue
        if sub_status == 'empty':
            add_exception(filepath, bank, '主体匹配失败：银行账号为空', '否', '保留原文件')
            continue

        rows = result['rows']
        problem_rows = result['problem_rows']

        # 先把"写坏了"的行逐行登记到异常清单——无论该文件最终是否有干净记录进总表，
        # 这些有交易痕迹却字段写坏的行都不能静默吞掉，必须让财务看到漏单风险。
        for pr in problem_rows:
            add_exception(
                filepath, bank,
                f'第 {pr["row"]} 行数据写坏：' + '；'.join(pr['reasons']),
                '否', '该行未进入总表，保留原文件待人工核对',
            )

        # 5) 识别成功但无干净交易明细 → 保留
        if not rows:
            if problem_rows:
                add_exception(
                    filepath, bank,
                    f'识别成功但 {len(problem_rows)} 行交易全部写坏，无干净明细', '否',
                    '存在漏单风险，逐行原因见上，保留原文件',
                )
            else:
                add_exception(filepath, bank, '识别成功但无有效交易明细', '否',
                              '未提取到任何交易行，已保留')
            continue

        # 6) 有干净明细 → 标记来源文件后并入待去重集合；是否算"成功件"要等去重后再定案
        for r in rows:
            r['__src'] = filepath
        all_rows.extend(rows)
        summary_candidates.append({
            'filepath': filepath,
            'bank': bank,
            'extracted': len(rows),
            'problem_count': len(problem_rows),
        })

    # ── 去重（只影响总表结果，不改动任何原始文件） ──
    deduped_rows, original_count, deduped_count = dedup_rows(all_rows)

    # ── 去重后定案：统计每个候选文件真正进入总表（存活）的记录数 ──
    # 关键规则：整份文件去重后若没有任何记录真正进入总表（纯重复补打件），
    # 绝不能按成功件删除；有存活记录、且无写坏行的才算完全成功、可删除。
    surviving_counts = {}
    for r in deduped_rows:
        src = r.get('__src')
        if src is not None:
            surviving_counts[src] = surviving_counts.get(src, 0) + 1

    success_full_files = []   # 完全成功、可删除
    for cand in summary_candidates:
        fp = cand['filepath']
        survived = surviving_counts.get(fp, 0)
        if survived == 0:
            # 提取到的记录全部与其它文件重复，去重后无一进入总表 → 纯重复补打件，保留
            add_exception(fp, cand['bank'], '重复补打：去重后无记录进入总表', '否',
                          f'提取 {cand["extracted"]} 条均为重复，未进入总表，保留原文件')
            logger.info('文件「%s」为纯重复补打件，去重后无记录进入总表，保留原文件', fp)
        elif cand['problem_count'] > 0:
            # 部分行干净、部分行写坏：不当成纯成功文件删除，保留待人工核对
            add_exception(fp, cand['bank'],
                          f'部分行写坏（{cand["problem_count"]} 行，逐行原因见上）', '是(部分)',
                          f'{survived} 条干净记录进入总表，文件保留待核对')
            logger.info('文件「%s」部分成功（进入总表 %d 条，写坏 %d 行），保留原文件',
                        fp, survived, cand['problem_count'])
        else:
            success_full_files.append(fp)
            logger.info('成功处理文件: %s（进入总表 %d 条）', fp, survived)

    # ── 输出总表 ──
    columns = [
        '唯一id', '银行', '银行账号', '主体', '交易日期',
        '付款', '收款', '摘要', '对方户名', '余额', '交易流水号',
    ]
    summary_written = False
    output_path = os.path.join(script_dir, OUTPUT_SUMMARY_NAME)
    if deduped_rows:
        df = pd.DataFrame(deduped_rows, columns=columns)
        # 固定各列输出格式，避免日期忽而 datetime 忽而字符串等不一致
        for col in ('唯一id', '银行', '银行账号', '主体', '交易日期',
                    '摘要', '对方户名', '交易流水号'):
            df[col] = df[col].fillna('').astype(str)
        for col in ('付款', '收款', '余额'):
            df[col] = pd.to_numeric(df[col], errors='coerce')
        try:
            df.to_excel(output_path, index=False, engine='openpyxl')
            summary_written = True
            logger.info('总表输出完成: %s（去重后 %d 条）', output_path, deduped_count)
        except Exception as e:
            logger.error('写出总表失败: %s', e, exc_info=True)
            show_warning('错误', f'写出总表失败：{e}\n为安全起见不删除任何文件。')
    else:
        logger.warning('未提取到任何有效银行流水记录，不生成总表')

    # ── 输出异常结果清单（与总表同目录） ──
    exception_path = os.path.join(script_dir, OUTPUT_EXCEPTION_NAME)
    if exception_records:
        try:
            ex_df = pd.DataFrame(exception_records, columns=[
                '原文件名', '所属银行', '失败或保留原因', '是否进入总表', '备注'])
            ex_df.to_excel(exception_path, index=False, engine='openpyxl')
            logger.info('异常结果清单输出完成: %s（共 %d 条）',
                        exception_path, len(exception_records))
        except Exception as e:
            logger.error('写出异常结果清单失败: %s', e, exc_info=True)

    # ── 删除文件：仅"成功识别+成功提取+去重后确有记录进入总表"的文件 ──
    # 只有总表确实写出成功后才执行删除，避免总表/异常清单/日志结论互相打架。
    deleted_count = 0
    if summary_written:
        for filepath in success_full_files:
            try:
                os.remove(filepath)
                deleted_count += 1
                logger.info('已删除完全成功的文件: %s', filepath)
            except OSError as e:
                logger.error('删除文件「%s」失败: %s', filepath, e)
    else:
        if success_full_files:
            logger.warning('总表未成功写出，出于安全考虑保留全部文件，未执行删除')

    # ── 汇总提示 ──
    msg = (
        f'处理完成！\n\n'
        f'扫描文件数：{len(excel_files)}\n'
        f'原始提取条数：{original_count}\n'
        f'去重后条数：{deduped_count}\n'
        f'完全成功并删除的文件数：{deleted_count}\n'
        f'异常/保留文件数：{len(exception_records)}\n'
    )
    if summary_written:
        msg += f'\n总表路径：{output_path}'
    else:
        msg += '\n（本次未生成总表）'
    if exception_records:
        msg += f'\n异常清单路径：{exception_path}'
        msg += f'\n检验版目录（保留文件在此）：{new_folder}'

    show_info('完成', msg)
    logger.info('========== 银行流水检验工具运行结束 ==========')


if __name__ == '__main__':
    main()
