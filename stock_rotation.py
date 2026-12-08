# -*- coding: utf-8 -*-
"""
股票轮动记录 —— GitHub Actions 移植版
（原文件：股票轮动记录_并行.py）

读取“轮动股票记录.xlsx”，自动补充每只股票从最早记录日到今日的所有交易日数据。
输出：将缺失的交易行情写入原文件，保留原有数据不变。
注意：日期列保持原始格式（如20260807），不作格式化。

【与本地版差异】
1. Excel 路径改为环境变量 EXCEL_FILE（默认取同目录下的 轮动股票记录.xlsx）。
2. Bark 推送密钥改为环境变量 BARK_KEY，通过 GitHub Secret 注入，不再硬编码。
"""

import requests
import json
import re
import pandas as pd
import time
import random
import os
import sys
import builtins
import traceback
from datetime import datetime, date, timedelta
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor   # ← 新增


# ===== 随机延时配置（每次访问链接后调用） =====
MIN_DELAY = 0.5      # 最短延时（秒）
MAX_DELAY = 1.3      # 最长延时（秒）

# ===== 并发配置（新增） =====
MAX_WORKERS = 5      # 并发线程数；4~6 较稳，太大易被新浪限流

# ===== 可配置项（通过环境变量注入） =====
# Excel 文件路径，默认取脚本同目录下的 轮动股票记录.xlsx
EXCEL_FILE = os.environ.get('EXCEL_FILE', os.path.join(os.path.dirname(os.path.abspath(__file__)), '轮动股票记录.xlsx'))


def random_delay(min_sec=MIN_DELAY, max_sec=MAX_DELAY):
    """访问链接后执行一次随机延时，模拟人工访问节奏"""
    t = random.uniform(min_sec, max_sec)
    time.sleep(t)
    return t


# ===== 获取最近的交易日（跳过周六日） =====
def get_last_trading_day(dt):
    """
    返回离 dt 最近的交易日（简单跳过周六日）。
    若 dt 是周六，退到周五；周日则退到周五。
    法定节假日需手动扩展，此处不做处理。
    """
    if dt.weekday() == 5:      # 周六
        return dt - timedelta(days=1)
    elif dt.weekday() == 6:    # 周日
        return dt - timedelta(days=2)
    else:
        return dt


# ---------- 缓存机制 ----------
_kline_cache = {}       # {sina_code: list_of_kline_dict}
_name_cache = {}        # {sina_code: stock_name}


# ---------- 文件占用检查 ----------
def is_file_in_use(filepath):
    """检查文件是否被其他进程占用（如Excel打开）"""
    if not os.path.exists(filepath):
        return False
    try:
        with open(filepath, 'rb+') as f:
            pass
        return False
    except (IOError, PermissionError):
        return True


# ---------- 数据获取函数（带重试 + 随机延时） ----------
def get_kline_sina(code, count=200, retries=3):
    """获取某只股票最近count个交易日（日线）数据"""
    url = 'http://money.finance.sina.com.cn/quotes_service/api/json_v2.php/CN_MarketData.getKLineData'
    params = {
        'symbol': code,
        'scale': '240',
        'ma': '5',
        'datalen': count
    }
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
        'Referer': 'https://finance.sina.com.cn'
    }
    for attempt in range(retries):
        try:
            resp = requests.get(url, params=params, headers=headers, timeout=8)
            resp.encoding = 'utf-8'
            data = json.loads(resp.text)
            if data:
                return data
        except Exception as e:
            print(f"获取K线失败 (尝试{attempt+1}/{retries}): {e}")
        finally:
            # 无论成功、失败还是异常，访问链接后都随机延时
            random_delay()
    return []


def get_stock_name_sina(code, retries=3):
    """获取股票名称（带缓存）"""
    if code in _name_cache:
        return _name_cache[code]
    url = f'http://hq.sinajs.cn/list={code}'
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
        'Referer': 'https://finance.sina.com.cn'
    }
    for attempt in range(retries):
        try:
            resp = requests.get(url, headers=headers, timeout=5)
            resp.encoding = 'gbk'
            text = resp.text
            match = re.search(r'="(.*?)"', text)
            if not match:
                return None
            parts = match.group(1).split(',')
            if len(parts) < 1:
                return None
            name = parts[0].strip()
            _name_cache[code] = name
            return name
        except Exception:
            pass
        finally:
            # 无论成功、失败还是异常，访问链接后都随机延时
            random_delay()
    return None


def get_stock_kline_cached(code, count=200):
    """获取某股票K线数据，并缓存结果"""
    if code not in _kline_cache:
        klines = get_kline_sina(code, count)
        if klines:
            klines_sorted = sorted(klines, key=lambda x: x['day'])
            _kline_cache[code] = klines_sorted
        else:
            _kline_cache[code] = []
    return _kline_cache[code]


def code_to_sina(code_str):
    """将6位数字代码转为新浪格式（如sh600721）"""
    code_str = str(code_str).strip().zfill(6)
    if code_str.startswith('6'):
        return 'sh' + code_str
    elif code_str.startswith('0') or code_str.startswith('3'):
        return 'sz' + code_str
    else:
        return code_str


def to_date_int(dt):
    """将date对象转为整数 YYYYMMDD"""
    return int(dt.strftime('%Y%m%d'))


def parse_date(val):
    """将原始日期值（整数或字符串）解析为date对象"""
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        val = int(val)
        s = str(val)
    else:
        s = str(val).strip()
    if len(s) == 8 and s.isdigit():
        return datetime.strptime(s, '%Y%m%d').date()
    else:
        try:
            dt = pd.to_datetime(val, errors='coerce')
            if pd.notna(dt):
                return dt.date()
        except:
            pass
    return None


# ============================================================
# ================ 新增：并发预取模块 ================
# ============================================================
def prefetch_all(codes):
    """
    并发预取 K 线与名称，填充 _kline_cache / _name_cache。
    - 失败静默（原循环走到时再按原逻辑处理）。
    - 因 unique_codes 已去重，每个 sina_code 只请求一次，无 race，无需加锁。
    """
    if not codes:
        return

    def _fetch_one(code_str):
        sina_code = code_to_sina(code_str)
        klines = get_stock_kline_cached(sina_code, count=200)
        # 与原逻辑一致：K 线成功才去取名称
        if klines:
            get_stock_name_sina(sina_code)

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        # map 会阻塞直到全部完成；_fetch_one 内部已捕获异常，不会抛出
        list(pool.map(_fetch_one, codes))
# ============================================================


# ---------- 主处理 ----------
def main():
    start_time = time.time()

    excel_file = EXCEL_FILE  # 通过环境变量 EXCEL_FILE 配置，默认同目录

    # ========== 检查目标文件是否被占用 ==========
    if is_file_in_use(excel_file):
        print(f"错误：目标文件 {excel_file} 正在被其他程序（如Excel）占用，请关闭后重试。")
        sys.exit(1)

    try:
        df = pd.read_excel(excel_file, sheet_name=0, dtype={'股票代码': str, '日期': object})
    except Exception as e:
        print(f"读取Excel失败: {e}")
        return

    # 检查必需列
    required_cols = ['日期', '股票代码']
    if not all(col in df.columns for col in required_cols):
        print("Excel缺少必要的列：日期 或 股票代码")
        return

    # 确保所有目标列存在并初始化类型
    str_cols = ['股票名称']
    for col in str_cols:
        if col not in df.columns:
            df[col] = ''
        df[col] = df[col].astype('object')

    numeric_cols = ['开盘价', '收盘价', '最高价', '最低价', '开盘涨幅', '涨跌幅(%)',
                    '成交量(手)', '成交额(万元)', '换手率(%)']
    for col in numeric_cols:
        if col not in df.columns:
            df[col] = 0.0
        else:
            df[col] = pd.to_numeric(df[col], errors='coerce').astype(float)
        df[col] = df[col].fillna(0.0)

    # 解析日期列
    df['日期_dt'] = df['日期'].apply(parse_date)
    if df['日期_dt'].isna().any():
        print("警告：存在无法解析的日期行，这些行将被忽略（不会用于补充数据）")

    today_raw = date.today()
    today = get_last_trading_day(today_raw)
    print(f"今日实际日期: {today_raw.strftime('%Y%m%d')}, 目标截止交易日: {today.strftime('%Y%m%d')}")

    unique_codes = df['股票代码'].unique()
    new_rows = []
    total_codes = len(unique_codes)

    # ===== 改动 1：新增中止标志 =====
    aborted = False

    # ============================================================
    # ================ 新增：并发预取阶段 ================
    # 先把真正需要请求的股票筛出来，再一次性并发拉取，填满缓存。
    # ============================================================
    prefetch_list = []
    for code in unique_codes:
        code_str = str(code).strip().zfill(6)
        sub_df = df[df['股票代码'] == code_str]
        valid_sub = sub_df[sub_df['日期_dt'].notna()]
        if valid_sub.empty:
            continue  # 无有效日期，原循环会跳过，无需预取
        max_date = valid_sub['日期_dt'].max()
        row_max = df[(df['股票代码'] == code_str) & (df['日期_dt'] == max_date)]
        if not row_max.empty:
            close_val = row_max.iloc[0]['收盘价']
            if pd.notna(close_val) and close_val != 0 and max_date == today:
                continue  # 已是最新，原循环会跳过，无需预取
        prefetch_list.append(code_str)

    if prefetch_list:
        print(f"\n=== 并发预取 {len(prefetch_list)} 只股票的K线（并发数 {MAX_WORKERS}）===")
        _t0 = time.time()
        prefetch_all(prefetch_list)
        print(f"=== 预取完成，耗时 {time.time() - _t0:.2f} 秒 ===\n")
    else:
        print("\n没有需要预取的股票（均已是最新或缺少有效日期）\n")
    # ============================================================

    for idx, code in enumerate(unique_codes, 1):
        code_str = str(code).strip().zfill(6)
        print(f"\n--- 进度: {idx}/{total_codes} --- 处理股票: {code_str}")

        sina_code = code_to_sina(code_str)
        print(f"处理股票: {code_str}")

        sub_df = df[df['股票代码'] == code_str]
        valid_sub = sub_df[sub_df['日期_dt'].notna()]
        if valid_sub.empty:
            print(f"  股票 {code_str} 没有有效日期记录，跳过补充")
            continue

        min_date = valid_sub['日期_dt'].min()
        max_date = valid_sub['日期_dt'].max()
        print(f"  最早记录日期: {min_date.strftime('%Y-%m-%d')}, 最新记录日期: {max_date.strftime('%Y-%m-%d')}")

        # 优化检查：最新日期已是今日且有数据则跳过
        row_max = df[(df['股票代码'] == code_str) & (df['日期_dt'] == max_date)]
        if not row_max.empty:
            close_val = row_max.iloc[0]['收盘价']
            if pd.notna(close_val) and close_val != 0 and max_date == today:
                print(f"  股票 {code_str} 最新日期 {max_date.strftime('%Y-%m-%d')} 已有数据且为今日（交易日），跳过更新")
                continue

        klines = get_stock_kline_cached(sina_code, count=200)   # ← 预取后直接命中缓存

        # ===== 改动 2：获取失败 → 中止循环，跳出后保存已获取的数据 =====
        if not klines:
            print(f"  无法获取 {sina_code} 的K线数据，终止程序，并保存已获取的数据")
            aborted = True
            break
        # =========================================================

        klines_sorted = klines
        date_to_idx = {datetime.strptime(k['day'], '%Y-%m-%d').date(): i
                       for i, k in enumerate(klines_sorted)}
        stock_name = get_stock_name_sina(sina_code) or "未知"      # ← 预取后直接命中缓存

        existing_date_info = {}
        for idx_row, row in df[df['股票代码'] == code_str].iterrows():
            d = row['日期_dt']
            if pd.notna(d):
                existing_date_info[d] = row['收盘价']

        for k in klines_sorted:
            k_date = datetime.strptime(k['day'], '%Y-%m-%d').date()
            if k_date < min_date or k_date > today:
                continue

            idx_date = date_to_idx.get(k_date)
            if idx_date is None or idx_date == 0:
                print(f"  日期 {k_date.strftime('%Y-%m-%d')} 无前一日数据，跳过")
                continue
            prev_k = klines_sorted[idx_date - 1]
            prev_close = float(prev_k['close'])

            open_p   = float(k['open'])
            close    = float(k['close'])
            high     = float(k['high'])
            low      = float(k['low'])
            volume   = int(k['volume'])
            change   = (close - prev_close) / prev_close * 100
            open_change = (open_p - prev_close) / prev_close * 100
            amount   = volume * close / 10000.0

            exists = k_date in existing_date_info

            if exists:
                if existing_date_info[k_date] == 0 or pd.isna(existing_date_info[k_date]):
                    row_idx = df[(df['股票代码'] == code_str) & (df['日期_dt'] == k_date)].index[0]
                    df.loc[row_idx, '开盘价']   = round(open_p, 3)
                    df.loc[row_idx, '收盘价']   = round(close, 3)
                    df.loc[row_idx, '最高价']   = round(high, 3)
                    df.loc[row_idx, '最低价']   = round(low, 3)
                    df.loc[row_idx, '开盘涨幅'] = round(open_change, 2)
                    df.loc[row_idx, '涨跌幅(%)'] = round(change, 2)
                    df.loc[row_idx, '成交量(手)'] = volume
                    df.loc[row_idx, '成交额(万元)'] = round(amount, 2)
                    df.loc[row_idx, '换手率(%)'] = 0.0
                    if pd.isna(df.loc[row_idx, '股票名称']) or df.loc[row_idx, '股票名称'] == '':
                        df.loc[row_idx, '股票名称'] = stock_name
                    print(f"  更新空白行: {k_date.strftime('%Y-%m-%d')} 开{open_p} 收{close} 涨{change:.2f}%")
                else:
                    continue
            else:
                new_row = {
                    '日期': to_date_int(k_date),
                    '股票代码': code_str,
                    '股票名称': stock_name,
                    '开盘价': round(open_p, 3),
                    '收盘价': round(close, 3),
                    '最高价': round(high, 3),
                    '最低价': round(low, 3),
                    '开盘涨幅': round(open_change, 2),
                    '涨跌幅(%)': round(change, 2),
                    '成交量(手)': volume,
                    '成交额(万元)': round(amount, 2),
                    '换手率(%)': 0.0
                }
                new_rows.append(new_row)
                print(f"  新增: {k_date.strftime('%Y-%m-%d')} 开{open_p} 收{close} 涨{change:.2f}%")

    # ==================== 保存（无论是否中止，均执行） ====================
    df_save = df.drop(columns=['日期_dt'], errors='ignore')

    if new_rows:
        df_new = pd.DataFrame(new_rows)
        df_save = pd.concat([df_save, df_new], ignore_index=True)
        df_save = df_save.sort_values(['日期', '股票代码']).reset_index(drop=True)
        df_save['日期'] = df_save['日期'].astype(int)
        print(f"共新增 {len(new_rows)} 条记录")
    else:
        print("没有需要新增的记录")

    try:
        df_save.to_excel(excel_file, index=False, sheet_name='Sheet1')
        print(f"数据已保存至 {excel_file}")
    except Exception as e:
        print(f"保存Excel失败: {e}")

    # ===== 改动 3：如果是因为抓取失败而中止的，保存完成后退出 =====
    if aborted:
        print("\n⚠ 由于K线数据获取失败，程序已提前终止，但已成功保存当前已获取的数据。")
        elapsed = time.time() - start_time
        print(f"总运行时长: {elapsed:.2f} 秒")
        sys.exit(2)
    # =========================================================

    elapsed = time.time() - start_time
    print(f"\n总运行时长: {elapsed:.2f} 秒")


# ============================================================
# ==================== Bark 推送通知 ====================
# ============================================================
BARK_KEY = os.environ.get('BARK_KEY', '').strip()
BARK_API = f'https://api.day.app/{BARK_KEY}' if BARK_KEY else ''


def send_bark(title, body, level='active', group='股票轮动'):
    """发送 Bark 推送；本身失败也不影响主流程，绝不抛出异常。未配置 BARK_KEY 时静默跳过。"""
    if not BARK_KEY:
        return
    try:
        payload = {
            'title': title,
            'body': body,
            'level': level,
            'group': group,
        }
        resp = requests.post(BARK_API, json=payload, timeout=8)
        _bark_print = getattr(builtins, '_bark_orig_print', print)
        if resp.status_code == 200:
            _bark_print(f"[Bark] 已推送: {title}")
        else:
            _bark_print(f"[Bark] 推送失败，状态码 {resp.status_code}: {resp.text[:120]}")
    except Exception as e:
        _bark_print = getattr(builtins, '_bark_orig_print', print)
        _bark_print(f"[Bark] 推送异常: {e}")


_ERROR_KEYWORDS = ('失败', '错误', '异常', '占用', '缺少')


def run_with_notification():
    """包一层 main()：开始 / 出错 / 结束 都会通过 Bark 推送。"""
    start_ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    if not BARK_KEY:
        print("[Bark] 未配置 BARK_KEY 环境变量，将跳过推送通知")
    send_bark('▶ 股票数据补充 开始', f'任务开始执行\n时间: {start_ts}')

    _orig_print = print
    builtins._bark_orig_print = _orig_print
    error_msgs = []

    def _hooked_print(*args, **kwargs):
        _orig_print(*args, **kwargs)
        try:
            msg = ' '.join(str(a) for a in args)
            if '失败' in msg and '尝试' in msg:
                return
            if any(kw in msg for kw in _ERROR_KEYWORDS):
                if msg not in error_msgs:
                    error_msgs.append(msg)
        except Exception:
            pass

    builtins.print = _hooked_print

    exit_code = 0
    uncaught = None
    try:
        main()
    except SystemExit as e:
        exit_code = e.code if isinstance(e.code, int) else 0
    except BaseException as e:
        traceback.print_exc()
        uncaught = e
        exit_code = 99
    finally:
        builtins.print = _orig_print

    end_ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    if uncaught is not None:
        send_bark('❌ 股票数据补充 出错',
                  f'未捕获异常: {type(uncaught).__name__}: {uncaught}\n时间: {end_ts}',
                  level='timeSensitive')
    elif exit_code == 1:
        send_bark('❌ 股票数据补充 出错',
                  f'目标 Excel 被占用或无法打开，程序退出\n时间: {end_ts}',
                  level='timeSensitive')
    elif exit_code == 2:
        send_bark('⚠️ 股票数据补充 提前终止',
                  f'K线数据获取失败，已保存当前已获取的数据\n时间: {end_ts}',
                  level='timeSensitive')
    elif error_msgs:
        body = '\n'.join(error_msgs[:5])
        if len(error_msgs) > 5:
            body += f'\n... 共 {len(error_msgs)} 条'
        send_bark('⚠️ 股票数据补充 完成(含警告)', f'{body}\n时间: {end_ts}')
    else:
        send_bark('✅ 股票数据补充 完成', f'任务已正常结束\n时间: {end_ts}')

    if exit_code != 0:
        sys.exit(exit_code)


if __name__ == '__main__':
    run_with_notification()
