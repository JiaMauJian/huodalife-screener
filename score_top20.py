# 長期強勢型成長股 評分選股工具
# 輸出：前20名詳細分析（主要缺點由 Claude 判斷）+ 歷史排名存檔 + 回寫前10名至 Excel
# 使用方式：python score_top20.py <xlsm檔案路徑>
#   例：python score_top20.py "選股名單\202604\長期強勢型成長股_圖表彙整_20260513_0938.xlsm"
#   不帶參數：自動找 選股名單 各子資料夾內最新的「長期強勢型」xlsm

import pandas as pd
import numpy as np
import sys
import os
import ast
import warnings
from datetime import datetime
warnings.filterwarnings('ignore')
sys.stdout.reconfigure(encoding='utf-8')

# ── 同時輸出到 txt 檔案 ──────────────────────────────────────
class _Tee:
    def __init__(self, *streams):
        self._streams = streams
    def write(self, s):
        for st in self._streams:
            st.write(s)
    def flush(self):
        for st in self._streams:
            st.flush()
    def reconfigure(self, **kw):   # 相容 sys.stdout.reconfigure 呼叫
        pass

_log_path = os.path.join(r'C:\Users\amau7\Desktop\選股',
                         f'score_output_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt')
_log_file = open(_log_path, 'w', encoding='utf-8')
sys.stdout = _Tee(sys.__stdout__, _log_file)

# ── 參數 ────────────────────────────────────────────────
BASE = r'C:\Users\amau7\Desktop\選股'

# 解析 argv：純數字 = TOP_N；--prepare/--apply = 半自動模式；其他 = xlsm 路徑
# 用法：python score_top20.py [xlsm路徑] [TOP_N] [--prepare|--apply]
#   python score_top20.py             → 預設 top 20
#   python score_top20.py 30          → top 30
#   python score_top20.py "path.xlsm"      → 預設 top 20
#   python score_top20.py "path.xlsm" 30   → top 30
#   python score_top20.py "path.xlsm" 25 --prepare → 第一次純評分，不回寫
#   python score_top20.py "path.xlsm" 25 --apply   → 第二次回寫 Excel，確認後手動儲存
TOP_N = 20
XLSM = None
MODE = 'interactive'
for arg in sys.argv[1:]:
    if arg in ('--prepare', '--first'):
        MODE = 'prepare'
    elif arg in ('--apply', '--writeback'):
        MODE = 'apply'
    elif arg in ('--interactive', '--manual'):
        MODE = 'interactive'
    elif arg.startswith('--'):
        print(f"未知參數：{arg}")
        sys.exit(1)
    elif arg.isdigit():
        TOP_N = int(arg)
    else:
        XLSM = arg
        if not os.path.isabs(XLSM):
            XLSM = os.path.join(BASE, XLSM)

if XLSM is not None and not os.path.exists(XLSM):
    wanted = os.path.basename(XLSM)
    found = []
    for dirpath, _, filenames in os.walk(BASE):
        for f in filenames:
            if f == wanted and not f.startswith('~$'):
                found.append(os.path.join(dirpath, f))
    if found:
        XLSM = sorted(found)[-1]

if XLSM is None:
    # 自動找 選股名單 各子資料夾內最新的「長期強勢型」xlsm
    # 排除 ~$ 開頭的 Excel 鎖檔
    root = os.path.join(BASE, '選股名單')
    found = []
    for dirpath, _, filenames in os.walk(root):
        for f in filenames:
            if f.endswith('.xlsm') and '長期強勢型' in f and not f.startswith('~$'):
                found.append(os.path.join(dirpath, f))
    if not found:
        # fallback：找 長期強勢型成長股 資料夾
        root2 = os.path.join(BASE, '長期強勢型成長股')
        if os.path.isdir(root2):
            for f in os.listdir(root2):
                if f.endswith('.xlsm') and not f.startswith('~$'):
                    found.append(os.path.join(root2, f))
    if not found:
        print("找不到長期強勢型 xlsm 檔案")
        sys.exit(1)
    XLSM = sorted(found)[-1]  # 依檔名排序，最新日期在最後

print("="*70)
print("長期強勢型成長股 評分腳本")
print("="*70)
print("""
【半自動流程】
  第 1 次：產生分析，不回寫 Excel
    python score_top20.py "xxx.xlsm" 30 --prepare

  將輸出貼給 Claude，取得新的 DRAWBACKS dict。

  第 2 次：讀取 / 貼上 DRAWBACKS，回寫 Excel，確認後手動 Ctrl+S 儲存
    python score_top20.py "xxx.xlsm" 30 --apply

【CLI 參數】
  python score_top20.py          → 預設前 20
  python score_top20.py 30       → 前 30
  python score_top20.py "xxx.xlsm" 25 → 指定檔案 + 前 25
""")
print("="*70)
print(f"分析檔案：{os.path.basename(XLSM)}")
print(f"TOP_N = {TOP_N}")
print(f"MODE = {MODE}")
print("="*70 + "\n")

# ── 開啟 Excel（程式一開始，讓使用者確認後再繼續）────────────
_excel_obj = None
_wb_obj    = None
_clear_drawbacks = MODE == 'prepare'
_skip_writeback = MODE == 'prepare'
_auto_save_excel = False

if MODE == 'prepare':
    print("[半自動] prepare 模式：本次會清空 DRAWBACKS、只輸出分析，不開啟/回寫 Excel。\n")
else:
    try:
        import win32com.client
        _excel_obj = win32com.client.Dispatch('Excel.Application')
        _excel_obj.Visible = True
        _excel_obj.DisplayAlerts = False

        xlsm_abs = os.path.abspath(XLSM)
        xlsm_basename = os.path.basename(XLSM).lower()
        for book in _excel_obj.Workbooks:
            if os.path.basename(book.FullName).lower() == xlsm_basename:
                _wb_obj = book
                break
        if _wb_obj is None:
            _wb_obj = _excel_obj.Workbooks.Open(xlsm_abs)

        if MODE == 'apply':
            print(f"Excel 已開啟：{os.path.basename(XLSM)}\n[半自動] apply 模式：保留 DRAWBACKS，完成後會自動回寫；請確認後手動 Ctrl+S 儲存。\n")
        else:
            input(f"Excel 已開啟：{os.path.basename(XLSM)}\n確認後請回到這裡按 Enter 開始評分與回寫...")
            _ans = input("要清空 DRAWBACKS（清除上期缺點資料，重新分析）嗎？[y/N] ").strip().lower()
            _clear_drawbacks = _ans in ('y', 'yes')
    except ImportError:
        print("[提示] 未安裝 pywin32，跳過 Excel 互動（只輸出分析，不回寫）\n")
    except Exception as _e:
        print(f"[提示] 開啟 Excel 失敗：{_e}，跳過互動\n")

# ── 讀取資料 ────────────────────────────────────────────
xl = pd.ExcelFile(XLSM, engine='openpyxl')

df_all = xl.parse('選股名單與條件', header=None)
# 欄數可能因 F欄「主要缺點」而變成 6 欄，只取前 5 欄
df_all = df_all.iloc[:, :5]
df_all.columns = ['股號', '公司名稱', '選擇', '排名', '成交金額']

df_rev = xl.parse('營收與月均價', header=None)
rev_index = {}
for idx, val in df_rev[0].items():
    if isinstance(val, str) and '(' in val and ')' in val:
        code = val.split('(')[1].replace(')', '').strip()
        if code not in rev_index:
            rev_index[code] = idx

df_q = xl.parse('季表', header=None)
q_index = {}
for idx, val in df_q[0].items():
    if isinstance(val, str) and '(' in val and ')' in val:
        code = val.split('(')[1].replace(')', '').strip()
        if code not in q_index:
            q_index[code] = idx

df_yr = xl.parse('年表', header=None)
yr_index = {}
for idx, val in df_yr[0].items():
    if isinstance(val, str) and '(' in val and ')' in val:
        code = val.split('(')[1].replace(')', '').strip()
        if code not in yr_index:
            yr_index[code] = idx


REV_COLS = ['年月','營業收入','月增率','去年同期','年增率',
            '累計營收','累計去年同期','累積營收年增率','達成率',
            '3月均收','12月均收','3月累積年增率','12月累積年增率',
            '備註','月均價','最高價','最低價']

# ── 工具函式 ────────────────────────────────────────────
def sf(v):
    try:
        if v is None or (isinstance(v, float) and np.isnan(v)): return None
        return float(v)
    except:
        return None

def pct(v):
    if v is None: return 'N/A'
    return f"{v*100:+.1f}%"

def get_rev(code):
    if code not in rev_index: return None
    start = rev_index[code]
    block = df_rev.iloc[start:start+50, :len(REV_COLS)].copy()
    block.columns = REV_COLS
    return block.iloc[3:].dropna(subset=['年月']).copy()

def get_q(code):
    if code not in q_index: return None
    start = q_index[code]
    block = df_q.iloc[start:start+38, :].copy()
    periods = block.iloc[1, 1:].tolist()
    block.index = block.iloc[:, 0].tolist()
    data = block.iloc[:, 1:]
    data.columns = periods
    return data

def get_yr_block(code):
    """回傳年表的原始 block（保留 row offset，對應 Excel 公式的列號）"""
    if code not in yr_index: return None
    start = yr_index[code]
    return df_yr.iloc[start:start+40, :].reset_index(drop=True)


def get_row(qdata, label, cols):
    for idx in qdata.index:
        if isinstance(idx, str) and label in idx:
            return [sf(qdata.loc[idx, c]) if c in qdata.columns else None for c in cols]
    return [None] * len(cols)

def fmt_pct_row(vals):
    return ' -> '.join('N/A' if v is None else f"{v*100:.1f}%" for v in vals)

def fmt_num_row(vals, dec=2):
    return ' -> '.join('N/A' if v is None else f"{v:.{dec}f}" for v in vals)

def fmt_big_row(vals):
    parts = []
    for v in vals:
        if v is None: parts.append('N/A')
        elif abs(v) >= 1000000: parts.append(f"{v/1000000:.1f}B")
        elif abs(v) >= 1000: parts.append(f"{v/1000:.0f}M")
        else: parts.append(f"{v:.0f}K")
    return ' -> '.join(parts)

def parse_drawbacks_text(text):
    """Accept either DRAWBACKS = {...} or a raw {...} dict."""
    text = text.strip()
    if not text:
        raise ValueError("內容是空的")

    if 'DRAWBACKS' in text and '=' in text:
        module = ast.parse(text)
        data = None
        for node in module.body:
            if not isinstance(node, ast.Assign):
                continue
            for target in node.targets:
                if isinstance(target, ast.Name) and target.id == 'DRAWBACKS':
                    data = ast.literal_eval(node.value)
                    break
            if data is not None:
                break
        if data is None:
            raise ValueError("找不到 DRAWBACKS = {...}")
    else:
        data = ast.literal_eval(text)

    if not isinstance(data, dict):
        raise ValueError("貼上的內容不是 dict")
    bad_keys = [k for k in data if not isinstance(k, str)]
    bad_vals = [k for k, v in data.items() if not isinstance(v, str)]
    if bad_keys:
        raise ValueError(f"股號 key 必須是字串：{bad_keys[:3]}")
    if bad_vals:
        raise ValueError(f"主要缺點 value 必須是字串：{bad_vals[:3]}")
    return data

def prompt_and_save_drawbacks():
    print("""
[半自動] drawbacks.py 目前沒有可用資料。
請貼上 Claude 給的 DRAWBACKS = {...}（或只貼 {...}）。
貼完後，另起一行輸入 END，再按 Enter。
""")
    lines = []
    while True:
        line = input()
        if line.strip() == 'END':
            break
        lines.append(line)

    data = parse_drawbacks_text('\n'.join(lines))
    drawbacks_path = os.path.join(BASE, 'drawbacks.py')
    with open(drawbacks_path, 'w', encoding='utf-8') as f:
        f.write("DRAWBACKS = ")
        f.write(repr(data))
        f.write("\n")
    print(f"[半自動] 已驗證並寫入 drawbacks.py（共 {len(data)} 筆）\n")
    return data

# ── 評分函式 ────────────────────────────────────────────
def score_stock(code):
    rev = get_rev(code)
    if rev is None: return -999, {}

    revs_all = [sf(v) for v in rev['營業收入'].tolist()]
    revs_all = [v for v in revs_all if v and v > 0]
    if len(revs_all) < 6: return -999, {}

    rev_median = np.median(revs_all)

    # 當月突兀：最新月 > 前3月均值 2倍，且前一個月沒有同幅跳升（孤立跳升，非持續趨勢）
    has_spike = False
    prev3_avg_score = None
    if len(revs_all) >= 4:
        prev3_avg_score = np.mean(revs_all[-4:-1])
        if prev3_avg_score > 0 and revs_all[-1] > prev3_avg_score * 2.0 and revs_all[-2] < prev3_avg_score * 1.5:
            has_spike = True

    # MoM：直接從 C欄（月增率）讀取 Excel 計算值，不自行推算
    rev_clean_s = rev.dropna(subset=['營業收入'])
    mom_raw = [sf(v) for v in rev_clean_s['月增率'].tolist()]
    mom_raw = [v for v in mom_raw if v is not None and abs(v) < 3.0]  # 排除極端異常值（>300%）
    recent_moms = mom_raw[-6:] if len(mom_raw) >= 6 else mom_raw
    if len(recent_moms) > 2:
        mom_score = np.mean(sorted(recent_moms)[:-1]) * 100  # trimmed：去掉最大值
    elif recent_moms:
        mom_score = np.mean(recent_moms) * 100
    else:
        mom_score = 0

    # 營收 R²（spike 時用前3月均值替換最新月，避免孤立跳升拉高趨勢分）
    clean_revs = list(revs_all)
    if has_spike and prev3_avg_score:
        clean_revs[-1] = prev3_avg_score
    x = np.arange(len(clean_revs))
    if len(x) >= 3:
        c = np.polyfit(x, clean_revs, 1)
        fitted = np.polyval(c, x)
        ss_res = np.sum((np.array(clean_revs) - fitted) ** 2)
        ss_tot = np.sum((np.array(clean_revs) - np.mean(clean_revs)) ** 2)
        r2 = max(0.0, 1 - ss_res / ss_tot) if ss_tot > 0 else 0.0
        slope = c[0]
    else:
        r2, slope = 0.0, 0.0

    # 月均價趨勢 R²（長期強勢型重視月均價與營收同步上升）
    rev_all_p = rev.dropna(subset=['年月'])
    price_r2, price_slope = 0.0, 0.0
    price_vals_s = [sf(v) for v in rev_all_p['月均價'].tolist()[-12:]]
    price_vals_s = [v for v in price_vals_s if v and v > 0]
    if len(price_vals_s) >= 4:
        px = np.arange(len(price_vals_s))
        pc = np.polyfit(px, price_vals_s, 1)
        pf = np.polyval(pc, px)
        pss_res = np.sum((np.array(price_vals_s) - pf) ** 2)
        pss_tot = np.sum((np.array(price_vals_s) - np.mean(price_vals_s)) ** 2)
        price_r2 = max(0.0, 1 - pss_res / pss_tot) if pss_tot > 0 else 0.0
        price_slope = pc[0]

    # 評分（長期強勢型：月增率 + 營收趨勢 + 月均價趨勢；累積YoY不列入評分）
    r2_score = r2 * 30 if slope > 0 else r2 * (-10)
    price_r2_score = price_r2 * 20 if price_slope > 0 else price_r2 * (-5)
    total = mom_score * 0.5 + r2_score + price_r2_score
    if has_spike:
        total -= 50  # 鐵則 8：當月突兀 = 重扣，配合 Claude 重排會放最後

    # 最新月及均值（供詳細輸出用）
    rev_clean = rev.dropna(subset=['營業收入'])
    last = rev_clean.iloc[-1]

    # 月線領先懲罰：前3月已大漲，但後3月漲幅明顯弱化（股價提前消化，現在橫盤或回落）
    price_lead_penalty = 0
    price_lead_desc = None
    rev_all_p = rev.dropna(subset=['年月'])
    raw_prices = [sf(v) for v in rev_all_p['月均價'].tolist()[-7:]]
    prices_ok = [p for p in raw_prices if p and p > 0]
    if len(prices_ok) >= 6:
        p6 = prices_ok[-6]   # 6個月前
        p3 = prices_ok[-3]   # 3個月前（前後段分界）
        p0 = prices_ok[-1]   # 最新月
        if p6 > 0 and p3 > 0:
            early_gain = (p3 - p6) / p6    # 前3個月漲幅
            recent_gain = (p0 - p3) / p3   # 後3個月漲幅
            # 條件：前段已大漲(>40%)，後段明顯弱化（< 前段的 1/3）
            if early_gain > 0.4 and recent_gain < early_gain * 0.33:
                if early_gain > 1.5:
                    price_lead_penalty = 15
                elif early_gain > 0.8:
                    price_lead_penalty = 10
                else:
                    price_lead_penalty = 5
                price_lead_desc = f"前3M+{early_gain*100:.0f}%→後3M{recent_gain*100:+.0f}%"
                total -= price_lead_penalty

    # Hockey stick 指標：近3月均收 / 12月均收（趨勢新鮮度）
    # Hockey stick 形狀是指數型，線性 R² 對它偏低，需獨立計分補償
    # 比值 > 1.3 代表近期衝得比長期均值快很多 → 趨勢新鮮
    hockey_ratio = 0.0
    hockey_score = 0
    rev_clean_h = rev.dropna(subset=['營業收入'])
    if len(rev_clean_h) > 0:
        last_3m_r  = sf(rev_clean_h.iloc[-1]['3月均收'])
        last_12m_r = sf(rev_clean_h.iloc[-1]['12月均收'])
        if last_3m_r and last_12m_r and last_12m_r > 0:
            hockey_ratio = last_3m_r / last_12m_r
            if   hockey_ratio > 2.0: hockey_score = 15
            elif hockey_ratio > 1.5: hockey_score = 10
            elif hockey_ratio > 1.3: hockey_score = 5
            elif hockey_ratio > 1.1: hockey_score = 2
    total += hockey_score

    # ── Hockey Stick 視覺特徵分數（獨立於演算法評分，純客觀視覺指紋）──
    # A. 3M/12M 比值（已算）  B. 底部復甦倍數  C. 底部CV（平坦度）  D. 6M股價漲幅
    hs_visual = 0
    hs_recover = 0.0
    hs_base_cv = 999.0
    hs_p6m = 0.0

    if len(revs_all) >= 12:
        n = len(revs_all)
        base_window = revs_all[:max(6, n - 6)]   # 早期窗口（排除近6月）
        base_min = min(base_window) if base_window else 0
        base_avg = np.mean(base_window) if base_window else 0
        if base_min > 0:
            hs_recover = revs_all[-1] / base_min
        if base_avg > 0:
            hs_base_cv = np.std(base_window) / base_avg

    if len(prices_ok) >= 7 and prices_ok[-7] > 0:
        hs_p6m = (prices_ok[-1] - prices_ok[-7]) / prices_ok[-7] * 100

    # A. 3M/12M ratio
    if   hockey_ratio > 2.0: hs_visual += 40
    elif hockey_ratio > 1.5: hs_visual += 25
    elif hockey_ratio > 1.3: hs_visual += 15
    elif hockey_ratio > 1.1: hs_visual += 5
    # B. 底部復甦倍數
    if   hs_recover > 5:   hs_visual += 30
    elif hs_recover > 3:   hs_visual += 20
    elif hs_recover > 2:   hs_visual += 12
    elif hs_recover > 1.5: hs_visual += 5
    # C. 底部CV（越小越平坦）
    if   hs_base_cv < 0.15: hs_visual += 20
    elif hs_base_cv < 0.25: hs_visual += 12
    elif hs_base_cv < 0.40: hs_visual += 5
    # D. 6M股價漲幅
    if   hs_p6m > 100: hs_visual += 15
    elif hs_p6m > 50:  hs_visual += 10
    elif hs_p6m > 20:  hs_visual += 5

    # ── 季表加分項目（V 規則：營益率 QoQ > 100% / Y 規則：由負轉正） ──
    qoq_score = 0
    qoq_desc = None
    turnaround_score = 0
    turnaround_desc = None
    profit_lag_desc = None
    qdata_for_score = get_q(code)
    if qdata_for_score is not None:
        valid_q_cols = [c for c in qdata_for_score.columns if not (isinstance(c, float) and np.isnan(c))]
        last4_q = valid_q_cols[-4:] if len(valid_q_cols) >= 4 else valid_q_cols
        gross_margin = get_row(qdata_for_score, '毛利率', last4_q)
        op_margin = get_row(qdata_for_score, '營業利益率', last4_q)
        eps_row = get_row(qdata_for_score, '每股盈餘', last4_q)

        # HS 已經很像，但最新季獲利指標 QoQ 下滑：不剔除，交給 Claude 降權保留
        if hs_visual >= 70 or hockey_ratio >= 1.5:
            lag_parts = []
            for label, vals, is_pct in (
                ('毛利率', gross_margin, True),
                ('營益率', op_margin, True),
                ('EPS', eps_row, False),
            ):
                clean_vals = [v for v in vals if v is not None]
                if len(clean_vals) < 2:
                    continue
                prev_v, latest_v = clean_vals[-2], clean_vals[-1]
                if latest_v < prev_v * 0.95:
                    if is_pct:
                        lag_parts.append(f"{label}{prev_v*100:.1f}%→{latest_v*100:.1f}%")
                    else:
                        lag_parts.append(f"{label}{prev_v:.2f}→{latest_v:.2f}")
            if lag_parts:
                profit_lag_desc = "圖形佳但獲利未跟上(" + "、".join(lag_parts) + ")"

        # 過濾 None
        op_valid = [v for v in op_margin if v is not None]
        if len(op_valid) >= 2:
            latest = op_valid[-1]
            prev   = op_valid[-2]
            # V 規則：營益率 QoQ > 100% 加分（跳級訊號，但要兩季都正向）
            if prev > 0 and latest > 0:
                qoq_change = (latest - prev) / abs(prev)
                if qoq_change > 1.0:   # +100% 以上
                    qoq_score = 10
                    qoq_desc = f"營益率QoQ+{qoq_change*100:.0f}%(跳級)"
                elif qoq_change > 0.5: # +50~100%
                    qoq_score = 5
                    qoq_desc = f"營益率QoQ+{qoq_change*100:.0f}%"
            # Y 規則：營益率由負轉正（轉機股加分）
            if prev < 0 and latest > 0:
                turnaround_score = 8
                turnaround_desc = f"營益率由虧轉盈({prev*100:.1f}%→+{latest*100:.1f}%)"
    total += qoq_score + turnaround_score

    # ── BB 規則：股價盤整偵測（僅顯示，不計分）──
    # 樣本僅 1 筆（神達 2025/10），且「盤整」也可能是「漲不動」的負訊號
    # 保留偵測供 Claude 與人工參考買進時機，但不加入演算法總分
    consol_score = 0  # 保留欄位以維持 meta dict 結構，但永遠 0
    consol_desc = None
    if len(prices_ok) >= 3:
        recent3 = prices_ok[-3:]
        mean3 = np.mean(recent3)
        if mean3 > 0:
            cv3 = np.std(recent3) / mean3
            if cv3 < 0.05:   # < 5% 變動 = 盤整
                consol_desc = f"股價盤整(近3月CV={cv3*100:.1f}%，僅參考)"
    # 不加進 total（B 選項：保留訊號顯示，不影響評分）

    # 累積YoY 僅供輸出參考，不列入評分
    cum_yoys = [sf(v) for v in rev['累積營收年增率'].tolist()[-6:]]
    cum_yoys = [min(v, 5.0) for v in cum_yoys if v is not None]
    cum_yoy_avg = np.mean(cum_yoys) * 100 if cum_yoys else 0

    return total, {
        'qoq_score': qoq_score,
        'qoq_desc': qoq_desc,
        'turnaround_score': turnaround_score,
        'turnaround_desc': turnaround_desc,
        'profit_lag_desc': profit_lag_desc,
        'consol_score': consol_score,
        'consol_desc': consol_desc,
        'mom_score': mom_score,
        'r2': r2,
        'slope': slope,
        'price_r2': price_r2,
        'price_slope': price_slope,
        'hockey_ratio': hockey_ratio,
        'hockey_score': hockey_score,
        'hs_visual': hs_visual,
        'hs_recover': hs_recover,
        'hs_base_cv': hs_base_cv,
        'hs_p6m': hs_p6m,
        'cum_yoy': cum_yoy_avg,          # 僅顯示用，不計分
        'latest_yoy': (sf(last['年增率']) or 0) * 100,
        'latest_cum_yoy': sf(last['累積營收年增率']),
        'latest_mom': sf(last['月增率']),
        'latest_rev': sf(last['營業收入']),
        'latest_period': str(last['年月'])[:7],
        'spike': has_spike,
        'rev_median': rev_median,
        'price_lead_penalty': price_lead_penalty,
        'price_lead_desc': price_lead_desc,
    }

# ── 主要缺點（DRAWBACKS）從外部 drawbacks.py 讀取 ──────────────────
# 編輯方式：直接打開 drawbacks.py，將 Claude 提供的 dict 整個替換 DRAWBACKS = {...}
# 有資料時：依 key 順序作為最終排名 + 回寫 Excel
# 全空 {}：跳過回寫，僅輸出供 Claude 分析
try:
    from drawbacks import DRAWBACKS
    print(f"[DRAWBACKS 來源] drawbacks.py（共 {len(DRAWBACKS)} 筆）\n")
except ImportError:
    DRAWBACKS = {}
    print("[警告] 找不到 drawbacks.py，DRAWBACKS 設為空\n")
except Exception as _de:
    DRAWBACKS = {}
    print(f"[警告] 讀取 drawbacks.py 失敗：{_de}，DRAWBACKS 設為空\n")

if _clear_drawbacks:
    DRAWBACKS = {}
    print("[DRAWBACKS 已清空，本次以演算法分數排名]\n")
elif MODE == 'apply' and not DRAWBACKS:
    try:
        DRAWBACKS = prompt_and_save_drawbacks()
    except Exception as e:
        print(f"[半自動] 貼上的 DRAWBACKS 無法使用：{e}")
        print("[略過] 本次不回寫，請修正 dict 後再執行 --apply。\n")
        _skip_writeback = True

# ── 評分所有候選股 ───────────────────────────────────────
# 成交值不另外過濾，交給人工判斷
scores = []
for _, row in df_all.iterrows():
    code = str(row['股號']).strip()
    name = str(row['公司名稱']).strip()
    s, meta = score_stock(code)
    if s > -900:
        meta['score'] = s
        scores.append((s, code, name, meta))

scores.sort(reverse=True)

# DRAWBACKS 已填入時，依 DRAWBACKS 鍵順序作為最終排名（Claude 人工排名優先）
if DRAWBACKS:
    score_lookup = {code: (s, code, name, meta) for s, code, name, meta in scores}
    top20 = [score_lookup[code] for code in DRAWBACKS if code in score_lookup][:TOP_N]
    print(f"[排名模式] DRAWBACKS 已填入（{len(DRAWBACKS)} 筆），依 Claude 分析排名\n")
else:
    top20 = scores[:TOP_N]
    print(f"[排名模式] DRAWBACKS 為空，依演算法分數排名\n")

# prepare 時補充「HS 高但演算法未進前 N」的詳細資料，避免像華邦電只出現在 HS 表、沒有季表判斷依據
top_codes = {code for _, code, _, _ in top20}
hs_supplement = []
if not DRAWBACKS:
    for item in sorted(scores, key=lambda x: x[3].get('hs_visual', 0), reverse=True):
        s, code, name, meta = item
        if code in top_codes:
            continue
        if meta.get('hs_visual', 0) >= 70 or meta.get('hockey_ratio', 0) >= 1.5:
            hs_supplement.append(item)

_hui_data = {}  # 預留，目前停用（彙整讀取需確認正確儲存格位置）

# ── 詳細分析輸出（只列主要缺點）───────────────────────────
def analyze(rank, code, name, meta):
    rev = get_rev(code)
    qdata = get_q(code)
    yrblock = get_yr_block(code)

    print(f"\n{'='*65}")
    print(f"【排名 {rank:2d}】{code} {name}  (分={meta.get('score', 0):.1f})")

    # --- 營收趨勢 ---
    print("\n[營收趨勢]")
    price_vals = []
    avg_mom = None
    last_cum = None

    if rev is not None:
        rev_clean = rev.dropna(subset=['營業收入'])
        revs_all = [sf(v) for v in rev_clean['營業收入'].tolist()]
        revs_all = [v for v in revs_all if v and v > 0]
        rev_median = np.median(revs_all) if revs_all else 0

        # 當月突兀：最新月 > 前3月均值 2倍，且前一個月沒有同幅跳升（孤立跳升，非持續趨勢）
        has_spike = False
        if len(revs_all) >= 4:
            latest_r = revs_all[-1]
            prev1_r  = revs_all[-2]
            prev3_avg = np.mean(revs_all[-4:-1])
            if prev3_avg > 0 and latest_r > prev3_avg * 2.0 and prev1_r < prev3_avg * 1.5:
                has_spike = True

        recent12 = rev_clean.tail(12)
        mom_vals, rev_vals, cum_yoy_vals = [], [], []
        mom_months = []  # 對應 mom_vals 的年月，用於標記春節月
        for _, r in recent12.iterrows():
            rv = sf(r['營業收入'])
            mo = sf(r['月增率'])
            pr = sf(r['月均價'])
            cy = sf(r['累積營收年增率'])
            ym = str(r['年月'])[:7]  # e.g. '2026/01'
            if rv and rv > 0: rev_vals.append(rv)
            if mo is not None:
                mom_vals.append(mo)
                mom_months.append(ym)
            if pr: price_vals.append(pr)
            if cy is not None: cum_yoy_vals.append(cy)

        last = rev_clean.iloc[-1]
        last_rev = sf(last['營業收入'])
        last_yoy = sf(last['年增率'])
        last_cum = sf(last['累積營收年增率'])
        last_mom = sf(last['月增率'])
        last_price = sf(last['月均價'])
        last_3m = sf(last['3月均收'])

        spike_note = " [當月突兀]" if has_spike else ""
        print(f"  最新月({str(last['年月'])[:7]}): {last_rev:,.0f}仟  YoY:{pct(last_yoy)}  MoM:{pct(last_mom)}{spike_note}")
        if last_3m: print(f"  3月均收: {last_3m:,.0f}仟  月均價: {last_price}")
        if last_cum is not None: print(f"  累積YoY: {pct(last_cum)}")

        clean_moms = [(m, ym) for m, ym in zip(mom_vals, mom_months) if abs(m) < 3.0]
        if clean_moms:
            recent6 = clean_moms[-6:]
            avg_mom = np.mean([m for m, _ in recent6]) * 100
            pos_c = sum(1 for m, _ in recent6 if m > 0)
            def is_cny(ym):
                try: return ym[5:7] in ('01', '02')
                except: return False
            strs = [f"{m*100:+.0f}%{'*' if is_cny(ym) else ''}" for m, ym in recent6]
            cny_note = "  (*春節月，工作天數少，MoM請人工判斷)" if any(is_cny(ym) for _, ym in recent6) else ""
            print(f"  近6月MoM: {', '.join(strs)}  均值:{avg_mom:+.1f}%  正向:{pos_c}/6{cny_note}")

        if len(rev_vals) >= 4:
            last6r = rev_vals[-6:]
            r_strs = [f"{v/1000:.0f}K" if v >= 1000 else f"{v:.0f}" for v in last6r]
            print(f"  近6月營收: {' -> '.join(r_strs)}")

        if len(cum_yoy_vals) >= 3:
            rc = cum_yoy_vals[-3:]
            if rc[-1] > rc[0] * 1.05: ctrend = "持續上升"
            elif rc[-1] > 0 and rc[0] < 0: ctrend = "由負轉正"
            elif rc[-1] > 0 and rc[-1] < rc[0] * 0.95: ctrend = "仍正但收斂"
            elif rc[-1] < 0: ctrend = "負值中"
            else: ctrend = "持平"
            print(f"  累積YoY: {' -> '.join([pct(v) for v in rc])} ({ctrend})")

        # 月均價顯示：用含O52的完整資料（即使最新月無營收，仍有最新價格）
        rev_all_p2 = rev.dropna(subset=['年月'])
        p_all = [sf(r['月均價']) for _, r in rev_all_p2.iterrows()]
        p_all = [p for p in p_all if p and p > 0]
        if len(p_all) >= 3:
            p_show = p_all[-7:]   # 最多顯示7個月（含O52當月價格）
            p_chg = (p_show[-1] - p_show[0]) / p_show[0] * 100
            p_strs = [f"{p:.0f}" for p in p_show]
            print(f"  月均價: {' -> '.join(p_strs)} (期間{p_chg:+.0f}%)")

        # 近3月/12月均收比（hockey stick 新鮮度）
        last_3m_d  = sf(rev_clean.iloc[-1]['3月均收'])  if len(rev_clean) > 0 else None
        last_12m_d = sf(rev_clean.iloc[-1]['12月均收']) if len(rev_clean) > 0 else None
        if last_3m_d and last_12m_d and last_12m_d > 0:
            hk_r = last_3m_d / last_12m_d
            hk_label = '  ★ Hockey stick（趨勢新鮮）' if hk_r > 1.3 else ('  趨勢成熟' if hk_r < 1.1 else '')
            print(f"  近3月/12月均收比: {hk_r:.2f}{hk_label}")

        if meta.get('price_lead_penalty', 0) > 0:
            print(f"  *** 月線領先：{meta['price_lead_desc']}，股價已提前消化，評分扣{meta['price_lead_penalty']}分 ***")

        if has_spike:
            print(f"  *** 有spike：中位數={rev_median:,.0f}  最大={max(revs_all):,.0f} ***")

    # --- 獲利指標 ---
    print("\n[獲利指標]")
    gross_vals, eps_vals = [], []
    gross_r, op_r, net_r, eps_r = [], [], [], []  # noqa: keep defaults for彙整指標 section

    if qdata is not None:
        valid_cols = [c for c in qdata.columns if not (isinstance(c, float) and np.isnan(c))]
        last4 = valid_cols[-4:] if len(valid_cols) >= 4 else valid_cols
        print(f"  期別: {' -> '.join([str(c)[:7] for c in last4])}")

        gross_r = get_row(qdata, '毛利率', last4)
        op_r    = get_row(qdata, '營業利益率', last4)
        net_r   = get_row(qdata, '純益率', last4)
        eps_r   = get_row(qdata, '每股盈餘', last4)

        gross_vals = [v for v in gross_r if v is not None]
        eps_vals   = [v for v in eps_r if v is not None]

        if any(v is not None for v in gross_r):  print(f"  毛利率:     {fmt_pct_row(gross_r)}")
        if any(v is not None for v in op_r):     print(f"  營業利益率: {fmt_pct_row(op_r)}")
        if any(v is not None for v in net_r):    print(f"  稅後純益率: {fmt_pct_row(net_r)}")
        if any(v is not None for v in eps_r):    print(f"  EPS:        {fmt_num_row(eps_r)}")

    # --- 彙整關鍵指標（對應 彙整第二列 公式，用 Python 直接計算）---
    print("\n[彙整關鍵指標]")

    # 用含當月股價的完整資料（含無營收的最新一列，對應 Excel O52）
    rev_all = rev.dropna(subset=['年月']) if rev is not None else None
    p_latest = sf(rev_all.iloc[-1]['月均價']) if rev_all is not None and len(rev_all) > 0 else None

    if rev_all is not None and p_latest:
        # 近6個月股價漲幅 =IF(O52<>"",(O52-O46)/O46,"N/A")
        if len(rev_all) >= 7:
            p_6m = sf(rev_all.iloc[-7]['月均價'])
            if p_6m and p_6m > 0:
                print(f"  近6個月股價漲幅: {(p_latest-p_6m)/p_6m*100:+.1f}%")

        # 近3個月股價高低價差幅度 =(MAX(P49:P51,O52)-MIN(Q49:Q51,O52))/MIN(Q49:Q51,O52)
        if len(rev_all) >= 4:
            last3 = rev_all.iloc[-4:-1]
            hi3 = [sf(r['最高價']) for _, r in last3.iterrows() if sf(r['最高價'])]
            lo3 = [sf(r['最低價']) for _, r in last3.iterrows() if sf(r['最低價'])]
            if hi3 and lo3:
                hi_max = max(hi3 + [p_latest])
                lo_min = min(lo3 + [p_latest])
                if lo_min > 0:
                    print(f"  近3個月股價高低價差幅度: {(hi_max-lo_min)/lo_min*100:.1f}%")

    # 本益比 =O52/SUM(季表!F13:I13)   近1季年化本益比 =O52/(季表!I13*4)
    if eps_r and p_latest:
        trailing = sum(v for v in eps_r if v is not None)
        if trailing > 0:
            print(f"  本益比: {p_latest/trailing:.1f}倍")
        latest_q_eps = next((v for v in reversed(eps_r) if v is not None and v > 0), None)
        if latest_q_eps:
            print(f"  近1季年化本益比: {p_latest/(latest_q_eps*4):.1f}倍")

    # 年表 metrics（row offset 對應 Excel 公式列號 - 第一列 company name = offset 0）
    if yrblock is not None:
        try:
            # 近8年自由現金流量比重 =SUM(B18:I18)/SUM(B16:I16)  → offset 17, 15；cols 1-8
            denom = sum(sf(v) or 0 for v in yrblock.iloc[15, 1:9].tolist())
            numer = sum(sf(v) or 0 for v in yrblock.iloc[17, 1:9].tolist())
            if denom > 0:
                print(f"  近8年自由現金流量比重: {numer/denom*100:.1f}%")
        except Exception: pass

        try:
            # 近5年平均配息率 =AVERAGE(E34:I34)  → offset 33；cols 4-8
            payout = [sf(v) for v in yrblock.iloc[33, 4:9].tolist() if sf(v) is not None]
            if payout:
                avg_p = np.mean(payout)
                # 若值在 0~2 之間代表是小數格式，乘以 100
                print(f"  近5年平均配息率: {avg_p*100:.1f}%" if avg_p < 3 else f"  近5年平均配息率: {avg_p:.1f}%")
        except Exception: pass

        try:
            # 近5年股利殖利率 =AVERAGE(E25:I25)/O52  → offset 24；cols 4-8
            divs = [sf(v) for v in yrblock.iloc[24, 4:9].tolist() if sf(v) is not None]
            if divs and p_latest and p_latest > 0:
                print(f"  近5年股利殖利率: {np.mean(divs)/p_latest*100:.1f}%")
        except Exception: pass

    # 近1個月營收備註 =N51（最後一筆有營收的列）
    if rev is not None:
        rev_clean_note = rev.dropna(subset=['營業收入'])
        if len(rev_clean_note) > 0:
            note = str(rev_clean_note.iloc[-1].get('備註', '') or '').strip()
            if note and note not in ('nan', 'None', ''):
                print(f"  近1月營收備註: {note}")

    print("\n!! 主要缺點：[待 Claude 分析]")


# ── 印出前 TOP_N 名排名總覽 ───────────────────────────────────
print(f"=== 排名總覽（前{TOP_N}）===")

for i, (s, code, name, meta) in enumerate(top20, 1):
    notes = []
    if meta.get('price_lead_penalty', 0) > 0:
        notes.append(f"⚠月線領先({meta['price_lead_desc']},扣{meta['price_lead_penalty']})")
    if meta.get('qoq_score', 0) > 0:
        notes.append(f"★{meta['qoq_desc']}+{meta['qoq_score']}")
    if meta.get('turnaround_score', 0) > 0:
        notes.append(f"★{meta['turnaround_desc']}+{meta['turnaround_score']}")
    if meta.get('profit_lag_desc'):
        notes.append(f"⚠{meta['profit_lag_desc']}")
    if meta.get('consol_desc'):
        notes.append(f"☆{meta['consol_desc']}")
    note_str = "  " + " ".join(notes) if notes else ""

    price_dir = '↑' if meta['price_slope'] > 0 else '↓'
    hk = meta.get('hockey_ratio', 0)
    hs = meta.get('hockey_score', 0)
    hsv = meta.get('hs_visual', 0)
    hk_str = f"  3M/12M={hk:.2f}(★+{hs})" if hs >= 5 else f"  3M/12M={hk:.2f}"
    hsv_str = f"  HS={hsv}" + ("★" if hsv >= 70 else "")
    print(f"  {i:2d}. {name}({code})  分={s:.1f}  MoM={meta['mom_score']:+.1f}%  收R²={meta['r2']:.2f}  價R²={meta['price_r2']:.2f}{price_dir}{hk_str}{hsv_str}  累積YoY={meta['cum_yoy']:.0f}%(參考){note_str}")

# ── 平行輸出：Hockey Stick 視覺前 TOP_N ──────────────────────────
print(f"\n=== Hockey Stick 視覺前{TOP_N}（純圖形匹配，獨立於演算法分數）===")
hs_sorted = sorted(scores, key=lambda x: x[3].get('hs_visual', 0), reverse=True)[:TOP_N]
print(f"  {'排':>2}  {'股名(股號)':18}  {'HS分':>5}  {'3M/12M':>7}  {'底部倍':>6}  {'底部CV':>7}  {'價6M%':>7}  {'演算法':>6}")
print("  " + "-"*92)
for i, (s, code, name, meta) in enumerate(hs_sorted, 1):
    hsv = meta.get('hs_visual', 0)
    mark = "★" if hsv >= 70 else " "
    label = f"{mark}{name}({code})"
    print(f"  {i:2d}. {label:18}  {hsv:>5}  "
          f"{meta.get('hockey_ratio', 0):>7.2f}  "
          f"{meta.get('hs_recover', 0):>6.2f}  "
          f"{meta.get('hs_base_cv', 0):>7.3f}  "
          f"{meta.get('hs_p6m', 0):>+6.0f}%  "
          f"{s:>6.1f}")
print("\n  ★ HS≥70 = 圖形高度匹配「底部期+加速期+量價齊揚」三特徵")

# ── 回寫至 Excel（用 win32com，不破壞 xlsm 結構）─────────
TOPN_MAP = {str(code): rank for rank, (s, code, name, meta) in enumerate(top20[:TOP_N], 1)}

try:
    if _skip_writeback:
        print("[略過回寫] --prepare 模式只產生分析輸出，不寫回 Excel。")
    else:
        if _excel_obj is None:
            raise RuntimeError("Excel 未開啟，跳過回寫")

        excel = _excel_obj

        # 從已開啟的活頁簿中找目標檔案（避免 _wb_obj 指向臨時副本）
        xlsm_basename = os.path.basename(XLSM).lower()
        wb = None
        for book in excel.Workbooks:
            if os.path.basename(book.FullName).lower() == xlsm_basename:
                wb = book
                break
        if wb is None:
            raise RuntimeError(f"找不到已開啟的 {os.path.basename(XLSM)}，請確認 Excel 中已開啟該檔案")

        if not DRAWBACKS:
            print(f"[略過回寫] DRAWBACKS 為空，先輸出分析；填入 DRAWBACKS 後再跑一次才回寫排名")
        else:
            print(f"回寫中...（{wb.Name}）")

            ws = wb.Worksheets('選股名單與條件')
            last_row = ws.UsedRange.Rows.Count

            # 確保欄位標頭
            ws.Cells(1, 6).Value = '主要缺點'

            # 清空 C、D、F 欄（排名、O、主要缺點）
            for r in range(2, last_row + 1):
                ws.Cells(r, 3).Value = ''
                ws.Cells(r, 4).Value = ''
                ws.Cells(r, 6).Value = ''

            # 寫入前 TOP_N 名排名 + 主要缺點
            written_rank = 0
            written_draw = 0
            for r in range(2, last_row + 1):
                raw = str(ws.Cells(r, 1).Value or '').strip().split('.')[0]
                if raw in TOPN_MAP:
                    ws.Cells(r, 3).Value = 'O'
                    ws.Cells(r, 4).Value = TOPN_MAP[raw]
                    written_rank += 1
                if raw in DRAWBACKS:
                    ws.Cells(r, 6).Value = DRAWBACKS[raw]
                    written_draw += 1

            # 彙整 X1：VLOOKUP 公式
            try:
                ws_hui = wb.Worksheets('彙整')
                ws_hui.Cells(1, 24).Value = '主要缺點'
                ws_hui.Cells(1, 25).Value = '=VLOOKUP(VALUE(B1),選股名單與條件!A:F,6,FALSE)&""'
                print(f"  彙整 X1：VLOOKUP 公式已寫入")
            except Exception as e2:
                print(f"  彙整 X1 寫入失敗：{e2}")

            print(f"  排名回寫：{written_rank} 筆（前{TOP_N}名）")
            print(f"  主要缺點回寫：{written_draw} 筆")

            if _auto_save_excel:
                wb.Save()
                print(f"  Excel 已自動儲存：{wb.Name}")
            else:
                print(f"\n  *** 請記得手動存檔 Excel（Ctrl+S）***")
except ImportError:
    print("\n  [略過回寫] 需安裝 pywin32：pip install pywin32")
except Exception as e:
    print(f"\n  [回寫失敗] {e}")

# ── 詳細分析 ────────────────────────────────────────────
print("\n\n=== 詳細分析（只列主要缺點由 Claude 判斷）===")
for rank, (s, code, name, meta) in enumerate(top20, 1):
    analyze(rank, code, name, meta)

if hs_supplement:
    print("\n\n=== HS補充候選詳細分析（圖形佳但演算法未進前段，供 Claude 判斷是否後段保留）===")
    for rank, (s, code, name, meta) in enumerate(hs_supplement, 1):
        analyze(rank, code, name, meta)

print("\n\n=== 完成 ===")
print(f"\n輸出已存：{_log_path}")

if not DRAWBACKS:
    print(f"""
========================================================
【貼給 Claude 的指令】

請依照「長期強勢型成長股」邏輯：
1. 重新判斷主要缺點
2. 重新排名
3. 輸出可直接貼入 drawbacks.py 的 DRAWBACKS dict
4. key 順序就是最終排名
5. 排名時請明確區分「加速型」與「穩定型」：本系統優先選營收加速、Hockey Stick、新鮮度、獲利跟上的股票；若公司基本面穩但缺少加速型態，請在排名中反映這一點
6. 同時扣除股價提前反映、估值過高、FCF差、單月spike等風險
7. 若股票 HS / Hockey Stick 型態很強，但最新季獲利未跟上，不要直接剔除；請標記「圖形佳但獲利尚未確認」，並排在獲利已同步改善者後面
8. 請只使用本 score_output 內容判斷，不要上網搜尋，也不要補充外部資料
9. 只能使用本 score_output 中明確列出的股票，不可自行新增、替換或臆測其他股票

--------------------------------------------------------
【你的操作步驟】
→ 將本檔案全部內容貼給新的 Claude 對話
→ 取得 DRAWBACKS dict 後，執行 --apply
→ 若 drawbacks.py 是空的，程式會請你直接貼上 dict，驗證後自動寫入並回寫 Excel

【半自動指令】
第 1 次：
python score_top20.py "{XLSM}" {TOP_N} --prepare

第 2 次：
python score_top20.py "{XLSM}" {TOP_N} --apply
========================================================""")

_log_file.close()
sys.stdout = sys.__stdout__
