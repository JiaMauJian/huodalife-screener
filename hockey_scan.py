# Hockey stick 圖形掃描器
# 用客觀指標重現使用者圖片中的視覺特徵：
#   1. 底部期清楚（左側棒形圖低且平）
#   2. 近期加速（3M >> 12M）
#   3. 量價齊揚（月均價同步上漲）

import pandas as pd
import numpy as np
import sys, os
sys.stdout.reconfigure(encoding='utf-8')

XLSM = r'C:\Users\amau7\Desktop\選股\選股名單\202604\長期強勢型成長股_圖表彙整_20260513_0938.xlsm'

xl = pd.ExcelFile(XLSM, engine='openpyxl')

# 載入「選股名單與條件」找有 O 的股票
df_all = xl.parse('選股名單與條件', header=None).iloc[:, :5]
df_all.columns = ['股號', '公司名稱', '選擇', '排名', '成交金額']

# 載入「營收與月均價」
df_rev = xl.parse('營收與月均價', header=None)
REV_COLS = ['年月','營業收入','月增率','去年同期','年增率',
            '累計營收','累計去年同期','累積營收年增率','達成率',
            '3月均收','12月均收','3月累積年增率','12月累積年增率',
            '備註','月均價','最高價','最低價']

rev_index = {}
for idx, val in df_rev[0].items():
    if isinstance(val, str) and '(' in val and ')' in val:
        code = val.split('(')[1].replace(')', '').strip()
        if code not in rev_index:
            rev_index[code] = idx

def sf(v):
    try:
        if v is None or (isinstance(v, float) and np.isnan(v)): return None
        return float(v)
    except:
        return None

def get_rev(code):
    if code not in rev_index: return None
    start = rev_index[code]
    block = df_rev.iloc[start:start+50, :len(REV_COLS)].copy()
    block.columns = REV_COLS
    return block.iloc[3:].dropna(subset=['年月']).copy()

def hockey_stick_score(code):
    """
    回傳 hockey stick 視覺特徵分數，越高越像使用者圖片中的長相。
    特徵：
      A. 3M/12M 比值 (>1.3 = fresh)
      B. 最新月 / 底部期最低值 (倍數放大)
      C. 底部期 CV (越小=底部越平)
      D. 月均價同步上漲 (近6M漲幅)
    """
    rev = get_rev(code)
    if rev is None or len(rev) < 12: return None

    rev_clean = rev.dropna(subset=['營業收入'])
    revs = [sf(v) for v in rev_clean['營業收入'].tolist()]
    revs = [v for v in revs if v and v > 0]
    if len(revs) < 12: return None

    # === A. 3M / 12M 比值 ===
    last_3m  = sf(rev_clean.iloc[-1]['3月均收'])
    last_12m = sf(rev_clean.iloc[-1]['12月均收'])
    ratio_3m_12m = (last_3m / last_12m) if (last_3m and last_12m and last_12m > 0) else 0

    # === B. 底部復甦倍數 ===
    # 用前半段（最舊 6~12 個月）的最低點 vs 最新月
    n = len(revs)
    base_window = revs[:max(6, n - 6)]   # 較早的窗口（排除近6月）
    base_min = min(base_window) if base_window else 0
    base_avg = np.mean(base_window) if base_window else 0
    recover_mult = (revs[-1] / base_min) if base_min > 0 else 0
    latest_vs_base_avg = (revs[-1] / base_avg) if base_avg > 0 else 0

    # === C. 底部期平坦度（CV = 標準差 / 均值，越小越平）===
    if base_avg > 0:
        base_cv = np.std(base_window) / base_avg
    else:
        base_cv = 999

    # === D. 月均價同步性 ===
    rev_all_p = rev.dropna(subset=['年月'])
    prices = [sf(v) for v in rev_all_p['月均價'].tolist() if sf(v) and sf(v) > 0]
    if len(prices) >= 7:
        p_6m_gain = (prices[-1] - prices[-7]) / prices[-7] * 100
    else:
        p_6m_gain = 0

    # === 合成評分 ===
    # 偏好：3M/12M 高、復甦倍數高、底部平、價格同步漲
    score = 0
    if ratio_3m_12m > 2.0: score += 40
    elif ratio_3m_12m > 1.5: score += 25
    elif ratio_3m_12m > 1.3: score += 15
    elif ratio_3m_12m > 1.1: score += 5

    if recover_mult > 5: score += 30
    elif recover_mult > 3: score += 20
    elif recover_mult > 2: score += 12
    elif recover_mult > 1.5: score += 5

    if base_cv < 0.15: score += 20      # 底部很平
    elif base_cv < 0.25: score += 12
    elif base_cv < 0.4: score += 5

    if p_6m_gain > 100: score += 15
    elif p_6m_gain > 50: score += 10
    elif p_6m_gain > 20: score += 5

    return {
        'ratio_3m_12m': ratio_3m_12m,
        'recover_mult': recover_mult,
        'latest_vs_base_avg': latest_vs_base_avg,
        'base_cv': base_cv,
        'p_6m_gain': p_6m_gain,
        'score': score,
        'latest_rev': revs[-1],
        'base_min': base_min,
        'base_avg': base_avg,
        'n_months': n,
    }

# ── 掃描全部候選股 ──────────────────────────────────────
results = []
for _, row in df_all.iterrows():
    code = str(row['股號']).strip()
    name = str(row['公司名稱']).strip()
    if not code or code == 'nan': continue
    rank = sf(row['排名'])
    chosen = str(row['選擇']).strip() == 'O'

    r = hockey_stick_score(code)
    if r is None: continue
    r['code'] = code
    r['name'] = name
    r['rank'] = int(rank) if rank else None
    r['chosen'] = chosen
    results.append(r)

# 按 hockey stick score 排序
results.sort(key=lambda x: x['score'], reverse=True)

print(f"{'='*100}")
print(f"Hockey Stick 圖形匹配掃描（共掃描 {len(results)} 支股）")
print(f"視覺特徵：底部期平坦 → 近期急速加速 → 量價齊揚")
print(f"{'='*100}\n")

print(f"{'序':>3} {'股號':>6} {'公司':12} {'HS分':>5} | {'3M/12M':>7} {'底部倍':>6} {'底部CV':>7} {'價6M%':>7} | {'O排名':>6}")
print(f"{'-'*100}")
for i, r in enumerate(results[:35], 1):
    rank_str = f"#{r['rank']}" if r['rank'] else "—"
    chosen_mark = "★" if r['chosen'] else " "
    print(f"{i:>3} {r['code']:>6} {r['name']:12} {r['score']:>5} | "
          f"{r['ratio_3m_12m']:>7.2f} {r['recover_mult']:>6.2f} {r['base_cv']:>7.3f} {r['p_6m_gain']:>+6.0f}% | "
          f"{chosen_mark} {rank_str:>5}")

print(f"\n{'='*100}")
print("【★ 表示有被系統選中（有 O mark），#N 是當期排名】")
print("\n【匹配解讀】")
print("• 3M/12M 比值 > 1.5：近期衝得遠比長期均值快（fresh hockey stick）")
print("• 底部倍 > 3：最新月是底部最低點的 3 倍以上（明確復甦）")
print("• 底部CV < 0.2：底部期確實平坦（不是緩升）")
print("• 價6M > 50%：股價跟著營收一起多頭")
