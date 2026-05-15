# 找出 txt/ 內標題含「長期強勢型成長股」、日期 2023~2026 的檔案
# 並對照 images/ 找出對應圖片路徑，輸出文字檔

import os, re, glob, sys
from datetime import datetime
sys.stdout.reconfigure(encoding='utf-8')

BASE       = r'C:\Users\amau7\Desktop\選股'
TXT_DIR    = os.path.join(BASE, 'txt')
IMG_DIR    = os.path.join(BASE, 'images')
OUTPUT     = os.path.join(BASE, '長期強勢型_txt與圖片對照.txt')

KEYWORD    = '長期強勢型成長股'
YEAR_MIN   = 2023
YEAR_MAX   = 2026

results = []
for txt_path in sorted(glob.glob(os.path.join(TXT_DIR, '*.txt'))):
    file_id = os.path.splitext(os.path.basename(txt_path))[0]
    try:
        with open(txt_path, encoding='utf-8') as f:
            title = f.readline().strip()
            date_line = f.readline().strip()
    except Exception as e:
        print(f"[skip] {file_id}: {e}")
        continue

    if KEYWORD not in title:
        continue

    # 抓年份（第二行通常是 ISO 格式：2025-12-16T19:45:00+08:00）
    m = re.search(r'(\d{4})', date_line)
    if not m:
        continue
    year = int(m.group(1))
    if year < YEAR_MIN or year > YEAR_MAX:
        continue

    # 找對應圖片：images/<file_id>_*.png
    images = sorted(glob.glob(os.path.join(IMG_DIR, f'{file_id}_*.png')))

    results.append({
        'id'   : file_id,
        'title': title,
        'date' : date_line,
        'year' : year,
        'txt'  : txt_path,
        'images': images,
    })

# 依日期由舊→新排序
results.sort(key=lambda r: r['date'])

# ── 輸出 ──────────────────────────────────────────────
with open(OUTPUT, 'w', encoding='utf-8') as f:
    f.write(f"長期強勢型成長股 txt 與圖片對照表\n")
    f.write(f"範圍：{YEAR_MIN}~{YEAR_MAX}　筆數：{len(results)}\n")
    f.write(f"產生時間：{datetime.now():%Y-%m-%d %H:%M:%S}\n")
    f.write("=" * 80 + "\n\n")

    for r in results:
        f.write(f"【{r['title']}】\n")
        f.write(f"  ID    : {r['id']}\n")
        f.write(f"  日期  : {r['date']}\n")
        f.write(f"  TXT   : {r['txt']}\n")
        f.write(f"  圖片數: {len(r['images'])}\n")
        for img in r['images']:
            f.write(f"    {img}\n")
        f.write("\n")

print(f"完成：{len(results)} 筆，輸出 → {OUTPUT}")
