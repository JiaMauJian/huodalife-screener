# huodalife-screener

豁達人生「長期強勢型成長股」選股系統的 LLM 輔助分析工具。

結合演算法評分（hockey stick 視覺指紋、QoQ 跳級、由虧轉盈、月線領先扣分等）與 Claude / ChatGPT SKILL 框架（鐵則 + 經驗模式 + 處罰矩陣），半自動化每月選股流程。

> ⚠️ 本工具僅供研究與輔助分析，不構成投資建議。豁達人生原始選股系統與月報內容著作權屬豁達人生本人，本 repo **不收錄任何月報原始資料**。

---

## 快速開始

### 環境需求

- Windows + Python 3.11+
- Microsoft Excel（用於回寫排名與缺點）
- 套件：`pandas`, `numpy`, `openpyxl`, `pywin32`

```bash
pip install pandas numpy openpyxl pywin32
```

### 第一次使用

```bash
# 1. 複製 drawbacks 範本
cp drawbacks.example.py drawbacks.py

# 2. 將豁達月報的 xlsm 放到 選股名單/YYYYMM/ 資料夾下

# 3. 跑分析（純評分，不開 Excel）
python score_top20.py --prepare

# 4. 將終端輸出貼給 Claude，請它依 SKILL 規則重排
#    取得新的 DRAWBACKS dict，貼進 drawbacks.py

# 5. 跑回寫（開啟 Excel + 寫入排名與缺點）
python score_top20.py --apply

# 6. 在 Excel 按 Ctrl+S 儲存
```

---

## 核心概念

### 兩個 SKILL 層次

1. **演算法評分**（`score_top20.py`）
   - MoM trimmed 均值
   - 營收 R² × 方向、月均價 R² × 方向
   - Hockey stick 比值（3M/12M）+ HS 視覺指紋分數（105 滿分）
   - 營益率 QoQ 跳級加分（V 規則）
   - 由虧轉盈加分（Y 規則）
   - 月線領先扣分、spike 扣分（鐵則 8）

2. **Claude SKILL 重排**（`.claude/skills/stock-analysis/SKILL.md`）
   - 7 條核心鐵則（跨時代驗證）
   - 28+ 條經驗模式（情境匹配時參考）
   - 鐵則違反處罰矩陣
   - 兜底原則（規則衝突時的回歸點）

### 三種長期強勢型圖形

- **Hockey stick（指數型）** - 長底部 + 急速加速
- **U 型谷底復甦** - 大幅下滑 → 盤底 → 緩升
- **下降趨勢突然轉折** - 長期下滑後 1~2 個月暴起

---

## 檔案結構

| 檔案 | 用途 |
|------|------|
| `score_top20.py` | 主腳本：評分、排名、回寫 Excel |
| `drawbacks.py` | DRAWBACKS dict（每期更新，已 gitignore）|
| `drawbacks.example.py` | DRAWBACKS 範本 |
| `hockey_scan.py` | Hockey stick 圖形匹配獨立掃描工具 |
| `find_長期強勢型_images.py` | txt 與圖片對照工具 |
| `.claude/skills/stock-analysis/SKILL.md` | 長期強勢型分析規則 |
| `CHANGELOG.md` | Claude 與 ChatGPT 共用變更記錄 |

---

## CLI 用法

```bash
# 預設前 20
python score_top20.py

# 前 30
python score_top20.py 30

# 指定檔案 + 前 25
python score_top20.py "選股名單/202604/xxx.xlsm" 25

# 半自動模式
python score_top20.py "xxx.xlsm" 25 --prepare  # 純評分，不開 Excel
python score_top20.py "xxx.xlsm" 25 --apply    # 回寫 Excel
```

---

## 鳴謝

選股方法論源自[豁達人生](https://huodalife.com/)的長期強勢型/短期強勢型/穩定型分類框架。本 repo 是該方法論的 LLM 輔助實作，所有 SKILL 規則皆從公開月報中歸納得出。
