# DRAWBACKS dict 範本檔
# ─────────────────────────────────────────────────────────────
# 用法：
#   1. 將本檔複製為 drawbacks.py（drawbacks.py 已被 .gitignore 排除）
#   2. 跑 score_top20.py --prepare 取得分析輸出
#   3. 把輸出貼給 Claude，請它依 SKILL 規則重排，給你新的 DRAWBACKS dict
#   4. 將 dict 整個替換進 drawbacks.py 的 DRAWBACKS = { ... }
#   5. 跑 score_top20.py --apply，自動回寫 Excel
# ─────────────────────────────────────────────────────────────

DRAWBACKS = {
    # 範例（實際使用時 key 順序就是排名順序）
    # '2451': '主要缺點文字 1；主要缺點文字 2；主要缺點文字 3',
    # '2408': '...',
    # '8299': '...',
}
