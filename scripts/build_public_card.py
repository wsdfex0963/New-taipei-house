#!/usr/bin/env python3
"""把 data/negotiation_cards.json 嵌進公開版決策卡 HTML。

用法：python3 scripts/build_public_card.py [--asof YYYY-MM-DD]
輸出：public/decision_card.html（純 HTML、不依賴 Dashboard 資料庫，可用 Artifact 發佈後分享）
"""
import argparse
import glob
import json
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def latest_search_date():
    files = sorted(glob.glob(os.path.join(ROOT, 'data', 'projects_data_*.json')))
    if not files:
        return ''
    with open(files[-1], encoding='utf-8') as f:
        return json.load(f).get('search_date', '')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--asof', default=None, help='資料日期，預設取最新 projects_data JSON 的 search_date')
    args = ap.parse_args()
    with open(os.path.join(ROOT, 'data', 'negotiation_cards.json'), encoding='utf-8') as f:
        cards = json.load(f)
    payload = json.dumps({'asof': args.asof or latest_search_date(), 'cards': cards}, ensure_ascii=False)
    payload = payload.replace('</', '<\\/')  # 避免資料內文字提前關閉 <script>
    with open(os.path.join(ROOT, 'public', 'decision_card.template.html'), encoding='utf-8') as f:
        tpl = f.read()
    assert tpl.count('/*CARDS_JSON*/') == 1
    out = os.path.join(ROOT, 'public', 'decision_card.html')
    with open(out, 'w', encoding='utf-8') as f:
        f.write(tpl.replace('/*CARDS_JSON*/', payload))
    print(out, len(cards), 'cards')


if __name__ == '__main__':
    main()
