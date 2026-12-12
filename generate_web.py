# -*- coding: utf-8 -*-
"""
Web公開用 index.html 生成スクリプト
- ホーム画面から範囲選択可能 (No.401〜500 / No.501〜600 / No.601〜700 Coming Soon)
- 出題順: 選択範囲の番号順で固定
- 10択の選択肢: 毎回出題時/リセット時に完全にランダム生成
- 選択肢記号: 1〜0
- スクロール不要の1画面完結レイアウト (100dvh) + 大きな押しやすいボタン + 自動文字サイズ調整
- 単語帳一覧モード（検索・発音・全項目表示）
- Web Speech API ネイティブ発音再生
- 問題一覧ジャンプモーダル
- Googleスプレッドシート用CSV & Excel ダウンロード
- 絵文字なし / 効果音なし
"""

import os
import shutil
import json
from words_401_500 import words_data_401_500
from quiz_data import words_data as words_data_501_600

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))

ANALYTICS_ENDPOINT = "https://script.google.com/macros/s/AKfycbyxBICpBW-BySN4UzQLT-U8QiXZH3o6cM8BA2pkg9WHRJ5td4gy2gEnYLRP-BRxKR7BUA/exec"  # Google Apps Script ウェブアプリURL (/exec)
analytics_endpoint_json = json.dumps(ANALYTICS_ENDPOINT)

word_units = [
    {
        "id": "401-500",
        "shortLabel": "No.401-500",
        "title": "No.401 〜 500",
        "subtitle": "100語",
        "count": len(words_data_401_500),
        "preview": " / ".join(w["word"] for w in words_data_401_500[:4]) + " ...",
        "csvFile": "TOEIC_Words_401-500_List.csv",
        "xlsxFile": "TOEIC_Words_401-500_100Quiz.xlsx",
        "comingSoon": False,
        "words": words_data_401_500,
    },
    {
        "id": "501-600",
        "shortLabel": "No.501-600",
        "title": "No.501 〜 600",
        "subtitle": "100語",
        "count": len(words_data_501_600),
        "preview": " / ".join(w["word"] for w in words_data_501_600[:4]) + " ...",
        "csvFile": "TOEIC_Words_501-600_List.csv",
        "xlsxFile": "TOEIC_Words_501-600_100Quiz.xlsx",
        "comingSoon": False,
        "words": words_data_501_600,
    },
    {
        "id": "601-700",
        "shortLabel": "No.601-700",
        "title": "No.601 〜 700",
        "subtitle": "Coming Soon",
        "count": 100,
        "preview": "ただいま準備中です",
        "csvFile": "",
        "xlsxFile": "",
        "comingSoon": True,
        "words": [],
    },
]
word_units_json = json.dumps(word_units, ensure_ascii=False)

html_content = f'''<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>単語帳 10択クイズ</title>
  <meta name="description" content="単語帳 10択クイズ（No.401〜500 / 501〜600）。ホームから範囲を選択して学習できます。単語帳一覧、ネイティブ音声・解説付き。">
  <meta name="theme-color" content="#1e3a8a">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@500;600;700;800&family=Noto+Sans+JP:wght@400;500;700&display=swap" rel="stylesheet">
  <style>
    :root {{
      --primary: #2563eb;
      --primary-dark: #1d4ed8;
      --primary-light: #eff6ff;
      --success: #16a34a;
      --success-light: #dcfce7;
      --danger: #dc2626;
      --danger-light: #fee2e2;
      --bg: #f1f5f9;
      --card-bg: #ffffff;
      --text-main: #0f172a;
      --text-muted: #64748b;
      --border: #e2e8f0;
      --shadow-sm: 0 1px 2px 0 rgb(0 0 0 / 0.05);
      --shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
      --shadow-lg: 0 10px 15px -3px rgb(0 0 0 / 0.1), 0 4px 6px -4px rgb(0 0 0 / 0.1);
    }}

    * {{
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      font-family: 'Plus Jakarta Sans', 'Noto Sans JP', sans-serif;
      -webkit-tap-highlight-color: transparent;
    }}

    html, body {{
      height: 100%;
    }}

    body {{
      background: var(--bg);
      color: var(--text-main);
      height: 100dvh;
      overflow: hidden;
      display: flex;
      flex-direction: column;
    }}

    .container {{
      position: relative;
      z-index: 2;
      max-width: 1120px;
      max-height: 860px;
      width: 100%;
      height: 100%;
      margin: auto;
      padding: 0.5rem 0.75rem;
      display: flex;
      flex-direction: column;
      gap: 0.5rem;
      min-height: 0;
    }}

    header {{
      flex-shrink: 0;
      background: var(--card-bg);
      padding: 0.45rem 0.85rem;
      border-radius: 0.75rem;
      box-shadow: var(--shadow-sm);
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 0.5rem;
      border: 1px solid var(--border);
    }}

    .title-group h1 {{
      font-size: 1.05rem;
      font-weight: 800;
      color: #1e3a8a;
      display: flex;
      align-items: baseline;
      gap: 0.25rem;
      letter-spacing: -0.01em;
    }}

    .range-sub {{
      font-size: 0.82rem;
      font-weight: 600;
      color: var(--text-muted);
      margin-left: 0.25rem;
    }}

    .controls {{
      display: flex;
      gap: 0.45rem;
      flex-wrap: wrap;
      align-items: center;
    }}

    select, button.control-btn, a.control-btn {{
      padding: 0.4rem 0.85rem;
      min-height: 36px;
      border-radius: 0.55rem;
      border: 1px solid var(--border);
      background: var(--card-bg);
      color: var(--text-main);
      font-size: 0.86rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      gap: 0.25rem;
      user-select: none;
    }}

    select:focus, button.control-btn:focus {{
      outline: 2px solid var(--primary);
    }}

    button.control-btn:hover, a.control-btn:hover {{
      background: var(--primary-light);
      border-color: var(--primary);
      color: var(--primary-dark);
    }}

    .btn-tab-active {{
      background: #1e3a8a !important;
      color: #ffffff !important;
      border-color: #1e3a8a !important;
    }}

    /* クイズエリア */
    #quizArea {{
      flex: 1;
      min-height: 0;
      display: flex;
      flex-direction: column;
    }}

    .quiz-card {{
      position: relative;
      flex: 1;
      min-height: 0;
      background: var(--card-bg);
      border-radius: 0.9rem;
      box-shadow: var(--shadow);
      border: 1px solid var(--border);
      overflow: hidden;
      display: flex;
      flex-direction: column;
    }}

    .card-sheen {{
      position: absolute;
      inset: 0;
      pointer-events: none;
      z-index: 6;
      opacity: 0;
      background: linear-gradient(115deg, transparent 30%, rgba(254, 240, 138, 0.52) 48%, rgba(255, 255, 255, 0.72) 50%, rgba(239, 68, 68, 0.35) 54%, transparent 70%);
      transform: translateX(-120%) skewX(-18deg);
    }}
    .card-sheen.sweep {{
      animation: cardSheenSweep 0.45s ease-out forwards;
    }}

    .progress-bar-bg {{
      height: 4px;
      width: 100%;
      background: var(--border);
      flex-shrink: 0;
    }}

    .progress-bar-fill {{
      height: 100%;
      background: linear-gradient(90deg, #2563eb, #3b82f6);
      width: 1%;
      transition: width 0.25s ease;
    }}

    .quiz-body {{
      flex: 1;
      min-height: 0;
      padding: 0.7rem 1rem 0.8rem 1rem;
      display: flex;
      flex-direction: column;
      gap: 0.55rem;
    }}

    .question-header {{
      flex-shrink: 0;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 0.45rem;
      flex-wrap: wrap;
    }}

    .header-left, .header-right {{
      display: flex;
      align-items: center;
      gap: 0.4rem;
      flex-wrap: wrap;
    }}

    .q-number {{
      font-size: 0.85rem;
      font-weight: 700;
      color: var(--primary);
      background: var(--primary-light);
      padding: 0.3rem 0.7rem;
      min-height: 34px;
      display: inline-flex;
      align-items: center;
      border-radius: 0.45rem;
      cursor: pointer;
      transition: background 0.15s;
    }}
    .q-number:hover {{
      background: #dbeafe;
    }}

    .pos-tag {{
      font-size: 0.85rem;
      font-weight: 700;
      color: #475569;
      background: #f1f5f9;
      padding: 0.3rem 0.7rem;
      min-height: 34px;
      display: inline-flex;
      align-items: center;
      border-radius: 0.45rem;
    }}

    .mode-select {{
      padding: 0.3rem 0.7rem;
      min-height: 34px;
      font-size: 0.85rem;
    }}

    .stat-badge {{
      position: relative;
      overflow: visible;
      display: inline-flex;
      align-items: center;
      gap: 0.25rem;
      padding: 0.24rem 0.6rem;
      border-radius: 9999px;
      font-size: 0.82rem;
      font-weight: 700;
    }}

    .stat-badge.counter-pop-ok {{
      animation: counterPopOk 0.45s cubic-bezier(0.2, 1.5, 0.4, 1);
    }}
    .stat-badge.counter-pop-ng {{
      animation: counterPopNg 0.42s ease-out;
    }}
    .stat-badge.counter-ring::after {{
      content: "";
      position: absolute;
      inset: -3px;
      border-radius: 9999px;
      border: 2px solid #facc15;
      pointer-events: none;
      animation: counterRing 0.48s ease-out forwards;
    }}
    .badge-wrong.counter-ring::after {{
      border-color: #ef4444;
    }}
    .badge-accuracy.counter-glint {{
      animation: counterGlint 0.36s ease-out;
    }}
    .counter-float {{
      position: absolute;
      left: 50%;
      top: -4px;
      transform: translateX(-50%);
      font-weight: 900;
      font-size: 0.95rem;
      pointer-events: none;
      white-space: nowrap;
      z-index: 30;
      animation: counterFloatUp 0.62s ease-out forwards;
    }}
    .counter-float.ok {{
      color: #fde047;
      text-shadow: 0 0 8px #dc2626, 0 1px 0 #000000;
    }}
    .counter-float.ng {{
      color: #ff4d6d;
      text-shadow: 0 0 8px #450a0a, 0 1px 0 #000000;
    }}

    .badge-correct {{ background: var(--success-light); color: var(--success); }}
    .badge-wrong {{ background: var(--danger-light); color: var(--danger); }}
    .badge-accuracy {{ background: var(--primary-light); color: var(--primary); }}

    .turbo-toggle {{
      display: inline-flex;
      align-items: center;
      gap: 0.4rem;
      padding: 0.22rem 0.55rem;
      min-height: 32px;
      border-radius: 9999px;
      border: 1px solid var(--border);
      background: #f8fafc;
      cursor: pointer;
      user-select: none;
      touch-action: manipulation;
      transition: all 0.15s ease;
      margin-left: 0.2rem;
      position: relative;
    }}
    .turbo-toggle.active {{
      background: #eff6ff;
      border-color: var(--primary);
    }}
    .turbo-toggle.charging {{
      border-color: #facc15;
      background: linear-gradient(90deg, #450a0a, #581c87);
      box-shadow: 0 0 14px rgba(250, 204, 21, 0.9), 0 0 22px rgba(220, 38, 38, 0.85);
      animation: hyperCharge 0.18s linear infinite;
    }}
    .turbo-toggle.charging .turbo-label {{
      color: #fef08a;
    }}
    .turbo-toggle.hyper {{
      background: linear-gradient(135deg, #dc2626 0%, #7e22ce 55%, #0f0314 100%);
      border: 1.5px solid #facc15;
      box-shadow: 0 0 14px rgba(239, 68, 68, 0.9), 0 0 24px rgba(168, 85, 247, 0.8);
      animation: hyperPulse 1.1s ease-in-out infinite;
    }}
    .turbo-label {{
      font-size: 0.8rem;
      font-weight: 700;
      color: #475569;
      white-space: nowrap;
    }}
    .turbo-toggle.active .turbo-label {{
      color: var(--primary-dark);
    }}
    .turbo-toggle.hyper .turbo-label {{
      color: #fef08a;
      font-weight: 800;
      font-style: italic;
      letter-spacing: 0.04em;
      text-shadow: 0 0 8px rgba(250, 204, 21, 0.9), 0 1px 0 #000000;
    }}
    .turbo-toggle input {{
      position: absolute;
      opacity: 0;
      width: 0;
      height: 0;
      pointer-events: none;
    }}
    .toggle-slider {{
      position: relative;
      width: 36px;
      height: 20px;
      background: #cbd5e1;
      border-radius: 9999px;
      transition: background 0.2s ease;
      flex-shrink: 0;
    }}
    .toggle-slider::after {{
      content: "";
      position: absolute;
      top: 2px;
      left: 2px;
      width: 16px;
      height: 16px;
      border-radius: 50%;
      background: #ffffff;
      box-shadow: 0 1px 2px rgb(0 0 0 / 0.2);
      transition: transform 0.2s ease;
    }}
    .turbo-toggle input:checked + .toggle-slider {{
      background: var(--primary);
    }}
    .turbo-toggle input:checked + .toggle-slider::after {{
      transform: translateX(16px);
    }}
    .turbo-toggle.hyper input:checked + .toggle-slider {{
      background: linear-gradient(90deg, #ef4444, #facc15);
      box-shadow: 0 0 10px rgba(250, 204, 21, 0.85);
    }}
    .turbo-toggle.hyper input:checked + .toggle-slider::after {{
      background: #140318;
      border: 1px solid #fef08a;
    }}

    .target-wrapper {{
      flex-shrink: 0;
      width: 100%;
      overflow: visible;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 0.6rem;
      padding: 0.15rem 0.25rem;
      min-height: 50px;
      min-width: 0;
    }}

    .target-word {{
      flex: 0 1 auto;
      font-size: clamp(1.75rem, 4vw, 2.5rem);
      font-weight: 800;
      color: var(--text-main);
      letter-spacing: -0.02em;
      text-align: center;
      line-height: 1.2;
      overflow-wrap: break-word;
      max-width: 100%;
      min-width: 0;
      padding: 0.06em 0.28em;
    }}

    .btn-audio {{
      background: #f1f5f9;
      border: 1px solid var(--border);
      border-radius: 0.55rem;
      padding: 0.45rem 0.9rem;
      min-height: 38px;
      font-size: 0.9rem;
      font-weight: 700;
      color: #334155;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 0.2rem;
      transition: all 0.15s ease;
      flex-shrink: 0;
    }}
    .btn-audio:hover {{
      background: #e2e8f0;
      color: #0f172a;
    }}

    /* 常時2列 10択グリッド (5行均等伸縮) */
    .choices-grid {{
      flex: 1;
      min-height: 0;
      max-height: 460px;
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      grid-template-rows: repeat(5, minmax(0, 1fr));
      gap: 0.6rem 0.8rem;
    }}

    .choice-btn {{
      height: 100%;
      width: 100%;
      min-height: 46px;
      background: var(--card-bg);
      border: 1.5px solid var(--border);
      border-radius: 0.7rem;
      padding: 0.45rem 0.9rem;
      text-align: left;
      font-size: 1.25rem;
      font-weight: 600;
      color: var(--text-main);
      cursor: pointer;
      display: flex;
      align-items: center;
      gap: 0.75rem;
      min-width: 0;
      overflow: hidden;
      transition: all 0.12s ease;
    }}

    .choice-btn:hover:not(:disabled) {{
      border-color: var(--primary);
      background: var(--primary-light);
    }}

    .choice-key {{
      display: flex;
      align-items: center;
      justify-content: center;
      width: 32px;
      height: 32px;
      border-radius: 7px;
      background: #f1f5f9;
      font-size: 0.95rem;
      font-weight: 800;
      color: #475569;
      flex-shrink: 0;
      border: 1px solid #cbd5e1;
    }}

    .choice-text {{
      flex: 1;
      min-width: 0;
      white-space: normal;
      word-break: normal;
      overflow-wrap: break-word;
      line-height: 1.22;
    }}

    .choice-btn:hover:not(:disabled) .choice-key {{
      background: var(--primary);
      color: #ffffff;
      border-color: var(--primary);
    }}

    .choice-btn.dimmed {{
      opacity: 0.5;
    }}

    .choice-btn.correct {{
      background: var(--success-light) !important;
      border-color: var(--success) !important;
      color: var(--success) !important;
      font-weight: 700;
      opacity: 1 !important;
    }}
    .choice-btn.correct .choice-key {{
      background: var(--success);
      color: #ffffff;
      border-color: var(--success);
    }}

    .choice-btn.wrong {{
      background: var(--danger-light) !important;
      border-color: var(--danger) !important;
      color: var(--danger) !important;
      font-weight: 700;
      opacity: 1 !important;
    }}
    .choice-btn.wrong .choice-key {{
      background: var(--danger);
      color: #ffffff;
      border-color: var(--danger);
    }}

    .choice-btn:disabled {{
      cursor: default;
    }}

    /* 固定高さフィードバックパネル (レイアウトシフトなし・選択肢に縦幅を譲る) */
    .feedback-panel {{
      flex: 0 0 auto;
      height: clamp(136px, 22dvh, 176px);
      border-radius: 0.75rem;
      border: 1px solid var(--border);
      background: #f8fafc;
      padding: 0.65rem 0.95rem;
      display: flex;
      flex-direction: column;
      gap: 0.35rem;
      overflow: hidden;
    }}

    .feedback-panel.is-correct {{
      background: #f0fdf4;
      border-color: #86efac;
    }}

    .feedback-panel.is-wrong {{
      background: #fef2f2;
      border-color: #fca5a5;
    }}

    .feedback-idle {{
      flex: 1;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 0.92rem;
      color: var(--text-muted);
      text-align: center;
    }}

    .feedback-answered {{
      display: none;
      flex: 1;
      min-height: 0;
      flex-direction: column;
      gap: 0.35rem;
    }}

    .feedback-header {{
      flex-shrink: 0;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 0.5rem;
    }}

    .result-status {{
      font-size: 1rem;
      font-weight: 800;
      line-height: 1.3;
    }}
    .result-status.correct {{
      color: var(--success);
    }}
    .result-status.wrong {{
      color: var(--danger);
    }}

    .btn-next {{
      background: var(--primary);
      color: #ffffff;
      border: none;
      padding: 0.55rem 1.45rem;
      min-height: 42px;
      min-width: 170px;
      font-size: 0.98rem;
      font-weight: 700;
      border-radius: 0.6rem;
      cursor: pointer;
      transition: background 0.15s;
      flex-shrink: 0;
      white-space: nowrap;
      display: inline-flex;
      align-items: center;
      justify-content: center;
    }}
    .btn-next:hover {{
      background: var(--primary-dark);
    }}

    .explanation-body {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      display: flex;
      flex-direction: column;
      gap: 0.2rem;
    }}

    .example-en-row {{
      display: flex;
      align-items: center;
      gap: 0.45rem;
      flex-wrap: wrap;
    }}

    .example-en {{
      font-size: 0.98rem;
      font-weight: 600;
      color: #1e293b;
      line-height: 1.35;
    }}

    .btn-audio-sm {{
      background: rgba(255, 255, 255, 0.85);
      border: 1px solid var(--border);
      cursor: pointer;
      font-size: 0.8rem;
      padding: 0.22rem 0.6rem;
      border-radius: 4px;
      color: var(--primary);
      font-weight: 700;
      flex-shrink: 0;
    }}
    .btn-audio-sm:hover {{
      background: #e2e8f0;
    }}

    .example-ja {{
      font-size: 0.88rem;
      color: #475569;
      line-height: 1.35;
    }}

    .notes-text {{
      font-size: 0.82rem;
      color: #64748b;
      background: rgba(255, 255, 255, 0.75);
      padding: 0.28rem 0.5rem;
      border-radius: 0.4rem;
      border: 1px dashed var(--border);
      line-height: 1.35;
    }}

    /* リザルト画面 */
    .result-view {{
      flex: 1;
      min-height: 0;
      display: none;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      text-align: center;
      padding: 1.5rem;
    }}

    .result-score {{
      font-size: 3.5rem;
      font-weight: 800;
      color: var(--primary);
      margin: 0.75rem 0;
    }}

    .result-sub {{
      color: var(--text-muted);
      margin-top: 0.5rem;
    }}

    .result-accuracy {{
      font-size: 1.15rem;
      font-weight: 600;
      color: #334155;
    }}

    .result-actions {{
      display: flex;
      justify-content: center;
      gap: 0.75rem;
      margin-top: 1.5rem;
      flex-wrap: wrap;
    }}

    /* ホーム画面（範囲選択） */
    .home-view {{
      flex: 1;
      min-height: 0;
      display: flex;
      flex-direction: column;
    }}

    .home-card {{
      flex: 1;
      min-height: 0;
      display: flex;
      flex-direction: column;
      overflow-y: auto;
      background: #ffffff;
      padding: 1.25rem 1.4rem;
      border-radius: 0.9rem;
      border: 1px solid var(--border);
      box-shadow: var(--shadow);
      gap: 1rem;
    }}

    .home-hero {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.75rem;
      border-bottom: 1px solid var(--border);
      padding-bottom: 0.85rem;
    }}

    .home-title {{
      font-size: 1.25rem;
      font-weight: 800;
      color: #1e3a8a;
    }}

    .home-sub {{
      font-size: 0.86rem;
      color: var(--text-muted);
      margin-top: 0.2rem;
    }}

    .home-mode-switch {{
      display: inline-flex;
      background: #f1f5f9;
      border: 1px solid var(--border);
      border-radius: 0.6rem;
      padding: 0.2rem;
      gap: 0.2rem;
    }}

    .home-mode-btn {{
      border: none;
      background: transparent;
      color: var(--text-muted);
      font-size: 0.84rem;
      font-weight: 700;
      padding: 0.4rem 0.85rem;
      border-radius: 0.45rem;
      cursor: pointer;
      transition: all 0.15s;
    }}

    .home-mode-btn.active {{
      background: var(--primary);
      color: #ffffff;
      box-shadow: var(--shadow-sm);
    }}

    .unit-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
      gap: 0.9rem;
    }}

    .unit-card {{
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 0.75rem;
      background: #f8fafc;
      border: 1.5px solid var(--border);
      border-radius: 0.85rem;
      padding: 1.05rem 1.15rem;
      transition: border-color 0.15s, box-shadow 0.15s, transform 0.12s;
    }}

    .unit-card:hover {{
      border-color: var(--primary);
      box-shadow: var(--shadow);
      transform: translateY(-1px);
    }}

    .unit-card.is-active {{
      border-color: var(--primary);
      background: #eff6ff;
    }}

    .unit-card-top {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 0.5rem;
      flex-wrap: wrap;
    }}

    .unit-badge {{
      display: inline-flex;
      align-items: center;
      font-size: 0.78rem;
      font-weight: 800;
      color: #1e40af;
      background: #dbeafe;
      padding: 0.2rem 0.6rem;
      border-radius: 999px;
    }}

    .unit-record {{
      font-size: 0.76rem;
      font-weight: 700;
      color: var(--text-muted);
      background: #ffffff;
      border: 1px solid var(--border);
      padding: 0.18rem 0.5rem;
      border-radius: 999px;
    }}

    .unit-title {{
      font-size: 1.2rem;
      font-weight: 800;
      color: var(--text-main);
      line-height: 1.25;
    }}

    .unit-subtitle {{
      font-size: 0.84rem;
      font-weight: 600;
      color: var(--primary-dark);
      margin-top: 0.15rem;
    }}

    .unit-preview {{
      font-size: 0.8rem;
      color: var(--text-muted);
      line-height: 1.4;
      margin-top: 0.35rem;
    }}

    .unit-actions {{
      display: flex;
      gap: 0.5rem;
      margin-top: 0.25rem;
    }}

    .btn-unit-start {{
      flex: 1;
      background: var(--primary);
      color: #ffffff;
      border: none;
      border-radius: 0.6rem;
      min-height: 44px;
      padding: 0.55rem 0.9rem;
      font-size: 0.92rem;
      font-weight: 700;
      cursor: pointer;
      transition: background 0.15s;
    }}

    .btn-unit-start:hover {{
      background: var(--primary-dark);
    }}

    .btn-unit-list {{
      background: #ffffff;
      color: var(--text-main);
      border: 1px solid var(--border);
      border-radius: 0.6rem;
      min-height: 44px;
      padding: 0.55rem 0.85rem;
      font-size: 0.86rem;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.15s;
      white-space: nowrap;
    }}

    .btn-unit-list:hover {{
      background: #f1f5f9;
      border-color: #94a3b8;
    }}

    .unit-card.is-coming-soon {{
      background: #f8fafc;
      border-style: dashed;
      border-color: #cbd5e1;
      opacity: 0.82;
    }}

    .unit-card.is-coming-soon:hover {{
      border-color: #cbd5e1;
      box-shadow: none;
      transform: none;
    }}

    .unit-badge.coming-soon {{
      color: #475569;
      background: #e2e8f0;
    }}

    .unit-card.is-coming-soon .unit-title {{
      color: #475569;
    }}

    .unit-card.is-coming-soon .unit-subtitle {{
      color: #64748b;
    }}

    .btn-unit-disabled {{
      flex: 1;
      background: #e2e8f0;
      color: #64748b;
      border: 1px solid #cbd5e1;
      border-radius: 0.6rem;
      min-height: 44px;
      padding: 0.55rem 0.9rem;
      font-size: 0.9rem;
      font-weight: 700;
      cursor: not-allowed;
    }}

    /* 単語帳一覧ビュー */
    .wordbook-view {{
      flex: 1;
      min-height: 0;
      display: none;
      flex-direction: column;
    }}

    .wordbook-card {{
      flex: 1;
      min-height: 0;
      display: flex;
      flex-direction: column;
      background: #ffffff;
      padding: 0.9rem 1rem;
      border-radius: 0.9rem;
      border: 1px solid var(--border);
      box-shadow: var(--shadow-sm);
    }}

    .wordbook-top {{
      flex-shrink: 0;
    }}

    .search-box {{
      width: 100%;
      padding: 0.6rem 0.85rem;
      border-radius: 0.65rem;
      border: 1px solid var(--border);
      font-size: 0.9rem;
      margin-bottom: 0.65rem;
      outline: none;
    }}
    .search-box:focus {{
      border-color: var(--primary);
    }}

    #wordListContainer {{
      flex: 1;
      min-height: 0;
      overflow-y: auto;
      padding-right: 0.2rem;
    }}

    .word-card {{
      background: #ffffff;
      border: 1px solid var(--border);
      border-radius: 0.65rem;
      padding: 0.8rem 0.9rem;
      margin-bottom: 0.55rem;
    }}
    .word-card:hover {{
      box-shadow: var(--shadow-sm);
    }}
    .word-header {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 0.3rem;
      gap: 0.5rem;
    }}

    .wordbook-title {{
      font-size: 1.05rem;
      font-weight: 800;
      color: #1e3a8a;
    }}

    .word-no {{
      font-weight: 800;
      color: #1e3a8a;
      font-size: 0.85rem;
      margin-right: 0.45rem;
    }}

    .word-en {{
      font-size: 1.1rem;
      color: #0f172a;
    }}

    .word-pos {{
      font-size: 0.78rem;
      background: #f1f5f9;
      padding: 0.15rem 0.45rem;
      border-radius: 4px;
      margin-left: 0.45rem;
      color: #475569;
    }}

    .word-meaning {{
      font-size: 0.95rem;
      font-weight: 700;
      color: #2563eb;
      margin-bottom: 0.3rem;
    }}

    .word-ex-en {{
      font-size: 0.88rem;
      font-weight: 600;
      color: #334155;
      margin-bottom: 0.15rem;
    }}

    .word-ex-ja {{
      font-size: 0.82rem;
      color: #64748b;
      margin-bottom: 0.3rem;
    }}

    .word-notes {{
      font-size: 0.78rem;
      background: #f8fafc;
      padding: 0.3rem 0.55rem;
      border-radius: 4px;
      color: #475569;
    }}

    /* モーダル */
    .modal-overlay {{
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.6);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 1000;
      padding: 1rem;
    }}
    .modal-content {{
      background: #ffffff;
      border-radius: 1rem;
      max-width: 620px;
      width: 100%;
      max-height: 80vh;
      overflow-y: auto;
      padding: 1.25rem;
      box-shadow: var(--shadow-lg);
    }}

    .modal-title {{
      font-size: 1.05rem;
      font-weight: 700;
    }}

    .modal-sub {{
      font-size: 0.82rem;
      color: var(--text-muted);
      margin-top: 0.3rem;
    }}
    .modal-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(48px, 1fr));
      gap: 0.45rem;
      margin-top: 0.85rem;
    }}
    .grid-num-btn {{
      height: 38px;
      border-radius: 6px;
      border: 1px solid var(--border);
      background: #f8fafc;
      font-weight: 700;
      cursor: pointer;
      font-size: 0.85rem;
      transition: all 0.15s;
    }}
    .grid-num-btn:hover {{
      border-color: var(--primary);
      background: var(--primary-light);
    }}
    .grid-num-btn.answered-correct {{ background: var(--success-light); color: var(--success); border-color: var(--success); }}
    .grid-num-btn.answered-wrong {{ background: var(--danger-light); color: var(--danger); border-color: var(--danger); }}
    .grid-num-btn.current {{ outline: 2px solid var(--primary); border-color: var(--primary); }}

    @media (max-width: 768px) {{
      .choice-btn {{
        font-size: 1.1rem;
        padding: 0.4rem 0.7rem;
        gap: 0.55rem;
      }}
      .choice-key {{
        width: 28px;
        height: 28px;
        font-size: 0.86rem;
      }}
    }}

    @media (max-width: 640px) {{
      .container {{
        padding: 0.35rem 0.45rem;
        gap: 0.35rem;
      }}
      header {{
        padding: 0.35rem 0.55rem;
        gap: 0.3rem;
      }}
      .title-group h1 {{
        font-size: 0.9rem;
      }}
      .range-sub {{
        font-size: 0.72rem;
      }}
      .controls {{
        gap: 0.24rem;
      }}
      select, button.control-btn, a.control-btn {{
        padding: 0.24rem 0.44rem;
        min-height: 28px;
        font-size: 0.72rem;
        white-space: nowrap;
      }}
      .home-card {{
        padding: 0.85rem 0.9rem;
        gap: 0.75rem;
      }}
      .home-title {{
        font-size: 1.05rem;
      }}
      .unit-grid {{
        grid-template-columns: 1fr;
        gap: 0.7rem;
      }}
      .unit-card {{
        padding: 0.85rem 0.95rem;
        gap: 0.6rem;
      }}
      .quiz-body {{
        padding: 0.5rem 0.6rem 0.55rem 0.6rem;
        gap: 0.4rem;
      }}
      .q-number, .mode-select, .pos-tag {{
        font-size: 0.76rem;
        padding: 0.22rem 0.5rem;
        min-height: 28px;
      }}
      .stat-badge {{
        font-size: 0.74rem;
        padding: 0.18rem 0.45rem;
      }}
      .header-right {{
        width: 100%;
        justify-content: flex-start;
      }}
      .turbo-toggle {{
        margin-left: auto;
        min-height: 28px;
        padding: 0.16rem 0.48rem;
        gap: 0.32rem;
      }}
      .turbo-label {{
        font-size: 0.72rem;
      }}
      .toggle-slider {{
        width: 32px;
        height: 18px;
      }}
      .toggle-slider::after {{
        width: 14px;
        height: 14px;
      }}
      .turbo-toggle input:checked + .toggle-slider::after {{
        transform: translateX(14px);
      }}
      .turbo-toggle.hyper .turbo-label {{
        font-size: 0.68rem;
        letter-spacing: 0.02em;
      }}
      .target-wrapper {{
        min-height: 38px;
        padding: 0.1rem 0;
        gap: 0.5rem;
      }}
      .target-word {{
        font-size: 1.55rem;
      }}
      .btn-audio {{
        padding: 0.3rem 0.65rem;
        min-height: 32px;
        font-size: 0.8rem;
      }}
      .choices-grid {{
        max-height: none;
        gap: 0.4rem 0.45rem;
      }}
      .choice-btn {{
        min-height: 44px;
        padding: 0.35rem 0.55rem;
        font-size: 1.05rem;
        gap: 0.45rem;
        border-radius: 0.6rem;
      }}
      .choice-key {{
        width: 24px;
        height: 24px;
        font-size: 0.8rem;
        border-radius: 5px;
      }}
      .feedback-panel {{
        height: clamp(122px, 22dvh, 152px);
        padding: 0.5rem 0.65rem;
        gap: 0.28rem;
      }}
      .btn-next {{
        padding: 0.45rem 0.95rem;
        min-height: 38px;
        min-width: 132px;
        font-size: 0.88rem;
      }}
      .result-status {{
        font-size: 0.88rem;
      }}
      .example-en {{
        font-size: 0.86rem;
      }}
      .example-ja {{
        font-size: 0.78rem;
      }}
      .notes-text {{
        font-size: 0.74rem;
      }}
      .pachinko-ticker {{
        height: 18px;
        font-size: 0.66rem;
        letter-spacing: 0.08em;
      }}
      #comboHud {{
        top: 52px;
        right: 8px;
      }}
      .combo-hud-num {{
        font-size: 1.75rem;
      }}
      .combo-hud-label {{
        font-size: 0.68rem;
      }}
      .combo-hud-sub {{
        font-size: 0.62rem;
        padding: 0.06rem 0.36rem;
      }}
      .patrol-lamp {{
        width: 80px;
        height: 80px;
      }}
    }}

    @media (max-height: 520px) {{
      body {{
        height: auto;
        min-height: 100dvh;
        overflow-y: auto;
      }}
      .container {{
        max-height: none;
      }}
      .choices-grid {{
        flex: none;
        grid-template-rows: auto;
      }}
      .feedback-panel {{
        height: auto;
        min-height: 115px;
      }}
    }}

    /* === HYPER TURBO やりすぎ炎・稲妻・パチンコ風コンボ演出 === */
    #hyperFxLayer {{
      position: fixed;
      inset: 0;
      pointer-events: none;
      overflow: hidden;
      z-index: 1;
      display: none;
    }}

    body.hyper-turbo #hyperFxLayer {{
      display: block;
    }}

    #hyperCanvas {{
      position: absolute;
      inset: 0;
      width: 100%;
      height: 100%;
      display: block;
    }}

    .pachinko-rays {{
      position: absolute;
      left: 50%;
      top: 50%;
      width: 180vmax;
      height: 180vmax;
      transform: translate(-50%, -50%);
      opacity: 0;
      transition: opacity 0.35s ease;
      background: repeating-conic-gradient(
        from 0deg,
        rgba(250, 204, 21, 0.22) 0deg 10deg,
        transparent 10deg 22deg,
        rgba(168, 85, 247, 0.18) 22deg 30deg,
        transparent 30deg 42deg
      );
      animation: pachinkoSpin 14s linear infinite;
    }}

    body.hyper-turbo.hyper-tier-1 .pachinko-rays {{
      opacity: 0.34;
    }}
    body.hyper-turbo.hyper-tier-2 .pachinko-rays {{
      opacity: 0.75;
    }}
    body.hyper-turbo.hyper-tier-3 .pachinko-rays {{
      opacity: 0.95;
      animation-duration: 7.5s;
      background: repeating-conic-gradient(
        from 0deg,
        rgba(250, 204, 21, 0.34) 0deg 8deg,
        rgba(239, 68, 68, 0.26) 8deg 14deg,
        transparent 14deg 24deg,
        rgba(192, 38, 211, 0.32) 24deg 32deg,
        rgba(56, 189, 248, 0.26) 32deg 38deg,
        transparent 38deg 48deg
      );
    }}
    body.hyper-turbo.hyper-tier-4 .pachinko-rays {{
      opacity: 1;
      animation-duration: 4.2s;
    }}

    .hyper-flash {{
      position: absolute;
      inset: 0;
      opacity: 0;
      pointer-events: none;
    }}
    .hyper-flash.flash-ok {{
      background: radial-gradient(circle at center, rgba(250, 204, 21, 0.62) 0%, rgba(168, 85, 247, 0.32) 50%, transparent 82%);
      animation: hyperFlashOk 0.28s ease-out;
    }}
    .hyper-flash.flash-rainbow {{
      background: radial-gradient(circle at center, rgba(255, 255, 255, 0.78) 0%, rgba(250, 204, 21, 0.52) 32%, rgba(236, 72, 153, 0.36) 58%, rgba(56, 189, 248, 0.28) 76%, transparent 92%);
      animation: hyperFlashOk 0.36s ease-out;
    }}
    .hyper-flash.flash-ng {{
      background: radial-gradient(circle at center, rgba(239, 68, 68, 0.6) 0%, rgba(127, 29, 29, 0.34) 55%, transparent 84%);
      animation: hyperFlashNg 0.28s ease-out;
    }}

    /* 前面パチンコ・コンボ過負荷レイヤー (クリック透過) */
    #hyperFgLayer {{
      position: fixed;
      inset: 0;
      pointer-events: none;
      overflow: hidden;
      z-index: 45;
      display: none;
    }}
    body.hyper-turbo.in-quiz-view #hyperFgLayer {{
      display: block;
    }}
    #hyperFgCanvas {{
      position: absolute;
      inset: 0;
      width: 100%;
      height: 100%;
      display: block;
    }}

    .pachinko-frame {{
      position: absolute;
      inset: 0;
      pointer-events: none;
      opacity: 0;
      transition: opacity 0.25s ease;
    }}
    body.hyper-turbo.hyper-tier-1 .pachinko-frame {{
      opacity: 0.58;
      box-shadow: inset 0 0 38px rgba(250, 204, 21, 0.45), inset 0 0 76px rgba(220, 38, 38, 0.35);
    }}
    body.hyper-turbo.hyper-tier-2 .pachinko-frame {{
      opacity: 0.92;
      border: 4px solid #facc15;
      box-shadow: inset 0 0 50px rgba(250, 204, 21, 0.68), inset 0 0 98px rgba(220, 38, 38, 0.58);
      animation: framePulse 0.42s ease-in-out infinite alternate;
    }}
    body.hyper-turbo.hyper-tier-3 .pachinko-frame {{
      opacity: 1;
      border: 5px solid #facc15;
      box-shadow: inset 0 0 64px rgba(250, 204, 21, 0.85), inset 0 0 116px rgba(192, 38, 211, 0.72);
      animation: rainbowBorder 1.0s linear infinite;
    }}
    body.hyper-turbo.hyper-tier-4 .pachinko-frame {{
      opacity: 1;
      border: 6px solid #fef08a;
      box-shadow: inset 0 0 84px rgba(254, 240, 138, 0.92), inset 0 0 144px rgba(239, 68, 68, 0.85);
      animation: rainbowBorder 0.52s linear infinite;
    }}

    .patrol-lamp {{
      position: absolute;
      width: 130px;
      height: 130px;
      border-radius: 50%;
      filter: blur(12px);
      opacity: 0;
      pointer-events: none;
    }}
    .patrol-lamp.tl {{ top: -32px; left: -32px; background: radial-gradient(circle, #fef08a 0%, #ef4444 55%, transparent 75%); }}
    .patrol-lamp.tr {{ top: -32px; right: -32px; background: radial-gradient(circle, #fef08a 0%, #c026d3 55%, transparent 75%); }}
    .patrol-lamp.bl {{ bottom: -32px; left: -32px; background: radial-gradient(circle, #38bdf8 0%, #7e22ce 55%, transparent 75%); }}
    .patrol-lamp.br {{ bottom: -32px; right: -32px; background: radial-gradient(circle, #fef08a 0%, #dc2626 55%, transparent 75%); }}

    body.hyper-turbo.hyper-tier-2 .patrol-lamp {{
      animation: patrolBlink 0.36s ease-in-out infinite alternate;
    }}
    body.hyper-turbo.hyper-tier-3 .patrol-lamp {{
      animation: patrolBlink 0.22s ease-in-out infinite alternate;
    }}
    body.hyper-turbo.hyper-tier-4 .patrol-lamp {{
      animation: patrolBlink 0.14s ease-in-out infinite alternate;
    }}
    body.hyper-turbo.hyper-tier-2 .patrol-lamp.tr,
    body.hyper-turbo.hyper-tier-2 .patrol-lamp.bl,
    body.hyper-turbo.hyper-tier-3 .patrol-lamp.tr,
    body.hyper-turbo.hyper-tier-3 .patrol-lamp.bl,
    body.hyper-turbo.hyper-tier-4 .patrol-lamp.tr,
    body.hyper-turbo.hyper-tier-4 .patrol-lamp.bl {{
      animation-delay: 0.16s;
    }}

    .pachinko-ticker {{
      position: absolute;
      left: 0;
      right: 0;
      height: 22px;
      overflow: hidden;
      display: none;
      align-items: center;
      font-weight: 900;
      font-style: italic;
      font-size: 0.78rem;
      letter-spacing: 0.14em;
      white-space: nowrap;
      pointer-events: none;
      z-index: 48;
      border-top: 1px solid rgba(254, 240, 138, 0.7);
      border-bottom: 1px solid rgba(254, 240, 138, 0.7);
      text-shadow: 0 1px 2px #000000, 0 0 8px rgba(0, 0, 0, 0.9);
    }}
    .pachinko-ticker.top {{ top: 0; }}
    .pachinko-ticker.bottom {{ bottom: 0; }}
    .ticker-track {{
      display: inline-block;
      padding-left: 0;
      will-change: transform;
      animation: tickerScrollLeft 10s linear infinite;
    }}
    .pachinko-ticker.bottom .ticker-track {{
      animation: tickerScrollRight 8.5s linear infinite;
    }}

    body.hyper-turbo.hyper-tier-1 .pachinko-ticker.top {{
      display: flex;
      background: linear-gradient(90deg, rgba(69, 10, 10, 0.92), rgba(147, 51, 234, 0.9), rgba(69, 10, 10, 0.92));
      color: #fde047;
    }}
    body.hyper-turbo.hyper-tier-2 .pachinko-ticker {{
      display: flex;
      background: repeating-linear-gradient(-45deg, #450a0a 0 14px, #b91c1c 14px 28px);
      color: #fef08a;
      box-shadow: 0 0 16px rgba(250, 204, 21, 0.65);
    }}
    body.hyper-turbo.hyper-tier-2 .ticker-track {{ animation-duration: 7.2s; }}
    body.hyper-turbo.hyper-tier-3 .pachinko-ticker {{
      display: flex;
      background: linear-gradient(90deg, #dc2626, #f59e0b, #16a34a, #0284c7, #9333ea, #ec4899, #dc2626);
      background-size: 200% 100%;
      color: #ffffff;
      box-shadow: 0 0 22px rgba(250, 204, 21, 0.9);
      animation: rainbowFlow 1.6s linear infinite;
    }}
    body.hyper-turbo.hyper-tier-3 .ticker-track {{ animation-duration: 4.8s; }}
    body.hyper-turbo.hyper-tier-4 .pachinko-ticker {{
      display: flex;
      background: linear-gradient(90deg, #ef4444, #facc15, #4ade80, #38bdf8, #c026d3, #f43f5e, #ef4444);
      background-size: 200% 100%;
      color: #ffffff;
      box-shadow: 0 0 28px #fde047;
      animation: rainbowFlow 0.75s linear infinite;
    }}
    body.hyper-turbo.hyper-tier-4 .ticker-track {{ animation-duration: 3.0s; }}

    #comboHud {{
      position: absolute;
      right: max(14px, 2vw);
      top: 66px;
      text-align: right;
      display: none;
      flex-direction: column;
      align-items: flex-end;
      transform: skewX(-10deg);
      pointer-events: none;
      z-index: 49;
    }}
    #comboHud.visible {{
      display: flex;
    }}
    #comboHud.slam {{
      animation: comboSlam 0.34s cubic-bezier(0.18, 1.5, 0.36, 1);
    }}
    .combo-hud-num {{
      font-size: clamp(2.1rem, 4.8vw, 3.5rem);
      font-weight: 900;
      font-style: italic;
      line-height: 0.92;
      background: linear-gradient(180deg, #fef9c3 0%, #facc15 48%, #ef4444 95%);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      filter: drop-shadow(0 2px 0 #000000) drop-shadow(0 0 12px rgba(239, 68, 68, 0.95));
    }}
    body.hyper-turbo.hyper-tier-3 .combo-hud-num,
    body.hyper-turbo.hyper-tier-4 .combo-hud-num {{
      background: linear-gradient(90deg, #fef08a, #ef4444, #ec4899, #38bdf8, #4ade80, #fef08a);
      background-size: 200% 100%;
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      animation: rainbowFlow 1.1s linear infinite, comboJitter 0.24s ease-in-out infinite alternate;
      filter: drop-shadow(0 2px 0 #000000) drop-shadow(0 0 18px rgba(250, 204, 21, 0.95));
    }}
    .combo-hud-label {{
      font-size: 0.84rem;
      font-weight: 900;
      letter-spacing: 0.12em;
      color: #fef08a;
      text-shadow: 0 1.5px 0 #000000, 0 0 10px #dc2626;
      margin-top: 0.08rem;
    }}
    .combo-hud-sub {{
      font-size: 0.72rem;
      font-weight: 900;
      letter-spacing: 0.1em;
      color: #ffffff;
      background: linear-gradient(90deg, #dc2626, #9333ea);
      border: 1.5px solid #facc15;
      padding: 0.08rem 0.5rem;
      border-radius: 4px;
      margin-top: 0.15rem;
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.75);
    }}

    #pachinkoStamps {{
      position: absolute;
      inset: 0;
      pointer-events: none;
      overflow: hidden;
      z-index: 47;
    }}
    .pachinko-stamp {{
      position: absolute;
      font-weight: 900;
      font-style: italic;
      font-size: clamp(0.82rem, 1.9vw, 1.15rem);
      letter-spacing: 0.06em;
      padding: 0.18rem 0.72rem;
      border-radius: 6px;
      border: 2px solid #fef08a;
      white-space: nowrap;
      pointer-events: none;
      box-shadow: 0 0 16px rgba(250, 204, 21, 0.85), 0 3px 0 #000000;
      text-shadow: 0 1.5px 0 #000000;
      animation: stampPop 0.7s cubic-bezier(0.16, 1.38, 0.34, 1) forwards;
    }}
    .pachinko-stamp.gold {{ background: linear-gradient(135deg, #ca8a04, #facc15); color: #09020f; text-shadow: 0 0 6px #ffffff; }}
    .pachinko-stamp.crimson {{ background: linear-gradient(135deg, #991b1b, #ef4444); color: #fef9c3; }}
    .pachinko-stamp.purple {{ background: linear-gradient(135deg, #581c87, #c026d3); color: #fef08a; }}
    .pachinko-stamp.rainbow {{ background: linear-gradient(90deg, #dc2626, #facc15, #16a34a, #0284c7, #c026d3); color: #ffffff; border-color: #ffffff; }}

    #pachinkoOverlay {{
      position: fixed;
      inset: 0;
      pointer-events: none;
      z-index: 50;
      display: flex;
      align-items: flex-start;
      justify-content: center;
      padding-top: min(14vh, 110px);
      overflow: hidden;
    }}

    .pachinko-banner {{
      opacity: 0;
      transform: scale(0.5) skewX(-12deg);
      padding: 0.32rem 1.45rem;
      border-radius: 0.55rem;
      text-align: center;
      pointer-events: none;
      border: 2px solid #facc15;
      background: linear-gradient(135deg, rgba(15, 3, 24, 0.94) 0%, rgba(127, 29, 29, 0.94) 50%, rgba(88, 28, 135, 0.94) 100%);
      box-shadow: 0 0 18px rgba(250, 204, 21, 0.85), 0 0 32px rgba(220, 38, 38, 0.8);
    }}
    .pachinko-banner.show {{
      animation: pachinkoPop 0.72s cubic-bezier(0.18, 1.35, 0.38, 1) forwards;
    }}
    .pachinko-banner.show.milestone {{
      animation: pachinkoMilestone 1.02s cubic-bezier(0.16, 1.42, 0.34, 1) forwards;
    }}
    .pachinko-banner.tier-2 {{
      min-width: min(88vw, 460px);
      border-width: 2.5px;
      background: linear-gradient(90deg, #1a041f 0%, #dc2626 30%, #facc15 50%, #dc2626 70%, #1a041f 100%);
      box-shadow: 0 0 28px #facc15, 0 0 48px #dc2626;
    }}
    .pachinko-banner.tier-3,
    .pachinko-banner.tier-4 {{
      min-width: min(94vw, 600px);
      border-width: 3px;
      border-color: #fef08a;
      background: linear-gradient(90deg, #4c0519 0%, #dc2626 20%, #facc15 40%, #ffffff 50%, #c026d3 68%, #2563eb 86%, #14031c 100%);
      box-shadow: 0 0 34px #fde047, 0 0 60px #c026d3, 0 0 82px #ef4444;
    }}
    .pachinko-tier {{
      font-size: clamp(1rem, 2.8vw, 1.35rem);
      font-weight: 900;
      font-style: italic;
      letter-spacing: 0.08em;
      color: #fef08a;
      text-shadow: 0 0 10px #ef4444, 0 2px 0 #000000;
      line-height: 1.15;
    }}
    .pachinko-banner.tier-3 .pachinko-tier,
    .pachinko-banner.tier-4 .pachinko-tier {{
      color: #09020f;
      text-shadow: 0 0 10px #ffffff, 0 0 18px #facc15;
    }}
    .pachinko-combo {{
      font-size: clamp(0.86rem, 2.2vw, 1.05rem);
      font-weight: 900;
      letter-spacing: 0.06em;
      color: #ffffff;
      text-shadow: 0 0 8px #000000, 0 1.5px 0 #000000;
      line-height: 1.15;
    }}

    @keyframes pachinkoSpin {{
      0% {{ transform: translate(-50%, -50%) rotate(0deg); }}
      100% {{ transform: translate(-50%, -50%) rotate(360deg); }}
    }}

    @keyframes pachinkoPop {{
      0% {{ opacity: 0; transform: scale(0.5) skewX(-12deg) translateY(10px); }}
      22% {{ opacity: 1; transform: scale(1.08) skewX(-12deg) translateY(0); }}
      72% {{ opacity: 1; transform: scale(1) skewX(-12deg) translateY(0); }}
      100% {{ opacity: 0; transform: scale(1.04) skewX(-12deg) translateY(-10px); }}
    }}

    @keyframes cardSheenSweep {{
      0% {{ opacity: 0.9; transform: translateX(-120%) skewX(-18deg); }}
      100% {{ opacity: 0; transform: translateX(140%) skewX(-18deg); }}
    }}

    @keyframes hyperPunch {{
      0% {{ transform: scale(1); }}
      45% {{ transform: scale(1.015); }}
      100% {{ transform: scale(1); }}
    }}

    @keyframes hyperPunchBig {{
      0% {{ transform: scale(1); }}
      35% {{ transform: scale(1.025) translateY(-3px) rotate(0.35deg); }}
      70% {{ transform: scale(0.996) translateY(1px); }}
      100% {{ transform: scale(1); }}
    }}

    @keyframes hyperScreenKick {{
      0%, 100% {{ transform: translate(0, 0); }}
      20% {{ transform: translate(-3px, 2px); }}
      45% {{ transform: translate(3px, -2px); }}
      75% {{ transform: translate(-2px, -1px); }}
    }}

    @keyframes pachinkoMilestone {{
      0% {{ opacity: 0; transform: scale(0.4) skewX(-14deg) translateY(14px); }}
      18% {{ opacity: 1; transform: scale(1.18) skewX(-12deg) translateY(0); }}
      78% {{ opacity: 1; transform: scale(1.06) skewX(-12deg) translateY(0); }}
      100% {{ opacity: 0; transform: scale(1.12) skewX(-12deg) translateY(-14px); }}
    }}

    @keyframes stampPop {{
      0% {{ opacity: 0; transform: scale(0.35) rotate(var(--stamp-rot, -6deg)); }}
      24% {{ opacity: 1; transform: scale(1.16) rotate(var(--stamp-rot, -6deg)); }}
      76% {{ opacity: 1; transform: scale(1) rotate(var(--stamp-rot, -6deg)) translateY(-8px); }}
      100% {{ opacity: 0; transform: scale(1.05) rotate(var(--stamp-rot, -6deg)) translateY(-18px); }}
    }}

    @keyframes comboSlam {{
      0% {{ transform: skewX(-10deg) scale(1.48) rotate(2deg); }}
      60% {{ transform: skewX(-10deg) scale(0.96); }}
      100% {{ transform: skewX(-10deg) scale(1); }}
    }}

    @keyframes comboJitter {{
      0% {{ transform: translate(0, 0); }}
      50% {{ transform: translate(-1px, 1px); }}
      100% {{ transform: translate(1px, -1px); }}
    }}

    @keyframes tickerScrollLeft {{
      0% {{ transform: translateX(0); }}
      100% {{ transform: translateX(-50%); }}
    }}

    @keyframes tickerScrollRight {{
      0% {{ transform: translateX(-50%); }}
      100% {{ transform: translateX(0); }}
    }}

    @keyframes framePulse {{
      0% {{ border-color: #facc15; filter: brightness(1); }}
      100% {{ border-color: #ef4444; filter: brightness(1.2); }}
    }}

    @keyframes rainbowBorder {{
      0% {{ border-color: #ef4444; }}
      20% {{ border-color: #facc15; }}
      40% {{ border-color: #4ade80; }}
      60% {{ border-color: #38bdf8; }}
      80% {{ border-color: #c026d3; }}
      100% {{ border-color: #ef4444; }}
    }}

    @keyframes rainbowFlow {{
      0% {{ background-position: 0% 50%; }}
      100% {{ background-position: 200% 50%; }}
    }}

    @keyframes patrolBlink {{
      0% {{ opacity: 0.12; transform: scale(0.85); }}
      100% {{ opacity: 0.82; transform: scale(1.22); }}
    }}

    @keyframes counterPopOk {{
      0% {{ transform: scale(1); box-shadow: none; }}
      35% {{ transform: scale(1.42); box-shadow: 0 0 18px #facc15, 0 0 28px #ef4444; background: #713f12; color: #fef08a; }}
      100% {{ transform: scale(1); box-shadow: none; }}
    }}

    @keyframes counterPopNg {{
      0% {{ transform: scale(1) translateX(0); box-shadow: none; }}
      25% {{ transform: scale(1.38) translateX(-3px); box-shadow: 0 0 18px #ef4444, 0 0 26px #7e22ce; }}
      55% {{ transform: scale(1.25) translateX(3px); }}
      100% {{ transform: scale(1) translateX(0); box-shadow: none; }}
    }}

    @keyframes counterRing {{
      0% {{ opacity: 0.95; transform: scale(0.95); }}
      100% {{ opacity: 0; transform: scale(1.85); }}
    }}

    @keyframes counterFloatUp {{
      0% {{ opacity: 1; transform: translate(-50%, 0) scale(0.9); }}
      35% {{ opacity: 1; transform: translate(-50%, -12px) scale(1.18); }}
      100% {{ opacity: 0; transform: translate(-50%, -26px) scale(1); }}
    }}

    @keyframes counterGlint {{
      0% {{ filter: brightness(1); }}
      40% {{ filter: brightness(1.75); transform: scale(1.15); }}
      100% {{ filter: brightness(1); transform: scale(1); }}
    }}

    @keyframes hyperPulse {{
      0%, 100% {{
        box-shadow: 0 0 10px rgba(239, 68, 68, 0.85), 0 0 20px rgba(168, 85, 247, 0.7);
      }}
      50% {{
        box-shadow: 0 0 18px rgba(250, 204, 21, 0.95), 0 0 30px rgba(220, 38, 38, 0.95);
      }}
    }}

    @keyframes hyperCharge {{
      0%, 100% {{ transform: translateX(0); }}
      25% {{ transform: translateX(-1.5px); }}
      75% {{ transform: translateX(1.5px); }}
    }}

    @keyframes hyperShake {{
      0%, 100% {{ transform: translateX(0); }}
      20% {{ transform: translateX(-4px) rotate(-0.3deg); }}
      40% {{ transform: translateX(4px) rotate(0.3deg); }}
      60% {{ transform: translateX(-3px); }}
      80% {{ transform: translateX(3px); }}
    }}

    @keyframes hyperFlashOk {{
      0% {{ opacity: 0.95; }}
      100% {{ opacity: 0; }}
    }}

    @keyframes hyperFlashNg {{
      0% {{ opacity: 1; }}
      100% {{ opacity: 0; }}
    }}

    @keyframes hyperBgGlow {{
      0%, 100% {{ background-color: #07020c; }}
      50% {{ background-color: #160416; }}
    }}

    body.hyper-turbo {{
      background:
        radial-gradient(circle at 50% 105%, rgba(220, 38, 38, 0.45) 0%, rgba(126, 34, 206, 0.34) 38%, rgba(7, 2, 12, 0.98) 78%),
        #07020c;
      color: #fef9c3;
      animation: hyperBgGlow 2.4s ease-in-out infinite;
    }}

    body.hyper-turbo header,
    body.hyper-turbo .home-card,
    body.hyper-turbo .quiz-card,
    body.hyper-turbo .wordbook-card,
    body.hyper-turbo .modal-content {{
      background: rgba(10, 3, 18, 0.84);
      border: 2px solid #facc15;
      box-shadow:
        0 0 16px rgba(220, 38, 38, 0.8),
        0 0 32px rgba(147, 51, 234, 0.65),
        inset 0 0 18px rgba(220, 38, 38, 0.28);
      color: #fef9c3;
    }}

    body.hyper-turbo.hyper-tier-2 .quiz-card {{
      border-color: #facc15;
      box-shadow:
        0 0 22px rgba(250, 204, 21, 0.8),
        0 0 38px rgba(220, 38, 38, 0.72),
        inset 0 0 20px rgba(250, 204, 21, 0.22);
    }}

    body.hyper-turbo.hyper-tier-3 .quiz-card,
    body.hyper-turbo.hyper-tier-4 .quiz-card {{
      border-color: #fde047;
      box-shadow:
        0 0 26px #facc15,
        0 0 48px #dc2626,
        0 0 68px #a855f7,
        inset 0 0 26px rgba(250, 204, 21, 0.3);
      animation: rainbowBorder 1.2s linear infinite;
    }}

    body.hyper-turbo .quiz-card.hyper-shake {{
      animation: hyperShake 0.22s ease-in-out;
    }}
    body.hyper-turbo .quiz-card.hyper-punch {{
      animation: hyperPunch 0.18s ease-out;
    }}
    body.hyper-turbo .quiz-card.hyper-punch-big {{
      animation: hyperPunchBig 0.24s ease-out;
    }}
    body.hyper-turbo .container.hyper-screen-kick {{
      animation: hyperScreenKick 0.22s ease-out;
    }}

    body.hyper-turbo .title-group h1 {{
      background: linear-gradient(90deg, #fef08a 0%, #facc15 40%, #ef4444 75%, #c084fc 100%);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      filter: drop-shadow(0 0 8px rgba(239, 68, 68, 0.85));
    }}

    body.hyper-turbo .range-sub {{
      color: #e9d5ff;
      -webkit-text-fill-color: #e9d5ff;
    }}

    body.hyper-turbo select,
    body.hyper-turbo button.control-btn,
    body.hyper-turbo a.control-btn {{
      background: linear-gradient(180deg, #2b0938 0%, #14041a 100%);
      border: 1.5px solid #a855f7;
      color: #fef08a;
      box-shadow: 0 0 8px rgba(168, 85, 247, 0.45);
    }}

    body.hyper-turbo button.control-btn:hover,
    body.hyper-turbo a.control-btn:hover {{
      background: linear-gradient(180deg, #991b1b 0%, #581c87 100%);
      border-color: #facc15;
      color: #ffffff;
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.8);
    }}

    body.hyper-turbo .btn-tab-active {{
      background: linear-gradient(135deg, #dc2626 0%, #7e22ce 100%) !important;
      border-color: #facc15 !important;
      color: #fef9c3 !important;
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.75);
    }}

    body.hyper-turbo .progress-bar-bg {{
      height: 6px;
      background: repeating-linear-gradient(-45deg, #27091f 0 6px, #120312 6px 12px);
    }}

    body.hyper-turbo .progress-bar-fill {{
      background: linear-gradient(90deg, #dc2626, #facc15, #a855f7, #ef4444);
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.9);
    }}

    body.hyper-turbo.hyper-tier-3 .progress-bar-fill,
    body.hyper-turbo.hyper-tier-4 .progress-bar-fill {{
      background: linear-gradient(90deg, #ef4444, #facc15, #4ade80, #38bdf8, #c026d3, #ef4444);
      box-shadow: 0 0 16px #fde047;
    }}

    body.hyper-turbo .q-number {{
      background: linear-gradient(90deg, #450a0a, #3b0764);
      border: 1px solid #facc15;
      color: #fde047;
    }}

    body.hyper-turbo .pos-tag {{
      background: #24082e;
      border: 1px solid #a855f7;
      color: #e9d5ff;
    }}

    body.hyper-turbo .badge-correct {{
      background: #142b16;
      border: 1px solid #facc15;
      color: #fde047;
    }}
    body.hyper-turbo .badge-wrong {{
      background: #3d0814;
      border: 1px solid #ef4444;
      color: #fca5a5;
    }}
    body.hyper-turbo .badge-accuracy {{
      background: #2e1065;
      border: 1px solid #c084fc;
      color: #fef08a;
    }}

    body.hyper-turbo .target-word {{
      display: inline-block;
      padding: 0.06em 0.32em;
      font-style: italic;
      background: linear-gradient(180deg, #fef9c3 0%, #facc15 42%, #ef4444 82%, #c026d3 100%);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      filter: drop-shadow(0 0 10px rgba(239, 68, 68, 0.95)) drop-shadow(0 2px 0 #000000);
    }}

    body.hyper-turbo .btn-audio,
    body.hyper-turbo .btn-audio-sm {{
      background: linear-gradient(180deg, #7f1d1d 0%, #3b0764 100%);
      border: 1.5px solid #facc15;
      color: #fef08a;
      box-shadow: 0 0 10px rgba(239, 68, 68, 0.6);
    }}
    body.hyper-turbo .btn-audio:hover,
    body.hyper-turbo .btn-audio-sm:hover {{
      background: linear-gradient(180deg, #b91c1c 0%, #6b21a8 100%);
      border-color: #fef08a;
      color: #ffffff;
      box-shadow: 0 0 14px rgba(250, 204, 21, 0.85);
    }}

    body.hyper-turbo .choice-btn {{
      background: linear-gradient(180deg, rgba(42, 12, 59, 0.92) 0%, rgba(20, 4, 28, 0.94) 52%, rgba(36, 5, 16, 0.94) 100%);
      border: 2px solid #a855f7;
      color: #fef08a;
      box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.25), 0 0 10px rgba(168, 85, 247, 0.45);
    }}

    body.hyper-turbo .choice-btn:hover:not(:disabled) {{
      background: linear-gradient(180deg, #991b1b 0%, #7f1d1d 45%, #4c0519 100%);
      border-color: #facc15;
      color: #ffffff;
      box-shadow:
        inset 0 1px 0 rgba(254, 240, 138, 0.5),
        0 0 18px rgba(250, 204, 21, 0.75),
        0 0 28px rgba(220, 38, 38, 0.85);
    }}

    body.hyper-turbo .choice-key {{
      background: linear-gradient(180deg, #fde047 0%, #dc2626 100%);
      color: #0a020d;
      border: 1px solid #fef08a;
      box-shadow: 0 0 8px rgba(250, 204, 21, 0.6);
    }}

    body.hyper-turbo .feedback-panel {{
      background: rgba(10, 3, 18, 0.9);
      border: 2px solid #9333ea;
      box-shadow: inset 0 0 16px rgba(147, 51, 234, 0.35);
    }}
    body.hyper-turbo .feedback-panel.is-correct {{
      background: linear-gradient(180deg, rgba(46, 36, 4, 0.92), rgba(14, 5, 22, 0.95));
      border-color: #facc15;
      box-shadow: 0 0 16px rgba(250, 204, 21, 0.55), inset 0 0 14px rgba(250, 204, 21, 0.2);
    }}
    body.hyper-turbo .feedback-panel.is-wrong {{
      background: linear-gradient(180deg, rgba(69, 10, 10, 0.94), rgba(16, 4, 20, 0.95));
      border-color: #ef4444;
      box-shadow: 0 0 16px rgba(239, 68, 68, 0.65), inset 0 0 14px rgba(239, 68, 68, 0.25);
    }}
    body.hyper-turbo .feedback-idle {{
      color: #facc15;
      font-weight: 700;
      text-shadow: 0 0 8px rgba(220, 38, 38, 0.8);
    }}
    body.hyper-turbo .result-status.correct {{
      color: #fde047;
      text-shadow: 0 0 10px rgba(250, 204, 21, 0.8);
    }}
    body.hyper-turbo .result-status.wrong {{
      color: #ff4d6d;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.85);
    }}
    body.hyper-turbo .example-en {{
      color: #fef9c3;
    }}
    body.hyper-turbo .example-ja {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .notes-text {{
      color: #fde68a;
      background: rgba(38, 12, 54, 0.7);
      border-color: #a855f7;
    }}
    body.hyper-turbo .btn-next {{
      background: linear-gradient(135deg, #dc2626 0%, #a855f7 100%);
      border: 1.5px solid #facc15;
      color: #fef9c3;
    }}
    body.hyper-turbo .result-score {{
      color: #facc15;
      text-shadow: 0 0 16px rgba(239, 68, 68, 0.9);
    }}
    body.hyper-turbo .result-sub {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .result-accuracy {{
      color: #fef08a;
      text-shadow: 0 0 8px rgba(250, 204, 21, 0.65);
    }}
    body.hyper-turbo .wordbook-title {{
      color: #fde047;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.9), 0 0 18px rgba(168, 85, 247, 0.65);
    }}
    body.hyper-turbo .search-box {{
      background: rgba(13, 2, 23, 0.92);
      border: 1.5px solid #a855f7;
      color: #fef9c3;
      box-shadow: inset 0 0 10px rgba(168, 85, 247, 0.28);
    }}
    body.hyper-turbo .search-box::placeholder {{
      color: #c084fc;
    }}
    body.hyper-turbo .search-box:focus {{
      border-color: #facc15;
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.65), inset 0 0 10px rgba(220, 38, 38, 0.25);
    }}
    body.hyper-turbo #wordListContainer {{
      scrollbar-color: #a855f7 #12041c;
    }}
    body.hyper-turbo .word-card {{
      background: linear-gradient(135deg, rgba(26, 6, 38, 0.94) 0%, rgba(16, 4, 24, 0.96) 65%, rgba(44, 7, 18, 0.92) 100%);
      border: 1.5px solid #9333ea;
      box-shadow: 0 0 10px rgba(147, 51, 234, 0.32), inset 0 1px 0 rgba(250, 204, 21, 0.14);
      color: #fef9c3;
      transition: border-color 0.15s, box-shadow 0.15s;
    }}
    body.hyper-turbo .word-card:hover {{
      border-color: #facc15;
      box-shadow: 0 0 14px rgba(250, 204, 21, 0.55), 0 0 22px rgba(220, 38, 38, 0.45);
    }}
    body.hyper-turbo .word-no {{
      color: #fde047;
      background: linear-gradient(90deg, #450a0a, #3b0764);
      border: 1px solid rgba(250, 204, 21, 0.75);
      padding: 0.08rem 0.42rem;
      border-radius: 4px;
      text-shadow: 0 0 6px rgba(250, 204, 21, 0.6);
    }}
    body.hyper-turbo .word-en {{
      color: #fef9c3;
      font-style: italic;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.9), 0 1px 0 #000000;
      letter-spacing: 0.01em;
    }}
    body.hyper-turbo .word-pos {{
      background: #2b0938;
      border: 1px solid #a855f7;
      color: #e9d5ff;
    }}
    body.hyper-turbo .word-meaning {{
      color: #facc15;
      text-shadow: 0 0 8px rgba(220, 38, 38, 0.65);
    }}
    body.hyper-turbo .word-ex-en {{
      color: #fef9c3;
    }}
    body.hyper-turbo .word-ex-ja {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .word-notes {{
      color: #fde68a;
      background: rgba(45, 10, 58, 0.72);
      border: 1px dashed #a855f7;
    }}
    body.hyper-turbo .modal-title {{
      color: #fde047;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.85);
    }}
    body.hyper-turbo .modal-sub {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .grid-num-btn {{
      background: #1a0628;
      border-color: #7e22ce;
      color: #fef08a;
    }}
    body.hyper-turbo .grid-num-btn:hover {{
      background: #4c0519;
      border-color: #facc15;
      color: #ffffff;
      box-shadow: 0 0 10px rgba(250, 204, 21, 0.65);
    }}
    body.hyper-turbo .grid-num-btn.answered-correct {{
      background: #142b16;
      color: #fde047;
      border-color: #facc15;
      box-shadow: 0 0 8px rgba(250, 204, 21, 0.45);
    }}
    body.hyper-turbo .grid-num-btn.answered-wrong {{
      background: #450a0a;
      color: #fca5a5;
      border-color: #ef4444;
      box-shadow: 0 0 8px rgba(239, 68, 68, 0.5);
    }}
    body.hyper-turbo .grid-num-btn.current {{
      outline: 2px solid #facc15;
      border-color: #fef08a;
      box-shadow: 0 0 12px rgba(250, 204, 21, 0.8);
    }}
    body.hyper-turbo .home-hero {{
      border-bottom-color: #7e22ce;
    }}
    body.hyper-turbo .home-title {{
      color: #fde047;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.9), 0 0 18px rgba(168, 85, 247, 0.65);
    }}
    body.hyper-turbo .home-sub {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .home-mode-switch {{
      background: #12041c;
      border-color: #9333ea;
    }}
    body.hyper-turbo .home-mode-btn {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .home-mode-btn.active {{
      background: linear-gradient(135deg, #dc2626 0%, #7e22ce 100%);
      border: 1px solid #facc15;
      color: #fef9c3;
      box-shadow: 0 0 10px rgba(250, 204, 21, 0.65);
    }}
    body.hyper-turbo .unit-card {{
      background: linear-gradient(135deg, rgba(26, 6, 38, 0.94) 0%, rgba(16, 4, 24, 0.96) 65%, rgba(44, 7, 18, 0.92) 100%);
      border: 1.5px solid #9333ea;
      box-shadow: 0 0 12px rgba(147, 51, 234, 0.35), inset 0 1px 0 rgba(250, 204, 21, 0.15);
    }}
    body.hyper-turbo .unit-card:hover,
    body.hyper-turbo .unit-card.is-active {{
      border-color: #facc15;
      box-shadow: 0 0 16px rgba(250, 204, 21, 0.65), 0 0 26px rgba(220, 38, 38, 0.48);
    }}
    body.hyper-turbo .unit-badge {{
      color: #fde047;
      background: linear-gradient(90deg, #450a0a, #3b0764);
      border: 1px solid rgba(250, 204, 21, 0.75);
    }}
    body.hyper-turbo .unit-record {{
      color: #fde68a;
      background: rgba(45, 10, 58, 0.85);
      border-color: #a855f7;
    }}
    body.hyper-turbo .unit-title {{
      color: #fef9c3;
      font-style: italic;
      text-shadow: 0 0 10px rgba(239, 68, 68, 0.9), 0 1px 0 #000000;
    }}
    body.hyper-turbo .unit-subtitle {{
      color: #facc15;
    }}
    body.hyper-turbo .unit-preview {{
      color: #e9d5ff;
    }}
    body.hyper-turbo .btn-unit-start {{
      background: linear-gradient(135deg, #dc2626 0%, #9333ea 100%);
      border: 1.5px solid #facc15;
      color: #fef9c3;
      box-shadow: 0 0 12px rgba(239, 68, 68, 0.65);
    }}
    body.hyper-turbo .btn-unit-start:hover {{
      background: linear-gradient(135deg, #ef4444 0%, #a855f7 100%);
      box-shadow: 0 0 18px rgba(250, 204, 21, 0.85);
    }}
    body.hyper-turbo .btn-unit-list {{
      background: linear-gradient(180deg, #2b0938 0%, #14041a 100%);
      border: 1.5px solid #a855f7;
      color: #fef08a;
    }}
    body.hyper-turbo .btn-unit-list:hover {{
      background: linear-gradient(180deg, #991b1b 0%, #581c87 100%);
      border-color: #facc15;
      color: #ffffff;
    }}
    body.hyper-turbo .unit-card.is-coming-soon {{
      background: rgba(16, 4, 24, 0.72);
      border: 1.5px dashed #7e22ce;
      box-shadow: none;
      opacity: 0.85;
    }}
    body.hyper-turbo .unit-card.is-coming-soon:hover {{
      border-color: #7e22ce;
      box-shadow: none;
    }}
    body.hyper-turbo .unit-badge.coming-soon {{
      color: #e9d5ff;
      background: rgba(45, 10, 58, 0.9);
      border: 1px solid #a855f7;
    }}
    body.hyper-turbo .unit-card.is-coming-soon .unit-title {{
      color: #e9d5ff;
      text-shadow: none;
    }}
    body.hyper-turbo .unit-card.is-coming-soon .unit-subtitle {{
      color: #c084fc;
    }}
    body.hyper-turbo .btn-unit-disabled {{
      background: rgba(30, 10, 44, 0.85);
      color: #c084fc;
      border: 1px dashed #7e22ce;
    }}
  </style>
</head>
<body>
  <div id="hyperFxLayer" aria-hidden="true">
    <div class="pachinko-rays" id="pachinkoRays"></div>
    <canvas id="hyperCanvas"></canvas>
    <div class="hyper-flash" id="hyperFlash"></div>
  </div>
  <div id="hyperFgLayer" aria-hidden="true">
    <div id="pachinkoFrame" class="pachinko-frame">
      <span class="patrol-lamp tl"></span>
      <span class="patrol-lamp tr"></span>
      <span class="patrol-lamp bl"></span>
      <span class="patrol-lamp br"></span>
    </div>
    <div id="pachinkoTickerTop" class="pachinko-ticker top"><div class="ticker-track" id="tickerTrackTop"></div></div>
    <div id="pachinkoTickerBottom" class="pachinko-ticker bottom"><div class="ticker-track" id="tickerTrackBottom"></div></div>
    <canvas id="hyperFgCanvas"></canvas>
    <div id="pachinkoStamps"></div>
    <div id="comboHud" class="combo-hud">
      <div class="combo-hud-num" id="comboHudNum">2</div>
      <div class="combo-hud-label" id="comboHudLabel">COMBO!!</div>
      <div class="combo-hud-sub" id="comboHudSub">RUSH</div>
    </div>
  </div>
  <div id="pachinkoOverlay" aria-hidden="true">
    <div class="pachinko-banner" id="pachinkoBanner">
      <div class="pachinko-tier" id="pachinkoTier"></div>
      <div class="pachinko-combo" id="pachinkoCombo"></div>
    </div>
  </div>

  <div class="container">
    <header>
      <div class="title-group" onclick="showHomeTab()" style="cursor: pointer;" title="ホームへ戻る">
        <h1>単語帳<span class="range-sub" id="headerRangeSub">ホーム</span></h1>
      </div>
      <div class="controls">
        <button class="control-btn btn-tab-active" id="btnHomeTab" onclick="showHomeTab()">ホーム</button>
        <button class="control-btn" id="btnQuizTab" onclick="showQuizTab()">クイズ</button>
        <button class="control-btn" id="btnWordbookTab" onclick="showWordbookTab()">単語帳一覧</button>
        <button class="control-btn" onclick="openJumpModal()">進捗一覧</button>
        <a class="control-btn sheet-link" href="https://docs.google.com/spreadsheets/d/1BaAIXt7jKJIoEdopA-uozzmqyQw_e2ePdSPwFk4MSac/edit?usp=sharing" target="_blank" rel="noopener">単語帳(スプレットシート)</a>
      </div>
    </header>

    <!-- ホーム画面（範囲選択） -->
    <div id="homeArea" class="home-view">
      <div class="home-card">
        <div class="home-hero">
          <div>
            <h2 class="home-title">出題範囲を選択</h2>
            <p class="home-sub">学習する範囲を選んでスタートしてください。</p>
          </div>
          <div class="home-mode-switch" role="group" aria-label="出題形式">
            <button type="button" class="home-mode-btn active" id="homeModeEnJa" onclick="setHomeMode('en_ja')">英 → 日</button>
            <button type="button" class="home-mode-btn" id="homeModeJaEn" onclick="setHomeMode('ja_en')">日 → 英</button>
          </div>
        </div>
        <div class="unit-grid" id="unitGrid"></div>
      </div>
    </div>

    <!-- クイズ画面エリア -->
    <div id="quizArea" style="display: none;">
      <div class="quiz-card" id="quizCard">
        <div class="card-sheen" id="cardSheen" aria-hidden="true"></div>
        <div class="progress-bar-bg">
          <div class="progress-bar-fill" id="progressBar"></div>
        </div>
        <div class="quiz-body">
          <div class="question-header">
            <div class="header-left">
              <span class="q-number" id="qNumberBadge" onclick="openJumpModal()" title="クリックして問題一覧を開く">Q1 / 100 [No. 501]</span>
              <select id="modeSelect" class="mode-select" onchange="changeMode()">
                <option value="en_ja">英 → 日</option>
                <option value="ja_en">日 → 英</option>
              </select>
              <span class="pos-tag" id="posTag">動詞</span>
            </div>
            <div class="header-right">
              <span class="stat-badge badge-correct" id="badgeCorrect">○ <span id="correctCount">0</span></span>
              <span class="stat-badge badge-wrong" id="badgeWrong">× <span id="wrongCount">0</span></span>
              <span class="stat-badge badge-accuracy" id="badgeAccuracy"><span id="accuracyText">0.0%</span></span>
              <label class="turbo-toggle" id="turboToggleWrap" title="オンにすると回答と同時に次の問題へ進みます">
                <span class="turbo-label" id="turboLabel">turbo</span>
                <input type="checkbox" id="turboToggle">
                <span class="toggle-slider"></span>
              </label>
            </div>
          </div>

          <div class="target-wrapper" id="targetWrapper">
            <div class="target-word" id="targetWord">aim</div>
            <button class="btn-audio" id="btnSpeakWord" title="単語の発音を聞く" onclick="speakTargetWord()">発音</button>
          </div>

          <div class="choices-grid" id="choicesGrid"></div>

          <div class="feedback-panel" id="feedbackPanel">
            <div class="feedback-idle" id="feedbackIdle">
              数字キー (1〜0) または選択肢をクリックして回答
            </div>
            <div class="feedback-answered" id="feedbackAnswered">
              <div class="feedback-header">
                <div id="resultStatus" class="result-status"></div>
                <button class="btn-next" id="btnNext" onclick="nextQuestion()">次の問題へ (Enter)</button>
              </div>
              <div class="explanation-body">
                <div class="example-en-row">
                  <span class="example-en" id="expEn"></span>
                  <button class="btn-audio-sm" id="btnSpeakSentence" title="例文の発音を聞く" onclick="speakSentence()">例文音声</button>
                </div>
                <div class="example-ja" id="expJa"></div>
                <div class="notes-text" id="expNotes"></div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <div class="quiz-card result-view" id="resultView">
        <h2>お疲れ様でした！クイズ終了</h2>
        <p class="result-sub" id="resultSubText">全100問の挑戦が完了しました。</p>
        <div class="result-score" id="finalScore">95 / 100</div>
        <p id="finalAccuracy" class="result-accuracy">正答率: 95.0%</p>
        <div class="result-actions">
          <button class="btn-next" style="padding: 0.7rem 1.4rem; font-size: 0.95rem;" onclick="retryWrongOnly()" id="btnRetryWrong">間違えた問題のみ復習</button>
          <button class="control-btn" style="padding: 0.7rem 1.4rem; font-size: 0.95rem;" onclick="resetQuiz()">もう一度最初から</button>
          <button class="control-btn" style="padding: 0.7rem 1.4rem; font-size: 0.95rem;" onclick="showHomeTab()">ホームへ戻る</button>
        </div>
      </div>
    </div>

    <!-- 素の単語帳一覧エリア -->
    <div id="wordbookArea" class="wordbook-view">
      <div class="wordbook-card">
        <div class="wordbook-top">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem; flex-wrap: wrap; gap: 0.5rem;">
            <h2 class="wordbook-title" id="wordbookTitle">単語帳一覧 (No.501 〜 600 全100語)</h2>
            <div style="display: flex; gap: 0.4rem; flex-wrap: wrap;">
              <a class="control-btn sheet-link" href="https://docs.google.com/spreadsheets/d/1BaAIXt7jKJIoEdopA-uozzmqyQw_e2ePdSPwFk4MSac/edit?usp=sharing" target="_blank" rel="noopener">単語帳(スプレットシート)</a>
              <a class="control-btn" id="btnDownloadCsv" href="TOEIC_Words_501-600_List.csv" download>CSV保存</a>
              <a class="control-btn" id="btnDownloadXlsx" href="TOEIC_Words_501-600_100Quiz.xlsx" download>Excel保存</a>
            </div>
          </div>
          <input type="text" id="searchInput" class="search-box" placeholder="単語・意味・例文を検索..." oninput="filterWordList()">
        </div>
        <div id="wordListContainer"></div>
      </div>
    </div>
  </div>

  <!-- 問題一覧ジャンプモーダル -->
  <div class="modal-overlay" id="jumpModal" onclick="closeJumpModal(event)">
    <div class="modal-content" onclick="event.stopPropagation()">
      <div style="display: flex; justify-content: space-between; align-items: center;">
        <h3 class="modal-title" id="jumpModalTitle">問題一覧 (No.501 〜 600)</h3>
        <button class="control-btn" onclick="document.getElementById('jumpModal').style.display='none'">閉じる</button>
      </div>
      <p class="modal-sub">番号をクリックするとその問題に直接ジャンプします。（出題順: 番号順）</p>
      <div class="modal-grid" id="jumpGrid"></div>
    </div>
  </div>

  <script>
    const WORD_UNITS = {word_units_json};
    const CHOICE_KEYS = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "0"];
    const ANALYTICS_ENDPOINT = {analytics_endpoint_json};

    let activeUnitId = "501-600";
    let currentMode = "en_ja";

    function getActiveUnit() {{
      return WORD_UNITS.find(u => u.id === activeUnitId && !u.comingSoon) || WORD_UNITS.find(u => !u.comingSoon);
    }}

    function getActiveWords() {{
      return getActiveUnit().words;
    }}
    let questionsList = [];
    let currentIndex = 0;
    let correctTotal = 0;
    let wrongTotal = 0;
    let wrongQuestions = [];
    let isAnswered = false;
    let answerHistory = {{}};
    let currentChoicesData = null;
    let fitRafId = null;
    let turboLevel = 0;
    let hyperCombo = 0;
    let currentHyperTier = 0;
    let longPressTimer = null;
    let chargeVisualTimer = null;
    let longPressTriggered = false;
    const CHARGE_VISUAL_DELAY_MS = 420;
    const LONG_PRESS_MS = 700;
    let lastFeedbackQuestion = null;
    let pachinkoTimer = null;
    let hyperCanvasActive = false;
    let hyperRafId = null;
    let hyperFlames = [];
    let hyperEmbers = [];
    let hyperBursts = [];
    let hyperBolts = [];
    let hyperCtx = null;
    let hyperFgCtx = null;
    let hyperRings = [];
    let hyperCoins = [];
    let hyperConfetti = [];
    let hyperFgBolts = [];
    let hyperW = 0;
    let hyperH = 0;
    let hyperLastTs = 0;
    let hyperTick = 0;

    let sessionAnswered = 0;
    let sessionCorrect = 0;
    let lastSentAnswered = 0;
    let lastSentCorrect = 0;

    function getDeviceId() {{
      const key = "wordbook_device_id";
      try {{
        let id = localStorage.getItem(key);
        if (!id) {{
          const arr = new Uint8Array(4);
          if (window.crypto && window.crypto.getRandomValues) {{
            window.crypto.getRandomValues(arr);
          }} else {{
            for (let i = 0; i < arr.length; i++) {{
              arr[i] = Math.floor(Math.random() * 256);
            }}
          }}
          const hex = Array.from(arr, b => b.toString(16).padStart(2, "0")).join("");
          id = `dev_${{hex}}`;
          localStorage.setItem(key, id);
        }}
        return id;
      }} catch (_) {{
        return "dev_anonymous";
      }}
    }}

    function incrementVisitCount() {{
      const key = "wordbook_visit_count";
      try {{
        const prev = parseInt(localStorage.getItem(key) || "0", 10);
        const next = (isNaN(prev) || prev < 0 ? 0 : prev) + 1;
        localStorage.setItem(key, String(next));
        return next;
      }} catch (_) {{
        return 1;
      }}
    }}

    function detectDeviceType() {{
      const ua = navigator.userAgent || "";
      if (/iPhone/i.test(ua)) return "iPhone";
      if (/iPad/i.test(ua) || (/Macintosh/i.test(ua) && navigator.maxTouchPoints > 1)) return "iPad";
      if (/Android/i.test(ua)) return "Android";
      if (/Windows/i.test(ua)) return "Windows";
      if (/Macintosh|Mac OS X/i.test(ua)) return "Mac";
      if (/Linux/i.test(ua)) return "Linux";
      return "Other";
    }}

    function detectBrowser() {{
      const ua = navigator.userAgent || "";
      if (/Line\\//i.test(ua)) return "LINE";
      if (/Instagram/i.test(ua)) return "Instagram";
      if (/Edg\\//i.test(ua)) return "Edge";
      if (/Chrome|CriOS/i.test(ua)) return "Chrome";
      if (/Safari/i.test(ua)) return "Safari";
      if (/Firefox|FxiOS/i.test(ua)) return "Firefox";
      return "Other";
    }}

    const DEVICE_ID = getDeviceId();
    const VISIT_COUNT = incrementVisitCount();
    const DEVICE_TYPE = detectDeviceType();
    const BROWSER_NAME = detectBrowser();

    function sendAnalyticsEvent(eventName, extra = {{}}, useBeacon = false) {{
      if (!ANALYTICS_ENDPOINT || location.hostname === "localhost" || location.hostname === "127.0.0.1" || location.protocol === "file:") return;
      try {{
        const payload = JSON.stringify({{
          event: eventName,
          deviceId: DEVICE_ID,
          visitCount: VISIT_COUNT,
          deviceType: DEVICE_TYPE,
          browser: BROWSER_NAME,
          screen: `${{window.screen.width}}x${{window.screen.height}}`,
          mode: `${{activeUnitId}}:${{currentMode}}`,
          answered: extra.answered || 0,
          correct: extra.correct || 0,
          referrer: document.referrer || "direct"
        }});

        if (useBeacon && navigator.sendBeacon) {{
          const blob = new Blob([payload], {{ type: "text/plain;charset=utf-8" }});
          if (navigator.sendBeacon(ANALYTICS_ENDPOINT, blob)) return;
        }}

        fetch(ANALYTICS_ENDPOINT, {{
          method: "POST",
          mode: "no-cors",
          headers: {{ "Content-Type": "text/plain;charset=utf-8" }},
          body: payload,
          keepalive: true
        }}).catch(() => {{}});
      }} catch (_) {{}}
    }}

    function flushSessionProgress(eventName = "session_summary", useBeacon = true) {{
      const deltaAnswered = sessionAnswered - lastSentAnswered;
      const deltaCorrect = sessionCorrect - lastSentCorrect;
      if (deltaAnswered <= 0) return;
      lastSentAnswered = sessionAnswered;
      lastSentCorrect = sessionCorrect;
      sendAnalyticsEvent(eventName, {{ answered: deltaAnswered, correct: deltaCorrect }}, useBeacon);
    }}

    function fitButtonText(btn, textEl) {{
      if (!btn || !textEl || btn.clientHeight === 0 || btn.clientWidth === 0) return;

      textEl.style.fontSize = "";
      textEl.style.lineHeight = "";
      textEl.style.overflowWrap = "break-word";

      let size = parseFloat(window.getComputedStyle(btn).fontSize) || 18;
      const minSize = 11;

      while (
        (btn.scrollHeight > btn.clientHeight + 1 ||
         btn.scrollWidth > btn.clientWidth + 1 ||
         textEl.scrollWidth > textEl.clientWidth + 1) &&
        size > minSize
      ) {{
        size -= 1;
        textEl.style.fontSize = `${{size}}px`;
        if (size <= 14) {{
          textEl.style.lineHeight = "1.15";
        }}
      }}

      if (btn.scrollWidth > btn.clientWidth + 1 || textEl.scrollWidth > textEl.clientWidth + 1) {{
        textEl.style.overflowWrap = "anywhere";
        while (
          (btn.scrollHeight > btn.clientHeight + 1 ||
           btn.scrollWidth > btn.clientWidth + 1 ||
           textEl.scrollWidth > textEl.clientWidth + 1) &&
          size > minSize
        ) {{
          size -= 1;
          textEl.style.fontSize = `${{size}}px`;
          if (size <= 14) {{
            textEl.style.lineHeight = "1.15";
          }}
        }}
      }}
    }}

    function fitTargetWord() {{
      const wrapper = document.getElementById("targetWrapper");
      const targetEl = document.getElementById("targetWord");
      const audioBtn = document.getElementById("btnSpeakWord");
      if (!wrapper || !targetEl || wrapper.clientWidth === 0) return;

      targetEl.style.fontSize = "";
      let size = parseFloat(window.getComputedStyle(targetEl).fontSize) || 28;
      const minSize = 16;

      const isColliding = () => {{
        if (wrapper.scrollWidth > wrapper.clientWidth + 1 || targetEl.scrollWidth > targetEl.clientWidth + 1) {{
          return true;
        }}
        if (audioBtn && audioBtn.style.display !== "none") {{
          const tRect = targetEl.getBoundingClientRect();
          const aRect = audioBtn.getBoundingClientRect();
          if (aRect.width > 0 && tRect.right > aRect.left - 4) {{
            return true;
          }}
        }}
        return false;
      }};

      while (isColliding() && size > minSize) {{
        size -= 1;
        targetEl.style.fontSize = `${{size}}px`;
      }}
    }}

    function fitAllTexts() {{
      if (fitRafId !== null) {{
        cancelAnimationFrame(fitRafId);
      }}
      fitRafId = requestAnimationFrame(() => {{
        fitRafId = null;
        fitTargetWord();
        document.querySelectorAll(".choice-btn").forEach((btn) => {{
          const textEl = btn.querySelector(".choice-text");
          fitButtonText(btn, textEl);
        }});
      }});
    }}

    function shuffleArray(arr) {{
      const copy = [...arr];
      for (let i = copy.length - 1; i > 0; i--) {{
        const j = Math.floor(Math.random() * (i + 1));
        [copy[i], copy[j]] = [copy[j], copy[i]];
      }}
      return copy;
    }}

    function generateDynamicChoices(targetItem, mode) {{
      const isEnJa = (mode === "en_ja");
      const correctAnswer = isEnJa ? targetItem.meaning : targetItem.word;

      const others = getActiveWords().filter(w => w.no !== targetItem.no);
      const shuffledOthers = shuffleArray(others);

      const dummyAnswers = [];
      for (const item of shuffledOthers) {{
        if (!isEnJa && item.meaning === targetItem.meaning) continue;
        const ans = isEnJa ? item.meaning : item.word;
        if (ans !== correctAnswer && !dummyAnswers.includes(ans)) {{
          dummyAnswers.push(ans);
        }}
        if (dummyAnswers.length === 9) break;
      }}

      const choices = shuffleArray([correctAnswer, ...dummyAnswers]);

      const correctLetter = CHOICE_KEYS[choices.indexOf(correctAnswer)];

      return {{
        choices: choices,
        correctLetter: correctLetter
      }};
    }}

    function init() {{
      questionsList = [...getActiveWords()];
      currentIndex = 0;
      correctTotal = 0;
      wrongTotal = 0;
      wrongQuestions = [];
      isAnswered = false;
      hyperCombo = 0;
      updateHyperTierClasses(0);
      answerHistory = {{}};
      syncUnitChrome();

      document.getElementById("correctCount").textContent = "0";
      document.getElementById("wrongCount").textContent = "0";
      document.getElementById("accuracyText").textContent = "0.0%";

      document.getElementById("quizCard").style.display = "flex";
      document.getElementById("resultView").style.display = "none";

      renderQuestion();
    }}

    function getComboTier(combo) {{
      if (combo >= 15) return 4;
      if (combo >= 8) return 3;
      if (combo >= 4) return 2;
      if (combo >= 2) return 1;
      return 0;
    }}

    function resetComboVisuals() {{
      const hud = document.getElementById("comboHud");
      if (hud) hud.classList.remove("visible", "slam");
      const stamps = document.getElementById("pachinkoStamps");
      if (stamps) stamps.innerHTML = "";
    }}

    function updateHyperTierClasses(tier) {{
      currentHyperTier = tier;
      document.body.classList.remove("hyper-tier-1", "hyper-tier-2", "hyper-tier-3", "hyper-tier-4");
      if (turboLevel === 2 && tier >= 1) {{
        document.body.classList.add(`hyper-tier-${{tier}}`);
      }} else {{
        resetComboVisuals();
      }}
    }}

    function resizeHyperCanvas() {{
      const canvas = document.getElementById("hyperCanvas");
      const fgCanvas = document.getElementById("hyperFgCanvas");
      if (!canvas && !fgCanvas) return;
      const dpr = Math.min(window.devicePixelRatio || 1, 1.5);
      hyperW = window.innerWidth;
      hyperH = window.innerHeight;
      if (canvas) {{
        canvas.width = Math.max(1, Math.floor(hyperW * dpr));
        canvas.height = Math.max(1, Math.floor(hyperH * dpr));
        hyperCtx = canvas.getContext("2d");
        if (hyperCtx) hyperCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
      }}
      if (fgCanvas) {{
        fgCanvas.width = Math.max(1, Math.floor(hyperW * dpr));
        fgCanvas.height = Math.max(1, Math.floor(hyperH * dpr));
        hyperFgCtx = fgCanvas.getContext("2d");
        if (hyperFgCtx) hyperFgCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
      }}
    }}

    function spawnFlameParticle(tier) {{
      if (hyperFlames.length > 160) return;
      const intensity = 1 + tier * 0.28;
      const fromSide = Math.random() < 0.18;
      let x, y, vx, vy;
      if (fromSide) {{
        const left = Math.random() < 0.5;
        x = left ? (Math.random() * 48) : (hyperW - Math.random() * 48);
        y = hyperH * (0.55 + Math.random() * 0.45);
        vx = (left ? 1 : -1) * (0.2 + Math.random() * 0.7);
        vy = -(1.4 + Math.random() * 2.2) * intensity;
      }} else {{
        x = Math.random() * hyperW;
        y = hyperH + 14;
        vx = (Math.random() - 0.5) * 0.9;
        vy = -(1.8 + Math.random() * 2.8) * intensity;
      }}
      hyperFlames.push({{
        x, y, vx, vy,
        r: (24 + Math.random() * 44) * (1 + tier * 0.14),
        life: 0,
        maxLife: (0.7 + Math.random() * 0.75) * (1 + tier * 0.15),
        wobble: Math.random() * Math.PI * 2,
        freq: 3 + Math.random() * 3.5,
        purpleTint: Math.random() < (0.22 + tier * 0.05)
      }});
    }}

    function spawnEmberParticle(tier) {{
      if (hyperEmbers.length > 90) return;
      const palette = tier >= 3
        ? ["#fef08a", "#facc15", "#f97316", "#ec4899", "#38bdf8"]
        : ["#fef08a", "#facc15", "#fb923c", "#ef4444", "#c084fc"];
      hyperEmbers.push({{
        x: Math.random() * hyperW,
        y: hyperH + 6,
        vx: (Math.random() - 0.5) * 1.4,
        vy: -(2.0 + Math.random() * 3.4) * (1 + tier * 0.2),
        size: 1.5 + Math.random() * 2.8,
        life: 0,
        maxLife: 1.2 + Math.random() * 1.5,
        phase: Math.random() * Math.PI * 2,
        color: palette[Math.floor(Math.random() * palette.length)]
      }});
    }}

    function spawnLightningBolt(color, branches = 1) {{
      if (!hyperW || !hyperH) return;
      const startX = Math.random() < 0.5
        ? hyperW * (0.02 + Math.random() * 0.18)
        : hyperW * (0.8 + Math.random() * 0.18);
      const endX = startX + (Math.random() - 0.5) * 140;
      const endY = hyperH * (0.48 + Math.random() * 0.44);
      const buildSegment = (x0, y0, x1, y1, disp, depth) => {{
        if (depth === 0) return [[x0, y0], [x1, y1]];
        const mx = (x0 + x1) * 0.5 + (Math.random() - 0.5) * disp;
        const my = (y0 + y1) * 0.5 + (Math.random() - 0.5) * (disp * 0.35);
        const left = buildSegment(x0, y0, mx, my, disp * 0.55, depth - 1);
        const right = buildSegment(mx, my, x1, y1, disp * 0.55, depth - 1);
        return left.concat(right.slice(1));
      }};
      const pts = buildSegment(startX, -10, endX, endY, 90, 4);
      hyperBolts.push({{ pts, color, life: 0, maxLife: 0.24 }});
      for (let b = 0; b < branches; b++) {{
        const pick = pts[Math.floor(pts.length * (0.25 + Math.random() * 0.45))];
        if (pick) {{
          const bx = pick[0] + (Math.random() - 0.5) * 110;
          const by = pick[1] + 70 + Math.random() * 130;
          hyperBolts.push({{
            pts: buildSegment(pick[0], pick[1], bx, by, 45, 3),
            color,
            life: 0,
            maxLife: 0.2
          }});
        }}
      }}
    }}

    function spawnHyperBurst(isCorrect, tier) {{
      if (!hyperCanvasActive || !hyperW || !hyperH) return;
      const cx = hyperW * 0.5;
      const cy = hyperH * 0.42;
      if (isCorrect) {{
        const counts = [18, 30, 48, 75, 100];
        const count = counts[Math.min(tier, 4)];
        const colors = tier >= 3
          ? ["#fef08a", "#facc15", "#ef4444", "#c026d3", "#38bdf8", "#4ade80"]
          : (tier >= 1 ? ["#fef08a", "#facc15", "#ef4444", "#a855f7"] : ["#fef08a", "#facc15", "#fb923c"]);
        for (let i = 0; i < count && hyperBursts.length < 240; i++) {{
          const ang = Math.random() * Math.PI * 2;
          const spd = 2.6 + Math.random() * (6.2 + tier * 1.4);
          hyperBursts.push({{
            x: cx + (Math.random() - 0.5) * 120,
            y: cy + (Math.random() - 0.5) * 80,
            vx: Math.cos(ang) * spd,
            vy: Math.sin(ang) * spd - 1.5,
            size: 2 + Math.random() * (2.5 + tier * 0.4),
            life: 0,
            maxLife: 0.45 + Math.random() * 0.4,
            color: colors[Math.floor(Math.random() * colors.length)]
          }});
        }}
        if (tier >= 1) {{
          const boltCount = tier >= 3 ? 3 : (tier === 2 ? 2 : 1);
          const boltColor = tier >= 3 ? "#38bdf8" : (tier === 2 ? "#facc15" : "#c084fc");
          for (let i = 0; i < boltCount; i++) {{
            spawnLightningBolt(boltColor, tier >= 2 ? 2 : 1);
          }}
        }}
      }} else {{
        for (let i = 0; i < 16 && hyperBursts.length < 240; i++) {{
          const ang = Math.random() * Math.PI * 2;
          const spd = 2 + Math.random() * 4.5;
          hyperBursts.push({{
            x: cx,
            y: cy,
            vx: Math.cos(ang) * spd,
            vy: Math.sin(ang) * spd,
            size: 2 + Math.random() * 2.5,
            life: 0,
            maxLife: 0.38 + Math.random() * 0.25,
            color: i % 2 === 0 ? "#ef4444" : "#9333ea"
          }});
        }}
      }}
    }}

    function drawFlameColor(p) {{
      const t = p.life / p.maxLife;
      const alpha = Math.max(0, (1 - t) * 0.52);
      const grad = hyperCtx.createRadialGradient(p.x, p.y, 0, p.x, p.y, p.r * (1 - t * 0.35));
      if (t < 0.25) {{
        grad.addColorStop(0, `rgba(254, 249, 195, ${{alpha}})`);
        grad.addColorStop(0.45, `rgba(250, 204, 21, ${{alpha * 0.85}})`);
        grad.addColorStop(1, "rgba(220, 38, 38, 0)");
      }} else if (t < 0.65) {{
        grad.addColorStop(0, `rgba(251, 146, 60, ${{alpha}})`);
        grad.addColorStop(0.5, `rgba(220, 38, 38, ${{alpha * 0.85}})`);
        grad.addColorStop(1, "rgba(126, 34, 206, 0)");
      }} else {{
        const c = p.purpleTint ? "168, 85, 247" : "185, 28, 28";
        grad.addColorStop(0, `rgba(${{c}}, ${{alpha * 0.8}})`);
        grad.addColorStop(1, "rgba(15, 3, 24, 0)");
      }}
      return grad;
    }}

    function spawnShockwaveRing(tier, delayScale = 1) {{
      if (!hyperCanvasActive || !hyperW || !hyperH || hyperRings.length >= 12) return;
      const palette = ["#fef08a", "#facc15", "#ec4899", "#38bdf8", "#4ade80"];
      const color = tier >= 3 ? palette[Math.floor(Math.random() * palette.length)] : (tier >= 2 ? "#facc15" : "#fb923c");
      hyperRings.push({{
        x: hyperW * 0.5,
        y: hyperH * 0.44,
        r: 22 * delayScale,
        maxR: Math.max(hyperW, hyperH) * (0.48 + tier * 0.12),
        life: 0,
        maxLife: 0.42 + tier * 0.06,
        color,
        width: 4 + tier * 1.4
      }});
    }}

    function spawnGoldCoins(count, tier) {{
      if (!hyperCanvasActive || !hyperW || !hyperH) return;
      for (let i = 0; i < count && hyperCoins.length < 70; i++) {{
        const fromLeft = (i % 2 === 0);
        const startX = fromLeft ? (Math.random() * Math.min(120, hyperW * 0.2)) : (hyperW - Math.random() * Math.min(120, hyperW * 0.2));
        const vxDir = fromLeft ? 1 : -1;
        hyperCoins.push({{
          x: startX,
          y: hyperH * (0.75 + Math.random() * 0.22),
          vx: vxDir * (1.8 + Math.random() * (4.4 + tier * 0.7)),
          vy: -(8.5 + Math.random() * (6.2 + tier * 1.1)),
          r: 8 + Math.random() * 6,
          spin: Math.random() * Math.PI * 2,
          spinSpeed: (Math.random() < 0.5 ? 1 : -1) * (8 + Math.random() * 10),
          life: 0,
          maxLife: 1.3 + Math.random() * 0.7
        }});
      }}
    }}

    function spawnConfetti(count, tier) {{
      if (!hyperCanvasActive || !hyperW || !hyperH) return;
      const palette = tier >= 3
        ? ["#facc15", "#ef4444", "#ec4899", "#38bdf8", "#4ade80", "#ffffff"]
        : ["#facc15", "#fb923c", "#ef4444", "#c084fc", "#fef08a"];
      for (let i = 0; i < count && hyperConfetti.length < 110; i++) {{
        const fromSide = Math.random() < 0.4;
        let x, y, vx, vy;
        if (fromSide) {{
          const left = Math.random() < 0.5;
          x = left ? -10 : hyperW + 10;
          y = hyperH * (0.1 + Math.random() * 0.55);
          vx = (left ? 1 : -1) * (3 + Math.random() * 6);
          vy = -(1 + Math.random() * 4);
        }} else {{
          x = Math.random() * hyperW;
          y = -12;
          vx = (Math.random() - 0.5) * 4.5;
          vy = 2.5 + Math.random() * 4.2;
        }}
        hyperConfetti.push({{
          x, y, vx, vy,
          w: 7 + Math.random() * 7,
          h: 4 + Math.random() * 5,
          rot: Math.random() * Math.PI * 2,
          rotSpeed: (Math.random() - 0.5) * 14,
          flip: Math.random() * Math.PI * 2,
          life: 0,
          maxLife: 1.4 + Math.random() * 0.9,
          color: palette[Math.floor(Math.random() * palette.length)]
        }});
      }}
    }}

    function spawnFgLightning(color, branches = 2) {{
      if (!hyperW || !hyperH || hyperFgBolts.length >= 12) return;
      const side = Math.random() < 0.5;
      const startX = side ? hyperW * (0.01 + Math.random() * 0.14) : hyperW * (0.85 + Math.random() * 0.14);
      const endX = startX + (side ? 1 : -1) * (30 + Math.random() * 90);
      const endY = hyperH * (0.45 + Math.random() * 0.48);
      const seg = (x0, y0, x1, y1, disp, depth) => {{
        if (depth === 0) return [[x0, y0], [x1, y1]];
        const mx = (x0 + x1) * 0.5 + (Math.random() - 0.5) * disp;
        const my = (y0 + y1) * 0.5 + (Math.random() - 0.5) * (disp * 0.35);
        return seg(x0, y0, mx, my, disp * 0.55, depth - 1).concat(seg(mx, my, x1, y1, disp * 0.55, depth - 1).slice(1));
      }};
      const pts = seg(startX, 0, endX, endY, 75, 4);
      hyperFgBolts.push({{ pts, color, life: 0, maxLife: 0.24 }});
      for (let b = 0; b < branches; b++) {{
        const pick = pts[Math.floor(pts.length * (0.25 + Math.random() * 0.5))];
        if (pick) {{
          hyperFgBolts.push({{
            pts: seg(pick[0], pick[1], pick[0] + (Math.random() - 0.5) * 90, pick[1] + 60 + Math.random() * 110, 40, 3),
            color,
            life: 0,
            maxLife: 0.2
          }});
        }}
      }}
    }}

    function drawSpeedlines(tier) {{
      if (!hyperFgCtx || tier < 2 || !hyperW || !hyperH) return;
      const cx = hyperW * 0.5;
      const cy = hyperH * 0.5;
      const maxDist = Math.hypot(cx, cy);
      const innerClear = maxDist * (tier >= 4 ? 0.58 : (tier === 3 ? 0.63 : 0.68));
      const count = tier >= 4 ? 46 : (tier === 3 ? 34 : 24);
      const colors = tier >= 3
        ? ["rgba(254, 240, 138, 0.55)", "rgba(239, 68, 68, 0.45)", "rgba(56, 189, 248, 0.45)", "rgba(192, 38, 211, 0.45)"]
        : ["rgba(250, 204, 21, 0.42)", "rgba(239, 68, 68, 0.34)"];
      hyperFgCtx.save();
      for (let i = 0; i < count; i++) {{
        const ang = (i / count) * Math.PI * 2 + hyperTick * (tier >= 3 ? 1.4 : 0.75) + Math.sin(hyperTick * 9 + i) * 0.04;
        const pulse = 0.55 + 0.45 * Math.sin(hyperTick * 16 + i * 1.7);
        const startR = innerClear + pulse * (maxDist * 0.08);
        const x0 = cx + Math.cos(ang) * startR;
        const y0 = cy + Math.sin(ang) * startR;
        const x1 = cx + Math.cos(ang) * maxDist;
        const y1 = cy + Math.sin(ang) * maxDist;
        hyperFgCtx.strokeStyle = colors[i % colors.length];
        hyperFgCtx.lineWidth = (1.5 + pulse * (tier >= 3 ? 3.2 : 2.1));
        hyperFgCtx.beginPath();
        hyperFgCtx.moveTo(x0, y0);
        hyperFgCtx.lineTo(x1, y1);
        hyperFgCtx.stroke();
      }}
      hyperFgCtx.restore();
    }}

    function stepHyperCanvas(ts) {{
      if (!hyperCanvasActive || !hyperCtx) return;
      const dt = Math.min(0.05, hyperLastTs ? (ts - hyperLastTs) / 1000 : 0.016);
      hyperLastTs = ts;
      hyperTick += dt;

      hyperCtx.clearRect(0, 0, hyperW, hyperH);
      if (hyperFgCtx) hyperFgCtx.clearRect(0, 0, hyperW, hyperH);

      const tier = currentHyperTier;
      const spawnFlames = 3 + tier * 3;
      for (let i = 0; i < spawnFlames; i++) spawnFlameParticle(tier);
      if (Math.random() < 0.45 + tier * 0.18) spawnEmberParticle(tier);
      if (Math.random() < (0.014 + tier * 0.02)) {{
        spawnLightningBolt(tier >= 3 ? "#facc15" : "#a855f7", tier >= 2 ? 2 : 1);
      }}
      if (document.body.classList.contains("in-quiz-view") && tier >= 2) {{
        if (Math.random() < (tier >= 4 ? 0.1 : (tier === 3 ? 0.055 : 0.025))) {{
          spawnFgLightning(tier >= 3 ? "#fef08a" : "#facc15", tier >= 3 ? 2 : 1);
        }}
        if (tier >= 3 && Math.random() < (tier === 4 ? 0.35 : 0.18)) {{
          spawnConfetti(1, tier);
        }}
        if (tier >= 3 && Math.random() < (tier === 4 ? 0.16 : 0.08)) {{
          spawnGoldCoins(1, tier);
        }}
      }}

      hyperCtx.save();
      hyperCtx.globalCompositeOperation = "lighter";

      for (let i = hyperFlames.length - 1; i >= 0; i--) {{
        const p = hyperFlames[i];
        p.life += dt;
        if (p.life >= p.maxLife) {{
          hyperFlames.splice(i, 1);
          continue;
        }}
        p.x += (p.vx + Math.sin(hyperTick * p.freq + p.wobble) * 1.1) * (dt * 60);
        p.y += p.vy * (dt * 60);
        const radius = p.r * (1 - (p.life / p.maxLife) * 0.35);
        hyperCtx.fillStyle = drawFlameColor(p);
        hyperCtx.beginPath();
        hyperCtx.arc(p.x, p.y, Math.max(2, radius), 0, Math.PI * 2);
        hyperCtx.fill();
      }}

      for (let i = hyperEmbers.length - 1; i >= 0; i--) {{
        const e = hyperEmbers[i];
        e.life += dt;
        if (e.life >= e.maxLife || e.y < -10) {{
          hyperEmbers.splice(i, 1);
          continue;
        }}
        e.x += (e.vx + Math.sin(hyperTick * 5 + e.phase) * 0.7) * (dt * 60);
        e.y += e.vy * (dt * 60);
        const alpha = Math.max(0, (1 - e.life / e.maxLife) * (0.55 + 0.45 * Math.sin(hyperTick * 18 + e.phase)));
        hyperCtx.globalAlpha = alpha;
        hyperCtx.fillStyle = e.color;
        hyperCtx.beginPath();
        hyperCtx.arc(e.x, e.y, e.size, 0, Math.PI * 2);
        hyperCtx.fill();
      }}

      for (let i = hyperBursts.length - 1; i >= 0; i--) {{
        const b = hyperBursts[i];
        b.life += dt;
        if (b.life >= b.maxLife) {{
          hyperBursts.splice(i, 1);
          continue;
        }}
        b.x += b.vx * (dt * 60);
        b.y += b.vy * (dt * 60);
        b.vy += 0.14 * (dt * 60);
        b.vx *= 0.985;
        const alpha = Math.max(0, 1 - b.life / b.maxLife);
        hyperCtx.globalAlpha = alpha;
        hyperCtx.fillStyle = b.color;
        hyperCtx.beginPath();
        hyperCtx.arc(b.x, b.y, b.size, 0, Math.PI * 2);
        hyperCtx.fill();
      }}

      for (let i = hyperBolts.length - 1; i >= 0; i--) {{
        const bolt = hyperBolts[i];
        bolt.life += dt;
        if (bolt.life >= bolt.maxLife) {{
          hyperBolts.splice(i, 1);
          continue;
        }}
        const alpha = Math.max(0, 1 - bolt.life / bolt.maxLife);
        hyperCtx.globalAlpha = alpha;
        hyperCtx.shadowColor = bolt.color;
        hyperCtx.shadowBlur = 16;
        hyperCtx.strokeStyle = bolt.color;
        hyperCtx.lineWidth = 4.5;
        hyperCtx.beginPath();
        bolt.pts.forEach((pt, idx) => {{
          if (idx === 0) hyperCtx.moveTo(pt[0], pt[1]);
          else hyperCtx.lineTo(pt[0], pt[1]);
        }});
        hyperCtx.stroke();

        hyperCtx.shadowBlur = 0;
        hyperCtx.strokeStyle = "#fef9c3";
        hyperCtx.lineWidth = 1.6;
        hyperCtx.stroke();
      }}

      hyperCtx.restore();

      if (hyperFgCtx && document.body.classList.contains("in-quiz-view")) {{
        drawSpeedlines(tier);

        for (let i = hyperRings.length - 1; i >= 0; i--) {{
          const rg = hyperRings[i];
          rg.life += dt;
          if (rg.life >= rg.maxLife) {{
            hyperRings.splice(i, 1);
            continue;
          }}
          const t = rg.life / rg.maxLife;
          const r = rg.r + (rg.maxR - rg.r) * (1 - Math.pow(1 - t, 2));
          hyperFgCtx.save();
          hyperFgCtx.globalAlpha = Math.max(0, (1 - t) * 0.85);
          hyperFgCtx.strokeStyle = rg.color;
          hyperFgCtx.shadowColor = rg.color;
          hyperFgCtx.shadowBlur = 14;
          hyperFgCtx.lineWidth = Math.max(1.5, rg.width * (1 - t * 0.7));
          hyperFgCtx.beginPath();
          hyperFgCtx.arc(rg.x, rg.y, r, 0, Math.PI * 2);
          hyperFgCtx.stroke();
          hyperFgCtx.restore();
        }}

        for (let i = hyperConfetti.length - 1; i >= 0; i--) {{
          const c = hyperConfetti[i];
          c.life += dt;
          if (c.life >= c.maxLife || c.y > hyperH + 24) {{
            hyperConfetti.splice(i, 1);
            continue;
          }}
          c.x += (c.vx + Math.sin(hyperTick * 6 + c.flip) * 0.9) * (dt * 60);
          c.y += c.vy * (dt * 60);
          c.vy += 0.08 * (dt * 60);
          c.rot += c.rotSpeed * dt;
          const scaleY = Math.cos(hyperTick * 9 + c.flip);
          hyperFgCtx.save();
          hyperFgCtx.globalAlpha = Math.max(0, 1 - Math.pow(c.life / c.maxLife, 2));
          hyperFgCtx.translate(c.x, c.y);
          hyperFgCtx.rotate(c.rot);
          hyperFgCtx.scale(1, Math.abs(scaleY) < 0.2 ? 0.2 : scaleY);
          hyperFgCtx.fillStyle = c.color;
          hyperFgCtx.fillRect(-c.w * 0.5, -c.h * 0.5, c.w, c.h);
          hyperFgCtx.restore();
        }}

        for (let i = hyperCoins.length - 1; i >= 0; i--) {{
          const cn = hyperCoins[i];
          cn.life += dt;
          if (cn.life >= cn.maxLife || cn.y > hyperH + 36) {{
            hyperCoins.splice(i, 1);
            continue;
          }}
          cn.x += cn.vx * (dt * 60);
          cn.y += cn.vy * (dt * 60);
          cn.vy += 0.34 * (dt * 60);
          cn.spin += cn.spinSpeed * dt;
          const squish = Math.max(0.22, Math.abs(Math.cos(cn.spin)));
          hyperFgCtx.save();
          hyperFgCtx.globalAlpha = Math.max(0, 1 - Math.pow(cn.life / cn.maxLife, 3));
          hyperFgCtx.translate(cn.x, cn.y);
          hyperFgCtx.scale(squish, 1);
          hyperFgCtx.fillStyle = "#facc15";
          hyperFgCtx.strokeStyle = "#fef9c3";
          hyperFgCtx.lineWidth = 1.8;
          hyperFgCtx.beginPath();
          hyperFgCtx.arc(0, 0, cn.r, 0, Math.PI * 2);
          hyperFgCtx.fill();
          hyperFgCtx.stroke();
          if (squish > 0.5) {{
            hyperFgCtx.fillStyle = "#92400e";
            hyperFgCtx.font = `900 ${{Math.round(cn.r * 1.15)}}px sans-serif`;
            hyperFgCtx.textAlign = "center";
            hyperFgCtx.textBaseline = "middle";
            hyperFgCtx.fillText("7", 0, 1);
          }}
          hyperFgCtx.restore();
        }}

        for (let i = hyperFgBolts.length - 1; i >= 0; i--) {{
          const fb = hyperFgBolts[i];
          fb.life += dt;
          if (fb.life >= fb.maxLife) {{
            hyperFgBolts.splice(i, 1);
            continue;
          }}
          hyperFgCtx.save();
          hyperFgCtx.globalAlpha = Math.max(0, 1 - fb.life / fb.maxLife);
          hyperFgCtx.shadowColor = fb.color;
          hyperFgCtx.shadowBlur = 18;
          hyperFgCtx.strokeStyle = fb.color;
          hyperFgCtx.lineWidth = 4;
          hyperFgCtx.beginPath();
          fb.pts.forEach((pt, idx) => {{
            if (idx === 0) hyperFgCtx.moveTo(pt[0], pt[1]);
            else hyperFgCtx.lineTo(pt[0], pt[1]);
          }});
          hyperFgCtx.stroke();
          hyperFgCtx.shadowBlur = 0;
          hyperFgCtx.strokeStyle = "#ffffff";
          hyperFgCtx.lineWidth = 1.5;
          hyperFgCtx.stroke();
          hyperFgCtx.restore();
        }}
      }}

      hyperRafId = requestAnimationFrame(stepHyperCanvas);
    }}

    function startHyperCanvas() {{
      if (hyperCanvasActive) return;
      hyperCanvasActive = true;
      resizeHyperCanvas();
      for (let i = 0; i < 24; i++) {{
        spawnFlameParticle(currentHyperTier);
      }}
      hyperLastTs = 0;
      hyperRafId = requestAnimationFrame(stepHyperCanvas);
    }}

    function stopHyperCanvas() {{
      hyperCanvasActive = false;
      if (hyperRafId !== null) {{
        cancelAnimationFrame(hyperRafId);
        hyperRafId = null;
      }}
      hyperFlames = [];
      hyperEmbers = [];
      hyperBursts = [];
      hyperBolts = [];
      hyperRings = [];
      hyperCoins = [];
      hyperConfetti = [];
      hyperFgBolts = [];
      if (hyperCtx && hyperW && hyperH) {{
        hyperCtx.clearRect(0, 0, hyperW, hyperH);
      }}
      if (hyperFgCtx && hyperW && hyperH) {{
        hyperFgCtx.clearRect(0, 0, hyperW, hyperH);
      }}
    }}

    function triggerCounterFx(isCorrect) {{
      const badge = document.getElementById(isCorrect ? "badgeCorrect" : "badgeWrong");
      const accBadge = document.getElementById("badgeAccuracy");
      if (badge) {{
        const popClass = isCorrect ? "counter-pop-ok" : "counter-pop-ng";
        badge.classList.remove("counter-pop-ok", "counter-pop-ng", "counter-ring");
        void badge.offsetWidth;
        badge.classList.add(popClass, "counter-ring");

        const floatEl = document.createElement("span");
        floatEl.className = isCorrect ? "counter-float ok" : "counter-float ng";
        floatEl.textContent = "+1";
        badge.appendChild(floatEl);
        setTimeout(() => floatEl.remove(), 650);
      }}
      if (accBadge) {{
        accBadge.classList.remove("counter-glint");
        void accBadge.offsetWidth;
        accBadge.classList.add("counter-glint");
      }}
    }}

    function updateComboHud(combo, tier) {{
      const hud = document.getElementById("comboHud");
      const numEl = document.getElementById("comboHudNum");
      const labelEl = document.getElementById("comboHudLabel");
      const subEl = document.getElementById("comboHudSub");
      const topTrack = document.getElementById("tickerTrackTop");
      const botTrack = document.getElementById("tickerTrackBottom");

      if (turboLevel !== 2 || combo < 2) {{
        if (hud) hud.classList.remove("visible", "slam");
        return;
      }}
      const subLabels = ["HIT", "COMBO RUSH", "FEVER!!", "SUPER FEVER!!", "MAX 確変!!"];
      if (numEl) numEl.textContent = String(combo);
      if (labelEl) labelEl.textContent = combo >= 8 ? "CHAIN!!" : "COMBO!!";
      if (subEl) subEl.textContent = subLabels[Math.min(tier, 4)];
      if (hud) {{
        hud.classList.add("visible");
        hud.classList.remove("slam");
        void hud.offsetWidth;
        hud.classList.add("slam");
      }}

      const tickerMsgs = [
        "",
        `COMBO RUSH // ${{combo}} COMBO // HYPER TURBO // 連続正解ボーナス // `,
        `FEVER ZONE // 激アツ ${{combo}} COMBO!! // GOLD FEVER // 大当り継続中 // `,
        `SUPER FEVER // 超激アツ ${{combo}} COMBO // 777 RUSH // 虹色ゾーン突入 // `,
        `確変 MAX FEVER // ${{combo}} COMBO OVERDRIVE // 777 無双状態 // 最高到達点 // `
      ];
      const msg = (tickerMsgs[Math.min(tier, 4)] || "").repeat(4);
      if (topTrack) topTrack.textContent = msg;
      if (botTrack) botTrack.textContent = msg;
    }}

    function spawnSideStamps(combo, tier) {{
      const wrap = document.getElementById("pachinkoStamps");
      if (!wrap || tier < 1) return;
      const pools = [
        [],
        ["NICE!", "RUSH!", "連チャン!", "GOOD!"],
        ["FEVER!", "激アツ!", "大当り!", "継続!", `${{combo}}連!`],
        ["SUPER FEVER!", "超激アツ!", "777!", "確変!", "無双!", `${{combo}}連!!`],
        ["神連チャン!", "MAX OVERDRIVE!", "777 FEVER!", "確変継続!", "虹ゾーン!", `${{combo}}連突破!!`]
      ];
      const styles = ["gold", "crimson", "purple", "rainbow"];
      const count = tier >= 3 ? 3 : (tier === 2 ? 2 : 1);
      const list = pools[Math.min(tier, 4)];

      for (let i = 0; i < count; i++) {{
        if (wrap.children.length > 14) wrap.firstElementChild.remove();
        const el = document.createElement("div");
        const styleClass = tier >= 3 ? styles[Math.floor(Math.random() * 4)] : styles[Math.floor(Math.random() * 3)];
        el.className = `pachinko-stamp ${{styleClass}}`;
        el.textContent = list[Math.floor(Math.random() * list.length)];

        const onLeft = (i % 2 === 0);
        const horiz = (2 + Math.random() * 7).toFixed(1);
        const topPct = (18 + Math.random() * 48).toFixed(1);
        const rot = ((onLeft ? -1 : 1) * (4 + Math.random() * 10)).toFixed(1);
        if (onLeft) el.style.left = `${{horiz}}%`;
        else el.style.right = `${{horiz}}%`;
        el.style.top = `${{topPct}}%`;
        el.style.setProperty("--stamp-rot", `${{rot}}deg`);

        wrap.appendChild(el);
        setTimeout(() => el.remove(), 720);
      }}
    }}

    function triggerPachinkoEffect(isCorrect, combo) {{
      if (turboLevel !== 2) return;
      const tier = isCorrect ? getComboTier(combo) : 0;
      updateHyperTierClasses(tier);
      spawnHyperBurst(isCorrect, tier);

      const flashEl = document.getElementById("hyperFlash");
      if (flashEl) {{
        flashEl.classList.remove("flash-ok", "flash-rainbow", "flash-ng");
        void flashEl.offsetWidth;
        if (!isCorrect) flashEl.classList.add("flash-ng");
        else flashEl.classList.add(tier >= 3 ? "flash-rainbow" : "flash-ok");
      }}

      const banner = document.getElementById("pachinkoBanner");
      const tierEl = document.getElementById("pachinkoTier");
      const comboEl = document.getElementById("pachinkoCombo");

      if (isCorrect) {{
        updateComboHud(combo, tier);
        spawnShockwaveRing(tier, 1);
        if (tier >= 3) spawnShockwaveRing(tier, 1.8);
        if (tier >= 1) {{
          const confettiCounts = [0, 14, 26, 42, 60];
          spawnConfetti(confettiCounts[Math.min(tier, 4)], tier);
          spawnSideStamps(combo, tier);
        }}
        if (tier >= 2) {{
          const coinCounts = [0, 0, 12, 22, 34];
          spawnGoldCoins(coinCounts[Math.min(tier, 4)], tier);
          const fgBoltCounts = [0, 0, 1, 2, 4];
          const fgBoltColor = tier >= 3 ? "#fef08a" : "#facc15";
          for (let i = 0; i < fgBoltCounts[Math.min(tier, 4)]; i++) {{
            spawnFgLightning(fgBoltColor, tier >= 3 ? 2 : 1);
          }}
          const container = document.querySelector(".container");
          if (container) {{
            container.classList.remove("hyper-screen-kick");
            void container.offsetWidth;
            container.classList.add("hyper-screen-kick");
            setTimeout(() => container.classList.remove("hyper-screen-kick"), 240);
          }}
        }}

        const isMilestone = (combo === 4 || combo === 8 || combo === 15 || (combo >= 20 && combo % 5 === 0));
        if (banner && tierEl && comboEl) {{
          const labels = ["HIT!", "COMBO RUSH!!", "FEVER!!", "SUPER FEVER!!", "確変 MAX FEVER!!"];
          tierEl.textContent = labels[tier];
          comboEl.textContent = combo >= 2 ? `${{combo}} COMBO!!` : "";
          banner.classList.remove("show", "milestone", "tier-0", "tier-1", "tier-2", "tier-3", "tier-4");
          void banner.offsetWidth;
          banner.classList.add("show", `tier-${{tier}}`);
          if (isMilestone) banner.classList.add("milestone");
          if (pachinkoTimer !== null) clearTimeout(pachinkoTimer);
          pachinkoTimer = setTimeout(() => banner.classList.remove("show", "milestone"), isMilestone ? 1020 : 740);
        }}
        if (tier >= 1) {{
          const sheen = document.getElementById("cardSheen");
          if (sheen) {{
            sheen.classList.remove("sweep");
            void sheen.offsetWidth;
            sheen.classList.add("sweep");
          }}
          const card = document.getElementById("quizCard");
          if (card) {{
            const pCls = tier >= 2 ? "hyper-punch-big" : "hyper-punch";
            card.classList.remove("hyper-punch", "hyper-punch-big");
            void card.offsetWidth;
            card.classList.add(pCls);
            setTimeout(() => card.classList.remove(pCls), 250);
          }}
        }}
      }} else {{
        resetComboVisuals();
        if (banner) banner.classList.remove("show", "milestone");
        const card = document.getElementById("quizCard");
        if (card) {{
          card.classList.remove("hyper-shake");
          void card.offsetWidth;
          card.classList.add("hyper-shake");
          setTimeout(() => card.classList.remove("hyper-shake"), 240);
        }}
      }}
    }}

    function applyTurboState(level, persist = true) {{
      const nextLevel = (level === 2) ? 2 : (level === 1 ? 1 : 0);
      turboLevel = nextLevel;

      const cb = document.getElementById("turboToggle");
      const wrap = document.getElementById("turboToggleWrap");
      const label = document.getElementById("turboLabel");

      if (cb) cb.checked = (nextLevel >= 1);
      if (wrap) {{
        wrap.classList.toggle("active", nextLevel >= 1);
        wrap.classList.toggle("hyper", nextLevel === 2);
        wrap.classList.remove("charging");
      }}
      if (label) {{
        label.textContent = (nextLevel === 2) ? "HYPER TURBO" : "turbo";
      }}
      document.body.classList.toggle("hyper-turbo", nextLevel === 2);

      if (nextLevel === 2) {{
        const curTier = getComboTier(hyperCombo);
        updateHyperTierClasses(curTier);
        updateComboHud(hyperCombo, curTier);
        startHyperCanvas();
      }} else {{
        updateHyperTierClasses(0);
        resetComboVisuals();
        stopHyperCanvas();
        const banner = document.getElementById("pachinkoBanner");
        if (banner) banner.classList.remove("show", "milestone");
      }}

      if (persist) {{
        try {{
          localStorage.setItem("wordbook_turbo_mode", String(nextLevel));
        }} catch (_) {{}}
      }}

      if (nextLevel >= 1 && isAnswered && lastFeedbackQuestion) {{
        const q = lastFeedbackQuestion;
        const promptText = currentMode === "en_ja" ? q.word : q.meaning;
        const answerText = currentMode === "en_ja" ? q.meaning : q.word;
        const statusEl = document.getElementById("resultStatus");
        const wasCorrect = answerHistory[q.no] === "correct";
        statusEl.className = wasCorrect ? "result-status correct" : "result-status wrong";
        statusEl.textContent = wasCorrect
          ? `正解 [No.${{q.no}}] ${{promptText}} → ${{answerText}}`
          : `不正解 [No.${{q.no}}] ${{promptText}} → 正解: ${{answerText}}`;
        document.getElementById("btnNext").style.display = "none";

        if (currentIndex + 1 < questionsList.length) {{
          currentIndex++;
          renderQuestion({{ keepFeedback: true }});
        }} else {{
          showResult();
        }}
      }} else {{
        fitAllTexts();
      }}
    }}

    function loadTurboMode() {{
      let saved = 0;
      try {{
        const raw = localStorage.getItem("wordbook_turbo_mode");
        if (raw === "2") saved = 2;
        else if (raw === "1") saved = 1;
      }} catch (_) {{
        saved = 0;
      }}
      applyTurboState(saved, false);
    }}

    function setupTurboControls() {{
      const wrap = document.getElementById("turboToggleWrap");
      const cb = document.getElementById("turboToggle");
      if (!wrap || !cb) return;

      const cancelLongPress = () => {{
        if (chargeVisualTimer !== null) {{
          clearTimeout(chargeVisualTimer);
          chargeVisualTimer = null;
        }}
        if (longPressTimer !== null) {{
          clearTimeout(longPressTimer);
          longPressTimer = null;
        }}
        wrap.classList.remove("charging");
      }};

      wrap.addEventListener("pointerdown", (e) => {{
        if (e.button === 2) return;
        cancelLongPress();
        longPressTriggered = false;
        chargeVisualTimer = setTimeout(() => {{
          chargeVisualTimer = null;
          wrap.classList.add("charging");
        }}, CHARGE_VISUAL_DELAY_MS);
        longPressTimer = setTimeout(() => {{
          longPressTimer = null;
          longPressTriggered = true;
          wrap.classList.remove("charging");
          applyTurboState(turboLevel === 2 ? 1 : 2, true);
        }}, LONG_PRESS_MS);
      }});

      wrap.addEventListener("pointerup", () => {{
        cancelLongPress();
      }});

      wrap.addEventListener("pointerleave", () => {{
        cancelLongPress();
        longPressTriggered = false;
      }});

      wrap.addEventListener("pointercancel", () => {{
        cancelLongPress();
        longPressTriggered = false;
      }});

      wrap.addEventListener("contextmenu", (e) => {{
        e.preventDefault();
      }});

      wrap.addEventListener("click", (e) => {{
        e.preventDefault();
        if (cb) cb.blur();
        if (longPressTriggered) {{
          longPressTriggered = false;
          return;
        }}
        applyTurboState(turboLevel === 0 ? 1 : 0, true);
      }});

      cb.addEventListener("keydown", (e) => {{
        if (e.key === "Enter" || e.key === " ") {{
          e.preventDefault();
          applyTurboState(turboLevel === 0 ? 1 : 0, true);
        }}
      }});
    }}

    function setHomeMode(mode) {{
      currentMode = (mode === "ja_en") ? "ja_en" : "en_ja";
      const modeSelect = document.getElementById("modeSelect");
      if (modeSelect) modeSelect.value = currentMode;
      const btnEnJa = document.getElementById("homeModeEnJa");
      const btnJaEn = document.getElementById("homeModeJaEn");
      if (btnEnJa) btnEnJa.classList.toggle("active", currentMode === "en_ja");
      if (btnJaEn) btnJaEn.classList.toggle("active", currentMode === "ja_en");
    }}

    function changeMode() {{
      const modeSelect = document.getElementById("modeSelect");
      setHomeMode(modeSelect.value);
      modeSelect.blur();
      init();
    }}

    function resetQuiz() {{
      init();
    }}

    function renderQuestion(options = {{}}) {{
      const keepFeedback = Boolean(options && options.keepFeedback);
      isAnswered = false;
      const q = questionsList[currentIndex];

      document.getElementById("qNumberBadge").textContent = `Q${{currentIndex + 1}} / ${{questionsList.length}} [No. ${{q.no}}]`;
      document.getElementById("posTag").textContent = q.pos;

      const pct = (currentIndex / questionsList.length) * 100;
      document.getElementById("progressBar").style.width = `${{Math.max(pct, 1)}}%`;

      const target = currentMode === "en_ja" ? q.word : q.meaning;
      document.getElementById("targetWord").textContent = target;

      const audioBtn = document.getElementById("btnSpeakWord");
      audioBtn.style.display = (currentMode === "en_ja") ? "inline-flex" : "none";

      currentChoicesData = generateDynamicChoices(q, currentMode);

      const grid = document.getElementById("choicesGrid");
      grid.innerHTML = "";

      currentChoicesData.choices.forEach((choice, idx) => {{
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "choice-btn";

        const keySpan = document.createElement("span");
        keySpan.className = "choice-key";
        keySpan.textContent = CHOICE_KEYS[idx];

        const textSpan = document.createElement("span");
        textSpan.className = "choice-text";
        textSpan.textContent = choice;

        btn.appendChild(keySpan);
        btn.appendChild(textSpan);
        btn.addEventListener("click", () => handleAnswer(CHOICE_KEYS[idx], btn, q));
        grid.appendChild(btn);
      }});

      if (!keepFeedback) {{
        lastFeedbackQuestion = null;
        const feedbackPanel = document.getElementById("feedbackPanel");
        feedbackPanel.classList.remove("is-correct", "is-wrong");
        document.getElementById("feedbackIdle").style.display = "flex";
        document.getElementById("feedbackAnswered").style.display = "none";
      }}

      fitAllTexts();
    }}

    function handleAnswer(selectedKey, clickedBtn, q) {{
      if (isAnswered) return;
      isAnswered = true;
      lastFeedbackQuestion = q;

      if (document.activeElement && document.activeElement !== document.body) {{
        document.activeElement.blur();
      }}

      const isCorrect = (selectedKey === currentChoicesData.correctLetter);
      answerHistory[q.no] = isCorrect ? 'correct' : 'wrong';

      const feedbackPanel = document.getElementById("feedbackPanel");
      const statusEl = document.getElementById("resultStatus");
      const nextBtn = document.getElementById("btnNext");
      feedbackPanel.classList.remove("is-correct", "is-wrong");

      if (isCorrect) {{
        correctTotal++;
        sessionAnswered++;
        sessionCorrect++;
        document.getElementById("correctCount").textContent = correctTotal;
        feedbackPanel.classList.add("is-correct");
        statusEl.className = "result-status correct";
      }} else {{
        wrongTotal++;
        sessionAnswered++;
        document.getElementById("wrongCount").textContent = wrongTotal;
        wrongQuestions.push(q);
        feedbackPanel.classList.add("is-wrong");
        statusEl.className = "result-status wrong";
      }}

      const answeredCount = correctTotal + wrongTotal;
      const acc = answeredCount > 0 ? ((correctTotal / answeredCount) * 100).toFixed(1) : "0.0";
      document.getElementById("accuracyText").textContent = `${{acc}}%`;

      document.getElementById("expEn").textContent = q.example_en;
      document.getElementById("expJa").textContent = q.example_ja;
      document.getElementById("expNotes").textContent = q.notes;

      document.getElementById("feedbackIdle").style.display = "none";
      document.getElementById("feedbackAnswered").style.display = "flex";

      if (turboLevel >= 1) {{
        if (turboLevel === 2) {{
          hyperCombo = isCorrect ? (hyperCombo + 1) : 0;
          triggerCounterFx(isCorrect);
          triggerPachinkoEffect(isCorrect, hyperCombo);
        }} else {{
          hyperCombo = 0;
        }}
        const promptText = currentMode === "en_ja" ? q.word : q.meaning;
        const answerText = currentMode === "en_ja" ? q.meaning : q.word;
        const comboSuffix = (turboLevel === 2 && isCorrect && hyperCombo >= 2) ? `  [${{hyperCombo}} COMBO]` : "";
        statusEl.textContent = isCorrect
          ? `正解 [No.${{q.no}}] ${{promptText}} → ${{answerText}}${{comboSuffix}}`
          : `不正解 [No.${{q.no}}] ${{promptText}} → 正解: ${{answerText}}`;
        nextBtn.style.display = "none";

        if (currentIndex + 1 < questionsList.length) {{
          currentIndex++;
          renderQuestion({{ keepFeedback: true }});
        }} else {{
          showResult();
        }}
        return;
      }}

      const allBtns = document.querySelectorAll(".choice-btn");
      allBtns.forEach((btn, idx) => {{
        btn.disabled = true;
        if (CHOICE_KEYS[idx] === currentChoicesData.correctLetter) {{
          btn.classList.add("correct");
        }} else if (btn !== clickedBtn) {{
          btn.classList.add("dimmed");
        }}
      }});

      if (!isCorrect) {{
        clickedBtn.classList.add("wrong");
      }}

      const correctAns = currentMode === "en_ja" ? q.meaning : q.word;
      statusEl.textContent = isCorrect
        ? "正解"
        : `不正解 — 正解: [${{currentChoicesData.correctLetter}}] ${{correctAns}}`;
      nextBtn.style.display = "inline-flex";
    }}

    function nextQuestion() {{
      currentIndex++;
      if (currentIndex < questionsList.length) {{
        renderQuestion();
      }} else {{
        showResult();
      }}
    }}

    function loadBestScores() {{
      try {{
        const raw = localStorage.getItem("wordbook_best_scores");
        const parsed = raw ? JSON.parse(raw) : {{}};
        return (parsed && typeof parsed === "object") ? parsed : {{}};
      }} catch (_) {{
        return {{}};
      }}
    }}

    function saveBestScore(unitId, correct, total) {{
      if (!total) return;
      try {{
        const scores = loadBestScores();
        const pct = Math.round((correct / total) * 1000) / 10;
        const prev = scores[unitId];
        if (!prev || pct > prev.pct || (pct === prev.pct && correct > prev.correct)) {{
          scores[unitId] = {{ correct, total, pct }};
          localStorage.setItem("wordbook_best_scores", JSON.stringify(scores));
        }}
      }} catch (_) {{}}
      renderHomeUnits();
    }}

    function renderHomeUnits() {{
      const grid = document.getElementById("unitGrid");
      if (!grid) return;
      const bestScores = loadBestScores();
      grid.innerHTML = "";

      WORD_UNITS.forEach((unit) => {{
        const card = document.createElement("div");
        card.className = "unit-card" + (unit.comingSoon ? " is-coming-soon" : (unit.id === activeUnitId ? " is-active" : ""));

        const top = document.createElement("div");
        top.className = "unit-card-top";

        const badge = document.createElement("span");
        badge.className = "unit-badge" + (unit.comingSoon ? " coming-soon" : "");
        badge.textContent = unit.comingSoon ? "Coming Soon" : `${{unit.count}}語`;
        top.appendChild(badge);

        if (!unit.comingSoon && bestScores[unit.id]) {{
          const best = bestScores[unit.id];
          const rec = document.createElement("span");
          rec.className = "unit-record";
          rec.textContent = `最高 ${{best.correct}}/${{best.total}} (${{best.pct.toFixed(1)}}%)`;
          top.appendChild(rec);
        }}

        const body = document.createElement("div");
        const title = document.createElement("div");
        title.className = "unit-title";
        title.textContent = unit.title;

        const sub = document.createElement("div");
        sub.className = "unit-subtitle";
        sub.textContent = unit.subtitle;

        const preview = document.createElement("div");
        preview.className = "unit-preview";
        preview.textContent = unit.preview;

        body.appendChild(title);
        body.appendChild(sub);
        body.appendChild(preview);

        const actions = document.createElement("div");
        actions.className = "unit-actions";

        if (unit.comingSoon) {{
          const disabledBtn = document.createElement("button");
          disabledBtn.type = "button";
          disabledBtn.className = "btn-unit-disabled";
          disabledBtn.disabled = true;
          disabledBtn.textContent = "Coming Soon";
          actions.appendChild(disabledBtn);
        }} else {{
          const startBtn = document.createElement("button");
          startBtn.type = "button";
          startBtn.className = "btn-unit-start";
          startBtn.textContent = "クイズを始める";
          startBtn.addEventListener("click", () => startUnit(unit.id, "quiz"));

          const listBtn = document.createElement("button");
          listBtn.type = "button";
          listBtn.className = "btn-unit-list";
          listBtn.textContent = "単語帳を見る";
          listBtn.addEventListener("click", () => startUnit(unit.id, "wordbook"));

          actions.appendChild(startBtn);
          actions.appendChild(listBtn);
        }}

        card.appendChild(top);
        card.appendChild(body);
        card.appendChild(actions);
        grid.appendChild(card);
      }});
    }}

    function syncUnitChrome() {{
      const unit = getActiveUnit();
      const wbTitle = document.getElementById("wordbookTitle");
      if (wbTitle) wbTitle.textContent = `単語帳一覧 (${{unit.title}} 全${{unit.count}}語)`;

      const modalTitle = document.getElementById("jumpModalTitle");
      if (modalTitle) modalTitle.textContent = `問題一覧 (${{unit.title}})`;

      const resSub = document.getElementById("resultSubText");
      if (resSub) resSub.textContent = `${{unit.title}} 全${{unit.count}}問の挑戦が完了しました。`;

      const csvLink = document.getElementById("btnDownloadCsv");
      if (csvLink) csvLink.setAttribute("href", unit.csvFile);

      const xlsxLink = document.getElementById("btnDownloadXlsx");
      if (xlsxLink) {{
        if (unit.xlsxFile) {{
          xlsxLink.style.display = "inline-flex";
          xlsxLink.setAttribute("href", unit.xlsxFile);
        }} else {{
          xlsxLink.style.display = "none";
        }}
      }}
    }}

    function selectUnit(unitId, options = {{ reset: true }}) {{
      const target = WORD_UNITS.find(u => u.id === unitId && !u.comingSoon);
      if (!target) return;
      const changed = (activeUnitId !== target.id);
      activeUnitId = target.id;
      try {{
        localStorage.setItem("wordbook_last_unit", activeUnitId);
      }} catch (_) {{}}
      if (changed) {{
        const searchEl = document.getElementById("searchInput");
        if (searchEl) searchEl.value = "";
      }}
      syncUnitChrome();
      renderHomeUnits();
      if (options.reset !== false) {{
        init();
      }}
    }}

    function startUnit(unitId, targetView = "quiz") {{
      const target = WORD_UNITS.find(u => u.id === unitId && !u.comingSoon);
      if (!target) return;
      selectUnit(unitId, {{ reset: true }});
      if (targetView === "wordbook") {{
        showWordbookTab();
      }} else {{
        showQuizTab();
      }}
    }}

    function showResult() {{
      flushSessionProgress("quiz_complete", false);
      document.getElementById("quizCard").style.display = "none";
      const resView = document.getElementById("resultView");
      resView.style.display = "flex";

      const unit = getActiveUnit();
      const resSub = document.getElementById("resultSubText");
      if (resSub) resSub.textContent = `${{unit.title}} 全${{questionsList.length}}問の挑戦が完了しました。`;

      if (questionsList.length === getActiveWords().length) {{
        saveBestScore(unit.id, correctTotal, questionsList.length);
      }}

      document.getElementById("progressBar").style.width = "100%";
      document.getElementById("finalScore").textContent = `${{correctTotal}} / ${{questionsList.length}}`;
      const acc = ((correctTotal / questionsList.length) * 100).toFixed(1);
      document.getElementById("finalAccuracy").textContent = `正答率: ${{acc}}%`;

      const btnRetry = document.getElementById("btnRetryWrong");
      if (wrongQuestions.length === 0) {{
        btnRetry.style.display = "none";
      }} else {{
        btnRetry.style.display = "inline-flex";
        btnRetry.textContent = `間違えた${{wrongQuestions.length}}問のみ復習`;
      }}
    }}

    function retryWrongOnly() {{
      if (wrongQuestions.length === 0) return;
      questionsList = [...wrongQuestions];
      currentIndex = 0;
      correctTotal = 0;
      wrongTotal = 0;
      wrongQuestions = [];
      isAnswered = false;
      hyperCombo = 0;
      updateHyperTierClasses(0);

      document.getElementById("correctCount").textContent = "0";
      document.getElementById("wrongCount").textContent = "0";
      document.getElementById("accuracyText").textContent = "0.0%";

      document.getElementById("quizCard").style.display = "flex";
      document.getElementById("resultView").style.display = "none";

      renderQuestion();
    }}

    function openJumpModal() {{
      const grid = document.getElementById("jumpGrid");
      grid.innerHTML = "";
      questionsList.forEach((q, idx) => {{
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "grid-num-btn";
        btn.textContent = q.no;
        if (idx === currentIndex) btn.classList.add("current");
        if (answerHistory[q.no] === 'correct') btn.classList.add("answered-correct");
        if (answerHistory[q.no] === 'wrong') btn.classList.add("answered-wrong");
        btn.onclick = () => {{
          currentIndex = idx;
          document.getElementById("jumpModal").style.display = "none";
          showQuizTab();
          document.getElementById("quizCard").style.display = "flex";
          document.getElementById("resultView").style.display = "none";
          renderQuestion();
        }};
        grid.appendChild(btn);
      }});
      document.getElementById("jumpModal").style.display = "flex";
    }}

    function closeJumpModal(e) {{
      if (e.target.id === 'jumpModal') {{
        document.getElementById("jumpModal").style.display = "none";
      }}
    }}

    /* タブ切り替え */
    function showHomeTab() {{
      document.body.classList.remove("in-quiz-view");
      document.getElementById("homeArea").style.display = "flex";
      document.getElementById("quizArea").style.display = "none";
      document.getElementById("wordbookArea").style.display = "none";
      document.getElementById("btnHomeTab").classList.add("btn-tab-active");
      document.getElementById("btnQuizTab").classList.remove("btn-tab-active");
      document.getElementById("btnWordbookTab").classList.remove("btn-tab-active");
      document.getElementById("headerRangeSub").textContent = "ホーム";
      document.title = "単語帳 10択クイズ";
      renderHomeUnits();
    }}

    function showQuizTab() {{
      const unit = getActiveUnit();
      document.body.classList.add("in-quiz-view");
      document.getElementById("homeArea").style.display = "none";
      document.getElementById("quizArea").style.display = "flex";
      document.getElementById("wordbookArea").style.display = "none";
      document.getElementById("btnHomeTab").classList.remove("btn-tab-active");
      document.getElementById("btnQuizTab").classList.add("btn-tab-active");
      document.getElementById("btnWordbookTab").classList.remove("btn-tab-active");
      document.getElementById("headerRangeSub").textContent = unit.shortLabel;
      document.title = `単語帳 10択クイズ (${{unit.shortLabel}})`;
      fitAllTexts();
    }}

    function showWordbookTab() {{
      const unit = getActiveUnit();
      document.body.classList.remove("in-quiz-view");
      document.getElementById("homeArea").style.display = "none";
      document.getElementById("quizArea").style.display = "none";
      document.getElementById("wordbookArea").style.display = "flex";
      document.getElementById("btnHomeTab").classList.remove("btn-tab-active");
      document.getElementById("btnQuizTab").classList.remove("btn-tab-active");
      document.getElementById("btnWordbookTab").classList.add("btn-tab-active");
      document.getElementById("headerRangeSub").textContent = unit.shortLabel;
      document.title = `単語帳一覧 (${{unit.shortLabel}})`;
      syncUnitChrome();
      filterWordList();
    }}

    function renderWordbookList(words) {{
      const container = document.getElementById("wordListContainer");
      container.innerHTML = "";
      words.forEach(w => {{
        const card = document.createElement("div");
        card.className = "word-card";

        const header = document.createElement("div");
        header.className = "word-header";

        const leftInfo = document.createElement("div");
        const noSpan = document.createElement("span");
        noSpan.className = "word-no";
        noSpan.textContent = `No.${{w.no}}`;

        const wordStrong = document.createElement("strong");
        wordStrong.className = "word-en";
        wordStrong.textContent = w.word;

        const posSpan = document.createElement("span");
        posSpan.className = "word-pos";
        posSpan.textContent = w.pos;

        leftInfo.appendChild(noSpan);
        leftInfo.appendChild(wordStrong);
        leftInfo.appendChild(posSpan);

        const speakBtn = document.createElement("button");
        speakBtn.type = "button";
        speakBtn.className = "btn-audio-sm";
        speakBtn.textContent = "発音";
        speakBtn.addEventListener("click", () => speakDirect(w.word));

        header.appendChild(leftInfo);
        header.appendChild(speakBtn);

        const meaningDiv = document.createElement("div");
        meaningDiv.className = "word-meaning";
        meaningDiv.textContent = w.meaning;

        const exEnDiv = document.createElement("div");
        exEnDiv.className = "word-ex-en";
        exEnDiv.textContent = w.example_en;

        const exJaDiv = document.createElement("div");
        exJaDiv.className = "word-ex-ja";
        exJaDiv.textContent = w.example_ja;

        const notesDiv = document.createElement("div");
        notesDiv.className = "word-notes";
        notesDiv.textContent = w.notes;

        card.appendChild(header);
        card.appendChild(meaningDiv);
        card.appendChild(exEnDiv);
        card.appendChild(exJaDiv);
        card.appendChild(notesDiv);
        container.appendChild(card);
      }});
    }}

    function filterWordList() {{
      const q = document.getElementById("searchInput").value.toLowerCase();
      const filtered = getActiveWords().filter(w =>
        w.word.toLowerCase().includes(q) ||
        w.meaning.toLowerCase().includes(q) ||
        w.no.toString().includes(q) ||
        w.example_en.toLowerCase().includes(q) ||
        w.example_ja.toLowerCase().includes(q)
      );
      renderWordbookList(filtered);
    }}

    function speakDirect(text) {{
      if (!window.speechSynthesis) return;
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      u.lang = 'en-US';
      u.rate = 0.9;
      window.speechSynthesis.speak(u);
    }}

    function speakText(text) {{
      speakDirect(text);
    }}

    function speakTargetWord() {{
      const q = questionsList[currentIndex];
      speakText(q.word);
    }}

    function speakSentence() {{
      const q = lastFeedbackQuestion || questionsList[currentIndex];
      if (q) speakText(q.example_en);
    }}

    window.addEventListener("resize", () => {{
      fitAllTexts();
      if (hyperCanvasActive) resizeHyperCanvas();
    }});
    if (document.fonts && document.fonts.ready) {{
      document.fonts.ready.then(fitAllTexts);
    }}

    window.addEventListener("keydown", (e) => {{
      if (e.repeat) return;
      if (e.ctrlKey || e.metaKey || e.altKey) return;

      const jumpModal = document.getElementById("jumpModal");
      if (jumpModal.style.display === "flex") {{
        if (e.key === "Escape") {{
          jumpModal.style.display = "none";
        }}
        return;
      }}

      if (document.getElementById("homeArea").style.display === "flex") return;
      if (document.getElementById("wordbookArea").style.display === "flex") return;
      if (document.getElementById("resultView").style.display === "flex") return;

      if (!isAnswered) {{
        const fullToHalf = {{'１':'1','２':'2','３':'3','４':'4','５':'5','６':'6','７':'7','８':'8','９':'9','０':'0'}};
        const normalizedKey = fullToHalf[e.key] || e.key;
        const index = CHOICE_KEYS.indexOf(normalizedKey);
        if (index !== -1) {{
          const btns = document.querySelectorAll(".choice-btn");
          if (btns[index]) btns[index].click();
        }}
      }} else {{
        if (e.key === "Enter" || e.key === " " || e.key === "ArrowRight") {{
          e.preventDefault();
          nextQuestion();
        }}
      }}
    }});

    document.querySelectorAll(".sheet-link").forEach((link) => {{
      link.addEventListener("click", () => sendAnalyticsEvent("sheet_click", {{}}, true));
    }});

    document.addEventListener("visibilitychange", () => {{
      if (document.visibilityState === "hidden") {{
        flushSessionProgress("session_summary", true);
      }}
    }});

    window.addEventListener("pagehide", () => {{
      flushSessionProgress("session_summary", true);
    }});

    setupTurboControls();
    loadTurboMode();

    let savedUnit = "501-600";
    try {{
      const lsUnit = localStorage.getItem("wordbook_last_unit");
      if (lsUnit && WORD_UNITS.some(u => u.id === lsUnit && !u.comingSoon)) {{
        savedUnit = lsUnit;
      }}
    }} catch (_) {{}}

    const urlParams = new URLSearchParams(window.location.search);
    const paramRange = urlParams.get("range");
    if (paramRange && WORD_UNITS.some(u => u.id === paramRange && !u.comingSoon)) {{
      startUnit(paramRange, "quiz");
    }} else {{
      selectUnit(savedUnit, {{ reset: true }});
      showHomeTab();
    }}
    sendAnalyticsEvent("page_view", {{}}, false);
  </script>
</body>
</html>
'''

index_path = os.path.join(OUTPUT_DIR, "index.html")
with open(index_path, mode="w", encoding="utf-8") as f:
    f.write(html_content)
print("Saved updated index.html:", index_path)

for app_name in ["TOEIC_100Quiz_App.html", "TOEIC_100問10択クイズ_学習アプリ.html"]:
    shutil.copyfile(index_path, os.path.join(OUTPUT_DIR, app_name))
    print(f"Copied to {app_name}")
