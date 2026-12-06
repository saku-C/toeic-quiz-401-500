# -*- coding: utf-8 -*-
"""
Web公開用 index.html 生成スクリプト
- 出題順: No.501 〜 No.600 (番号順で固定)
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
from quiz_data import words_data

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))

ANALYTICS_ENDPOINT = "https://script.google.com/macros/s/AKfycbyxBICpBW-BySN4UzQLT-U8QiXZH3o6cM8BA2pkg9WHRJ5td4gy2gEnYLRP-BRxKR7BUA/exec"  # Google Apps Script ウェブアプリURL (/exec)
analytics_endpoint_json = json.dumps(ANALYTICS_ENDPOINT)

all_words_json = json.dumps(words_data, ensure_ascii=False)

html_content = f'''<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
  <title>単語帳 100問10択クイズ (No.501-600)</title>
  <meta name="description" content="単語帳 No.501〜600。出題は番号順。単語帳閲覧機能、ネイティブ音声・解説付き。">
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
      display: inline-flex;
      align-items: center;
      gap: 0.25rem;
      padding: 0.24rem 0.6rem;
      border-radius: 9999px;
      font-size: 0.82rem;
      font-weight: 700;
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
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 0.75rem;
      padding: 0.2rem 0;
      min-height: 50px;
      min-width: 0;
    }}

    .target-word {{
      font-size: clamp(1.75rem, 4vw, 2.5rem);
      font-weight: 800;
      color: var(--text-main);
      letter-spacing: -0.02em;
      text-align: center;
      line-height: 1.2;
      overflow-wrap: break-word;
      max-width: 100%;
      min-width: 0;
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

    .result-actions {{
      display: flex;
      justify-content: center;
      gap: 0.75rem;
      margin-top: 1.5rem;
      flex-wrap: wrap;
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
        gap: 0.28rem;
      }}
      select, button.control-btn, a.control-btn {{
        padding: 0.28rem 0.5rem;
        min-height: 30px;
        font-size: 0.74rem;
        white-space: nowrap;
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

    /* === HYPER TURBO やりすぎ炎・稲妻・黒赤黄紫テーマ === */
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

    .hyper-grid {{
      position: absolute;
      inset: 0;
      background-image:
        linear-gradient(rgba(168, 85, 247, 0.16) 1px, transparent 1px),
        linear-gradient(90deg, rgba(220, 38, 38, 0.16) 1px, transparent 1px);
      background-size: 36px 36px;
      opacity: 0.75;
    }}

    .hyper-flash {{
      position: absolute;
      inset: 0;
      opacity: 0;
      pointer-events: none;
    }}
    .hyper-flash.flash-ok {{
      background: radial-gradient(circle at center, rgba(250, 204, 21, 0.48) 0%, rgba(168, 85, 247, 0.24) 50%, transparent 80%);
      animation: hyperFlashOk 0.26s ease-out;
    }}
    .hyper-flash.flash-ng {{
      background: radial-gradient(circle at center, rgba(239, 68, 68, 0.56) 0%, rgba(127, 29, 29, 0.32) 55%, transparent 82%);
      animation: hyperFlashNg 0.28s ease-out;
    }}

    .hyper-bolt {{
      position: absolute;
      top: -10px;
      width: 150px;
      height: 82vh;
      opacity: 0;
      filter: drop-shadow(0 0 10px #facc15) drop-shadow(0 0 22px #a855f7);
    }}
    .hyper-bolt-left {{
      left: 0;
      animation: hyperLightning 3.2s infinite;
    }}
    .hyper-bolt-right {{
      right: 0;
      transform: scaleX(-1);
      animation: hyperLightning 2.6s 1.1s infinite;
    }}

    .hyper-flames {{
      position: absolute;
      left: -8%;
      right: -8%;
      bottom: -8px;
      height: 155px;
      pointer-events: none;
    }}
    .flame-svg {{
      position: absolute;
      left: 0;
      bottom: 0;
      width: 116%;
      height: 100%;
    }}
    .flame-back {{
      opacity: 0.78;
      filter: drop-shadow(0 0 18px #9333ea);
      animation: hyperFlameWave 2.8s ease-in-out infinite alternate;
    }}
    .flame-mid {{
      height: 86%;
      opacity: 0.85;
      filter: drop-shadow(0 0 16px #dc2626);
      animation: hyperFlameWave 2.1s -0.7s ease-in-out infinite alternate-reverse;
    }}
    .flame-front {{
      height: 68%;
      opacity: 0.9;
      filter: drop-shadow(0 0 14px #facc15);
      animation: hyperFlameWave 1.5s -0.3s ease-in-out infinite alternate;
    }}

    @keyframes hyperFlameWave {{
      0% {{ transform: translateX(-2%) scaleY(0.94); }}
      50% {{ transform: translateX(1.5%) scaleY(1.08); }}
      100% {{ transform: translateX(-1%) scaleY(1.0); }}
    }}

    @keyframes hyperLightning {{
      0%, 78%, 85%, 92%, 100% {{ opacity: 0; }}
      80% {{ opacity: 0.95; }}
      82% {{ opacity: 0.25; }}
      84% {{ opacity: 1; }}
      88% {{ opacity: 0.45; }}
      90% {{ opacity: 0.85; }}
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
        radial-gradient(circle at 50% 105%, rgba(220, 38, 38, 0.48) 0%, rgba(126, 34, 206, 0.35) 38%, rgba(7, 2, 12, 0.98) 78%),
        #07020c;
      color: #fef9c3;
      animation: hyperBgGlow 2.4s ease-in-out infinite;
    }}

    body.hyper-turbo header,
    body.hyper-turbo .quiz-card,
    body.hyper-turbo .wordbook-card,
    body.hyper-turbo .modal-content {{
      background: rgba(10, 3, 18, 0.92);
      border: 2px solid #facc15;
      box-shadow:
        0 0 16px rgba(220, 38, 38, 0.8),
        0 0 32px rgba(147, 51, 234, 0.65),
        inset 0 0 18px rgba(220, 38, 38, 0.28);
      color: #fef9c3;
    }}

    body.hyper-turbo .quiz-card.hyper-shake {{
      animation: hyperShake 0.22s ease-in-out;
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

    body.hyper-turbo .choice-btn {{
      background: linear-gradient(180deg, #2a0c3b 0%, #14041c 52%, #240510 100%);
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
      background: rgba(10, 3, 18, 0.94);
      border: 2px solid #9333ea;
      box-shadow: inset 0 0 16px rgba(147, 51, 234, 0.35);
    }}
    body.hyper-turbo .feedback-panel.is-correct {{
      background: linear-gradient(180deg, rgba(46, 36, 4, 0.94), rgba(14, 5, 22, 0.96));
      border-color: #facc15;
      box-shadow: 0 0 16px rgba(250, 204, 21, 0.55), inset 0 0 14px rgba(250, 204, 21, 0.2);
    }}
    body.hyper-turbo .feedback-panel.is-wrong {{
      background: linear-gradient(180deg, rgba(69, 10, 10, 0.95), rgba(16, 4, 20, 0.96));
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
    body.hyper-turbo .word-card {{
      background: #140520;
      border-color: #7e22ce;
      color: #fef9c3;
    }}
    body.hyper-turbo .search-box {{
      background: #0d0217;
      border-color: #a855f7;
      color: #fef9c3;
    }}
    body.hyper-turbo .grid-num-btn {{
      background: #1a0628;
      border-color: #7e22ce;
      color: #fef08a;
    }}
  </style>
</head>
<body>
  <div id="hyperFxLayer" aria-hidden="true">
    <div class="hyper-grid"></div>
    <div class="hyper-flash" id="hyperFlash"></div>
    <svg class="hyper-bolt hyper-bolt-left" viewBox="0 0 140 500" preserveAspectRatio="none">
      <polygon points="48,0 104,0 64,155 112,155 32,330 68,330 8,500 32,300 4,300 44,175 14,175" fill="#fef08a" stroke="#ef4444" stroke-width="4" stroke-linejoin="round"/>
    </svg>
    <svg class="hyper-bolt hyper-bolt-right" viewBox="0 0 140 500" preserveAspectRatio="none">
      <polygon points="48,0 104,0 64,155 112,155 32,330 68,330 8,500 32,300 4,300 44,175 14,175" fill="#fef08a" stroke="#a855f7" stroke-width="4" stroke-linejoin="round"/>
    </svg>
    <div class="hyper-flames">
      <svg class="flame-svg flame-back" viewBox="0 0 1200 160" preserveAspectRatio="none">
        <path d="M0,160 L0,92 Q38,20 75,88 Q115,12 160,82 Q205,18 250,90 Q295,8 340,86 Q390,15 435,88 Q480,10 525,84 Q575,20 620,90 Q665,12 710,82 Q760,18 805,88 Q850,10 895,84 Q945,20 990,90 Q1035,12 1085,84 Q1140,16 1200,88 L1200,160 Z" fill="#7e22ce"/>
      </svg>
      <svg class="flame-svg flame-mid" viewBox="0 0 1200 160" preserveAspectRatio="none">
        <path d="M0,160 L0,102 Q45,24 90,96 Q135,18 185,92 Q235,28 280,98 Q325,14 375,94 Q425,22 470,96 Q520,16 565,92 Q615,26 665,98 Q715,14 765,94 Q815,24 865,98 Q915,18 965,92 Q1015,24 1065,98 Q1130,22 1200,96 L1200,160 Z" fill="#dc2626"/>
      </svg>
      <svg class="flame-svg flame-front" viewBox="0 0 1200 160" preserveAspectRatio="none">
        <path d="M0,160 L0,114 Q52,42 105,110 Q155,34 210,108 Q265,44 318,112 Q370,32 425,108 Q478,40 532,112 Q588,36 640,108 Q695,44 748,112 Q802,32 855,108 Q910,42 965,112 Q1020,34 1075,110 Q1138,40 1200,112 L1200,160 Z" fill="#facc15"/>
      </svg>
    </div>
  </div>

  <div class="container">
    <header>
      <div class="title-group">
        <h1>単語帳<span class="range-sub">No.501-600</span></h1>
      </div>
      <div class="controls">
        <button class="control-btn btn-tab-active" id="btnQuizTab" onclick="showQuizTab()">クイズ</button>
        <button class="control-btn" id="btnWordbookTab" onclick="showWordbookTab()">単語帳一覧</button>
        <button class="control-btn" onclick="openJumpModal()">進捗一覧</button>
        <a class="control-btn sheet-link" href="https://docs.google.com/spreadsheets/d/1BaAIXt7jKJIoEdopA-uozzmqyQw_e2ePdSPwFk4MSac/edit?usp=sharing" target="_blank" rel="noopener">単語帳(スプレットシート)</a>
      </div>
    </header>

    <!-- クイズ画面エリア -->
    <div id="quizArea">
      <div class="quiz-card" id="quizCard">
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
              <span class="stat-badge badge-correct">○ <span id="correctCount">0</span></span>
              <span class="stat-badge badge-wrong">× <span id="wrongCount">0</span></span>
              <span class="stat-badge badge-accuracy"><span id="accuracyText">0.0%</span></span>
              <label class="turbo-toggle" id="turboToggleWrap" title="クリックでturbo切替 / 長押しで超演出モード">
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
        <p style="color: var(--text-muted); margin-top: 0.5rem;">全100問の挑戦が完了しました。</p>
        <div class="result-score" id="finalScore">95 / 100</div>
        <p id="finalAccuracy" style="font-size: 1.15rem; font-weight: 600; color: #334155;">正答率: 95.0%</p>
        <div class="result-actions">
          <button class="btn-next" style="padding: 0.7rem 1.4rem; font-size: 0.95rem;" onclick="retryWrongOnly()" id="btnRetryWrong">間違えた問題のみ復習</button>
          <button class="control-btn" style="padding: 0.7rem 1.4rem; font-size: 0.95rem;" onclick="resetQuiz()">もう一度最初から</button>
        </div>
      </div>
    </div>

    <!-- 素の単語帳一覧エリア -->
    <div id="wordbookArea" class="wordbook-view">
      <div class="wordbook-card">
        <div class="wordbook-top">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem; flex-wrap: wrap; gap: 0.5rem;">
            <h2 style="font-size: 1.05rem; font-weight: 800; color: #1e3a8a;">単語帳一覧 (No.501 〜 600 全100語)</h2>
            <div style="display: flex; gap: 0.4rem; flex-wrap: wrap;">
              <a class="control-btn sheet-link" href="https://docs.google.com/spreadsheets/d/1BaAIXt7jKJIoEdopA-uozzmqyQw_e2ePdSPwFk4MSac/edit?usp=sharing" target="_blank" rel="noopener">単語帳(スプレットシート)</a>
              <a class="control-btn" href="TOEIC_Words_501-600_List.csv" download>CSV保存</a>
              <a class="control-btn" href="TOEIC_Words_501-600_100Quiz.xlsx" download>Excel保存</a>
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
        <h3 style="font-size: 1.05rem; font-weight: 700;">問題一覧 (No.501 〜 600)</h3>
        <button class="control-btn" onclick="document.getElementById('jumpModal').style.display='none'">閉じる</button>
      </div>
      <p style="font-size: 0.82rem; color: var(--text-muted); margin-top: 0.3rem;">番号をクリックするとその問題に直接ジャンプします。（出題順: 番号順）</p>
      <div class="modal-grid" id="jumpGrid"></div>
    </div>
  </div>

  <script>
    const ALL_WORDS = {all_words_json};
    const CHOICE_KEYS = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "0"];
    const ANALYTICS_ENDPOINT = {analytics_endpoint_json};

    let currentMode = "en_ja";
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
    let longPressTimer = null;
    let longPressTriggered = false;
    const LONG_PRESS_MS = 650;
    let lastFeedbackQuestion = null;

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
          mode: currentMode,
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
      if (!wrapper || !targetEl || wrapper.clientWidth === 0) return;

      targetEl.style.fontSize = "";
      let size = parseFloat(window.getComputedStyle(targetEl).fontSize) || 28;
      const minSize = 18;

      while (
        (wrapper.scrollWidth > wrapper.clientWidth + 1 ||
         targetEl.scrollWidth > targetEl.clientWidth + 1) &&
        size > minSize
      ) {{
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

    function generateDynamicChoices(targetItem, mode) {{
      const isEnJa = (mode === "en_ja");
      const correctAnswer = isEnJa ? targetItem.meaning : targetItem.word;

      const others = ALL_WORDS.filter(w => w.no !== targetItem.no);
      const shuffledOthers = [...others].sort(() => Math.random() - 0.5);

      const dummyAnswers = [];
      for (const item of shuffledOthers) {{
        const ans = isEnJa ? item.meaning : item.word;
        if (ans !== correctAnswer && !dummyAnswers.includes(ans)) {{
          dummyAnswers.push(ans);
        }}
        if (dummyAnswers.length === 9) break;
      }}

      const choices = [correctAnswer, ...dummyAnswers];
      choices.sort(() => Math.random() - 0.5);

      const correctLetter = CHOICE_KEYS[choices.indexOf(correctAnswer)];

      return {{
        choices: choices,
        correctLetter: correctLetter
      }};
    }}

    function init() {{
      questionsList = [...ALL_WORDS];
      currentIndex = 0;
      correctTotal = 0;
      wrongTotal = 0;
      wrongQuestions = [];
      isAnswered = false;
      hyperCombo = 0;
      hyperCombo = 0;
      answerHistory = {{}};

      document.getElementById("correctCount").textContent = "0";
      document.getElementById("wrongCount").textContent = "0";
      document.getElementById("accuracyText").textContent = "0.0%";

      document.getElementById("quizCard").style.display = "flex";
      document.getElementById("resultView").style.display = "none";

      renderQuestion();
    }}

    function triggerHyperFx(isCorrect) {{
      if (turboLevel !== 2) return;
      const flashEl = document.getElementById("hyperFlash");
      if (flashEl) {{
        flashEl.classList.remove("flash-ok", "flash-ng");
        void flashEl.offsetWidth;
        flashEl.classList.add(isCorrect ? "flash-ok" : "flash-ng");
      }}
      if (!isCorrect) {{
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
        wrap.classList.add("charging");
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

    function changeMode() {{
      const modeSelect = document.getElementById("modeSelect");
      currentMode = modeSelect.value;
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
          triggerHyperFx(isCorrect);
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

    function showResult() {{
      flushSessionProgress("quiz_complete", false);
      document.getElementById("quizCard").style.display = "none";
      const resView = document.getElementById("resultView");
      resView.style.display = "flex";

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
    function showQuizTab() {{
      document.getElementById("quizArea").style.display = "flex";
      document.getElementById("wordbookArea").style.display = "none";
      document.getElementById("btnQuizTab").classList.add("btn-tab-active");
      document.getElementById("btnWordbookTab").classList.remove("btn-tab-active");
      fitAllTexts();
    }}

    function showWordbookTab() {{
      document.getElementById("quizArea").style.display = "none";
      document.getElementById("wordbookArea").style.display = "flex";
      document.getElementById("btnQuizTab").classList.remove("btn-tab-active");
      document.getElementById("btnWordbookTab").classList.add("btn-tab-active");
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
        noSpan.style.cssText = "font-weight: 800; color: #1e3a8a; font-size: 0.85rem; margin-right: 0.45rem;";
        noSpan.textContent = `No.${{w.no}}`;

        const wordStrong = document.createElement("strong");
        wordStrong.style.cssText = "font-size: 1.1rem; color: #0f172a;";
        wordStrong.textContent = w.word;

        const posSpan = document.createElement("span");
        posSpan.style.cssText = "font-size: 0.78rem; background: #f1f5f9; padding: 0.15rem 0.45rem; border-radius: 4px; margin-left: 0.45rem; color: #475569;";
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
        meaningDiv.style.cssText = "font-size: 0.95rem; font-weight: 700; color: #2563eb; margin-bottom: 0.3rem;";
        meaningDiv.textContent = w.meaning;

        const exEnDiv = document.createElement("div");
        exEnDiv.style.cssText = "font-size: 0.88rem; font-weight: 600; color: #334155; margin-bottom: 0.15rem;";
        exEnDiv.textContent = w.example_en;

        const exJaDiv = document.createElement("div");
        exJaDiv.style.cssText = "font-size: 0.82rem; color: #64748b; margin-bottom: 0.3rem;";
        exJaDiv.textContent = w.example_ja;

        const notesDiv = document.createElement("div");
        notesDiv.style.cssText = "font-size: 0.78rem; background: #f8fafc; padding: 0.3rem 0.55rem; border-radius: 4px; color: #475569;";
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
      const filtered = ALL_WORDS.filter(w =>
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

    window.addEventListener("resize", fitAllTexts);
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
    sendAnalyticsEvent("page_view", {{}}, false);
    init();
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
