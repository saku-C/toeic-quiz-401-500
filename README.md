# 単語帳 10択クイズ (No. 401 - 600)

単語帳 No.401〜600の重要単語（全200語）をホーム画面から範囲選択して学習できる10択クイズWebアプリです。

- **公開ページ**: https://saku-c.github.io/wordbook/
- **リポジトリ**: https://github.com/saku-C/wordbook

## 特徴
- **ホーム画面の範囲選択**: `No.401〜500`（100語）、`No.501〜600`（100語）、`No.401〜600`（全200語）から選択可能
- **出題順**: 選択範囲の番号順で固定
- **10択クイズ**: 正解1つ＋ダミー9択（毎回ランダム配置）
- **turbo / HYPER TURBO**: 回答と同時に次へ進む高速モード搭載
- **操作キー**: `1` 〜 `0` の数字キー対応
- **ネイティブ音声**: Web Speech APIによる単語・例文の発音再生
- **問題一覧ジャンプ**: 各範囲の進捗と正誤がひと目で分かり、好きな問題へ直接移動可能
- **間違えた問題の復習機能**: 不正解になった問題だけをやり直す集中モード
- **スプレッドシート（Excel / CSV）ダウンロード**: 単語帳一覧画面からファイルを直接保存可能
- **Googleスプレッドシート配布リンク完備**

---

## Webへのデプロイ方法

### 方法1: GitHub Pages（推奨・無料・最も簡単）
1. GitHubリポジトリ（https://github.com/saku-C/wordbook）の `main` ブランチへプッシュすると、`.github/workflows/deploy.yml` により自動デプロイされます。
2. リポジトリの `Settings` > `Pages` で、Sourceを `GitHub Actions` に設定します。
3. 公開URL（https://saku-c.github.io/wordbook/）からアクセスできます。

---

### 方法2: Google Cloud Run にデプロイ
1. Google Cloud SDK (`gcloud`) をインストール
2. ターミナルでログインとプロジェクト設定:
   ```bash
   gcloud auth login
   gcloud config set project <YOUR_PROJECT_ID>
   ```
3. このディレクトリで以下を実行（Dockerfileから自動ビルド＆デプロイ）:
   ```bash
   gcloud run deploy toeic-quiz --source . --platform managed --region asia-northeast1 --allow-unauthenticated
   ```
4. デプロイ完了後、`https://toeic-quiz-xxxxxx.a.run.app` のような公開URLが発行されます。

---

### 方法3: 今すぐローカルネットワーク（Wi-Fi）でスマホから解く
同じWi-Fi環境にあるスマホからすぐにアクセスできます。
1. PCのターミナルでサーバーを起動:
   ```bash
   python server.py
   ```
2. スマホのブラウザ（Safari / Chrome）で以下を開く:
   ```text
   http://192.168.10.20:8080
   ```
