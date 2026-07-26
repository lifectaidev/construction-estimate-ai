# 🏗️ 基礎工事 AI 見積アシスタント

図面・資料（PDF/画像）をアップロードするだけで、GPT-4o Vision が積算して見積書（Excel）を自動生成する Streamlit アプリです。

## 🚀 デモ

実際に動くアプリはこちら → https://construction-ai-demo.streamlit.app

## 機能

- 📄 PDF・画像（PNG/JPG）のアップロード対応（複数ファイル可）
- 🤖 GPT-4o Vision による図面解析（面積・基礎形式・鉄筋仕様・スラブ厚を自動検出）
- 📐 工事種別・地域・地盤改良の条件入力
- 💴 近畿 / 東海 / 関東の地域別単価マスター搭載
- 📊 材料費・労務費・機械経費の内訳明細を自動生成
- 📥 見積書を Excel（.xlsx）でダウンロード

## セットアップ

```bash
git clone https://github.com/lifectaidev/construction-estimate-ai.git
cd construction-estimate-ai
pip install -r requirements.txt
```

`.streamlit/secrets.toml` を作成:

```toml
OPENAI_API_KEY = "sk-..."
```

起動:

```bash
streamlit run app.py
```

## Streamlit Cloud へのデプロイ

1. このリポジトリを GitHub に push
2. [share.streamlit.io](https://share.streamlit.io) でアプリを新規作成
3. Secrets に `OPENAI_API_KEY = "sk-..."` を追加

## 開発者

[lifectaidev](https://github.com/lifectaidev) — 福祉施設運営 × AI 開発
