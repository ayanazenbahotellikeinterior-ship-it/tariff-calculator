# 公開手順（GitHub → Streamlit Cloud）— 初めての方向け

このフォルダの中身を Web に上げると、**URLリンクだけで誰でもブラウザから使えるアプリ**になります。
所要時間は約 10〜15 分。**コードのみ**で、会社の実データ（PO/計算書/履歴/許可証）は含めていません。

> ## ⛔ 重要: このアプリは **Vercel / Netlify では動きません**
> 本アプリは **Streamlit**（＝常時稼働するPythonサーバー型）で動作します。
> **Vercel はサーバーレス（短時間で終了）型**のため、Streamlit の常時稼働サーバーを保持できず、
> URLを開いても起動エラーになります（設定で回避不可）。
> **公開先は下記の Streamlit Community Cloud を使ってください**（無料・GitHub連携）。
> 代替として **Render / Railway / Hugging Face Spaces** でも動きます（いずれも常時稼働型）。

> ⚠️ 重要: このフォルダに **PDF / Excel（実データ）を絶対に入れない**でください。
> 公開リポジトリは誰でも閲覧できるため、取引先名・単価・税番が漏れます。
> （`.gitignore` で自動的に除外する設定済みですが、念のため）

---

## 事前に必要なもの
- **GitHub アカウント**（無料）… https://github.com/signup
- **Streamlit アカウント**（無料・GitHubでログイン可）… https://share.streamlit.io

---

## STEP 1. GitHub に新しいリポジトリを作る
1. https://github.com/new を開く
2. **Repository name**: 例 `tariff-calculator`
3. 公開範囲: **Public**（無料のStreamlit Cloudは公開リポジトリが前提）
4. 他は既定のまま **「Create repository」** をクリック

## STEP 2. このフォルダの中身をアップロード（ドラッグ＆ドロップ）
1. 作成したリポジトリ画面で **「Add file」→「Upload files」** をクリック
2. **この「関税率算出_公開用」フォルダの中身（下記6ファイル＋.gitignore）** を
   まとめてドラッグ＆ドロップ
   - `app.py`
   - `tariff_logic.py`
   - `requirements.txt`
   - `README.md`
   - `tariff_master.csv`
   - `tariff_provisional.csv`
   - `.gitignore`
3. 下の **「Commit changes」** をクリック
   - ※PDFやExcelが混ざっていないか必ず確認（混ざっていたら削除してから commit）

## STEP 3. Streamlit Cloud で公開（デプロイ）
1. https://share.streamlit.io を開き、**「Continue with GitHub」** でログイン
   （初回はGitHubが「Streamlitにアクセスを許可しますか？」と聞くので承認）
2. **「Create app」→「Deploy a public app from GitHub」** を選択
3. 次を指定：
   - **Repository**: `あなたのID/tariff-calculator`
   - **Branch**: `main`
   - **Main file path**: `app.py`
4. **「Deploy」** をクリック → 数分でビルド完了
5. 表示された **`https://〇〇.streamlit.app`** が、誰でも使える公開URLです 🎉

## STEP 4. 共有
- その `*.streamlit.app` のURLを平さんや関係者に送れば、ブラウザだけで利用できます。
- 利用者は各自の **PO / HSコード計算書 / 関税率履歴 / 許可証** をアップロードして使います
  （アップロードしたデータはサーバに常駐保存されません）。

---

## うまくいかない時
- **ModuleNotFoundError**: `requirements.txt` がアップロードされているか確認。
- **アプリが落ちる/真っ白**: Streamlit Cloud 画面右下の **「Manage app」→ログ** でエラーを確認。
- **税率の自動取得が動かない**: 社内ネットworkと違い通常は外部通信OKですが、
  万一不可でも内蔵 `tariff_provisional.csv` で暫定表示されます。

## 更新したいとき
- GitHub上でファイルを差し替えて commit すると、Streamlit Cloud が**自動で再デプロイ**します。
- 確定税率が増えたら `tariff_master.csv` を編集して commit すればOK。

---

## 補足: もっと自動化したい場合（GitHub CLI）
`gh`（GitHub CLI）を使うと STEP 1〜2 をコマンドで行えます（要・初回ログイン）。
ただし **STEP 3（Streamlit Cloud のデプロイ）は公式にAPI/CLIが無く、必ず上記の画面操作**になります。
