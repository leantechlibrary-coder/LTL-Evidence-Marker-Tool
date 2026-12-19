# AGENTS.md

このリポジトリでAIエージェントが作業するときの指示の大もと。

## 概要
LTL 証拠番号付与ツール（LTL-Evidence-Marker-Tool）。証拠のPDFの1ページ目に「甲001」などの証拠番号を刻印する Windows デスクトップアプリで、弁護士などの訴訟代理人が使う。
- GUI: `pdf_evidence_marker.py`（PyQt6）。刻印の処理は `stamp_core.py`。
- MCPサーバ: `mcp_server.py`（`requirements-mcp.txt`）。Microsoft Store 版には入れない。
- 配布: Microsoft Store（MSIX）。後継の「書証準備ツール」（LTL-Evidence-Prep-Tool）が同じストアのページで売られている。このリポジトリの今の扱い（保守を続けるか）は未確認。
- 刻印フォント: 同梱の LTL Evidence Sans（`fonts/`、SIL OFL 1.1）。

## 構成とコマンド
- 言語・主なライブラリ: Python 3.12（CI）、PyMuPDF（AGPL）、PyQt6、fonttools、mcp（MCPサーバだけ）
- チェック: `bash scripts/check.sh`（テストをまとめて回す。CIも同じものを回す）
- テスト: `python -m pytest -q -rs`（MCP のテストが黙って飛ばされないよう -rs をつける）
- 依存: `requirements.txt`（GUI）・`requirements-mcp.txt`（MCP）。テストは両方と pytest を入れる
- ビルド: `packaging/build.ps1`（GitHub Actions の windows-build も同じもの。手順は packaging/README-packaging.md）

## テストと品質
- 機能を足す・直すときは、先にテストを書いてから実装する。
- 不具合を直したら、その不具合を再現するテストを足す。
- 「終わった」と言ってよいのは `bash scripts/check.sh` が通ったときだけ。報告にはその結果を書く。
- check.sh が3回続けて失敗したら、そこで止めて、何が失敗しているかを報告する（同じ直し方を繰り返さない）。
- 画面の見た目や Windows の実機での動きは自動では確かめきれない。確かめていないものは報告に「未確認」と書く。

## アプリの決まり
- Store 版（exe・MSIX）に mcp を入れない（tests/test_store_build_has_no_mcp.py が確かめる）。

## セキュリティ
- 認証情報（APIキー、トークン、パスワード）をコードやコミットに入れない。署名の証明書は Actions の秘密（secrets）にだけ置き、.pfx をリポジトリに入れない。
- 外から来た文字列でSQLやコマンドを組み立てない。

## 禁止事項
- 本物の事件データ、実在の人の氏名・住所などを、コード・テスト・サンプル・コミットに入れない。テスト用の名前や住所は架空のものを使う。
- このリポジトリは公開している（誰でも読める）。PyMuPDF が AGPL v3 のため本リポジトリも AGPL v3。ビルドしたEXE・MSIX・zipはActionsの成果物にせず、下書きのReleaseにだけ置く（今の windows-build.yml は成果物を30日残すので、この決まりにまだ合っていない）。
- .env や認証情報のファイルを読まない・書かない。
- Opuさんの了解なしに依存ライブラリを足さない（知らない部品を入れると乗っ取りの入口になるため）。
- mainに直接pushしない。必ずブランチを切ってPRにする。
- PRをマージしない。マージはOpuさんがする（最後の判断はOpuさんがするため）。

## 作業を止めてOpuさんに聞く条件
- 本物のデータらしきものがリポジトリ内に見つかったとき。
- 依存ライブラリを足す必要が出たとき。
- 仕様が読み取れず、どちらを選んでも挙動が大きく変わるとき。

## PRの開き方と書き方
- check.sh が通ったら、PRは下書き（draft）で開いてよい。下書きは閉じればなかったことにでき、mainは変わらない。
- 何を変えたか、なぜか、テストの結果、残っている課題を日本語で短く書く。
- PRは pr-review-toolkit（/pr-review-toolkit:review-pr）でレビューし、はっきりした問題は同じブランチで直して check.sh を回し直し、判断が要るものはOpuさんに聞く。レビュー結果（見つかった点、直した点、残した点）も短く書く。
