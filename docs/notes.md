# 作業ノート

判断の経緯と作業ログ（日付つき）。方針・ルールは AGENTS.md。

## 2026-12-19 AGENTS.md等を追加

- Opuさんの方針（LTLの全リポジトリにそろえる、黙って足して報告）で、スキル ltl-repo-agent-setup のひな形を入れた。アプリの動きは変えていない。
- AGENTS.md・CLAUDE.md（`@AGENTS.md` と記録ルール）・.claude/settings.json（main への push・マージ・消すと戻せない git 操作を止める）を新設。
- .gitignore が `.claude/` を丸ごと除いていたので、`.claude/settings.json` だけ入るようにした（settings.local.json などは今までどおり入らない）。
- scripts/check.sh: `python -m pytest -q -rs`。
- CI: windows-build はファイルの種類で絞って動くので、どのPRでも動く test.yml（ジョブ名 test、check.sh を回す）を足した。windows-build の test ジョブは名前がぶつからないよう test-before-build にし、テストの行を check.sh に置き換えた。
- 部品のハッシュ固定はしていない（requirements が `>=` の指定で、固定すると依存の版を決め直すことになるため。決めるならOpuさんと）。
- 残り: windows-build はビルドした exe・MSIX を Actions の成果物に30日残す（公開リポジトリなので、ログインした人なら誰でも落とせる）。書証準備ツールと同じく、受け渡しのあとすぐ消す形に直すかは未定。
