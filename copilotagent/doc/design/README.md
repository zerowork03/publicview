# ここに対象プロジェクトの設計書を置く

エージェントが「設計書と実装が合っているか」を確認できるように、対象プロジェクトの設計書をこのフォルダに置く。

- 対応拡張子（Agent Builder のサポート対象）: `.docx` `.doc` `.pdf` `.md` `.xlsx` `.xls` `.pptx` `.ppt` `.csv` `.txt` など。詳細は [doc/agent_builder_skill.md](../agent_builder_skill.md) のサポートされるファイル種類の表を参照。
- `.java` の設計メモなど Markdown 以外のテキストで書いているだけなら `.md` に変換するのが確実。

同じ内容を [`source/skill_resources/java/`](../../source/skill_resources/java) ・ [`source/skill_resources/sql/`](../../source/skill_resources/sql) に置いた**実装側の解析結果**（逆コンパイル結果・symbols CSV・SQL まとめ）と突き合わせて、エージェントが「設計書のこのクラス/テーブルは実装にあるか」「実装のこの処理は設計書に書かれているか」を確認する。

アップロード用 zip では、このフォルダの中身は `resources/design/` としてまとめる（[doc/agent_builder_skill.md](../agent_builder_skill.md) 参照）。
