# Microsoft Copilot Studio のスキルとして登録する

対象: [`source/pack_tools_web`](../source/pack_tools_web)（file_pack Web 版）を、Copilot Studio のエージェントが呼び出せる「スキル」（カスタムコネクタのアクション）にする手順。

## 先に必ず確認すること: 到達性とセキュリティ

`source/pack_tools_web/app.py` は **127.0.0.1 専用**のローカル Web サーバーです（[app.py](../source/pack_tools_web/app.py) の `make_server` / `Handler._host_ok`）。Host ヘッダーを `127.0.0.1:<port>` / `localhost:<port>` 以外は 403 で拒否し、認証機能もありません。これはツール本来の README（[source/pack_tools_web/README.txt](../source/pack_tools_web/README.txt)）が「127.0.0.1 以外には公開しないでください（パスの一覧を返す機能があります）」と明記している通りで、`/api/fs/list` や `/api/fs/expand`、`/api/state` の `roots` はサーバーが動く PC のファイルシステムを閲覧できてしまうためです。

Copilot Studio はクラウドサービスなので、このままではユーザーの PC で動く本サーバーに直接到達できません。安全に繋ぐ方法は主に次の2つです。

1. **推奨: オンプレミス データ ゲートウェイ経由のカスタムコネクタ**
   Power Platform の「オンプレミスデータゲートウェイ」をこの PC（または同じネットワーク内のマシン）にインストールし、ゲートウェイ経由でこのローカル API を呼ぶカスタムコネクタを作る。サーバーのバインド先やホスト許可は変更不要（127.0.0.1 のままでよい）。Copilot Studio / Power Platform 側の設定のみで完結し、最も安全。
2. **非推奨・要変更: サーバーを直接ネットワークに公開する**
   `app.py` の `make_server` の bind 先 (`127.0.0.1`) と `Server.allowed_hosts` を変更すればネットワーク越しに呼べるようにはなるが、現状は認証が一切無く、`/api/fs/*` と `/api/state` の `roots` がファイルシステム情報を返すため、**社内ネットワークであっても無認証での公開は避けるべき**。どうしても直接公開する場合は、最低限リバースプロキシでの認証（Entra ID 認証など）を前段に置き、`/api/fs/*` を無効化・制限することを強く推奨します。この変更は本リポジトリには含めていません（セキュリティに関わる判断のため）。

以降の手順は方法1（オンプレミスデータゲートウェイ）を前提にします。

## 手順

1. **ツールを起動しておく**
   ```powershell
   cd source\pack_tools_web
   python app.py --port 8060 --no-browser
   ```
2. **オンプレミスデータゲートウェイを用意する**
   Power Platform 管理センターから、ゲートウェイをこの PC（または同一 LAN 内のマシン）にインストール・登録する。
3. **カスタムコネクタを作成する**
   Power Apps / Power Automate の「カスタムコネクタ」で [`doc/openapi/pack_tools_web.openapi.json`](openapi/pack_tools_web.openapi.json) をインポートする。
   - Host: ゲートウェイ経由で到達する `127.0.0.1:8060`（または実際に起動したポート）
   - 「全般」タブでこのコネクタに割り当てる **オンプレミスデータゲートウェイ** を選択する
   - 認証はゲートウェイ側のネットワーク境界に任せる（コネクタ自体の追加認証は無し＝ Prohibited な資格情報入力は発生しない）
4. **Copilot Studio でエージェントにスキル（アクション）として追加する**
   エージェントの「トピック」または「アクション」からこのカスタムコネクタのアクションを追加する。用途ごとに次のアクションを組み合わせる想定です。
   - `StartListJava` → `GetJobStatus` を done になるまでポーリング: 「一覧」機能
   - `StartPack` → `GetJobStatus`: 「まとめる」機能（.md 生成）
   - `StartDecompile` → `GetJobStatus`: 「ソースに戻す」機能
   - `ListTraceClasses` → `GetJobStatus`: 起点クラスの候補一覧
   - `StartTrace` → `GetJobStatus`: 「呼び出しをたどる」機能（trace.csv / trace_files.txt など）
   - 必要であれば `ListRoots` / `ListDirectory` / `ExpandDirectory` でフォルダ選択を会話的に行わせる（前述のとおり情報露出に注意）
5. **出力ファイルの受け渡し**
   ジョブ完了時の `result.files[].url` は `/output/<job>/<file>` の相対パス。エージェント側で中身を使う場合は、同じゲートウェイ経由でこの GET パスを取得する追加アクションを足すか、`GetJobStatus` の結果に含まれるサマリー文字列だけを会話に使う構成にする。

## 動作確認用サンプル

[`source/trace_test_sample.zip`](../source/trace_test_sample.zip) を展開すると、`StartTrace` / `ListTraceClasses` の動作確認に使えるダミーの Java プロジェクト（ビルド済み classes、ソース一式）が入っています。実運用では、ここを実際に解析したいプロジェクトのビルド出力・ソースパスに差し替えてください（ファイルをこのリポジトリにコピーする必要はなく、PC 上の任意のパスを `build` / `src` に指定するだけで使えます）。
