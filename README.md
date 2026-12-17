<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_SqlServer - Microsoft SQL Server 連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn_SqlServer** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **Microsoft SQL Server / SQL Server Express / LocalDB 専用アドオン（`DbAnalysis.SqlServer.dll`）** です。

国内製造工場の基幹システムや品質管理 DB で広く採用されている SQL Server に対し、標準 `.xlsx` ワークシートから VBA マクロ不要で安全に直接連携できます。Windows 統合認証（Active Directory / SSPI）および SQL 認証（DPAPI 暗号化プロファイル）の双方に対応し、LAN 瞬断時の DPAPI 暗号化オフライン退避キュー（`offline_queue.dat`）による自動退避・復旧時冪等再送（Store & Forward）により、基幹 DB 連携でも検査ラインを止めない高信頼運用を実現します。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは **Active (v0.9.7)** 製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_SqlServer.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）として提供されます。詳細マニュアルは **[SqlServer 取扱説明書](./Manual/SqlServer/SqlServer取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **Windows 統合認証（SSPI / AD）＆ DPAPI 暗号化 SQL 認証に両対応**
   * Active Directory ドメイン環境でのパスワードレス Windows 統合認証に加え、SQL 認証パスワードも Windows DPAPI で暗号化隔離するため、Excel シート（`.xlsx`）へ認証情報が一切残りません。
2. **SQL Server 最適化方言（`MERGE` Upsert・`TOP` 制限・`VARBINARY(MAX)`）**
   * `Db_Upsert` は SQL Server 標準の `MERGE` 文へ自動変換し、シリアル番号・ロット番号単位の安全な登録／更新を実行します。波形・エビデンス画像は `VARBINARY(MAX)` へ高速格納できます。
3. **オフライン退避キュー（Store & Forward）による工場 LAN 瞬断対策**
   * サーバ保守や工場無線 LAN 瞬断時でも DPAPI 暗号化オフライン退避キュー（`offline_queue.dat`）へ自動退避し、復旧後に `Db_SyncQueue` で重複なく本番 SQL Server へ反映します。
4. **SQL Server LocalDB / Express でのローカル検証対応**
   * 開発 PC 上の LocalDB や SQL Server Express を使って、本番基幹環境と同一のシーケンス検証を安全に行えます。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 15 コマンド）

| コマンド群 | コマンド名 | SQL Server における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | SQL Server / Express / LocalDB 接続（Windows 統合認証・TLS 暗号化対応） |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`MERGE` によるシリアル／ロット更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | `TOP` 制限付き高速抽出・2 次元配列展開、Read-Only ガード付きクエリ |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | `VARBINARY(MAX)` への画像・波形保存、オフライン退避キュー再送 |
| **拡張方言 SQL** | `Db_NativeSql` | 当該 DB 固有の方言 SQL（ストアド・固有構文等）の直接実行 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **接続インタフェース / 外部 ODBC ドライバ** | **標準接続方式**: .NET Framework 4.8 標準 **`System.Data.SqlClient`**（`Port` 指定対応、**外部 ODBC ドライバ不要**）<br>**外部 ODBC ドライバ（任意）**: ODBC 経由で接続する場合は `DBAddIn_ODBC` と正規 `ODBC Driver 17 / 18 for SQL Server`（Excel と同一ビット数）を併用可能<br>**サーバ未接続時**: ローカル起動中の `DbEmulator` がドライバを自動シミュレート |
| **対応ライセンス** | `DBAddIn_SqlServer.License`（未配置時は 10 分間試用モード） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Phase 1** | **`DBAddIn_SqlServer`** *(本ページ)* | SQL Server / Express / LocalDB | 本ページ |
| **Phase 1** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **Phase 1** | **`DBAddIn_ODBC`** | 汎用 ODBC（Db2 / HANA / 独自 DB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Phase 2** | **`DBAddIn_MySQL`** | MySQL / MariaDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **Phase 2** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Phase 2** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB（大量波形・Parquet 高速集計） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（時系列ロギング・Grafana 連携） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/DBAddIn_SqlServer/raw/main/Setup/DBAddIn_SqlServer_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`DBAddIn_SqlServer_Setup.zip`](https://github.com/Monaca-App/DBAddIn_SqlServer/raw/main/Setup/DBAddIn_SqlServer_Setup.zip)）が直接ダウンロードされます。展開後、`DbAnalysis.SqlServer\setup.exe`（または `DbAnalysis.SqlServer.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[DBAddIn 本体](https://github.com/Monaca-App/DBAddIn)** （`DB.Setup` および `DBAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/DBAddIn_SqlServer_Setup.zip`](https://github.com/Monaca-App/DBAddIn_SqlServer/raw/main/Setup/DBAddIn_SqlServer_Setup.zip)（収録内容: `DbAnalysis.SqlServer/setup.exe`, `DbAnalysis.SqlServer/DbAnalysis.SqlServer.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **DB** をすべて終了します。
2. ダウンロードした **`DBAddIn_SqlServer_Setup.zip`** を展開し、 **`DbAnalysis.SqlServer/`** フォルダ内の **`setup.exe`** （または **`DbAnalysis.SqlServer.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は `C:\Program Files (x86)\Monaca_App_Store\Monaca Common\` へ、サンプル資材は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\DBAddIn\RDB\SqlServer\` へ配置されます。
3. インストール完了後、Excel（または `DB.exe`）を起動し、接続先 DB 種別から **SQL Server** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」から **`Monaca DbAnalysis.SqlServer`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（DBAddIn_SqlServer）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`DBAddIn`）・`DB.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥49,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_sqlserver) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥4,400** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_sqlserver) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,500** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_sqlserver) |

* ※ **ライセンスファイル名**: `DBAddIn_SqlServer.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\DBAddIn_SqlServer.License`（または `%USERPROFILE%\Desktop\Monaca\DBAddIn_SqlServer.License`、`DbEmulator` と共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [DBAddIn 本体 README](https://github.com/Monaca-App/DBAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
