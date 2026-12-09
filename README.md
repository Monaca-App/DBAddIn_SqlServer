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

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
