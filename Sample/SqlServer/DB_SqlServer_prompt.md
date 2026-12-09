# 拡張サンプルガイド：DbAnalysis.SqlServer

## 概要
SQL Server (TDS) 工場 MES 連携・UPSERT 検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_SqlServer.csv`: `DbAnalysis.SqlServer` 向けシーケンス定義
* `DB_SqlServer.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `11433` / プリセット `Factory_QC`）
* `DB_SqlServer_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `MES_SqlServer_Prod` / 閲覧専用 `MES_SqlServer_ReadOnly`）
* `SqlServer_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_SqlServer.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `MES_SqlServer_Prod` を選択して `DB_SqlServer.csv` を実行します。
