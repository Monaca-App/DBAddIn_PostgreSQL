# 拡張サンプルガイド：DbAnalysis.PostgreSQL

## 概要
PostgreSQL 16 ロット管理・ON CONFLICT UPSERT 検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_PostgreSQL.csv`: `DbAnalysis.PostgreSQL` 向けシーケンス定義
* `DB_PostgreSQL.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `15432` / プリセット `Factory_QC`）
* `DB_PostgreSQL_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `QC_PostgreSQL_Prod` / 閲覧専用 `QC_PostgreSQL_RO`）
* `PostgreSQL_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_PostgreSQL.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `QC_PostgreSQL_Prod` を選択して `DB_PostgreSQL.csv` を実行します。
