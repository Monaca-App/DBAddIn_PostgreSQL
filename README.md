<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_PostgreSQL - PostgreSQL / TimescaleDB 連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Planned%20(Phase%201)-yellow.svg)]()

## 📖 概要

**DBAddIn_PostgreSQL** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **PostgreSQL（および TimescaleDB 拡張）専用アドオン（`DbAnalysis.PostgreSQL.dll`）** です。

高信頼オープンソース RDB である PostgreSQL に対し、Pure .NET ドライバ（`Npgsql`）による完全非同期接続で、標準 `.xlsx` ワークシートから VBA マクロ不要の規格マスタ取得・測定値自動登録・過去ロット統計抽出・エビデンス BLOB 保存を実現します。`JSONB` や `timestamptz`、時系列拡張 TimescaleDB との親和性が高く、オンプレミス工場サーバからクラウド環境（RDS / Supabase 等）まで幅広く対応します。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは現在設計・開発中（Phase 1 / MVP 予定）の公開予定製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_PostgreSQL.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作予定）として提供されます。詳細マニュアルは **[PostgreSQL 取扱説明書](./Manual/PostgreSQL/PostgreSQL取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **Pure .NET（`Npgsql`）同梱によるドライバ不要・完全非同期接続**
   * 別途 ODBC ドライバやクライアントツールをインストールすることなく、SSL/TLS 暗号化通信を含む PostgreSQL 接続を完結できます。
2. **PostgreSQL 固有機能（`ON CONFLICT DO UPDATE`・`JSONB`・`timestamptz`・TimescaleDB）対応**
   * `Db_Upsert` は `ON CONFLICT DO UPDATE` へ自動変換。検査項目が品種ごとに可変なデータも `JSONB` で柔軟に格納でき、TimescaleDB による長時間時系列データの高速集計にも対応します。
3. **3 重セキュリティガード ＆ オフライン退避キュー標準対応**
   * DPAPI 暗号化プロファイル・パラメータ化クエリ強制・Read-Only ガード・SHA-256 監査ハッシュ、および LAN 断絶時のローカル SQLite 退避・復旧時冪等再送をそのまま利用できます。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 14 コマンド）

| コマンド群 | コマンド名 | PostgreSQL における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | PostgreSQL / TimescaleDB 非同期接続・トランザクション制御 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`ON CONFLICT DO UPDATE` による更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | `LIMIT` 制限付き高速抽出・2 次元配列展開、JSONB / 時系列集計クエリ |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | `bytea` カラムへの画像・波形保存、オフライン退避キュー再送 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **同梱プロバイダ** | `Npgsql`（.NET Framework 4.8 対応・外部クライアント不要） |
| **対応ライセンス** | `DBAddIn_PostgreSQL.License`（未配置時は 10 分間試用モード予定） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Phase 1** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **Phase 1** | **`DBAddIn_PostgreSQL`** *(本ページ)* | PostgreSQL（＋ TimescaleDB） | 本ページ |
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
