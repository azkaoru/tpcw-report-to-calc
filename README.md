# tpcw-report-to-calc

tpcwのレポートをlibreofficeの一つのシートにまとめるプロジェクト。

##　概要

tpcwのreport(html)の内容は、各サーバごとのリソース情報は、ひとつのページにまとまっている。

複数のサーバで比較する際に、それぞれのページを開く必要がある。それぞれのページでスクロールして、リソースの画面を同じ高さにして目で比較している。

これをlibreofficeの一つのシートにまとめて表示したい。

tpcwのreportには、多くのリソースの画像があるため、libreofficeに表示する内容は、多くの情報が表示される。
デフォルトは、列名はServer1,Server2とサーバ名にして、リソース情報を示すpngやjpegを配置して、ひとつのシートで横並びで表示する。

オプションで必要最小限の情報を表示する。これは取得するリソースのカテゴリごとに表示する上限を設けて表示する。

シートへの出力例は、以下である。

Server1 , Server2,
CPU utilization (Time series graph),CPU utilization (Time series graph),
server1の画像(pngファイル),server1の画像(pngファイル)

tpcwのreportで表示しているサーバ名は以下である。

CL1,CL2,CL3,CL4,HOST,MASTER1,MASTER2,MASTER3,NODE1-AP1,NODE2-AP2,NODE3-DB,LB1,NFS1,WK-RSSLOGが表示されている行となる。

## 実装

TPC-W report の `index.html` を起点に各サーバのページをたどり、LibreOffice Calc で開ける単一シートの `.xlsx` を生成する。

- 1列目にリソース名を出力する
- 2列目以降にサーバごとの内容を横並びで出力する
- 先頭に `index.html` の内容、その次に `Performance(throughput/response)` ページの内容を出力し、そのあとに各サーバのリソース情報を出力する
- 画像はデフォルトで `280x210` px を上限に、セルごとに縮小して貼り付ける
- `--default-section-limit` と `--section-limit` でカテゴリごとの出力件数を制限できる
- 元レポート内に空の png がある場合は、画像の代わりに `[image unavailable]` をセル内に出力する

## セットアップ

```bash
python3 -m pip install -e .
```

## 使い方

### `sh` スクリプトでまとめて実行する

`_ref` 配下の tar.gz を展開し、そのまま Python エクスポータを実行するには次を使う。

```bash
sh scripts/run_tpcw_report_to_calc.sh
```

`_ref` に複数の tar.gz がある場合は、**すべてを順番に処理**する。正常終了した tar.gz は削除し、失敗した tar.gz はそのまま残す。

```bash
sh scripts/run_tpcw_report_to_calc.sh \
  _ref/F5-NGINXv5.3.4_CL28000_20260417_4.tar.gz
```

Python エクスポータのオプションも、そのまま後ろに渡せる。

```bash
sh scripts/run_tpcw_report_to_calc.sh \
  _ref/F5-NGINXv5.3.4_CL28000_20260417_4.tar.gz \
  --default-section-limit 2 \
  --section-limit "CPU utilization=1"
```

複数 tar.gz を明示することもできる。

```bash
sh scripts/run_tpcw_report_to_calc.sh \
  _ref/a.tar.gz \
  _ref/b.tar.gz
```

`--output` を使うと複数 tar.gz の出力先が衝突しやすいため、cron 運用では省略して既定の保存先を使う。

### cron で10分ごとに実行する

crontab を編集する。

```bash
crontab -e
```

次のように登録すると、10分ごとに `_ref` 配下の tar.gz を処理できる。

```cron
*/10 * * * * cd /path/to/tpcw-report-to-calc && /bin/sh scripts/run_tpcw_report_to_calc.sh >> /path/to/tpcw-report-to-calc/cron.log 2>&1
```

この設定では:

- `_ref` 配下の tar.gz を10分ごとに全件確認する
- 正常終了した tar.gz は削除する
- 生成された `.xlsx` は各 report ディレクトリの隣に保存する
- 実行ログは `cron.log` に追記する

### 手動で `_ref` の tar.gz を展開して実行する

```bash
mkdir -p _ref/F5-NGINXv5.3.4_CL28000_20260417_4
tar -xzf _ref/F5-NGINXv5.3.4_CL28000_20260417_4.tar.gz -C _ref/F5-NGINXv5.3.4_CL28000_20260417_4
```

### 全件を1シートに出力する

```bash
python3 -m tpcw_report_to_calc \
  _ref/F5-NGINXv5.3.4_CL28000_20260417_4/opt/tpcw/report/20260417_4/OSSC
```

生成されるシート名は、tpcw report のパスで `opt` の上位フォルダ名から自動取得する。31文字を超える場合は、Excel互換のため先頭31文字に切り詰める。上記のサンプルでは `F5-NGINXv5.3.4_CL28000_20260417` になる。

`--output` を省略した場合の保存ファイル名もこのシート名を使い、`_ref/F5-NGINXv5.3.4_CL28000_20260417_4/opt/tpcw/report/20260417_4/F5-NGINXv5.3.4_CL28000_20260417.xlsx` に保存する。

### カテゴリごとに件数を絞って出力する

```bash
python3 -m tpcw_report_to_calc \
  _ref/F5-NGINXv5.3.4_CL28000_20260417_4/opt/tpcw/report/20260417_4/OSSC \
  --output ./tpcw-report-lite.xlsx \
  --default-section-limit 2 \
  --section-limit "CPU utilization=1" \
  --section-limit "Memory information=2"
```

### 生成した `.xlsx` を LibreOffice Calc で開く

GUI で開く場合は、LibreOffice Calc を起動して `ファイル` -> `開く` から生成した `.xlsx` を選ぶ。

コマンドラインから開く場合:

```bash
libreoffice --calc \
  _ref/F5-NGINXv5.3.4_CL28000_20260417_4/opt/tpcw/report/20260417_4/F5-NGINXv5.3.4_CL28000_20260417.xlsx
```

## テスト

```bash
python3 -m unittest discover -s tests -v
```

単体で1件だけ実行する場合:

```bash
python3 -m unittest tests.test_exporter.ExporterTest.test_export_generates_single_sheet_workbook -v
```
