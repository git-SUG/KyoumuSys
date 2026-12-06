# 釣り情報（iPhone 向け Web アプリ）

iPhone の Safari で開いて使う釣り情報アプリです。インストールは不要で、Safari の共有ボタンから「ホーム画面に追加」を選ぶとアプリのように起動できます。

## できること

| 機能 | 内容 | データの取得元 |
|---|---|---|
| 釣りポイント・漁港の検索 | 都道府県を選ぶと、漁港・釣り場・海水浴場・港・堤防の一覧を表示。名前・種別での絞り込み、現在地から近い順、お気に入り | OpenStreetMap（Overpass API）。7日間端末に保存 |
| 潮汐・月齢 | 1日の潮位グラフ、満潮・干潮の時刻と潮位、月の形、月齢、潮回り（大潮・中潮など）、日の出・日の入 | Open-Meteo Marine API。取れない地点では月と太陽の位置からの簡易推算。月齢は端末内で計算 |
| 気象 | 1時間ごとの風向（矢印）・平均風速・最大瞬間風速・降水量のグラフと表（今日・明日・明後日） | Open-Meteo Forecast API |
| 海底地形図 | 地点の地図に海底地形と等深線入りの海洋図を重ねて表示。重ねる濃さを調整可能 | Google Maps JavaScript API ＋ GEBCO WMS／Esri World Ocean Base |

## データ構造（app.js）

- `LocationData`：`pref`（都道府県）、`name`（釣りポイント名）、`lat`/`lon`（緯度経度）、`type`/`kind`（施設種別：漁港、海水浴場など）
- `WeatherData`：`t`（タイムスタンプ）、`windDir`（風向）、`windSpeed`（風速）、`gust`、`precip`（降水量）、`tide`（潮位）、`moonAge`（月齢）
- `MapLayer`：`kind`（`terrain` 地形データ／`contour` 海底等深線データ）、`tile`（タイル URL の作り方）

## 処理の流れ

1. 都道府県を選ぶ → Overpass API に問い合わせて、その都道府県の釣りポイント一覧を表示
2. 地点を選ぶ → Open-Meteo から気象データと潮位データを取り、グラフを描画
3. 同時に Google Maps を地点の緯度経度に合わせ、海底地形図を `ImageMapType` のレイヤーとして重ねる

## Google Maps API キーの設定

1. Google Cloud Console で「Maps JavaScript API」を有効にし、API キーを作ります。
2. キーの「アプリケーションの制限」を **HTTP リファラー** にし、公開先の URL（例：`https://<ユーザー名>.github.io/*`）だけを許可します。
3. アプリ右上の歯車から API キーを入力して保存します。キーはその端末の中だけに保存され、リポジトリには入りません。

キーを設定しないときは、OpenStreetMap の地図（Leaflet）に同じレイヤーを重ねて表示します。

## 公開方法（GitHub Pages）

リポジトリの Settings → Pages で、このブランチの `/(root)` を公開元にすると、
`https://<ユーザー名>.github.io/<リポジトリ名>/fishing/` で開けます。

## 注意

- 潮位はモデルによる予測値で、平均海面を基準にしています。港の潮位表（気象庁の潮位表など）とは基準面や時刻が数十分ずれることがあります。「簡易推算」と表示されているときは目安としてください。
- OpenStreetMap に登録されていない釣り場は一覧に出ません。
