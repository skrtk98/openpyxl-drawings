# openpyxl-drawings

[![CI](https://github.com/skrtk98/openpyxl-drawings/actions/workflows/ci.yml/badge.svg)](https://github.com/skrtk98/openpyxl-drawings/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/openpyxl-drawings.svg)](https://pypi.org/project/openpyxl-drawings/)
[English](README.md) | [日本語](README.ja.md)

openpyxl で、ワークシート上の図形（オートシェイプ・テキストボックス・コネクタ・グループ）と画像を読み取れるようにするライブラリです。画像の読み取りに Pillow は不要です。

## インストール

```sh
pip install openpyxl-drawings
```

Python 3.10 以上と openpyxl 3.1.5 以上が必要です。

> [!NOTE]
> このライブラリは openpyxl の内部 API に依存しており、openpyxl 3.1.5 でテストしています。将来のメジャーリリース（4.0 など）では内部 API が変更・削除される可能性があります。互換性を固定したい場合は、プロジェクト側で `openpyxl<4` を指定してください。

## 使い方

`openpyxl.load_workbook` の代わりに `openpyxl_drawings.load_workbook` を使うと、各ワークシートに図形用と画像用のプロパティとメソッドが追加されます。セルの読み書きは openpyxl の API をそのまま使えます。

```python
from pathlib import Path

from openpyxl_drawings import load_workbook

wb = load_workbook("book.xlsx")
ws = wb["Sheet1"]

# 図形
for shape in ws.iter_drawings():  # グループ内も含めた全図形（深さ優先）
    print(shape.name, shape.kind, shape.anchor.start.coordinate, shape.text)

box = ws.get_drawing("TextBox 1")  # 名前で取得（無ければ KeyError）
print(box.html)  # インラインスタイル付きのテキスト（HTML）

# 画像
out = Path("images")
out.mkdir(exist_ok=True)
for i, image in enumerate(ws.images, start=1):
    if image.part is None:  # リンク画像（image.link）や欠損
        continue
    image.save(out / f"image_{i}.{image.format}")
```

### 図形

| API | 内容 |
|---|---|
| `ws.drawings` | トップレベル図形の tuple（文書順） |
| `ws.iter_drawings()` | グループ内を含む全図形 |
| `ws.get_drawing(name)` | 名前が一致する最初の図形 |
| `DrawingShape.children` / `.walk()` | グループの子 / 自身と子孫 |

`DrawingShape` の主な属性: `id`, `name`, `kind`（`shape` / `text_box` / `connector` / `group`）, `text`, `html`, `anchor`, `transform`, `fill`, `line`, `geometry`, `hidden`, `description`。

`text` は段落を改行でつないだ文字列で、段落内の改行（`a:br`）とフィールド（`a:fld`）の文字も含みます。テキスト本体（`txBody`）を持たない図形では `None` です。

`html` は同じテキストをインラインスタイル付きの HTML フラグメントにしたものです。段落の配置（`a:pPr/@algn`）を `<p style="text-align: ...">` に、文字単位の書式（`a:rPr` と段落の既定値 `a:pPr/a:defRPr`）を `<span style="...">` に反映し、`a:br` は `<br>` になります。テキストは HTML エスケープされます。

対応する書式は、フォントサイズ（`sz`）、太字（`b`）、斜体（`i`）、下線（`u`）、取り消し線（`strike`）、上付き・下付き（`baseline`）、フォント（`a:latin` / `a:ea` / `a:cs`）、sRGB / システム色（`srgbClr` / `sysClr`）です。`a:latin` / `a:ea` / `a:cs` は、`font-family` へこの順の候補として並べます（CSS には文字種別にフォントを選ぶ仕組みがないため、文字種別の指定を再現するものではなく近似です）。

```html
<p style="text-align: center"><span style="font-size: 18pt; font-weight: bold; color: #FF0000">Hello</span><br>World</p>
```

HTML で折り畳まれる空白（連続する空白、行頭・行末の空白、`a:t` 内の改行）を含む段落には `white-space: pre-wrap` を付与し、空の段落は `<p><br></p>` とします。

図形に直接指定された書式のみを読みます。テーマ色（`schemeClr`）、テーマフォント参照（`+mn-lt` など）、継承されるリスト・プレースホルダーのスタイル、色の透明度などの修飾（`alpha` など）は解決しません。テキスト本体が無い図形では `html` は `None` です。

### 画像

| API | 内容 |
|---|---|
| `ws.images` | グループ内も含む全画像の tuple（文書順） |
| `ws.iter_images()` | 同上のイテレータ |
| `ws.get_image(name)` | 名前が一致する最初の画像 |
| `SheetImage.save(path)` | 埋め込み画像をそのままファイルに書き出す |

`SheetImage` の主な属性: `id`, `name`, `description`（代替テキスト）, `title`, `hidden`, `anchor`, `transform`, `crop`, `group`（直近のグループ名）, `part`, `svg_part`, `link`, `data`, `format`。

`ImagePart` はパッケージ内の画像ファイル（`path`, `content_type`, `data`, `filename`, `extension`, `format`）です。同じファイルを表示する画像同士は同じ `ImagePart` を共有します。SVG 画像では `part` が Excel の保存する PNG 代替画像、`svg_part` が SVG 本体です。

openpyxl 本体の `ws._images` と比べて、次の画像も読み取れます。

- Pillow が無い環境の画像（openpyxl 本体はすべて破棄する）
- WMF や Pillow で開けない形式（EMF など）の画像
- グループ内の 2 つ目以降の画像（openpyxl 本体はグループ内の画像を 1 つしか読まない）
- openpyxl 本体が解析に失敗する描画パーツの画像

### 共通

長さはすべて EMU（914400 EMU = 1 inch）、`CellMarker.row` / `column` は `Cell` と同じ 1 始まりです。グループ内の図形と画像の `anchor` は、そのグループのものを返します。パッケージのバージョンは `openpyxl_drawings.__version__` で取得できます。

## 制限

- 読み取り専用です。openpyxl は図形を書き出さないため、`wb.save()` すると図形は失われます。保存時に画像が残るかは openpyxl 本体の挙動（Pillow の有無など）に従います。
- `read_only=True` には対応していません。`openpyxl.load_workbook` との差し替え互換性を保つため引数は受け付けますが、`True` を渡すと `ValueError` を送出します。
- グラフは対象外です（openpyxl 本体の `ws._charts` で読めます）。
- 図形の `fill` / `line` は図形に直接指定された値のみで、テーマのスタイル（`xdr:style`）は解決しません。`html` の色とフォントも同様に、テーマ色（`schemeClr`）、テーマフォント参照、色の修飾（`alpha` など）は解決しません。
- 画像は `xdr:pic` だけが対象です。図形の塗りつぶし画像、セル内画像（`IMAGE` 関数・セルに配置）、背景画像、ヘッダー/フッター画像、チャートシート上の画像は含みません。
- 画像の変換（形式変換およびトリミングの適用）は行いません。`data` は格納されたままのバイト列です。

## 開発

[uv](https://docs.astral.sh/uv/) を使ってテスト・lint・型検査を実行できます。

```sh
uv sync
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy
```

リリースは [GitHub CLI](https://cli.github.com/) で行います。コミットメッセージは [Conventional Commits](https://www.conventionalcommits.org/) に従います。バージョン `X.Y.Z` をリリースする手順は次のとおりです。

```sh
uv version --bump minor   # patch / major も可。pyproject.toml と uv.lock を更新する
git commit -am "chore: release vX.Y.Z"
git push
gh release create "vX.Y.Z" --title "vX.Y.Z" --generate-notes
```

GitHub Release を公開すると `publish.yml` が起動し、タグと `uv version --short` の一致を確認したうえでテストと lint を実行し、配布物をビルドして Trusted Publishing で PyPI に公開します。

## ライセンス

MIT
