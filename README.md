# xlsx2TeX2png

Excelファイル（.xlsx）の各セルをTeXコンパイルを介して個別のPNG画像として出力するツールです。

## 機能

- **セルごと変換**: 各セルを個別のPNG画像として出力
- **一括処理**: inputフォルダ内の全てのxlsxファイルを自動処理
- **設定**: スクリプト内で設定を変更

## 必要な環境

- Python 3.6以上
- LaTeX（pdflatex）
- ImageMagick（convertコマンド）

### macOSでのインストール

```bash
# Homebrewを使用
brew install --cask mactex
brew install imagemagick

# または、MacTeXとImageMagickを個別にインストール
```

### Ubuntu/Debianでのインストール

```bash
sudo apt-get update
sudo apt-get install texlive-full imagemagick
```

## セットアップ

1. 依存関係をインストール：
```bash
pip install -r requirements.txt
```

2. inputフォルダにxlsxファイルを配置

3. 設定を変更（必要に応じて）：
   - `xlsx2tex2png.py`の上部にある設定部分を編集

## 使用方法

### 基本的な使用方法（一括処理）

```bash
python xlsx2tex2png.py
```

このコマンドで、inputフォルダ内の全てのxlsxファイルが設定ファイルの内容に基づいて処理されます。

### 単一ファイル処理

```bash
python xlsx2tex2png.py --single sample.xlsx
```


### オプション説明

- `--single`: 単一ファイル処理（ファイル名を指定）
- `-o, --output`: 単一ファイル処理時の出力ファイル名（拡張子なし）

## 設定

スクリプトの上部にある設定部分を編集してください：

```python
# ===== 設定 =====
# ここで設定を変更してください
WIDTH = 800          # 画像の幅（ピクセル）
HEIGHT = 600         # 画像の高さ（ピクセル）
SHEET_NAME = 0       # シート名またはインデックス（0が最初のシート）
START_COL = 0        # 開始列（0ベース、Noneの場合は最初の列から）
END_COL = None       # 終了列（0ベース、Noneの場合は最後の列まで）
DPI = 600            # 画像の解像度（高いほど高画質、デフォルト: 600）

# 改行制御の設定
MAX_LINE_WIDTH = 60   # 1行の最大文字数（全角換算、目安）
MATH_THRESHOLD = 30   # この長さを超える数式は独立行に配置

# フォント設定（macOS用）
MAIN_FONT = "Hiragino Mincho ProN"  # メインフォント（明朝体）
# ================
```

### 設定項目の説明

- `WIDTH`: 画像の幅（ピクセル）
- `HEIGHT`: 画像の高さ（ピクセル）
- `SHEET_NAME`: シート名またはインデックス（0が最初のシート）
- `START_COL`: 開始列（0ベース、Noneの場合は最初の列から）
- `END_COL`: 終了列（0ベース、Noneの場合は最後の列まで）
- `DPI`: 画像の解像度（デフォルト: 600）。高い値ほど高画質になりますが、処理時間が増加します
- `MAX_LINE_WIDTH`: 1行の最大文字数（全角換算、デフォルト: 60）。この長さを超えるテキストは自動的に改行されます
- `MATH_THRESHOLD`: この長さを超える数式は独立した行に配置されます（デフォルト: 30）
- `MAIN_FONT`: 使用するフォント名（デフォルト: "Hiragino Mincho ProN"）
  - macOS: "Hiragino Mincho ProN" (ヒラギノ明朝、数学問題に最適)
  - macOS: "Yu Mincho" (游明朝)
  - Windows: "MS Mincho" (MS明朝)
  - Windows: "Yu Mincho" (游明朝)

### セルごと変換機能

- 各セルが個別のPNG画像として出力されます
- 出力ファイル名は `{元ファイル名}_R{行番号}_C{列番号}.png` の形式になります
- 例: `sample_R1_C1.png`, `sample_R1_C2.png`, `sample_R2_C1.png` など
- 空のセルは自動的にスキップされます

### 数式サポート

- **LaTeX数式記法をサポート**: セル内に`$...$`で囲まれた数式を記述できます
  - 例: `関数$y=ax^2+bx+c$について`
  - 例: `$\sin x + \cos x = 1$`
  - 例: `$a_{n+1} = 2a_n + 1$`（下付き文字）
  - 例: `$\frac{1}{2}$`（分数）
- **自動関数名修正**: `\sinx`のような記述を自動的に`\sin x`に修正
- **高画質レンダリング**: DPI 600の高解像度で数式を美しくレンダリング
- **白背景・中央配置**: すべての画像は白背景で、コンテンツは中央に配置されます
- **日本語対応**: 日本語テキストと数式の混在に対応

### 自動改行機能

- **インテリジェントな改行**: テキストが長い場合、適切な位置で自動的に改行されます
  - 句読点（、。）やスペースを考慮して、自然な位置で改行
  - `MAX_LINE_WIDTH`で1行の最大文字数を調整可能（デフォルト: 60文字）
  - 複数行の場合は中央揃えで表示
- **長い数式の独立表示**: 長い数式は自動的に独立した行に配置されます
  - `MATH_THRESHOLD`を超える数式は`\displaystyle`で独立行に表示
  - 短い数式はテキスト内にインライン表示
  - 例: 二次方程式の解の公式のような長い数式は、独立した行で大きく表示されます
- **幅のはみ出し防止**: テキストや数式が画像幅をはみ出さないように自動調整

## ディレクトリ構造

```
xlsx2TeX2png/
├── input/          # 入力xlsxファイルを配置
├── output/         # 出力PNG画像が保存される
├── xlsx2tex2png.py # メインスクリプト（設定も含む）
├── requirements.txt # 依存関係
└── README.md       # このファイル
```

## 使用例

### 基本的な使用例

1. `input/`フォルダにxlsxファイルを配置
2. `xlsx2tex2png.py`の設定部分で画像サイズや列範囲を調整（必要に応じて）
3. 以下のコマンドを実行：
```bash
python xlsx2tex2png.py
```
4. `output/`フォルダに各セルのPNG画像が生成される
   - `sample_R1_C1.png` (1行1列目)
   - `sample_R1_C2.png` (1行2列目)
   - `sample_R2_C1.png` (2行1列目)
   - など...

### 列範囲指定の例

特定の列のみを処理したい場合：
```python
START_COL = 2        # 3列目から開始
END_COL = 5          # 6列目まで（3,4,5,6列目を処理）
```

この場合、3列目から6列目までのセルのみがPNG画像として出力されます。

### 単一ファイル処理の例

1. `input/sample.xlsx`にExcelファイルを配置
2. 以下のコマンドを実行：
```bash
python xlsx2tex2png.py --single sample.xlsx
```
3. `output/`フォルダに各セルのPNG画像が生成される

## 注意事項

- LaTeXとImageMagickが正しくインストールされている必要があります
- 特殊文字（&, %, #, ^, _, {, }, ~, \）は自動的にエスケープされます
  - ただし、`$...$`で囲まれた数式内では、TeXの数式記法がそのまま使用されます
- 空のセルは自動的にスキップされます
- 長いテキストは自動的に改行されますが、`MAX_LINE_WIDTH`の設定で調整可能です
- 非常に長い数式は、画像サイズに収まらない場合があります。その場合は`WIDTH`や`HEIGHT`を大きくしてください
