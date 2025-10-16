import pandas as pd
import os
import sys
import argparse
import subprocess
import tempfile
import shutil
from pathlib import Path
import re

# ===== 設定 =====
WIDTH = 2000          # 画像の幅（ピクセル）
HEIGHT = 1600         # 画像の高さ（ピクセル）
DPI = 600            # 画像の解像度（高いほど高画質）

# 複数のシート・列セットを指定
# 各セットは (シート名, 開始列, 終了列) のタプル
# 終了列がNoneの場合は最後の列まで処理
SHEET_COLUMN_SETS = [
    ("Sheet1","Start","End"),
    ("Sheet2","Start","End"),
    ("Sheet3","Start","End"),
    ("Sheet4","Start","End"),
    ("Sheet5","Start","End"),
    ("Sheet6","Start","End"),
    ("Sheet7","Start","End"),
    ("Sheet8","Start","End"),
    ("Sheet9","Start","End"),
    ("Sheet10","Start","End"),
]

# 改行制御の設定
MAX_LINE_WIDTH = 50   # 1行の最大文字数（全角換算、目安）
MATH_THRESHOLD = 30   # この長さを超える数式は独立行に配置

# フォント設定（macOS用）
MAIN_FONT = "Hiragino Mincho ProN"  # メインフォント（明朝体）
# 他のフォント例:
# - "Hiragino Mincho ProN" (ヒラギノ明朝、数学問題に最適)
# - "Yu Mincho" (游明朝)
# - "MS Mincho" (MS明朝、Windows用)
# ================


class XlsxToTeXToPng:
    def __init__(self, input_dir="input", output_dir="output"):
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        
        # 出力ディレクトリが存在しない場合は作成
        self.output_dir.mkdir(exist_ok=True)
        
        # 設定の妥当性チェック
        self.validate_config()
    
    def validate_config(self):
        """設定の妥当性をチェックする"""
        if not SHEET_COLUMN_SETS:
            raise ValueError("SHEET_COLUMN_SETSが空です。少なくとも1つのシート・列セットを指定してください。")
        
        for i, (sheet_name, start_col, end_col) in enumerate(SHEET_COLUMN_SETS):
            if not sheet_name:
                raise ValueError(f"セット {i+1}: シート名が空です")
            
            # 列指定の妥当性チェック
            try:
                if start_col is not None:
                    self.column_to_index(start_col)
                if end_col is not None:
                    self.column_to_index(end_col)
            except ValueError as e:
                raise ValueError(f"セット {i+1}: {e}")
            
            # 開始列と終了列の順序チェック
            if start_col is not None and end_col is not None:
                start_idx = self.column_to_index(start_col)
                end_idx = self.column_to_index(end_col)
                if start_idx > end_idx:
                    raise ValueError(f"セット {i+1}: 開始列({start_col})が終了列({end_col})より後ろにあります")
    
    def column_to_index(self, column):
        """
        列指定を数値インデックスに変換する
        
        Args:
            column (str or int): 列指定（アルファベット: "A", "B", "C"... または数値: 0, 1, 2...）
        
        Returns:
            int: 0ベースの列インデックス
        """
        if column is None:
            return None
        
        if isinstance(column, int):
            return column
        
        if isinstance(column, str):
            # アルファベット列指定を数値に変換
            column = column.upper().strip()
            if not column.isalpha():
                raise ValueError(f"無効な列指定: {column}")
            
            result = 0
            for char in column:
                result = result * 26 + (ord(char) - ord('A') + 1)
            return result - 1  # 0ベースに変換
        
        raise ValueError(f"無効な列指定: {column}")
    
    def index_to_column(self, index):
        """
        数値インデックスをアルファベット列指定に変換する
        
        Args:
            index (int): 0ベースの列インデックス
        
        Returns:
            str: アルファベット列指定（"A", "B", "C"...）
        """
        if index is None:
            return None
        
        result = ""
        while index >= 0:
            result = chr(ord('A') + (index % 26)) + result
            index = index // 26 - 1
            if index < 0:
                break
        return result
    
    
    def get_xlsx_files(self):
        """inputフォルダ内のxlsxファイル一覧を取得"""
        xlsx_files = list(self.input_dir.glob("*.xlsx"))
        # 一時ファイル（~$で始まるファイル）を除外
        xlsx_files = [f for f in xlsx_files if not f.name.startswith("~$")]
        return xlsx_files
    
    def read_xlsx(self, file_path, sheet_name=0):
        """
        xlsxファイルを読み込む（空のセルに達したら処理終了）
        
        Args:
            file_path (str): xlsxファイルのパス
            sheet_name (int or str): シート名またはインデックス
        
        Returns:
            pandas.DataFrame: 読み込んだデータ
        """
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
            
            # 空のセルを検出して終了行を決定
            actual_end_row = 0
            for i in range(len(df)):
                # 行の全てのセルが空（NaN）かチェック
                row_data = df.iloc[i]
                if row_data.isna().all() or (row_data == '').all():
                    break
                actual_end_row = i + 1
            
            return df.iloc[0:actual_end_row]
        except Exception as e:
            print(f"エラー: xlsxファイルの読み込みに失敗しました: {e}")
            return None
    
    
    def cell_to_tex(self, cell_content):
        """
        単一セルの内容をTeX形式に変換する
        
        Args:
            cell_content (str): セルの内容
        
        Returns:
            str: TeX形式の文字列
        """
        if not cell_content or str(cell_content).strip() == "":
            return ""
        
        # セルの内容を処理（数式を保護してエスケープ）
        processed_content = self.process_cell_content(str(cell_content).strip())
        
        # 直接コンテンツを返す（tabular環境は使わない）
        return processed_content
    
    def convert_cells_to_png(self, df, base_output_name, sheet_name, start_col, end_col, width=800, height=600):
        """
        DataFrameの各セルを個別のPNG画像に変換する
        
        Args:
            df (pandas.DataFrame): 変換するデータフレーム
            base_output_name (str): 出力ファイル名のベース
            sheet_name (str): シート名
            start_col (str or int): 開始列（アルファベット指定: A, B, C... または数値: 0, 1, 2...）
            end_col (str or int or None): 終了列（アルファベット指定: A, B, C... または数値: 0, 1, 2...、Noneの場合は最後の列まで）
            width (int): 画像の幅（ピクセル）
            height (int): 画像の高さ（ピクセル）
        
        Returns:
            int: 成功したセル数
        """
        if df is None or df.empty:
            return 0
        
        # 列の範囲を決定（アルファベット指定を数値に変換）
        start_col_idx = self.column_to_index(start_col) if start_col is not None else 0
        if end_col is not None:
            end_col_idx = self.column_to_index(end_col) + 1  # スライス用に+1
            end_col_idx = min(end_col_idx, len(df.columns))
        else:
            end_col_idx = len(df.columns)  # 最後の列まで
        
        
        # 指定された列の範囲でDataFrameをスライス
        df_filtered = df.iloc[:, start_col_idx:end_col_idx]
        
        
        # 出力フォルダを作成（シート名_列アルファベット）
        start_col_display = self.index_to_column(start_col_idx)
        if end_col is not None:
            end_col_display = self.index_to_column(self.column_to_index(end_col))
        else:
            end_col_display = self.index_to_column(len(df.columns) - 1)
        
        folder_name = f"{sheet_name}_{start_col_display}"
        output_folder = self.output_dir / folder_name
        
        # 既存のフォルダがある場合は削除
        if output_folder.exists():
            
            shutil.rmtree(output_folder)
        
        # 新しいフォルダを作成
        output_folder.mkdir(parents=True, exist_ok=True)
        
        
        success_count = 0
        total_cells = df_filtered.size
        
        
        
        for row_idx, row in df_filtered.iterrows():
            for col_idx, cell in enumerate(row):
                if pd.isna(cell) or str(cell).strip() == "":
                    continue
                
                # セルをTeXに変換
                tex_content = self.cell_to_tex(cell)
                if not tex_content:
                    
                    continue
                
                # 実際の列番号を計算（元のDataFrameでの列番号）
                actual_col_idx = start_col_idx + col_idx
                
                # 出力ファイル名を生成（行番号のみ）
                output_name = f"{row_idx+1}"
                output_path = output_folder / f"{output_name}.png"
                
                
                
                # TeXをPNGに変換
                if self.tex_to_png(tex_content, output_path, width, height, DPI):
                    success_count += 1
                    
        
        
        return success_count
    
    def convert_single_column_range(self, df, base_output_name, sheet_name, start_col, end_col, width=800, height=600):
        """
        列範囲を処理し、各列ごとに個別のフォルダを作成する
        
        Args:
            df (pandas.DataFrame): 変換するデータフレーム
            base_output_name (str): 出力ファイル名のベース
            sheet_name (str): シート名
            start_col (str or int): 開始列
            end_col (str or int or None): 終了列
            width (int): 画像の幅（ピクセル）
            height (int): 画像の高さ（ピクセル）
        
        Returns:
            int: 成功したセル数
        """
        if df is None or df.empty:
            return 0
        
        # 列の範囲を決定
        start_col_idx = self.column_to_index(start_col) if start_col is not None else 0
        if end_col is not None:
            end_col_idx = self.column_to_index(end_col) + 1
            end_col_idx = min(end_col_idx, len(df.columns))
        else:
            end_col_idx = len(df.columns)
        
        total_success = 0
        
        # 各列を個別に処理
        for col_idx in range(start_col_idx, end_col_idx):
            col_display = self.index_to_column(col_idx)
            
            # フォルダ名を生成（シート名_列アルファベット）
            folder_name = f"{sheet_name}_{col_display}"
            output_folder = self.output_dir / folder_name
            
            # 既存のフォルダがある場合は削除
            if output_folder.exists():
                shutil.rmtree(output_folder)
            
            # 新しいフォルダを作成
            output_folder.mkdir(parents=True, exist_ok=True)
            
            # この列のデータを取得
            column_data = df.iloc[:, col_idx]
            
            success_count = 0
            total_cells = len(column_data)
            
            for row_idx, cell in enumerate(column_data):
                if pd.isna(cell) or str(cell).strip() == "":
                    continue
                
                # セルをTeXに変換
                tex_content = self.cell_to_tex(cell)
                if not tex_content:
                    continue
                
                # 出力ファイル名を生成（行番号のみ）
                output_name = f"{row_idx+1}"
                output_path = output_folder / f"{output_name}.png"
                
                # TeXをPNGに変換
                if self.tex_to_png(tex_content, output_path, width, height, DPI):
                    success_count += 1
            
            total_success += success_count
        
        return total_success
    
    def estimate_text_width(self, text):
        """
        テキストの視覚的な幅を推定する（全角文字=2、半角文字=1）
        
        Args:
            text (str): 推定するテキスト
        
        Returns:
            int: 推定幅
        """
        width = 0
        for char in text:
            # 全角文字（日本語、中国語、韓国語など）
            if ord(char) > 0x3000:
                width += 2
            else:
                width += 1
        return width
    
    def split_into_elements(self, text):
        """
        テキストを要素（通常テキスト、数式）に分割する
        
        Args:
            text (str): 分割するテキスト
        
        Returns:
            list: (type, content, original) のタプルのリスト
                  type: 'text' または 'math'
        """
        elements = []
        current_pos = 0
        
        # 数式部分（$...$）を見つける
        for match in re.finditer(r'\$[^$]+\$', text):
            # 数式の前のテキスト部分
            if match.start() > current_pos:
                text_part = text[current_pos:match.start()]
                elements.append(('text', text_part, text_part))
            
            # 数式部分
            math_content = match.group(0)
            elements.append(('math', math_content, math_content))
            current_pos = match.end()
        
        # 残りのテキスト
        if current_pos < len(text):
            text_part = text[current_pos:]
            elements.append(('text', text_part, text_part))
        
        return elements
    
    def wrap_text_with_breaks(self, text):
        """
        テキストを適切な幅で改行する
        長い数式は独立した行に配置する
        
        Args:
            text (str): 処理するテキスト
        
        Returns:
            str: 改行を含むTeXテキスト
        """
        # テキストを要素に分割
        elements = self.split_into_elements(text)
        
        lines = []
        current_line = []
        current_width = 0
        
        for elem_type, content, original in elements:
            if elem_type == 'math':
                # 数式の長さを推定
                math_width = self.estimate_text_width(content)
                
                # 長い数式の場合
                if math_width > MATH_THRESHOLD:
                    # 現在の行に内容があれば、それを保存
                    if current_line:
                        lines.append(''.join(current_line))
                        current_line = []
                        current_width = 0
                    
                    # 数式を独立した行として追加（displaystyleを使用）
                    # インライン数式を display モードに変換
                    display_math = content.replace('$', '')
                    lines.append(f'$\\displaystyle {display_math}$')
                else:
                    # 短い数式：現在の行に追加できるかチェック
                    if current_width + math_width > MAX_LINE_WIDTH:
                        # 行が満杯なので改行
                        if current_line:
                            lines.append(''.join(current_line))
                            current_line = []
                            current_width = 0
                    
                    current_line.append(content)
                    current_width += math_width
            
            else:  # text
                # テキストを処理（エスケープ）
                processed = self.escape_tex_chars(content)
                text_width = self.estimate_text_width(content)
                
                # テキストが長すぎる場合、適切な位置で分割
                words = self.split_text_smartly(content)
                
                for word in words:
                    word_processed = self.escape_tex_chars(word)
                    word_width = self.estimate_text_width(word)
                    
                    if current_width + word_width > MAX_LINE_WIDTH:
                        # 行が満杯なので改行
                        if current_line:
                            lines.append(''.join(current_line))
                            current_line = []
                            current_width = 0
                    
                    current_line.append(word_processed)
                    current_width += word_width
        
        # 最後の行を追加
        if current_line:
            lines.append(''.join(current_line))
        
        # 行を結合（段落区切りで改行）
        # 単一行の場合はそのまま返す
        if len(lines) == 0:
            return ''
        elif len(lines) == 1:
            return lines[0]
        else:
            # 複数行の場合は、center環境とtabular環境を使用（中央揃え）
            rows = [line for line in lines if line.strip()]
            return '\\begin{center}\n\\begin{tabular}{@{}c@{}}' + '\n' + ' \\\\\n'.join(rows) + '\n\\end{tabular}\n\\end{center}'
    
    def split_text_smartly(self, text):
        """
        テキストを適切な単位で分割する（句読点、スペースなどを考慮）
        
        Args:
            text (str): 分割するテキスト
        
        Returns:
            list: 分割されたテキストのリスト
        """
        # 句読点やスペースで分割しつつ、区切り文字も保持
        parts = re.split(r'([、。，．,.\s]+)', text)
        result = []
        
        for i in range(0, len(parts), 2):
            if i < len(parts):
                chunk = parts[i]
                if i + 1 < len(parts):
                    chunk += parts[i + 1]  # 区切り文字を追加
                if chunk.strip():
                    result.append(chunk)
        
        return result if result else [text]
    
    def escape_tex_chars(self, text):
        """
        TeX特殊文字をエスケープする
        
        Args:
            text (str): エスケープするテキスト
        
        Returns:
            str: エスケープされたテキスト
        """
        special_chars = {
            '\\': '\\textbackslash{}',
            '&': '\\&',
            '%': '\\%',
            '#': '\\#',
            '~': '\\textasciitilde{}',
            '^': '\\textasciicircum{}',
            '_': '\\_',
            '{': '\\{',
            '}': '\\}',
        }
        
        for char, replacement in special_chars.items():
            text = text.replace(char, replacement)
        
        return text
    
    def fix_math_content(self, math_content):
        """
        数式内容を修正する（関数名の後にスペースを追加、変数の補正など）
        
        Args:
            math_content (str): 数式内容（$を含む）
        
        Returns:
            str: 修正された数式内容
        """
        # 数式の内容部分を取得（$を除く）
        if math_content.startswith('$') and math_content.endswith('$'):
            inner_content = math_content[1:-1]
        else:
            inner_content = math_content
        
        # 1) 未バックスラッシュの関数名を補正（例: sinx -> \sin x, loga -> \log a）
        #   - sin, cos, tan は末尾が "h"（sinh, cosh, tanh）で始まる語は除外
        for func in ['sin', 'cos', 'tan']:
            pattern = rf'(?<!\\)\b{func}(?!h)'
            inner_content = re.sub(pattern, rf'\\{func}', inner_content)

        # よく使う他の関数（ハイパボリックでないもの）も補正
        for func in ['log', 'ln', 'exp']:
            pattern = rf'(?<!\\)\b{func}'
            inner_content = re.sub(pattern, rf'\\{func}', inner_content)

        # 2) 関数名の直後が変数・数字・別の制御綴（\\alpha など）の場合にスペースを補う
        space_fix_targets = ['sin', 'cos', 'tan', 'log', 'ln', 'exp', 'sqrt', 'lim', 'max', 'min']
        for func in space_fix_targets:
            # 直後が英字/数字のとき（例: \\sinx, \\log10 -> それぞれ " ")
            inner_content = re.sub(rf'(\\{func})([A-Za-z0-9])', rf'\1 \2', inner_content)
            # 直後が別の制御綴（例: \\sin\\alpha -> "\\sin \\alpha"）
            inner_content = re.sub(rf'(\\{func})(\\[A-Za-z]+)', rf'\1 \2', inner_content)

        # 3) 変数の補正：数式内の単独の変数（x, y, z等）を適切に処理
        # ただし、既に$で囲まれている場合は除外
        inner_content = self.fix_variables_in_math(inner_content)

        # 4) よくあるUnicode記号をTeXに置換（数式内のみ）
        unicode_to_tex = {
            '×': r'\\times ',
            '·': r'\\cdot ',
            '∙': r'\\cdot ',
            '・': r'\\cdot ',
            '÷': r'\\div ',
            '±': r'\\pm ',
            '∓': r'\\mp ',
            '∞': r'\\infty ',
            'π': r'\\pi ',
            '≤': r'\\leq ',
            '≦': r'\\leq ',
            '≥': r'\\geq ',
            '≧': r'\\geq ',
            '≠': r'\\ne ',
            '≈': r'\\approx ',
            '≒': r'\\simeq ',
            '→': r'\\to ',
            '←': r'\\leftarrow ',
            '↔': r'\\leftrightarrow ',
            '⇒': r'\\Rightarrow ',
            '⇔': r'\\Leftrightarrow ',
            '∈': r'\\in ',
            '∋': r'\\ni ',
            '⊂': r'\\subset ',
            '⊆': r'\\subseteq ',
            '⊃': r'\\supset ',
            '⊇': r'\\supseteq ',
            '∪': r'\\cup ',
            '∩': r'\\cap ',
            '°': r'^\\circ',
            '（': '(',
            '）': ')',
        }
        for uni, tex in unicode_to_tex.items():
            inner_content = inner_content.replace(uni, tex)

        # 元の形式に戻す
        if math_content.startswith('$') and math_content.endswith('$'):
            return f'${inner_content}$'
        else:
            return inner_content
    
    def fix_variables_in_math(self, math_content):
        """
        数式内の変数を適切に処理する
        
        Args:
            math_content (str): 数式内容（$を含まない）
        
        Returns:
            str: 修正された数式内容
        """
        # 一般的な変数名のリスト（数学でよく使われる変数）
        common_variables = ['x', 'y', 'z', 'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l', 'm', 'n', 'o', 'p', 'q', 'r', 's', 't', 'u', 'v', 'w']
        
        # 数式内の変数を適切に処理
        # 変数が単独で存在し、前後に英数字や記号がない場合のみ処理
        for var in common_variables:
            # 変数が単独で存在する場合（前後に英数字や記号がない場合）
            # ただし、既にバックスラッシュで始まる場合は除外
            pattern = rf'(?<![A-Za-z0-9\\])\b{var}\b(?![A-Za-z0-9])'
            
            # 置換処理：変数をそのまま保持（数式内では変数はそのまま書く）
            # この関数では変数の補正は行わず、元の変数を保持
            pass
        
        return math_content
    
    def process_cell_content(self, text):
        """
        セルの内容を処理する
        数式部分（$...$で囲まれた部分）は保持し、それ以外をエスケープする
        適切な位置で改行を挿入する
        
        Args:
            text (str): セルの内容
        
        Returns:
            str: 処理された文字列
        """
        # まず数式を修正
        text = re.sub(r'\$[^$]+\$', lambda m: self.fix_math_content(m.group(0)), text)
        
        # 数式でない部分で変数が単独で存在する場合の補正
        text = self.fix_standalone_variables(text)
        
        # テキストを適切に改行
        result = self.wrap_text_with_breaks(text)
        
        return result
    
    def fix_standalone_variables(self, text):
        """
        数式外で単独で存在する変数を適切に処理する
        
        Args:
            text (str): 処理するテキスト
        
        Returns:
            str: 修正されたテキスト
        """
        # 一般的な変数名のリスト
        common_variables = ['x', 'y', 'z', 'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l', 'm', 'n', 'o', 'p', 'q', 'r', 's', 't', 'u', 'v', 'w']
        
        # 関数名として使われる可能性が高い文字を除外
        function_names = ['f', 'g', 'h']
        
        # 数式部分を一時的に保護
        math_parts = []
        protected_text = text
        
        # 数式部分を抽出して保護
        for i, match in enumerate(re.finditer(r'\$[^$]+\$', text)):
            placeholder = f"__MATH_PLACEHOLDER_{i}__"
            math_parts.append(match.group(0))
            protected_text = protected_text.replace(match.group(0), placeholder, 1)
        
        # 数式外の部分で変数を処理
        for var in common_variables:
            # 関数名として使われる可能性が高い場合は除外
            if var in function_names:
                # より厳密な条件：前が英字でない、後が英字・数字・括弧でない
                pattern = rf'(?<![A-Za-z0-9\\$]){var}(?![A-Za-z0-9\\$\(])'
            else:
                # 一般的な変数：前が英字でない、後が英字・数字でない
                pattern = rf'(?<![A-Za-z0-9\\$]){var}(?![A-Za-z0-9\\$])'
            
            protected_text = re.sub(pattern, f'${var}$', protected_text)
        
        # 保護した数式部分を復元
        for i, math_part in enumerate(math_parts):
            placeholder = f"__MATH_PLACEHOLDER_{i}__"
            protected_text = protected_text.replace(placeholder, math_part)
        
        return protected_text
    
    def tex_to_png(self, tex_content, output_path, width=400, height=300, dpi=600):
        """
        TeXコンテンツをPNG画像に変換する
        
        Args:
            tex_content (str): TeXコンテンツ
            output_path (str): 出力ファイルパス
            width (int): 画像の幅（ピクセル）
            height (int): 画像の高さ（ピクセル）
            dpi (int): 解像度
        """
        try:
            # 一時ディレクトリを作成
            with tempfile.TemporaryDirectory() as temp_dir:
                temp_path = Path(temp_dir)
                
                # 完全なLaTeX文書を作成
                # standaloneクラスを使用して、コンテンツにぴったりのサイズで生成
                # varwidthを使用して、複数行のテキストを適切に処理
                full_tex = f"""
\\documentclass[border=10pt]{{standalone}}
\\usepackage{{amsmath}}
\\usepackage{{amsfonts}}
\\usepackage{{amssymb}}
\\usepackage{{fontspec}}
\\usepackage{{xcolor}}
\\usepackage{{varwidth}}
\\setmainfont{{{MAIN_FONT}}}
\\begin{{document}}
\\begin{{varwidth}}{{\\linewidth}}
{tex_content}
\\end{{varwidth}}
\\end{{document}}
"""
                
                # .texファイルを作成
                tex_file = temp_path / "temp.tex"
                with open(tex_file, 'w', encoding='utf-8') as f:
                    f.write(full_tex)
                
                # LaTeXをPDFにコンパイル（XeLaTeXを使用して日本語対応）
                latex_cmd = ["xelatex", "-interaction=nonstopmode", "-output-directory", str(temp_path), str(tex_file)]
                result = subprocess.run(latex_cmd, capture_output=True, text=True, cwd=temp_path)
                
                if result.returncode != 0:
                    print(f"エラー: LaTeXコンパイルに失敗しました: {result.stderr}")
                    return False
                
                # PDFをPNGに変換
                pdf_file = temp_path / "temp.pdf"
                if pdf_file.exists():
                    # ImageMagickを使用してPDFをPNGに変換
                    # 高解像度でPDFを読み込み、白背景で変換
                    convert_cmd = [
                        "magick",  # macOS用
                        "-density", str(dpi),
                        "-colorspace", "RGB",
                        "-background", "white",
                        "-alpha", "remove",
                        "-alpha", "off",
                        str(pdf_file),
                        "-quality", "100",
                        "-trim",  # 余白をトリミング
                        "+repage",
                        "-bordercolor", "white",
                        "-border", "20",  # 周囲に20pxの余白を追加
                        "-gravity", "center",
                        "-extent", f"{width}x{height}",  # 指定サイズに中央配置
                        str(output_path)
                    ]
                    
                    result = subprocess.run(convert_cmd, capture_output=True, text=True)
                    
                    # magickコマンドが失敗した場合、convertコマンドを試す
                    if result.returncode != 0:
                        convert_cmd = [
                            "convert",  # Linux用
                            "-density", str(dpi),
                            "-colorspace", "RGB",
                            "-background", "white",
                            "-alpha", "remove",
                            "-alpha", "off",
                            str(pdf_file),
                            "-quality", "100",
                            "-trim",
                            "+repage",
                            "-bordercolor", "white",
                            "-border", "20",
                            "-gravity", "center",
                            "-extent", f"{width}x{height}",
                            str(output_path)
                        ]
                        
                        result = subprocess.run(convert_cmd, capture_output=True, text=True)
                    
                    if result.returncode != 0:
                        print(f"エラー: ImageMagick変換に失敗しました: {result.stderr}")
                        return False
                    
                    return True
                else:
                    print("エラー: PDFファイルが生成されませんでした")
                    return False
                    
        except Exception as e:
            print(f"エラー: PNG変換に失敗しました: {e}")
            return False
    
    def convert_xlsx_to_png(self, xlsx_file, output_name=None):
        """
        xlsxファイルの各セルをPNG画像に変換する（複数シート・列セット対応）
        
        Args:
            xlsx_file (str): 入力xlsxファイル名
            output_name (str): 出力ファイル名（拡張子なし）
        """
        # 入力ファイルのパス
        input_path = self.input_dir / xlsx_file
        
        if not input_path.exists():
            return False
        
        # 出力ファイル名を決定
        if output_name is None:
            output_name = Path(xlsx_file).stem
        
        print(f"変換開始: {input_path}")
        print(f"処理セット: {len(SHEET_COLUMN_SETS)}個")
        for i, (sheet_name, start_col, end_col) in enumerate(SHEET_COLUMN_SETS, 1):
            print(f"  [{i}] シート: {sheet_name}, 列: {start_col} - {end_col if end_col else '最後'}")
        
        total_success = 0
        total_sets = len(SHEET_COLUMN_SETS)
        
        for i, (sheet_name, start_col, end_col) in enumerate(SHEET_COLUMN_SETS, 1):
            # xlsxを読み込み
            df = self.read_xlsx(input_path, sheet_name)
            if df is None:
                print(f"✗ エラー: シート '{sheet_name}' の読み込みに失敗")
                continue
            
            # 列ごとに個別に処理
            success_count = self.convert_single_column_range(df, output_name, sheet_name, start_col, end_col, WIDTH, HEIGHT)
            if success_count > 0:
                total_success += 1
        
        print(f"変換完了: {total_success}/{total_sets} セットが成功")
        return total_success > 0
    
    def process_all_files(self):
        """inputフォルダ内の全てのxlsxファイルを一括処理"""
        xlsx_files = self.get_xlsx_files()
        if not xlsx_files:
            print("エラー: inputフォルダ内にxlsxファイルが見つかりません")
            return False
        
        success_count = 0
        failed_files = []
        
        for i, xlsx_file in enumerate(xlsx_files, 1):
            # 出力ファイル名を決定
            output_name = xlsx_file.stem
            
            # 変換実行
            success = self.convert_xlsx_to_png(
                xlsx_file=xlsx_file.name,
                output_name=output_name
            )
            
            if success:
                success_count += 1
            else:
                failed_files.append(xlsx_file.name)
                print(f"✗ 失敗: {xlsx_file.name}")
        
        if failed_files:
            print(f"失敗したファイル: {', '.join(failed_files)}")
        
        return success_count > 0


def main():
    parser = argparse.ArgumentParser(description="xlsxファイルの各セルをPNG画像として出力する")
    parser.add_argument("--single", help="単一ファイル処理（ファイル名を指定）")
    parser.add_argument("-o", "--output", help="単一ファイル処理時の出力ファイル名（拡張子なし）")
    
    args = parser.parse_args()
    
    # コンバーターを作成
    converter = XlsxToTeXToPng()
    
    if args.single:
        # 単一ファイル処理
        success = converter.convert_xlsx_to_png(
            xlsx_file=args.single,
            output_name=args.output
        )
    else:
        # 一括処理（デフォルト）
        success = converter.process_all_files()
    
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
