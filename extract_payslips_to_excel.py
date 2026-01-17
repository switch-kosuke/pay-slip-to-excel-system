"""
給与・賞与明細をPDFから抽出してExcelにまとめるスクリプト  
項目が変動しても自動的に全項目を抽出します（改訂版）
"""
import os
import re
import json
import pandas as pd
from pathlib import Path
import pdfplumber
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from collections import defaultdict

class PayslipExtractor:
    def __init__(self, base_dir):
        self.base_dir = Path(base_dir)
        self.salary_dir = self.base_dir / "給与"
        self.bonus_dir = self.base_dir / "賞与"
        self.all_columns = set()
        
        # 設定ファイルからキーワードを読み込み
        self.allowance_keywords, self.deduction_keywords = self._load_config()
        
    def _load_config(self):
        """設定ファイルからキーワードリストを読み込む"""
        config_path = Path(__file__).parent / "config.json"
        
        # デフォルトのキーワード
        default_allowance = [
            '給', '手当', '賞与', '残業', '深夜', '休日', '通勤', '住宅', 
            '奨励', '食事', '在宅', '基本給', '支払基本給', '営業所手当',
            '超過勤務手当', '深夜勤務手当', '休日勤務手当', '通勤手当',
            '住宅手当', '業績奨励金', '食事手当', '在宅勤務手当'
        ]
        default_deduction = [
            '保険', '年金', '税', '組合', '自社株投資', '通信教育', 
            '財形', '共済', '互助', '控除', '受講', '健康保険', '介護保険',
            '厚生年金', '雇用保険', '所得税', '住民税', '組合費',
            '通信教育受講料', '自社株投資会積立金'
        ]
        
        # 設定ファイルが存在すれば読み込む
        if config_path.exists():
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    allowance = config.get('allowance_keywords', default_allowance)
                    deduction = config.get('deduction_keywords', default_deduction)
                    print(f"設定ファイルを読み込みました: {config_path}")
                    return allowance, deduction
            except Exception as e:
                print(f"設定ファイルの読み込みに失敗しました: {e}")
                print("デフォルトのキーワードを使用します")
        
        return default_allowance, default_deduction
        
    def extract_pdf_text(self, pdf_path):
        """PDFからテキストを抽出"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                text = ""
                for page in pdf.pages:
                    text += page.extract_text()
                return text
        except Exception as e:
            print(f"PDFの読み込みエラー ({pdf_path}): {e}")
            return None
    
    def extract_table_data(self, pdf_path):
        """PDFから表形式のデータを抽出"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                tables = []
                for page in pdf.pages:
                    page_tables = page.extract_tables()
                    if page_tables:
                        tables.extend(page_tables)
                return tables
        except Exception as e:
            print(f"表の抽出エラー ({pdf_path}): {e}")
            return None
    
    def parse_payslip_dynamic(self, text, pdf_path, pdf_name):
        """給与明細からデータを動的に抽出（全ての項目を自動検出）"""
        data = {}
        
        # 支払年月を取得（ファイル名から）
        year_month = pdf_name[:6]  # 202304 形式
        data['支払年月'] = f"{year_month[:4]}年{year_month[4:]}月"
        
        # 表からデータを抽出
        tables = self.extract_table_data(pdf_path)
        
        # 稼働日数を表から抽出
        data['稼働日数'] = 0
        if tables:
            # 表のヘッダーが「稼働日数」で始まる表を探す
            for table in tables:
                if table and len(table) >= 2:
                    # 最初の行に「稼働日数」が含まれているか確認
                    if table[0] and table[0][0] and '稼働日数' in str(table[0][0]):
                        # 2行目の最初のセルが稼働日数
                        if table[1] and table[1][0]:
                            try:
                                data['稼働日数'] = int(str(table[1][0]).strip())
                                break
                            except:
                                pass
        
        # テキストを行ごとに処理して支給・控除項目を抽出
        lines = text.split('\n')
        
        # 各行から「項目名 金額」のペアを抽出
        for line in lines:
            # 漢字・カタカナ・ひらがな・記号で始まる項目名と、その後の数字をマッチ
            pattern = r'([ぁ-んァ-ヶー一-龠々()（）\w]+)\s+(-?\d{1,3}(?:,\d{3})*)'
            matches = re.findall(pattern, line)
            
            for item_name, amount_str in matches:
                item_name = item_name.strip()
                amount = int(amount_str.replace(',', ''))
                
                # 項目名から支給・控除を判定
                # 支給項目のキーワード
                if any(kw in item_name for kw in self.allowance_keywords):
                    column_name = f'支給_{item_name}'
                    data[column_name] = amount
                    self.all_columns.add(column_name)
                    
                # 控除項目のキーワード
                elif any(kw in item_name for kw in self.deduction_keywords):
                    column_name = f'控除_{item_name}'
                    data[column_name] = amount
                    self.all_columns.add(column_name)
        
        # 総支給額を抽出
        total_patterns = [
            r'総支給額[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
            r'給与支給額[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
            r'支給合計[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
        ]
        for pattern in total_patterns:
            match = re.search(pattern, text)
            if match:
                data['総支給額'] = int(match.group(1).replace(',', ''))
                self.all_columns.add('総支給額')
                break
        
        # 控除合計を抽出
        deduction_total_patterns = [
            r'控除合計[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
            r'控除額合計[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
        ]
        for pattern in deduction_total_patterns:
            match = re.search(pattern, text)
            if match:
                data['控除合計'] = int(match.group(1).replace(',', ''))
                self.all_columns.add('控除合計')
                break
        
        # 差引支給額を抽出
        net_pay_patterns = [
            r'差引支給額[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
            r'差し引き支給額[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
            r'実支給額[：:\s]*(-?\d{1,3}(?:,\d{3})*)',
        ]
        for pattern in net_pay_patterns:
            match = re.search(pattern, text)
            if match:
                data['差引支給額'] = int(match.group(1).replace(',', ''))
                self.all_columns.add('差引支給額')
                break
        
        return data
    
    def process_all_payslips(self):
        """全ての給与明細を処理（2パスアルゴリズム）"""
        all_data = []
        pdf_list = []
        
        # ステップ1: 全PDFファイルを収集
        if self.salary_dir.exists():
            for pdf_file in sorted(self.salary_dir.glob("*.pdf")):
                pdf_list.append((pdf_file, '給与'))
        
        if self.bonus_dir.exists():
            for pdf_file in sorted(self.bonus_dir.glob("*.pdf")):
                pdf_list.append((pdf_file, '賞与'))
        
        # ステップ2: 全PDFを処理して項目を収集
        print("ステップ1: 全PDFから項目を収集中...")
        temp_data = []
        for pdf_file, type_name in pdf_list:
            print(f"  読み込み中: {pdf_file.name}")
            text = self.extract_pdf_text(pdf_file)
            if text:
                data = self.parse_payslip_dynamic(text, pdf_file, pdf_file.stem)
                data['種類'] = type_name
                temp_data.append(data)
        
        print(f"\n発見された項目数: {len(self.all_columns)}")
        print("項目一覧:")
        for col in sorted(self.all_columns):
            print(f"  - {col}")
        
        return temp_data
    
    def create_excel(self, data, output_path):
        """Excelファイルを作成（給与と賞与を別シートに分離）"""
        if not data:
            print("データがありません")
            return
        
        # DataFrameに変換
        df = pd.DataFrame(data)
        
        # 給与と賞与を分離
        df_salary = df[df['種類'] == '給与'].copy()
        df_bonus = df[df['種類'] == '賞与'].copy()
        
        # 列の順序を動的に決定（種類列は除外）
        def prepare_dataframe(df_input):
            if df_input.empty:
                return df_input
            
            base_columns = ['支払年月', '稼働日数']
            
            # 支給項目と控除項目を分離してソート
            allowance_cols = sorted([col for col in df_input.columns if col.startswith('支給_')])
            deduction_cols = sorted([col for col in df_input.columns if col.startswith('控除_')])
            
            # 合計と差引
            summary_cols = []
            if '総支給額' in df_input.columns:
                summary_cols.append('総支給額')
            if '控除合計' in df_input.columns:
                summary_cols.append('控除合計')
            if '差引支給額' in df_input.columns:
                summary_cols.append('差引支給額')
            
            # 列順を組み立て
            columns_order = base_columns + allowance_cols + summary_cols[:1] + deduction_cols + summary_cols[1:]
            
            # 存在する列のみ選択
            existing_columns = [col for col in columns_order if col in df_input.columns]
            
            # 存在しない列は0で埋める
            for col in self.all_columns:
                if col not in df_input.columns and col != '種類':
                    df_input[col] = 0
            
            df_result = df_input[existing_columns]
            
            # 欠損値を0で埋める
            df_result = df_result.fillna(0)
            
            return df_result
        
        df_salary = prepare_dataframe(df_salary)
        df_bonus = prepare_dataframe(df_bonus)
        
        # Excelに書き出し
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 給与シート
            if not df_salary.empty:
                df_salary.to_excel(writer, sheet_name='給与', index=False)
                self._format_sheet(writer.book['給与'])
            
            # 賞与シート
            if not df_bonus.empty:
                df_bonus.to_excel(writer, sheet_name='賞与', index=False)
                self._format_sheet(writer.book['賞与'])
        
        print(f"\n✓ Excelファイルを作成しました: {output_path}")
        print(f"  給与: {len(df_salary)}行")
        print(f"  賞与: {len(df_bonus)}行")
        print(f"  総列数: {len(df_salary.columns) if not df_salary.empty else len(df_bonus.columns)}")
    
    def _format_sheet(self, worksheet):
        """ワークシートのフォーマットを設定"""
        # ヘッダーの色を項目タイプごとに設定
        base_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')  # 青
        allowance_fill = PatternFill(start_color='70AD47', end_color='70AD47', fill_type='solid')  # 緑（支給）
        deduction_fill = PatternFill(start_color='FF6B6B', end_color='FF6B6B', fill_type='solid')  # 赤（控除）
        summary_fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')  # オレンジ（合計）
        header_font = Font(bold=True, color='FFFFFF')
        
        for cell in worksheet[1]:
            column_name = str(cell.value)
            
            # 列のタイプに応じて色を変更
            if column_name.startswith('支給_'):
                cell.fill = allowance_fill
            elif column_name.startswith('控除_'):
                cell.fill = deduction_fill
            elif column_name in ['総支給額', '控除合計', '差引支給額']:
                cell.fill = summary_fill
            else:
                cell.fill = base_fill
            
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # 列幅を調整
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 30)
            worksheet.column_dimensions[column_letter].width = adjusted_width
        
        # 数値列にカンマ区切りを適用
        for row in worksheet.iter_rows(min_row=2, min_col=3):
            for cell in row:
                if isinstance(cell.value, (int, float)) and cell.value != 0:
                    cell.number_format = '#,##0'

def main():
    # 基準ディレクトリ（親フォルダ）
    base_dir = Path(__file__).parent.parent
    
    # 抽出処理
    extractor = PayslipExtractor(base_dir)
    print("=" * 60)
    print("給与・賞与明細の自動抽出を開始します")
    print("=" * 60)
    data = extractor.process_all_payslips()
    
    if not data:
        print("\n⚠ 処理するPDFファイルが見つかりませんでした")
        return
    
    # Excel出力（親フォルダに出力、固定ファイル名）
    output_path = base_dir / "給与賞与明細まとめ.xlsx"
    
    # 既存ファイルがある場合は上書き
    if output_path.exists():
        print(f"\n既存のファイルを更新します: {output_path.name}")
    else:
        print(f"\n新規ファイルを作成します: {output_path.name}")
    
    print(f"ステップ2: Excelファイルを作成中...")
    extractor.create_excel(data, output_path)
    
    print("\n" + "=" * 60)
    print("✓ 処理が完了しました！")
    print("=" * 60)
    print(f"出力ファイル: {output_path.name}")
    print(f"保存場所: {output_path.parent}")

if __name__ == "__main__":
    main()
