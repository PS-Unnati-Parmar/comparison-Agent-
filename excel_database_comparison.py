"""
Excel Database Comparison Tool
===============================
Simple tool that compares two Excel database versions (v38 and v39).
Identifies added, deleted, and modified records.

Author: QA Automation Team
Date: 2025-12-02
"""

import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment


class ExcelDatabaseComparator:
    """
    Compares two Excel database versions and identifies changes.
    """
    
    def __init__(self, v38_excel, v39_excel):
        """
        Initialize with Excel file paths.
        
        Args:
            v38_excel (str): Path to version 38 Excel file
            v39_excel (str): Path to version 39 Excel file
        """
        self.v38_excel = v38_excel
        self.v39_excel = v39_excel
        
        # DataFrames to store loaded data
        self.df_v38 = None
        self.df_v39 = None
        
        # Comparison results
        self.added_records = None
        self.deleted_records = None
        self.modified_records = None
        
    def load_excel_data(self):
        """
        Load data from Excel files.
        
        Returns:
            tuple: (v38_dataframe, v39_dataframe)
        """
        print("📊 Loading Excel files...")
        try:
            self.df_v38 = pd.read_excel(self.v38_excel)
            self.df_v39 = pd.read_excel(self.v39_excel)
            
            print(f"✅ Version 38: {len(self.df_v38)} records loaded")
            print(f"✅ Version 39: {len(self.df_v39)} records loaded")
            
            return self.df_v38, self.df_v39
        except Exception as e:
            print(f"❌ Error loading Excel files: {e}")
            raise
    
    def compare_databases(self):
        """
        Compare two database versions and identify changes.
        
        Returns:
            dict: Dictionary containing added, deleted, and modified records
        """
        print("\n🔍 Starting database comparison...")
        
        # Load data if not already loaded
        if self.df_v38 is None or self.df_v39 is None:
            self.load_excel_data()
        
        df_v38 = self.df_v38
        df_v39 = self.df_v39
        
        # Determine the unique identifier column
        id_col = None
        for col in ['IDENT', 'CAS', 'RN']:
            if col in df_v38.columns and col in df_v39.columns:
                id_col = col
                break
        
        if id_col is None:
            raise ValueError("No suitable unique identifier column found (IDENT, CAS, or RN)")
        
        print(f"🔑 Using '{id_col}' as unique identifier")
        
        # Convert to string for consistent comparison
        df_v38[id_col] = df_v38[id_col].astype(str)
        df_v39[id_col] = df_v39[id_col].astype(str)
        
        # Find added, deleted, and common records
        v38_ids = set(df_v38[id_col])
        v39_ids = set(df_v39[id_col])
        
        added_ids = v39_ids - v38_ids
        deleted_ids = v38_ids - v39_ids
        common_ids = v38_ids & v39_ids
        
        self.added_records = df_v39[df_v39[id_col].isin(added_ids)].copy()
        self.deleted_records = df_v38[df_v38[id_col].isin(deleted_ids)].copy()
        
        print(f"\n📈 Added records: {len(self.added_records)}")
        print(f"📉 Deleted records: {len(self.deleted_records)}")
        
        # Find modified records
        modified_list = []
        print(f"🔄 Checking {len(common_ids)} common records for modifications...")
        
        for record_id in common_ids:
            v38_record = df_v38[df_v38[id_col] == record_id].iloc[0]
            v39_record = df_v39[df_v39[id_col] == record_id].iloc[0]
            
            # Compare all fields
            changes = {}
            for col in df_v38.columns:
                if col in df_v39.columns:
                    v38_val = str(v38_record.get(col, ''))
                    v39_val = str(v39_record.get(col, ''))
                    
                    if v38_val != v39_val:
                        changes[col] = {
                            'old_value': v38_val,
                            'new_value': v39_val
                        }
            
            if changes:
                modified_list.append({
                    id_col: record_id,
                    'changes': changes,
                    'num_changes': len(changes)
                })
        
        self.modified_records = pd.DataFrame(modified_list)
        print(f"🔄 Modified records: {len(self.modified_records)}")
        
        return {
            'added': self.added_records,
            'deleted': self.deleted_records,
            'modified': self.modified_records
        }
    
    def generate_excel_report(self, output_file='excel_comparison_report.xlsx'):
        """
        Generate a detailed Excel report with comparison results.
        
        Args:
            output_file (str): Output file path
        """
        print(f"\n📝 Generating Excel report: {output_file}")
        
        # Create Excel writer
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Consolidated All Records sheet (NEW - appears first)
            self._write_consolidated_records_sheet(writer)
            
            # Summary sheet
            summary_data = {
                'Category': ['Added Records', 'Deleted Records', 'Modified Records', 'Total Changes'],
                'Count': [
                    len(self.added_records) if self.added_records is not None else 0,
                    len(self.deleted_records) if self.deleted_records is not None else 0,
                    len(self.modified_records) if self.modified_records is not None else 0,
                    (len(self.added_records) if self.added_records is not None else 0) +
                    (len(self.deleted_records) if self.deleted_records is not None else 0) +
                    (len(self.modified_records) if self.modified_records is not None else 0)
                ]
            }
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
            # Added records sheet
            if self.added_records is not None and not self.added_records.empty:
                self.added_records.to_excel(writer, sheet_name='Added Records', index=False)
            
            # Deleted records sheet
            if self.deleted_records is not None and not self.deleted_records.empty:
                self.deleted_records.to_excel(writer, sheet_name='Deleted Records', index=False)
            
            # Modified records sheet (detailed view)
            if self.modified_records is not None and not self.modified_records.empty:
                self._write_modified_records_sheet(writer)
        
        # Apply formatting
        self._format_excel_report(output_file)
        
        print(f"✅ Excel report generated successfully!")
    
    
    def _write_consolidated_records_sheet(self, writer):
        """
        Write a consolidated sheet with all records and their status (Added/Modified/Deleted).
        """
        consolidated_records = []
        
        # Determine the unique identifier column
        id_col = None
        for col in ['IDENT', 'CAS', 'RN']:
            if col in self.df_v38.columns or col in self.df_v39.columns:
                id_col = col
                break
        
        # Add deleted records with Status column
        if self.deleted_records is not None and not self.deleted_records.empty:
            deleted_df = self.deleted_records.copy()
            deleted_df.insert(0, 'Status', 'D')
            deleted_df['Change_Details'] = "Record Deleted"
            consolidated_records.append(deleted_df)
        
        # Add added records with Status column
        if self.added_records is not None and not self.added_records.empty:
            added_df = self.added_records.copy()
            added_df.insert(0, 'Status', 'A')
            added_df['Change_Details'] = "New Record"
            consolidated_records.append(added_df)
        
        # Add modified records with Status column (showing v39 data)
        if self.modified_records is not None and not self.modified_records.empty:
            # Prepare modification details map
            change_descriptions = {}
            for _, row in self.modified_records.iterrows():
                rec_id = str(row[id_col])
                changes = row['changes']
                # Format: [Col]: Old->New
                desc = " | ".join([f"[{k}]: {v['old_value']} -> {v['new_value']}" for k, v in changes.items()])
                change_descriptions[rec_id] = desc
            
            modified_ids = self.modified_records[id_col].tolist()
            modified_df = self.df_v39[self.df_v39[id_col].isin(modified_ids)].copy()
            modified_df.insert(0, 'Status', 'M')
            # Map the details
            modified_df['Change_Details'] = modified_df[id_col].astype(str).map(change_descriptions)
            consolidated_records.append(modified_df)
        
        # Combine all records
        if consolidated_records:
            all_records_df = pd.concat(consolidated_records, ignore_index=True)
            # Sort by Status (A, M, D) 
            status_order = {'A': 1, 'M': 2, 'D': 3}
            all_records_df['_sort_order'] = all_records_df['Status'].map(status_order)
            all_records_df = all_records_df.sort_values(['_sort_order', id_col if id_col else all_records_df.columns[1]])
            all_records_df = all_records_df.drop('_sort_order', axis=1)
            
            all_records_df.to_excel(writer, sheet_name='All Records', index=False)
    
    def _write_modified_records_sheet(self, writer):
        """
        Write modified records to Excel with detailed change information.
        """
        modified_details = []
        
        for _, row in self.modified_records.iterrows():
            record_id = row.iloc[0]  # First column is the ID
            changes = row['changes']
            
            for field, change_info in changes.items():
                modified_details.append({
                    'Record ID': record_id,
                    'Field Changed': field,
                    'Old Value (v38)': change_info['old_value'],
                    'New Value (v39)': change_info['new_value']
                })
        
        if modified_details:
            modified_df = pd.DataFrame(modified_details)
            modified_df.to_excel(writer, sheet_name='Modified Records', index=False)
    
    def _format_excel_report(self, output_file):
        """
        Apply beautiful formatting to the Excel report.
        """
        wb = load_workbook(output_file)
        
        # Define colors
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        added_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        deleted_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        modified_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        
        header_font = Font(bold=True, color="FFFFFF")
        
        # Format each sheet
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            
            # Format headers
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Apply color coding based on sheet
            if sheet_name == 'All Records':
                # For consolidated sheet, color code based on Status column
                status_col_idx = None
                for idx, cell in enumerate(ws[1], 1):
                    if cell.value == 'Status':
                        status_col_idx = idx
                        break
                
                if status_col_idx:
                    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                        status_value = row[status_col_idx - 1].value
                        fill_color = None
                        
                        if status_value == 'A':
                            fill_color = added_fill
                        elif status_value == 'D':
                            fill_color = deleted_fill
                        elif status_value == 'M':
                            fill_color = modified_fill
                        
                        if fill_color:
                            for cell in row:
                                cell.fill = fill_color
            elif sheet_name == 'Added Records':
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    for cell in row:
                        cell.fill = added_fill
            elif sheet_name == 'Deleted Records':
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    for cell in row:
                        cell.fill = deleted_fill
            elif sheet_name == 'Modified Records':
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    for cell in row:
                        cell.fill = modified_fill
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
        
        wb.save(output_file)
    
    def print_summary(self):
        """
        Print a summary of the comparison results to console.
        """
        print("\n" + "="*60)
        print("📊 DATABASE COMPARISON SUMMARY")
        print("="*60)
        
        print(f"\n✨ Added Records: {len(self.added_records) if self.added_records is not None else 0}")
        if self.added_records is not None and not self.added_records.empty:
            print("\nSample added records (first 3):")
            print(self.added_records[['IDENT', 'PREF']].head(3) if 'PREF' in self.added_records.columns else self.added_records.head(3))
        
        print(f"\n🗑️  Deleted Records: {len(self.deleted_records) if self.deleted_records is not None else 0}")
        if self.deleted_records is not None and not self.deleted_records.empty:
            print("\nSample deleted records (first 3):")
            print(self.deleted_records[['IDENT', 'PREF']].head(3) if 'PREF' in self.deleted_records.columns else self.deleted_records.head(3))
        
        print(f"\n🔄 Modified Records: {len(self.modified_records) if self.modified_records is not None else 0}")
        if self.modified_records is not None and not self.modified_records.empty:
            print("\nSample modified records (first 3):")
            for idx, row in self.modified_records.head(3).iterrows():
                record_id = row.iloc[0]
                num_changes = row['num_changes']
                print(f"\n  Record {record_id}: {num_changes} fields changed")
                changes = row['changes']
                for field, change_info in list(changes.items())[:2]:
                    print(f"    - {field}: '{change_info['old_value']}' → '{change_info['new_value']}'")
        
        print("\n" + "="*60)


def main():
    """
    Main function to run the Excel database comparison.
    """
    print("🚀 Excel Database Comparison Tool")
    print("="*60)
    
    # Define Excel file paths
    v38_excel = r"DATA_v38.xlsx"
    v39_excel = r"DATA_v39.xlsx"
    
    # Create comparator instance
    comparator = ExcelDatabaseComparator(v38_excel, v39_excel)
    
    # Load and compare data
    comparator.load_excel_data()
    comparator.compare_databases()
    
    # Print summary
    comparator.print_summary()
    
    # Generate report (only once!)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_report = f"excel_comparison_{timestamp}.xlsx"
    
    comparator.generate_excel_report(excel_report)
    
    print(f"\n✅ Comparison complete!")
    print(f"📁 Report saved to: {excel_report}")


if __name__ == "__main__":
    main()
