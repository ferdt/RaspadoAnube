#!/usr/bin/env python3
"""
Rally Data Scraper
Scrapes rally classification and timing data from Anube rally timing website
and generates Excel reports with multiple sheets.
"""

import re
import sys
from typing import List, Dict, Tuple
import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows


class RallyScraper:
    """Scraper for Anube rally timing data."""
    
    def __init__(self, rally_id: str, dorsales: List[int]):
        """
        Initialize the scraper.
        
        Args:
            rally_id: Rally ID from the URL
            dorsales: List of car numbers to track
        """
        self.rally_id = rally_id
        self.dorsales = dorsales
        self.base_url = "https://times.anube.es/rallies/classic"
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })
    
    def scrape_classification(self) -> pd.DataFrame:
        """
        Scrape general classification data.
        
        Returns:
            DataFrame with classification data
        """
        url = f"{self.base_url}/clasificacion/{self.rally_id}"
        print(f"Scraping classification from: {url}")
        
        response = self.session.get(url)
        response.raise_for_status()
        
        soup = BeautifulSoup(response.content, 'html.parser')
        
        # Find the classification table
        table = soup.find('table', {'id': 'tabla_clasificacion'})
        if not table:
            # Try alternative table selection
            table = soup.find('table', class_=lambda x: x and 'table' in x)
        
        if not table:
            print("Warning: Could not find classification table")
            return pd.DataFrame()
        
        # Parse table headers
        headers = []
        header_row = table.find('thead')
        if header_row:
            headers = [th.get_text(strip=True) for th in header_row.find_all('th')]
        else:
            # Try to get headers from first row
            first_row = table.find('tr')
            if first_row:
                headers = [th.get_text(strip=True) for th in first_row.find_all(['th', 'td'])]
        
        # Parse table rows
        rows = []
        tbody = table.find('tbody')
        if tbody:
            for tr in tbody.find_all('tr'):
                row_data = [td.get_text(strip=True) for td in tr.find_all('td')]
                if row_data:
                    rows.append(row_data)
        else:
            # If no tbody, get all rows except header
            for tr in table.find_all('tr')[1:]:
                row_data = [td.get_text(strip=True) for td in tr.find_all('td')]
                if row_data:
                    rows.append(row_data)
        
        # Create DataFrame
        if headers and rows:
            df = pd.DataFrame(rows, columns=headers[:len(rows[0])])
        elif rows:
            df = pd.DataFrame(rows)
        else:
            df = pd.DataFrame()
        
        print(f"Found {len(df)} participants in classification")
        return df
    
    def get_stage_list(self) -> List[Dict[str, str]]:
        """
        Get list of stages (tramos) from the penalties page.
        
        Returns:
            List of dictionaries with stage info (id, name)
        """
        url = f"{self.base_url}/penalizaciones_tramo/{self.rally_id}/segundos"
        print(f"Getting stage list from: {url}")
        
        response = self.session.get(url)
        response.raise_for_status()
        
        soup = BeautifulSoup(response.content, 'html.parser')
        
        stages = []
        
        # Look for stage links
        stage_links = soup.find_all('a', href=re.compile(r'tramo_id=\d+'))
        
        for link in stage_links:
            stage_name = link.get_text(strip=True)
            href = link.get('href')
            match = re.search(r'tramo_id=(\d+)', href)
            if match:
                stage_id = match.group(1)
                stages.append({'id': stage_id, 'name': stage_name})
        
        print(f"Found {len(stages)} stages")
        return stages
    
    def scrape_stage_times(self, stage_id: str, stage_name: str) -> pd.DataFrame:
        """
        Scrape timing data for a specific stage.
        
        Args:
            stage_id: Stage ID
            stage_name: Stage name
            
        Returns:
            DataFrame with stage timing data
        """
        url = f"{self.base_url}/penalizaciones_tramo/{self.rally_id}/segundos?tramo_id={stage_id}"
        print(f"Scraping stage {stage_name} from: {url}")
        
        response = self.session.get(url)
        response.raise_for_status()
        
        soup = BeautifulSoup(response.content, 'html.parser')
        
        # Find the timing table
        table = soup.find('table', class_=lambda x: x and 'table' in x)
        
        if not table:
            print(f"Warning: Could not find timing table for stage {stage_name}")
            return pd.DataFrame()
        
        # Parse table headers
        headers = []
        header_row = table.find('thead')
        if header_row:
            headers = [th.get_text(strip=True) for th in header_row.find_all('th')]
        else:
            first_row = table.find('tr')
            if first_row:
                headers = [th.get_text(strip=True) for th in first_row.find_all(['th', 'td'])]
        
        # Parse table rows
        rows = []
        tbody = table.find('tbody')
        if tbody:
            for tr in tbody.find_all('tr'):
                row_data = [td.get_text(strip=True) for td in tr.find_all('td')]
                if row_data:
                    rows.append(row_data)
        else:
            for tr in table.find_all('tr')[1:]:
                row_data = [td.get_text(strip=True) for td in tr.find_all('td')]
                if row_data:
                    rows.append(row_data)
        
        # Create DataFrame
        if headers and rows:
            # Ensure unique headers
            unique_headers = []
            header_counts = {}
            
            # Use all headers if available, otherwise use up to row length
            header_source = headers
            
            for h in header_source:
                if h in header_counts:
                    header_counts[h] += 1
                    unique_headers.append(f"{h}_{header_counts[h]}")
                else:
                    header_counts[h] = 0
                    unique_headers.append(h)
            
            # Use only necessary unique headers for the data
            cols = unique_headers[:len(rows[0])]
            
            # If we have more data columns than headers, add generic headers
            if len(rows[0]) > len(cols):
                for i in range(len(cols), len(rows[0])):
                    cols.append(f"Column_{i}")
            
            df = pd.DataFrame(rows, columns=cols)
        elif rows:
            df = pd.DataFrame(rows)
        else:
            df = pd.DataFrame()
        
        print(f"Found {len(df)} entries for stage {stage_name}")
        return df
    
    def _generate_controles_dataframe(self, stage_data: Dict[str, pd.DataFrame], target_dorsales: List[int]) -> pd.DataFrame:
        """
        Helper method to create a control points DataFrame for a specific list of dorsales.
        
        Args:
            stage_data: Dictionary mapping stage names to their DataFrames
            target_dorsales: List of dorsales to include
            
        Returns:
            DataFrame with control points as rows and dorsales as columns
        """
        # Collect all control data organized by (tramo, control)
        all_rows = []
        
        for stage_name, df in stage_data.items():
            if df.empty:
                continue
            
            # Find dorsal column (might be named differently)
            dorsal_col = None
            for col in df.columns:
                col_lower = str(col).lower()
                if 'dorsal' in col_lower or 'num' in col_lower or str(col) == '#':
                    dorsal_col = col
                    break
            
            if not dorsal_col:
                # Try first column as dorsal
                dorsal_col = df.columns[0]
            
            # Get all control columns (exclude dorsal, name, and summary columns)
            control_columns = []
            excluded_cols = [
                'Nombre', 'Name', 'Driver', 'Total', 'Pen.', 'Penalty', 
                'Piloto', 'Copiloto', 'Vehículo', 'Auto', 'Car', 'Pos', 'Pos.', 
                'Gr', 'Cl', 'Media', 'Average', 'Diff', 'Diferencia',
                'Nac.', 'Nat.',
                'Participante', 'Pilot', 'Copilot'
            ]
            
            for col in df.columns:
                col_str = str(col)
                # Check if column is in excluded list (case insensitive)
                if col != dorsal_col and not any(ex.lower() == col_str.lower() for ex in excluded_cols):
                    control_columns.append(col)
            
            # For each control column, create a row
            for control_col in control_columns:
                row_data = {
                    'Tramo': stage_name,
                    'Control': str(control_col)
                }
                
                # Get value for each dorsal
                for dorsal in target_dorsales:
                    dorsal_str = str(dorsal)
                    # Find the row for this dorsal
                    matching_rows = df[df[dorsal_col].astype(str) == dorsal_str]
                    
                    if not matching_rows.empty:
                        try:
                            # Get the value for this control
                            value = matching_rows.iloc[0][control_col]
                            # Handle case where value might be a Series
                            if isinstance(value, pd.Series):
                                value = value.iloc[0] if len(value) > 0 else ''
                            # Convert to string, handling NaN
                            if value is None or (isinstance(value, float) and pd.isna(value)):
                                row_data[f'Dorsal {dorsal}'] = ''
                            else:
                                row_data[f'Dorsal {dorsal}'] = str(value).strip()
                        except Exception:
                            row_data[f'Dorsal {dorsal}'] = ''
                    else:
                        row_data[f'Dorsal {dorsal}'] = ''
                
                all_rows.append(row_data)
        
        if not all_rows:
            return pd.DataFrame()
        
        # Create DataFrame with proper column order
        df_controles = pd.DataFrame(all_rows)
        
        # Reorder columns: Tramo, Control, then dorsales in order
        column_order = ['Tramo', 'Control'] + [f'Dorsal {d}' for d in target_dorsales]
        # Only keep columns that exist in the DataFrame (in case some rows were missing keys)
        existing_cols = [col for col in column_order if col in df_controles.columns]
        # Ensure Tramo and Control are always there if we have data
        if 'Tramo' not in existing_cols and 'Tramo' in df_controles.columns:
            existing_cols.insert(0, 'Tramo')
        if 'Control' not in existing_cols and 'Control' in df_controles.columns:
            existing_cols.insert(1, 'Control')
            
        df_controles = df_controles[existing_cols]
        
        return df_controles

    def create_controles_sheet(self, stage_data: Dict[str, pd.DataFrame]) -> pd.DataFrame:
        """
        Create the 'controlestotales' sheet with control points for specified dorsales.
        """
        print(f"Creating controlestotales sheet for dorsales: {self.dorsales}")
        df = self._generate_controles_dataframe(stage_data, self.dorsales)
        if not df.empty:
             print(f"Created {len(df)} control rows for selected dorsales")
        else:
             print("Warning: No control data found for specified dorsales")
        return df

    def create_all_controles_sheet(self, stage_data: Dict[str, pd.DataFrame]) -> pd.DataFrame:
        """
        Create a 'controlestotales' sheet for ALL dorsales found in the stage data.
        """
        print("Creating controlestotales sheet for ALL dorsales found...")
        
        # Collect all unique dorsales from all stages
        all_dorsales = set()
        
        for df in stage_data.values():
            if df.empty:
                continue
                
            # Find dorsal column
            dorsal_col = None
            for col in df.columns:
                col_lower = str(col).lower()
                if 'dorsal' in col_lower or 'num' in col_lower or str(col) == '#':
                    dorsal_col = col
                    break
            
            if not dorsal_col:
                dorsal_col = df.columns[0]
                
            # Add all dorsales from this stage
            try:
                for d in df[dorsal_col].unique():
                    # Try to convert to int, if fails keep as is or skip
                    try:
                        d_int = int(str(d).strip())
                        all_dorsales.add(d_int)
                    except ValueError:
                        continue
            except Exception:
                continue
                
        sorted_dorsales = sorted(list(all_dorsales))
        print(f"Found {len(sorted_dorsales)} total dorsales in data")
        
        df = self._generate_controles_dataframe(stage_data, sorted_dorsales)
        if not df.empty:
             print(f"Created {len(df)} control rows for all dorsales")
        return df
    
    def generate_excel(self, output_file: str):
        """
        Generate Excel file with all sheets.
        
        Args:
            output_file: Path to output Excel file
        """
        print(f"\nGenerating Excel file: {output_file}")
        
        # Create Excel writer
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Sheet 1: General classification
            print("\n1. Creating 'Clasificación General' sheet...")
            df_classification = self.scrape_classification()
            if not df_classification.empty:
                df_classification.to_excel(writer, sheet_name='Clasificación General', index=False)
            else:
                print("Warning: Classification data is empty")
            
            # Get stages
            stages = self.get_stage_list()
            
            # Dictionary to store stage data for controles sheet
            stage_data = {}
            
            # Sheets 2-N: One sheet per stage
            print("\n2. Creating stage sheets...")
            for i, stage in enumerate(stages, 1):
                stage_name = stage['name']
                stage_id = stage['id']
                
                df_stage = self.scrape_stage_times(stage_id, stage_name)
                
                if not df_stage.empty:
                    # Excel sheet names have max 31 chars
                    sheet_name = stage_name[:31]
                    df_stage.to_excel(writer, sheet_name=sheet_name, index=False)
                    stage_data[stage_name] = df_stage
                else:
                    print(f"Warning: No data for stage {stage_name}")
            
            # Sheet: ControlesTotales for specified dorsales
            print("\n3. Creating 'ControlesTotales' sheet...")
            df_controles = self.create_controles_sheet(stage_data)
            if not df_controles.empty:
                df_controles.to_excel(writer, sheet_name='ControlesTotales', index=False)
            else:
                print("Warning: ControlesTotales data is empty")

            # Sheet: ControlesTotalesTodos for ALL dorsales
            print("\n4. Creating 'ControlesTotalesTodos' sheet...")
            df_all_controles = self.create_all_controles_sheet(stage_data)
            if not df_all_controles.empty:
                df_all_controles.to_excel(writer, sheet_name='ControlesTotalesTodos', index=False)
            else:
                print("Warning: ControlesTotalesTodos data is empty")
        
        print(f"\n[SUCCESS] Excel file generated successfully: {output_file}")


def parse_input_file(input_file: str) -> Tuple[str, List[int]]:
    """
    Parse input file to extract rally ID and dorsales.
    
    Args:
        input_file: Path to input file
        
    Returns:
        Tuple of (rally_id, dorsales_list)
    """
    with open(input_file, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Extract rally URL and ID
    url_match = re.search(r'RallyURL:\s*(.+)', content)
    if not url_match:
        raise ValueError("Could not find 'RallyURL' in input file")
    
    rally_url = url_match.group(1).strip()
    
    # Extract rally ID from URL
    id_match = re.search(r'/(\d+)\s*$', rally_url)
    if not id_match:
        raise ValueError(f"Could not extract rally ID from URL: {rally_url}")
    
    rally_id = id_match.group(1)
    
    # Extract dorsales
    dorsales_match = re.search(r'Dorsales:\s*(.+)', content)
    if not dorsales_match:
        raise ValueError("Could not find 'Dorsales' in input file")
    
    dorsales_str = dorsales_match.group(1).strip()
    dorsales = [int(d.strip()) for d in dorsales_str.split(',')]
    
    return rally_id, dorsales


def main():
    """Main entry point."""
    if len(sys.argv) < 2:
        print("Usage: python rally_scraper.py <input_file>")
        print("\nExample input file format:")
        print("  RallyURL: https://times.anube.es/rallies/classic/index/8328")
        print("  Dorsales: 1, 15, 7")
        sys.exit(1)
    
    input_file = sys.argv[1]
    
    try:
        # Parse input file
        print(f"Parsing input file: {input_file}")
        rally_id, dorsales = parse_input_file(input_file)
        print(f"Rally ID: {rally_id}")
        print(f"Dorsales to track: {dorsales}")
        
        # Create scraper
        scraper = RallyScraper(rally_id, dorsales)
        
        # Generate output filename
        output_file = f"rally_{rally_id}_output.xlsx"
        
        # Generate Excel report
        scraper.generate_excel(output_file)
        
    except Exception as e:
        print(f"\n[ERROR] {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
