import pandas as pd
import shutil
import os

def process_excel_tabs(input_file, output_file):
    # Create a writable copy of the input file
    temp_file = "temp_copy_gasto_trib.xlsx"
    shutil.copy(input_file, temp_file)

    sheets = [f'Q XI'] + [f'Q XII'] + [f'Q XIII'] + [f'Q XIV'] + [f'Q XV'] + [f'Q XVI'] + [f'Q XVII'] + [f'Q XVIII'] + [
        f'Q XIX'] + [f'Q XX'] + [f'Q XXI'] + [f'Q XXII'] + [f'Q XXIII'] + [f'Q XXIV'] + [f'Q XXV']
    all_data = []

    # Read each sheet and process
    for sheet in sheets:
        df = pd.read_excel(temp_file, sheet_name=sheet, header=None, engine='openpyxl')

        # Extract tax type from A3 cell (row index 2, column index 0)
        tax_type = df.iloc[2, 0]

        # Drop first four rows
        df = df.iloc[4:].reset_index(drop=True)

        # Rename columns using row 1 (now index 0 after dropping previous rows)
        df.columns = df.iloc[0]
        df = df[1:].reset_index(drop=True)

        # Add 'tipo de imposto' column
        df['tipo de imposto'] = tax_type

        # Drop rows where first column is empty
        df = df.dropna(subset=[df.columns[0]])

        # Append processed dataframe to the list
        all_data.append(df)

    # Merge all sheets
    final_df = pd.concat(all_data, ignore_index=True)

    # Save to new Excel file
    final_df.to_excel(output_file, index=False, engine='openpyxl')

    # Remove temporary file
    os.remove(temp_file)


# Example usage
input_excel = "C:/Users/tjrgi/Downloads/DGT Previsão PLOA 2025 - Quadros - v1.01.xlsx"
output_excel = "gastos_tributarios_vigencia.xlsx"
process_excel_tabs(input_excel, output_excel)
