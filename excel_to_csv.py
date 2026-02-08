import pandas as pd
import sys
import os
from pathlib import Path


def convert_excel_to_csv(excel_file, output_dir=None, sheet_name=None):
    """
    Convert Excel file to CSV format.

    Args:
        excel_file: Path to the Excel file (.xlsx or .xls)
        output_dir: Directory to save CSV files (default: same as Excel file)
        sheet_name: Specific sheet name to convert (default: all sheets)
    """
    try:
        # Read Excel file
        excel_path = Path(excel_file)

        if not excel_path.exists():
            print(f"Error: File '{excel_file}' not found.")
            return

        # Set output directory
        if output_dir is None:
            output_dir = excel_path.parent
        else:
            output_dir = Path(output_dir)
            output_dir.mkdir(parents=True, exist_ok=True)

        # Read all sheets or specific sheet
        if sheet_name:
            df = pd.read_excel(excel_file, sheet_name=sheet_name)
            output_file = output_dir / f"{excel_path.stem}_{sheet_name}.csv"
            df.to_csv(output_file, index=False, encoding='utf-8')
            print(f"Converted sheet '{sheet_name}' to: {output_file}")
        else:
            # Read all sheets
            excel_data = pd.read_excel(excel_file, sheet_name=None)

            if len(excel_data) == 1:
                # Single sheet: save without sheet name suffix
                sheet_name, df = list(excel_data.items())[0]
                output_file = output_dir / f"{excel_path.stem}.csv"
                df.to_csv(output_file, index=False, encoding='utf-8')
                print(f"Converted to: {output_file}")
            else:
                # Multiple sheets: save each with sheet name suffix
                for sheet_name, df in excel_data.items():
                    output_file = output_dir / f"{excel_path.stem}_{sheet_name}.csv"
                    df.to_csv(output_file, index=False, encoding='utf-8')
                    print(f"Converted sheet '{sheet_name}' to: {output_file}")

        print("Conversion completed successfully!")

    except Exception as e:
        print(f"Error converting file: {str(e)}")


def main():
    if len(sys.argv) < 2:
        print("Usage: python excel_to_csv.py <excel_file> [output_dir] [sheet_name]")
        print("\nExamples:")
        print("  python excel_to_csv.py data.xlsx")
        print("  python excel_to_csv.py data.xlsx output_folder")
        print("  python excel_to_csv.py data.xlsx output_folder Sheet1")
        sys.exit(1)

    excel_file = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else None
    sheet_name = sys.argv[3] if len(sys.argv) > 3 else None

    convert_excel_to_csv(excel_file, output_dir, sheet_name)


if __name__ == "__main__":
    main()
