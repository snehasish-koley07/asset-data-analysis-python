import pandas as pd

file_path = r"C:\Users\SNEHASISH KOLEY\Desktop\Book1.xlsx"
output_path = r"C:\Users\SNEHASISH KOLEY\Desktop\unique_assets_with_count.xlsx"

try:
    print("Reading asset data from Book1.xlsx...")
    df = pd.read_excel(file_path)

    print(f"\nOriginal rows: {len(df)}")
    print("Columns found:", list(df.columns))
    
    # Debug: Check Book val. column
    print(f"\nBook val. data type: {df['Book val.'].dtype}")
    print(f"Non-null Book val. entries: {df['Book val.'].notna().sum()}")
    print(f"Sample Book val. values:\n{df['Book val.'].head(10)}")
    
    # Convert Book val. to numeric, replacing errors with 0
    df['Book val.'] = pd.to_numeric(df['Book val.'], errors='coerce').fillna(0)

    # Group by Asset Description + Assets GL description
    asset_summary = df.groupby(
        ['Asset Description', 'Assets GL description'],
        as_index=False,
        dropna=False
    ).agg(
        Total_Count=('Book val.', 'size'),
        Total_Book_Value=('Book val.', 'sum')
    )

    # Sort alphabetically
    asset_summary = asset_summary.sort_values(
        by='Asset Description', ascending=True
    )

    # Add serial number
    asset_summary = asset_summary.reset_index(drop=True)
    asset_summary.insert(0, 'S.No', range(1, len(asset_summary) + 1))

    # Summary prints
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Total original records: {len(df)}")
    print(f"Unique asset descriptions: {len(asset_summary)}")
    print(f"Total Book Value: ₹{df['Book val.'].sum():,.2f}")
    
    # Show rows with zero counts
    zero_count_rows = asset_summary[asset_summary['Total_Count'] == 0]
    print(f"\nRows with zero count: {len(zero_count_rows)}")

    # Export to Excel
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        asset_summary.to_excel(
            writer, sheet_name='Unique Asset Summary', index=False
        )

        worksheet = writer.sheets['Unique Asset Summary']
        worksheet.column_dimensions['A'].width = 8
        worksheet.column_dimensions['B'].width = 45
        worksheet.column_dimensions['C'].width = 35
        worksheet.column_dimensions['D'].width = 15
        worksheet.column_dimensions['E'].width = 18

        for cell in worksheet[1]:
            cell.font = cell.font.copy(bold=True)

    print("\n✓ Unique asset summary created successfully")
    print(f"✓ Saved at: {output_path}")

except FileNotFoundError:
    print(f"❌ File not found: {file_path}")

except PermissionError:
    print("\n❌ PERMISSION DENIED!")
    print("The file is open in Excel. Please CLOSE it and run again.")

except Exception as e:
    print(f"❌ Error occurred: {e}")