import pandas as pd
import os
import re

# Read the Excel file
excel_path = r'c:\Users\E1547548\Desktop\ESSA Database_Updated.xlsx'
df = pd.read_excel(excel_path, sheet_name='Sheet2')

# Get list of files in the drawings folder (including subfolders)
drawings_folder = r'c:\Users\E1547548\Desktop\81 Rittal Manufacturing Approval Dwgs'
file_paths = {}  # Dictionary to map filename to full path
for root, dirs, files_list in os.walk(drawings_folder):
    for file in files_list:
        file_paths[file] = os.path.join(root, file)

files = list(file_paths.keys())

print(f"Found {len(files)} files in the drawings folder (including subfolders)")
print(f"Excel sheet has {len(df)} rows")

# Function to find matching file for a drawing reference
def find_file_path(drawing_ref):
    if pd.isna(drawing_ref) or drawing_ref == '':
        return ''
    
    # Clean the drawing reference
    ref_clean = str(drawing_ref).strip()
    
    # Try exact matches first (with various extensions)
    for ext in ['.pdf', '.dwg', '.PDF', '.DWG']:
        exact_match = ref_clean + ext
        if exact_match in files:
            return file_paths[exact_match]
    
    # Try partial matches (case insensitive)
    ref_pattern = re.escape(ref_clean.replace(' ', '').lower())
    for file in files:
        file_clean = file.replace(' ', '').lower()
        if ref_pattern in file_clean:
            return file_paths[file]
    
    # Extract base drawing number (e.g., "N126224" from "N126224 01 TS A3")
    base_match = re.match(r'([A-Z]\d+)', ref_clean, re.IGNORECASE)
    if base_match:
        base_num = base_match.group(1).lower()
        for file in files:
            file_lower = file.lower()
            # Check if file starts with the base number
            if file_lower.startswith(base_num):
                return file_paths[file]
    
    return 'Not Found'

# Add the file path column
print("\nMatching drawing references to files...")
df['Drawing File Path'] = df['Drawing Reference'].apply(find_file_path)

# Save the updated Excel file
print("\nSaving updated Excel file...")
with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
    df.to_excel(writer, sheet_name='Sheet2', index=False)

print('✓ Updated Excel file successfully!')
print(f'✓ Added column: "Drawing File Path"')
print(f'\nSample results:')
print('-' * 80)
for idx, row in df.head(15).iterrows():
    status = '✓' if row['Drawing File Path'] not in ['', 'Not Found'] else '✗'
    print(f"{status} {row['Drawing Reference']:<25} -> {os.path.basename(row['Drawing File Path']) if row['Drawing File Path'] not in ['', 'Not Found'] else row['Drawing File Path']}")

# Summary
matched = df[~df['Drawing File Path'].isin(['', 'Not Found'])].shape[0]
not_found = df[df['Drawing File Path'] == 'Not Found'].shape[0]
empty = df[df['Drawing File Path'] == ''].shape[0]

print('\n' + '=' * 80)
print(f"Summary:")
print(f"  Matched: {matched}/{len(df)}")
print(f"  Not Found: {not_found}/{len(df)}")
print(f"  Empty: {empty}/{len(df)}")
