import pandas as pd
import os

# --- Configuration ---
# Change this to your folder's path
folder_path = r'/Users/tikkim/Documents/PERLINTASAN NGR 2025/10. OKTOBER DEPARTURE'
# Output file name
output_file_name = 'OKTOBER DEP 2025.xlsx'
# --- End Configuration ---

output_file_path = os.path.join(folder_path, output_file_name)

# Get all .xlsx files (ignoring temp files and the output file itself)
try:
    files = sorted([
        f for f in os.listdir(folder_path)
        if f.endswith('.xlsx') and not f.startswith('~$') and f != output_file_name
    ])
except FileNotFoundError:
    print(f"❌ Error: Folder not found at: {folder_path}")
    print("Please update the 'folder_path' variable in the script.")
    files = []
except Exception as e:
    print(f"❌ Error reading folder: {e}")
    files = []

if not files:
    print("No Excel files found to merge.")
else:
    print(f"Found {len(files)} files to merge...")

    combined_data = []  # To store all DataFrames
    header_columns = None # To store column names from the first file

    for i, file in enumerate(files):
        file_path = os.path.join(folder_path, file)
        print(f"📥 Processing ({i+1}/{len(files)}): {file}")

        try:
            if i == 0:
                # --- First File ---
                # Exception: Use row 7 as header (index 6)
                df = pd.read_excel(file_path, header=6, dtype=str)
                # Save column names for other files
                header_columns = df.columns
                combined_data.append(df)
                print(f"  -> Success (Header captured from this file)")

            else:
                # --- Subsequent Files ---
                # Skip first 7 rows (including their headers)
                df = pd.read_excel(file_path, header=None, skiprows=7, dtype=str)
                
                # Check if column count matches before renaming
                if len(df.columns) == len(header_columns):
                    # Set column names to match the first file
                    df.columns = header_columns
                    combined_data.append(df)
                    print(f"  -> Success (Data appended)")
                else:
                    # Warn if the file structure is different
                    print(f"  -> ⚠️ Warning: {file} has {len(df.columns)} columns,")
                    print(f"     but the first file has {len(header_columns)}. This file will be SKIPPED.")

        except Exception as e:
            print(f"❌ Error reading {file}: {e}")

    # Merge all data into one DataFrame
    if combined_data:
        print("\n" + ("-" * 30))
        print(f"🔄 Merging data from {len(files)} files in memory...")
        final_df = pd.concat(combined_data, ignore_index=True)
        print(f"  -> Finished merging. Total {len(final_df)} rows.")

        # Save the combined file WITH header
        try:
            print(f"💾 Saving large file to '{output_file_name}'...")
            print("   (This might take a few minutes, please wait...)")
            final_df.to_excel(output_file_path, index=False, header=True)
            print("-" * 30)
            print(f"✅ All done! Please check. Combined data saved to:")
            print(output_file_path)
        except Exception as e:
            print(f"❌ Error while saving combined file: {e}")
    else:
        print("No data to merge after processing.")
