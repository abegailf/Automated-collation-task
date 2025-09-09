import pandas as pd
import os
import collections

def group_and_combine_tsvs(folder_path, output_filename):
    """
    Groups TSV files by a 4-digit prefix and type ('outcomes'/'questions'),
    combines the data for each group, and saves each group to a separate
    sheet in a single Excel file.
    """
    try:
        all_tsv_files = [f for f in os.listdir(folder_path) if f.endswith('.tsv')]

        if not all_tsv_files:
            print("No TSV files found in the specified folder.")
            return

        # Use a dictionary to group file paths by their final sheet name
        grouped_files = collections.defaultdict(list)
        for filename in all_tsv_files:
            # Make sure the filename is long enough
            if len(filename) > 4:
                prefix = filename[:4]
                if 'outcomes' in filename:
                    sheet_name = f"{prefix}-outcomes"
                elif 'questions' in filename:
                    sheet_name = f"{prefix}-questions"
                else:
                    continue # Skip files that don't fit the pattern
                
                full_path = os.path.join(folder_path, filename)
                grouped_files[sheet_name].append(full_path)

        # Create the Excel file and write the combined data for each group
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            # Sort the sheet names for a nice, predictable order
            for sheet_name in sorted(grouped_files.keys()):
                file_paths = grouped_files[sheet_name]
                
                # Read and combine all dataframes for the current group
                list_of_dfs = [pd.read_csv(f, sep='\t') for f in file_paths]
                combined_df = pd.concat(list_of_dfs, ignore_index=True)
                
                # Write the combined data to its own sheet
                combined_df.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"Created sheet '{sheet_name}' with data from {len(file_paths)} file(s).")

        print(f"\nSuccessfully created '{output_filename}' with all data grouped correctly.")

    except Exception as e:
        print(f"An error occurred: {e}")

# --- User Configuration ---
folder = "." 
output_excel_file = "collated_workbook_final.xlsx"
# --- End of User Configuration ---

if __name__ == "__main__":
    group_and_combine_tsvs(folder, output_excel_file)