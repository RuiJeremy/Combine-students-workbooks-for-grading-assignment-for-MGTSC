import pandas as pd
import os

# === TA INPUT ===
folder_path = input("Submissions are in which file?: ")        
target_sheet = input("what's the sheet name: ") 
output_file = 'All_Students_Workbook.xlsx' 

print(f"is taking excel files from {folder_path}")


with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    
    found_any = False 
    
    for filename in os.listdir(folder_path):
        if filename.endswith(".xlsx") and filename != output_file:
            file_path = os.path.join(folder_path, filename)
            
            try:
                # 1. read the submission
                df = pd.read_excel(file_path, sheet_name=target_sheet)
                
                # 2. 
                clean_sheet_name = filename.replace('.xlsx', '')[:20]
                
                # 3. 
                df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                
                print(f"✅{clean_sheet_name} has been added")
                found_any = True
                
            except Exception as e:
                print(f"⚠️ {filename}: failed to add; sheet required may not exist.")


    if found_any:
        print(f"\n{"-" * 10} summary {"-" * 10}")
        print(f"DONE！{output_file} has been created")
    else:
        print(f"No valid files,{output_file} is empty")


all_files = os.listdir(folder_path)
excel_files = []
for f in all_files:
    if f.endswith('.xlsx'):
        excel_files.append(f)
count = len(excel_files)
print(f"Data file has {count} workbook in total！\n Please check the total no. sheets in the {output_file}")