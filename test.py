# test_excel_module.py
from excel_module import ExcelModule   # assuming your class is saved as excel_module.py

def main():
    convert_excel = ExcelModule()

    # Test 1: Single file conversion (overwrite mode)
    # Source file will be converted in the same folder, original may be deleted
    convert_excel.single_file(r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\ALL_nj_nov_2025.xls", fmt=".xlsx")

    # Test 2: Single file conversion (with destination folder)
    # Converted file will be saved in 'converted' folder, source file stays
    convert_excel.single_file(
        r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\nj-sublate-11-20-2025.xls",
        dest_path=r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\single_destination_folder",
        fmt=".csv"
    )

    # Test 3: Folder conversion (overwrite mode)
    # All Excel files in folder will be converted in place, originals may be deleted
    convert_excel.in_folder(r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\folder", fmt=".xlsx")

    # Test 4: Folder conversion (with destination folder)
    # All Excel files in folder will be converted into 'converted' folder, originals stay
    convert_excel.in_folder(
        r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\folder - Copy",
        dest_path=r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\folder - Copy\destination",
        fmt=".csv"
    )


    # Test auto-create of destination folder (single file)
    convert_excel.single_file(
        r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\nj-tat-2025 (4).xls",
        dest_path=r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\auto_created_for_single",
        fmt=".xlsx"
    )

    # Test auto-create of destination folder (folder conversion)
    convert_excel.in_folder(
        r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\folder - Copy (2)",
        dest_path=r"C:\Users\Karl_Bacani\OneDrive - SGS\Desktop\Open Daily\z_for testing\excel converter - Copy\auto_created_for_foldered",
        fmt=".csv"
    )


    del convert_excel

if __name__ == "__main__":
    main()
