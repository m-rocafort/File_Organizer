import os
import shutil
import pandas as pd
from tkinter import Tk, filedialog, Button, Label
from datetime import datetime

# ---------------------------------------------------------
# Welcome Screen
# ---------------------------------------------------------

def show_completion_prompt():
    """Display a popup window when processing is completed."""
    popup = Tk()
    popup.title("Process Completed")
    popup.geometry("350x150")

    Label(
        popup,
        text="File processing completed successfully!",
        font=("Arial", 12),
        justify="center"
    ).pack(pady=20)

    Button(
        popup,
        text="OK",
        font=("Arial", 12),
        width=10,
        command=popup.destroy
    ).pack(pady=10)

    popup.mainloop()


def show_welcome_screen():
    """Display a simple welcome window with a Start button."""
    root = Tk()
    root.title("File Organizer Utility")
    root.geometry("400x200")

    Label(
        root,
        text="Welcome to the File Organizer Utility\n\nClick START to begin.",
        font=("Arial", 12),
        justify="center"
    ).pack(pady=20)

    Button(
        root,
        text="START",
        font=("Arial", 14),
        width=12,
        command=root.destroy
    ).pack(pady=10)

    root.mainloop()


# ---------------------------------------------------------
# File & Folder Selection Prompts
# ---------------------------------------------------------

def select_input_file():
    """Prompt user to select Excel or CSV file."""
    Tk().withdraw()
    file_path = filedialog.askopenfilename(
        title="Select Excel or CSV file",
        filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv")]
    )
    return file_path

def select_target_folder():
    """Prompt user to select folder containing files to process."""
    Tk().withdraw()
    folder_path = filedialog.askdirectory(title="Select folder containing files")
    return folder_path


# ---------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------

def clean_name(name):
    """Create a clean file name: lowercase, no spaces, safe characters."""
    name = name.lower().replace(" ", "_")
    for bad in ['#', '%', '&', '{', '}', '\\', '/', ':', '<', '>', '*', '?', '$', '!']:
        name = name.replace(bad, "")
    return name

def load_spreadsheet(path):
    """Load Excel or CSV file into a DataFrame."""
    try:
        if path.endswith(".csv"):
            df = pd.read_csv(path)
        else:
            df = pd.read_excel(path)
        return df
    except Exception as e:
        print(f"ERROR: Cannot read spreadsheet: {e}")
        return None

def ensure_folder(path):
    """Create folder if it does not exist."""
    if not os.path.exists(path):
        os.makedirs(path)


# ---------------------------------------------------------
# Main Processing
# ---------------------------------------------------------

def process_files(input_file, target_folder):
    df = load_spreadsheet(input_file)
    if df is None:
        return

    required_columns = {"file_name", "category"}
    if not required_columns.issubset(df.columns):
        print("ERROR: Spreadsheet must contain 'file_name' and 'category' columns.")
        return

    # Add result columns to the same spreadsheet
    df["clean_name"] = ""
    df["status"] = ""
    df["details"] = ""

    for index, row in df.iterrows():
        original_name = row["file_name"]
        category = str(row["category"])
        clean_filename = clean_name(original_name)

        original_path = os.path.join(target_folder, original_name)
        new_path = os.path.join(target_folder, clean_filename)

        category_folder = os.path.join(target_folder, category)
        ensure_folder(category_folder)
        final_path = os.path.join(category_folder, clean_filename)

        df.at[index, "clean_name"] = clean_filename

        if not os.path.exists(original_path):
            df.at[index, "status"] = "missing"
            df.at[index, "details"] = "File not found"
            continue

        try:
            os.rename(original_path, new_path)
            shutil.move(new_path, final_path)

            df.at[index, "status"] = "processed"
            df.at[index, "details"] = f"Moved to {category_folder}"

        except Exception as e:
            df.at[index, "status"] = "error"
            df.at[index, "details"] = str(e)

    # Save results back to the same file
    if input_file.endswith(".csv"):
        df.to_csv(input_file, index=False)
    else:
        # Save Excel file
        df.to_excel(input_file, index=False)

        # Auto-fit columns using openpyxl
        from openpyxl import load_workbook

        wb = load_workbook(input_file)
        ws = wb.active

        for column_cells in ws.columns:
            max_length = 0
            column = column_cells[0].column_letter

            for cell in column_cells:
                try:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
                except:
                    pass

            ws.column_dimensions[column].width = max_length + 2  # padding

        wb.save(input_file)

    print(f"Processing complete. Results written to: {input_file}")


# ---------------------------------------------------------
# Run Script
# ---------------------------------------------------------

if __name__ == "__main__":
    show_welcome_screen()

    print("Select your input spreadsheet...")
    input_file = select_input_file()

    print("Select the folder containing your files...")
    target_folder = select_target_folder()

    print("Starting file organizer...")
    process_files(input_file, target_folder)
    
    show_completion_prompt()
    print("Done.")
