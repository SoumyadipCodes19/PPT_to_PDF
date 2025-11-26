import sys
import os
import comtypes.client

def convert_files_in_folder(folder_path):
    folder_path = os.path.abspath(folder_path)

    if not os.path.isdir(folder_path):
        print(f"Error: Directory not found: {folder_path}")
        return

    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    powerpoint.Visible = 1

    try:
        files = os.listdir(folder_path)
        ppt_files = [f for f in files if f.lower().endswith((".ppt", ".pptx"))]

        if not ppt_files:
            print("No .ppt or .pptx files found in directory.")
            return

        print(f"Found {len(ppt_files)} files to convert...")

        for filename in ppt_files:
            input_path = os.path.join(folder_path, filename)
            file_name_no_ext = os.path.splitext(filename)[0]
            output_path = os.path.join(folder_path, f"{file_name_no_ext}.pdf")

            if os.path.exists(output_path):
                print(f"Skipping {filename} (PDF already exists)")
                continue

            print(f"Converting: {filename}")
            
            deck = powerpoint.Presentations.Open(input_path)
            deck.SaveAs(output_path, 32)
            deck.Close()
            os.remove(input_path)
            print(f"Deleted: {filename}")

        print("Conversion complete.")

    except Exception as e:
        print(f"An error occurred: {e}")
    finally:
        powerpoint.Quit()

if __name__ == "__main__":
    if len(sys.argv) > 1:
        target_folder = sys.argv[1]
    else:
        target_folder = os.getcwd()

    convert_files_in_folder(target_folder)