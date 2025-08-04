print("👋 GUI script started...")
import tkinter as tk            
from tkinter import filedialog, messagebox
import subprocess
import os
import shutil

# Create the main window
root = tk.Tk()
root.title("AI PowerPoint Generator")
root.geometry("400x250")
root.config(bg="#f0f0f0")

def select_file():
    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel files", "*.xlsx")]
    )
    
    if file_path:
        try:
            # Copy the selected Excel file to the project folder with fixed name
            shutil.copy(file_path, "uploaded_data.xlsx")

            # Run the PPT generation script
            subprocess.run(["python", "generate_ppy.py"], check=True)

            messagebox.showinfo("Success", "✅ PPT generated successfully!")
            if os.path.exists("output_presentation.pptx"):
                os.startfile("output_presentation.pptx")
        except Exception as e:
            messagebox.showerror("Error", f"Something went wrong:\n{e}")

# GUI Elements
label = tk.Label(root, text="Upload your Excel file:", font=("Arial", 12), bg="#f0f0f0")
label.pack(pady=20)

upload_btn = tk.Button(root, text="Browse & Generate PPT", command=select_file, bg="#4CAF50", fg="white", font=("Arial", 11))
upload_btn.pack(pady=10)

root.mainloop()