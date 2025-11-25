import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import win32com.client as win32
import os

# GUI functions

def select_claim_file():
    file_path = filedialog.askopenfilename(
        filetypes=[("Word Documents", "*.docx *.doc")]
    )
    entry_claim.delete(0, tk.END)
    entry_claim.insert(0, file_path)

def read_pairs_from_text():
    """
    Each line should be: element = reference
    """
    pairs = {}
    lines = text_pairs.get("1.0", tk.END).splitlines()
    for line in lines:
        if "=" in line:
            element, ref = line.split("=", 1)
            pairs[element.strip()] = ref.strip()
    return pairs

# Macro logic

def run_macro():
    claim_path = entry_claim.get()
    if not claim_path:
        messagebox.showerror("Error", "Select a claims document.")
        return

    element_dict = read_pairs_from_text()
    if not element_dict:
        messagebox.showerror("Error", "Enter at least one element → reference pair.")
        return

    try:
        # Opens Word and turns on track changes
        word = win32.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(claim_path)
        doc.TrackRevisions = True

        total_items = len(element_dict)
        done = 0

        # Loop through each element-reference pair
        for element, refnum in element_dict.items():
            doc_range = doc.Content
            find = doc_range.Find
            find.ClearFormatting()
            find.Text = element
            find.MatchCase = False
            find.MatchWholeWord = True
            find.MatchWildcards = False
            find.Wrap = 0

            found = True
            while found:
                found = find.Execute()
                if found:
                    found_range = doc_range.Duplicate
                    found_range.Collapse(0)

                    # Only insert if the reference is not already present
                    next_text_range = doc.Range(found_range.Start, found_range.Start + len(f" ({refnum})"))
                    if f"({refnum})" not in next_text_range.Text:
                        found_range.InsertAfter(f" ({refnum})")

                    # Advance the main search range to prevent infinite loop
                    doc_range.Start = found_range.End

            # Update progress bar
            done += 1
            progress_var.set(done / total_items * 100)
            root.update_idletasks()

        # Save new file
        base, ext = os.path.splitext(claim_path)
        new_path = base + "_reference_signs" + ext
        doc.SaveAs(new_path)
        doc.Close()
        word.Quit()

        progress_var.set(0)
        messagebox.showinfo("Success", f"New file created:\n{new_path}")

        if open_after_var.get():
            os.startfile(new_path)

    except Exception as e:
        messagebox.showerror("Error", str(e))

# GUI Layout

root = tk.Tk()
root.title("Reference Sign Inserter")
root.geometry("525x450")

# Claim file selection
frame_claim = tk.Frame(root, pady=5)
frame_claim.pack(fill="x")
tk.Label(frame_claim, text="Claims document:").pack(side="left", padx=5)
entry_claim = tk.Entry(frame_claim, width=50)
entry_claim.pack(side="left", padx=5)
tk.Button(frame_claim, text="Browse", command=select_claim_file).pack(side="left", padx=5)

# Element-reference pairs text box
tk.Label(root, text="Provide element-reference sign pairs below. One per line in the format: " "element = reference", 
         wraplength=600).pack(anchor="w", padx=10, pady=10)
text_pairs = tk.Text(root, height=15, width=70)
text_pairs.pack(padx=10, pady=5)

# Progress bar
progress_var = tk.DoubleVar()
progress_bar = ttk.Progressbar(root, variable=progress_var, maximum=100)
progress_bar.pack(fill="x", padx=10, pady=5)

# Auto-open checkbox
open_after_var = tk.BooleanVar(value=True)
tk.Checkbutton(root, text="Open file after processing", variable=open_after_var).pack(anchor="w", padx=10)

# Run button
tk.Button(root, text="Run", width=20, command=run_macro).pack(pady=10)

root.mainloop()