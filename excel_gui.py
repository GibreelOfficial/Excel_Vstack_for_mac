import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

try:
    from tksheet import Sheet
    TKSHEET_AVAILABLE = True
except ImportError:
    TKSHEET_AVAILABLE = False
    from tkinter import ttk


# Improved Excel-like UI with sheet switching, column selection, search, and editing
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
try:
    from tksheet import Sheet
    TKSHEET_AVAILABLE = True
except ImportError:
    TKSHEET_AVAILABLE = False
    from tkinter import ttk

class ExcelEditorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Editor - Enhanced UI")
        self.file_path = None
        self.excel_file = None
        self.sheet_names = []
        self.current_df = None
        self.current_sheet = None
        self.sheet_widget = None
        self.search_results = None

        # Top frame for file and sheet selection
        self.top_frame = tk.Frame(self.root)
        self.top_frame.pack(fill='x', padx=5, pady=5)
        self.open_btn = tk.Button(self.top_frame, text="Open Excel File", command=self.open_file)
        self.open_btn.pack(side='left')
        self.sheet_var = tk.StringVar()
        self.sheet_menu = tk.OptionMenu(self.top_frame, self.sheet_var, "")
        self.sheet_menu.pack(side='left', padx=5)
        self.sheet_var.trace('w', self.on_sheet_switch)

        # Search area
        self.search_frame = tk.Frame(self.root)
        self.search_frame.pack(fill='x', padx=5, pady=5)
        self.column_var = tk.StringVar()
        self.column_menu = tk.OptionMenu(self.search_frame, self.column_var, "")
        self.column_menu.pack(side='left')
        self.search_entry = tk.Entry(self.search_frame)
        self.search_entry.pack(side='left', padx=5)
        self.search_btn = tk.Button(self.search_frame, text="Search", command=self.search_rows)
        self.search_btn.pack(side='left', padx=5)
        self.show_all_btn = tk.Button(self.search_frame, text="Show All", command=self.show_all_rows)
        self.show_all_btn.pack(side='left', padx=5)

        # Status bar
        self.status_var = tk.StringVar()
        self.status_label = tk.Label(self.root, textvariable=self.status_var, anchor='w')
        self.status_label.pack(fill='x')
        self.status_var.set("Open an Excel file to begin.")

        # Main area for grid
        self.grid_frame = tk.Frame(self.root)
        self.grid_frame.pack(expand=True, fill='both')

        # Save button
        self.save_btn = tk.Button(self.root, text="Save Changes", command=self.save_changes)
        self.save_btn.pack(pady=5)

    def open_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if not file_path:
            return
        try:
            self.excel_file = pd.ExcelFile(file_path)
            self.sheet_names = self.excel_file.sheet_names
            self.file_path = file_path
            self.status_var.set(f"Loaded: {file_path}")
            self.update_sheet_menu()
            self.load_sheet(self.sheet_names[0])
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open file: {e}")

    def update_sheet_menu(self):
        menu = self.sheet_menu['menu']
        menu.delete(0, 'end')
        for sheet in self.sheet_names:
            menu.add_command(label=sheet, command=lambda s=sheet: self.sheet_var.set(s))
        self.sheet_var.set(self.sheet_names[0])

    def load_sheet(self, sheet_name):
        try:
            self.current_df = self.excel_file.parse(sheet_name)
            self.current_sheet = sheet_name
            self.status_var.set(f"Viewing sheet: {sheet_name}")
            self.update_column_menu()
            self.show_all_rows()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load sheet: {e}")

    def update_column_menu(self):
        menu = self.column_menu['menu']
        menu.delete(0, 'end')
        columns = list(self.current_df.columns)
        for col in columns:
            menu.add_command(label=col, command=lambda c=col: self.column_var.set(c))
        if columns:
            self.column_var.set(columns[0])

    def on_sheet_switch(self, *args):
        sheet = self.sheet_var.get()
        if sheet:
            self.load_sheet(sheet)

    def show_all_rows(self):
        self.display_grid(self.current_df)

    def search_rows(self):
        val = self.search_entry.get()
        if not val:
            messagebox.showerror("Error", "Enter a search value.")
            return
        all_results = []
        for sheet_name in self.sheet_names:
            df = self.excel_file.parse(sheet_name)
            mask = df.apply(lambda row: row.astype(str).str.contains(val, case=False, na=False).any(), axis=1)
            results = df[mask]
            if not results.empty:
                all_results.append((sheet_name, results))
        self.display_multi_sheet_results(all_results)

    def display_multi_sheet_results(self, all_results):
        for widget in self.grid_frame.winfo_children():
            widget.destroy()
        if not all_results:
            tk.Label(self.grid_frame, text="No results found in any sheet.").pack()
            return
        for sheet_name, df in all_results:
            tk.Label(self.grid_frame, text=f"Sheet: {sheet_name}", font="bold").pack(anchor='w', pady=(10,2))
            if TKSHEET_AVAILABLE:
                sheet_widget = Sheet(self.grid_frame,
                                     data=df.values.tolist(),
                                     headers=list(df.columns),
                                     show_x_scrollbar=True,
                                     show_y_scrollbar=True)
                sheet_widget.enable_bindings(("single_select", "drag_select", "column_select", "row_select", "edit_cell"))
                sheet_widget.pack(expand=True, fill='both', padx=5, pady=2)
                # Attach save button for this sheet's results
                save_btn = tk.Button(self.grid_frame, text=f"Save Changes to {sheet_name}",
                                    command=lambda sn=sheet_name, sw=sheet_widget, dfn=df: self.save_search_results(sn, sw, dfn))
                save_btn.pack(pady=(0,10))
            else:
                tree = ttk.Treeview(self.grid_frame)
                tree['columns'] = list(df.columns)
                tree['show'] = 'headings'
                for col in df.columns:
                    tree.heading(col, text=col)
                    tree.column(col, width=100)
                for row in df.itertuples(index=False):
                    tree.insert('', 'end', values=row)
                tree.pack(expand=True, fill='both', padx=5, pady=2)
                tk.Label(self.grid_frame, text="Install 'tksheet' for editing.").pack()

    def save_search_results(self, sheet_name, sheet_widget, df):
        # Get edited data from tksheet
        new_data = sheet_widget.get_sheet_data(return_copy=True)
        new_df = pd.DataFrame(new_data, columns=df.columns)
        # Load full sheet, update matching rows by index
        full_df = self.excel_file.parse(sheet_name)
        # Find indices in full_df that match the search results
        mask = full_df.apply(lambda row: row.astype(str).str.contains(self.search_entry.get(), case=False, na=False).any(), axis=1)
        full_df.loc[mask, :] = new_df.values
        try:
            with pd.ExcelWriter(self.file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                full_df.to_excel(writer, sheet_name=sheet_name, index=False)
            self.status_var.set(f"Changes saved to {sheet_name}.")
            messagebox.showinfo("Success", f"Changes saved to sheet '{sheet_name}'.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save: {e}")

    def display_grid(self, df):
        for widget in self.grid_frame.winfo_children():
            widget.destroy()
        if df is None or df.empty:
            tk.Label(self.grid_frame, text="No data to display.").pack()
            return
        if TKSHEET_AVAILABLE:
            self.sheet_widget = Sheet(self.grid_frame,
                                      data=df.values.tolist(),
                                      headers=list(df.columns),
                                      show_x_scrollbar=True,
                                      show_y_scrollbar=True)
            self.sheet_widget.enable_bindings(("single_select", "drag_select", "column_select", "row_select", "edit_cell"))
            self.sheet_widget.pack(expand=True, fill='both')
        else:
            tree = ttk.Treeview(self.grid_frame)
            tree['columns'] = list(df.columns)
            tree['show'] = 'headings'
            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
            for row in df.itertuples(index=False):
                tree.insert('', 'end', values=row)
            tree.pack(expand=True, fill='both')
            self.status_var.set("Install 'tksheet' for full Excel-like editing.")

    def save_changes(self):
        if not self.current_df or not self.file_path:
            messagebox.showerror("Error", "No data to save.")
            return
        if TKSHEET_AVAILABLE and self.sheet_widget:
            new_data = self.sheet_widget.get_sheet_data(return_copy=True)
            self.current_df = pd.DataFrame(new_data, columns=self.current_df.columns)
        try:
            with pd.ExcelWriter(self.file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                self.current_df.to_excel(writer, sheet_name=self.current_sheet, index=False)
            self.status_var.set("Changes saved.")
            messagebox.showinfo("Success", "Changes saved to Excel file.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelEditorApp(root)
    root.mainloop()
