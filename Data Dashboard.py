"""
Data Dashboard (Tkinter) - data_dashboard.py

Features:
- Open CSV / Excel
- Display data in a table (Treeview)
- Filter by column + value
- Plot Line / Bar / Pie inside the GUI
- Save plot as image and export filtered data to CSV

Required:
pip install pandas matplotlib openpyxl
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import os

# --------------------------
# Data Handling Class
# --------------------------
class DataDashboard:
    def __init__(self, root):
        self.root = root
        self.root.title("📊 Data Dashboard")
        self.root.geometry("1000x650")
        self.df = None
        self.filtered_df = None
        self.current_file = None

        self.create_widgets()

    def create_widgets(self):
        # ----------- Top Toolbar: Buttons -----------
        toolbar = ttk.Frame(self.root)
        toolbar.pack(side=tk.TOP, fill=tk.X, padx=6, pady=6)

        btn_open = ttk.Button(toolbar, text="Open File (CSV / Excel)", command=self.open_file)
        btn_open.pack(side=tk.LEFT, padx=4)

        btn_export_csv = ttk.Button(toolbar, text="Export Filtered to CSV", command=self.export_filtered_csv)
        btn_export_csv.pack(side=tk.LEFT, padx=4)

        btn_save_plot = ttk.Button(toolbar, text="Save Plot as Image", command=self.save_plot)
        btn_save_plot.pack(side=tk.LEFT, padx=4)

        ttk.Label(toolbar, text="Filter by:").pack(side=tk.LEFT, padx=(20,4))

        # Column dropdown
        self.col_var = tk.StringVar()
        self.col_menu = ttk.Combobox(toolbar, textvariable=self.col_var, state="readonly", width=25)
        self.col_menu.pack(side=tk.LEFT, padx=4)
        self.col_menu.bind("<<ComboboxSelected>>", self.on_column_selected)

        # Value dropdown
        self.value_var = tk.StringVar()
        self.value_menu = ttk.Combobox(toolbar, textvariable=self.value_var, state="readonly", width=25)
        self.value_menu.pack(side=tk.LEFT, padx=4)
        self.value_menu.bind("<<ComboboxSelected>>", self.apply_filter)

        # Chart type dropdown
        ttk.Label(toolbar, text="Chart:").pack(side=tk.LEFT, padx=(20,4))
        self.chart_type = tk.StringVar(value="line")
        chart_menu = ttk.Combobox(toolbar, textvariable=self.chart_type, state="readonly", width=10)
        chart_menu['values'] = ("line", "bar", "pie")
        chart_menu.pack(side=tk.LEFT, padx=4)
        chart_menu.bind("<<ComboboxSelected>>", lambda e: self.draw_default_plot())

        # ----------- Middle Layout: Table + Plot -----------
        middle = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        middle.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

        # Right: Data Table
        right_frame = ttk.Frame(middle, width=480)
        middle.add(right_frame, weight=1)

        self.tree = ttk.Treeview(right_frame, columns=(), show="headings")
        vsb = ttk.Scrollbar(right_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(right_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        # Search box
        search_frame = ttk.Frame(right_frame)
        search_frame.pack(fill=tk.X, pady=6)
        ttk.Label(search_frame, text="Search (text across all columns):").pack(side=tk.LEFT, padx=4)
        self.search_var = tk.StringVar()
        entry_search = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        entry_search.pack(side=tk.LEFT, padx=4)
        entry_search.bind("<Return>", lambda e: self.search_table())
        ttk.Button(search_frame, text="Search", command=self.search_table).pack(side=tk.LEFT, padx=4)
        ttk.Button(search_frame, text="Clear", command=self.reset_search).pack(side=tk.LEFT, padx=4)

        # Left: Plot Area
        left_frame = ttk.Frame(middle, width=520)
        middle.add(left_frame, weight=1)

        # Matplotlib Plot Area
        self.fig, self.ax = plt.subplots(figsize=(6,4))
        plt.tight_layout()
        self.canvas = FigureCanvasTkAgg(self.fig, master=left_frame)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        # X & Y axis selectors
        plot_opts = ttk.Frame(left_frame)
        plot_opts.pack(fill=tk.X, pady=6)
        ttk.Label(plot_opts, text="X Axis:").pack(side=tk.LEFT, padx=4)
        self.x_var = tk.StringVar()
        self.x_menu = ttk.Combobox(plot_opts, textvariable=self.x_var, state="readonly", width=18)
        self.x_menu.pack(side=tk.LEFT, padx=4)

        ttk.Label(plot_opts, text="Y Axis:").pack(side=tk.LEFT, padx=4)
        self.y_var = tk.StringVar()
        self.y_menu = ttk.Combobox(plot_opts, textvariable=self.y_var, state="readonly", width=18)
        self.y_menu.pack(side=tk.LEFT, padx=4)

        ttk.Button(plot_opts, text="Plot", command=self.draw_plot).pack(side=tk.LEFT, padx=6)

    # --------------------------
    # Load CSV / Excel
    # --------------------------
    def open_file(self):
        fpath = filedialog.askopenfilename(
            title="Select CSV or Excel File",
            filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx; *.xls"), ("All files", "*.*")]
        )
        if not fpath:
            return

        try:
            if fpath.lower().endswith((".xls", ".xlsx")):
                df = pd.read_excel(fpath)
            else:
                df = pd.read_csv(fpath)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open file:\n{e}")
            return

        self.df = df
        self.filtered_df = df.copy()
        self.current_file = fpath
        self.populate_table()
        self.populate_columns()
        self.draw_default_plot()

        messagebox.showinfo("Loaded", f"Loaded: {os.path.basename(fpath)}\nColumns: {len(df.columns)}  Rows: {len(df)}")

    # --------------------------
    # Table Display
    # --------------------------
    def populate_table(self):
        self.tree.delete(*self.tree.get_children())
        for c in self.tree["columns"]:
            self.tree.heading(c, text="")

        if self.df is None:
            return

        cols = list(self.filtered_df.columns)
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=120, anchor=tk.W)

        for r in self.filtered_df.itertuples(index=False, name=None):
            self.tree.insert("", tk.END, values=["" if pd.isna(v) else str(v) for v in r])

    def populate_columns(self):
        cols = list(self.df.columns)
        self.col_menu['values'] = ("(Select Column)",) + tuple(cols)
        self.col_menu.current(0)

        self.x_menu['values'] = ("",) + tuple(cols)
        self.y_menu['values'] = ("",) + tuple(cols)

        if len(cols) >= 2:
            self.x_menu.current(0)
            self.y_menu.current(0)

    # --------------------------
    # Filtering
    # --------------------------
    def on_column_selected(self, event=None):
        col = self.col_var.get()
        if not col or col == "(Select Column)":
            self.value_menu['values'] = ()
            return

        vals = sorted(list(map(str, self.df[col].dropna().unique().tolist())))[:200]
        self.value_menu['values'] = ("(All Values)",) + tuple(vals)
        self.value_menu.current(0)

    def apply_filter(self, event=None):
        col = self.col_var.get()
        val = self.value_var.get()
        if not col or col == "(Select Column)" or val == "(All Values)":
            self.filtered_df = self.df.copy()
        else:
            self.filtered_df = self.df[self.df[col].astype(str) == val].copy()

        self.populate_table()
        self.draw_default_plot()

    # --------------------------
    # Searching
    # --------------------------
    def search_table(self):
        q = self.search_var.get().strip().lower()
        if not q:
            self.reset_search()
            return

        mask = self.df.apply(lambda row: row.astype(str).str.lower().str.contains(q).any(), axis=1)
        self.filtered_df = self.df[mask].copy()
        self.populate_table()
        self.draw_default_plot()

    def reset_search(self):
        self.search_var.set("")
        self.filtered_df = self.df.copy()
        self.populate_table()
        self.draw_default_plot()

    # --------------------------
    # Plotting
    # --------------------------
    def clear_plot(self):
        self.ax.clear()

    def draw_default_plot(self):
        df = self.filtered_df
        if df is None or df.empty:
            self.clear_plot()
            self.ax.text(0.5, 0.5, "No data to plot", ha="center", va="center")
            self.canvas.draw()
            return

        numeric_cols = df.select_dtypes(include=["number"]).columns.tolist()
        all_cols = df.columns.tolist()

        if numeric_cols and len(all_cols) >= 2:
            x_col = all_cols[0]
            y_col = numeric_cols[0]
        else:
            x_col = all_cols[0]
            y_col = None

        self.x_var.set(x_col)
        self.y_var.set(y_col if y_col else "")

        self.clear_plot()

        try:
            if self.chart_type.get() == "line" and y_col:
                self.ax.plot(df[x_col].astype(str), df[y_col])
                self.ax.set_title(f"Line: {y_col} vs {x_col}")
            elif self.chart_type.get() == "bar" and y_col:
                self.ax.bar(df[x_col].astype(str), df[y_col])
                self.ax.set_title(f"Bar: {y_col} vs {x_col}")
            elif self.chart_type.get() == "pie":
                counts = df[x_col].astype(str).value_counts().nlargest(10)
                self.ax.pie(counts.values, labels=counts.index, autopct="%1.1f%%")
                self.ax.set_title(f"Pie: {x_col} (Top 10)")
            else:
                self.ax.text(0.5, 0.5, "No valid plot", ha="center", va="center")
        except Exception as e:
            self.ax.text(0.5, 0.5, f"Plot error:\n{e}", ha="center", va="center")

        self.canvas.draw()

    def draw_plot(self):
        df = self.filtered_df
        x_col = self.x_var.get()
        y_col = self.y_var.get()

        if x_col not in df.columns:
            messagebox.showwarning("Warning", "Select a valid X column")
            return

        self.clear_plot()

        if y_col and y_col in df.columns:
            x = df[x_col].astype(str)
            y = pd.to_numeric(df[y_col], errors="coerce").fillna(0)

            if self.chart_type.get() == "line":
                self.ax.plot(x, y)
            elif self.chart_type.get() == "bar":
                self.ax.bar(x, y)
            elif self.chart_type.get() == "pie":
                grouped = df.groupby(x_col)[y_col].sum().nlargest(10)
                self.ax.pie(grouped.values, labels=grouped.index, autopct="%1.1f%%")
        else:
            counts = df[x_col].astype(str).value_counts().nlargest(10)
            if self.chart_type.get() == "pie":
                self.ax.pie(counts.values, labels=counts.index, autopct="%1.1f%%")
            else:
                self.ax.bar(counts.index, counts.values)

        self.ax.set_title(f"{self.chart_type.get().capitalize()}: {y_col} vs {x_col}")
        for label in self.ax.get_xticklabels():
            label.set_rotation(45)
        self.canvas.draw()

    # --------------------------
    # Saving
    # --------------------------
    def save_plot(self):
        fpath = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG", "*.png")])
        if not fpath:
            return
        try:
            self.fig.savefig(fpath, bbox_inches="tight")
            messagebox.showinfo("Saved", f"Plot saved: {os.path.basename(fpath)}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save:\n{e}")

    def export_filtered_csv(self):
        fpath = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not fpath:
            return
        try:
            self.filtered_df.to_csv(fpath, index=False)
            messagebox.showinfo("Saved", f"Filtered data saved: {os.path.basename(fpath)}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed:\n{e}")


# --------------------------
# Run App
# --------------------------
def main():
    root = tk.Tk()
    app = DataDashboard(root)
    root.mainloop()

if __name__ == "__main__":
    main()
