import calendar
import os
from datetime import datetime

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import tkinter as tk
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from openpyxl.styles import PatternFill
from tkinter import filedialog, messagebox, ttk


class SmartSalesDistributor:
    def __init__(self, root):
        self.root = root
        self.root.title("Smart Sales Distributor Pro")
        self.root.geometry("1180x760")
        self.root.minsize(1040, 680)
        self.root.configure(bg="#f3f6fb")

        self.colors = {
            "bg": "#f3f6fb",
            "surface": "#ffffff",
            "surface_alt": "#edf3ff",
            "border": "#d8e0ef",
            "text": "#162033",
            "muted": "#60708a",
            "accent": "#1e5eff",
            "accent_dark": "#1547c9",
            "success": "#129a74",
            "success_dark": "#0b7d5d",
        }

        self.input_file = ""
        self.output_dir = ""
        self.df_monthly = None
        self.chart_canvas = None

        self.setup_styles()

        self.welcome_frame = tk.Frame(self.root, bg=self.colors["bg"])
        self.main_frame = tk.Frame(self.root, bg=self.colors["bg"])

        self.show_welcome()

    def setup_styles(self):
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        self.root.option_add("*Font", ("Segoe UI", 10))

        style.configure("App.TFrame", background=self.colors["bg"])
        style.configure("Card.TFrame", background=self.colors["surface"])
        style.configure(
            "Header.TLabel",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 22),
        )
        style.configure(
            "HeroTitle.TLabel",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 28),
        )
        style.configure(
            "Subtitle.TLabel",
            background=self.colors["bg"],
            foreground=self.colors["muted"],
            font=("Segoe UI", 11),
        )
        style.configure(
            "CardTitle.TLabel",
            background=self.colors["surface"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 12),
        )
        style.configure(
            "Body.TLabel",
            background=self.colors["surface"],
            foreground=self.colors["muted"],
            font=("Segoe UI", 10),
        )
        style.configure(
            "Value.TLabel",
            background=self.colors["surface"],
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 10),
        )
        style.configure(
            "Status.TLabel",
            background=self.colors["surface_alt"],
            foreground=self.colors["accent_dark"],
            font=("Segoe UI Semibold", 10),
            padding=(10, 6),
        )
        style.configure(
            "Primary.TButton",
            font=("Segoe UI Semibold", 10),
            foreground="white",
            background=self.colors["accent"],
            borderwidth=0,
            padding=(16, 10),
            relief="flat",
        )
        style.map(
            "Primary.TButton",
            background=[("active", self.colors["accent_dark"]), ("disabled", "#aac0ff")],
            foreground=[("disabled", "#ffffff")],
        )
        style.configure(
            "Success.TButton",
            font=("Segoe UI Semibold", 11),
            foreground="white",
            background=self.colors["success"],
            borderwidth=0,
            padding=(24, 14),
            relief="flat",
        )
        style.map(
            "Success.TButton",
            background=[("active", self.colors["success_dark"]), ("disabled", "#78bda8")],
            foreground=[("disabled", "#ffffff")],
        )
        style.configure(
            "Modern.TNotebook",
            background=self.colors["bg"],
            borderwidth=0,
            tabmargins=(0, 0, 0, 0),
        )
        style.configure(
            "Modern.TNotebook.Tab",
            padding=(18, 10),
            font=("Segoe UI Semibold", 10),
            background="#e7eefc",
            foreground=self.colors["text"],
            borderwidth=1,
            relief="flat",
        )
        style.map(
            "Modern.TNotebook.Tab",
            background=[("selected", self.colors["surface"])],
            foreground=[("selected", self.colors["text"])],
        )
        style.configure(
            "Modern.TNotebook",
            background=self.colors["surface"],
            borderwidth=0,
            tabmargins=(4, 4, 4, 0),
        )
        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor="#e8edf7",
            background=self.colors["accent"],
            bordercolor="#e8edf7",
            lightcolor=self.colors["accent"],
            darkcolor=self.colors["accent"],
            thickness=10,
        )
        style.configure(
            "Preview.Treeview",
            background=self.colors["surface"],
            fieldbackground=self.colors["surface"],
            foreground=self.colors["text"],
            rowheight=28,
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Preview.Treeview.Heading",
            background="#e8eef9",
            foreground=self.colors["text"],
            font=("Segoe UI Semibold", 10),
            padding=(8, 8),
        )
        style.map(
            "Preview.Treeview",
            background=[("selected", "#dce7ff")],
            foreground=[("selected", self.colors["text"])],
        )

    def show_welcome(self):
        self.main_frame.pack_forget()
        self.welcome_frame.pack(fill="both", expand=True)

        for widget in self.welcome_frame.winfo_children():
            widget.destroy()

        hero = tk.Frame(self.welcome_frame, bg=self.colors["bg"])
        hero.pack(fill="both", expand=True, padx=80, pady=60)

        badge = tk.Label(
            hero,
            text="Sales Automation Workspace",
            bg="#dfe9ff",
            fg=self.colors["accent_dark"],
            font=("Segoe UI Semibold", 10),
            padx=16,
            pady=8,
        )
        badge.pack(anchor="center", pady=(40, 18))

        title_label = ttk.Label(
            hero,
            text="Smart Sales Distributor",
            style="HeroTitle.TLabel",
        )
        title_label.pack()

        subtitle = tk.Label(
            hero,
            text="Import monthly sales, generate polished daily schedules, and export ready-to-share Excel files.",
            bg=self.colors["bg"],
            fg=self.colors["muted"],
            font=("Segoe UI", 12),
            wraplength=760,
            justify="center",
        )
        subtitle.pack(pady=(14, 32))

        highlight = tk.Frame(
            hero,
            bg=self.colors["surface"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            bd=0,
        )
        highlight.pack(padx=110, fill="x", pady=(0, 32))

        tk.Label(
            highlight,
            text="Designed for clean import flow, clearer status feedback, and executive-friendly presentation.",
            bg=self.colors["surface"],
            fg=self.colors["text"],
            font=("Segoe UI", 11),
            padx=28,
            pady=20,
        ).pack()

        start_button = ttk.Button(
            hero,
            text="Open Workspace",
            command=self.show_main,
            style="Primary.TButton",
        )
        start_button.pack()

    def show_main(self):
        self.welcome_frame.pack_forget()
        self.main_frame.pack(fill="both", expand=True)

        if not self.main_frame.winfo_children():
            self.create_widgets()

    def create_widgets(self):
        shell = tk.Frame(self.main_frame, bg=self.colors["bg"])
        shell.pack(fill="both", expand=True, padx=28, pady=24)

        header = tk.Frame(shell, bg=self.colors["bg"])
        header.pack(fill="x", pady=(0, 18))

        ttk.Label(
            header,
            text="Smart Sales Distributor",
            style="Header.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            header,
            text="Process monthly sales data and generate structured daily distribution files with a cleaner operational workflow.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(6, 0))

        content = tk.Frame(shell, bg=self.colors["bg"])
        content.pack(fill="both", expand=True)

        top_row = tk.Frame(content, bg=self.colors["bg"])
        top_row.pack(fill="x", pady=(0, 18))

        config_card = tk.Frame(
            top_row,
            bg=self.colors["surface"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            bd=0,
        )
        config_card.pack(side="left", fill="both", expand=True)

        action_card = tk.Frame(
            top_row,
            bg=self.colors["surface"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            bd=0,
            width=280,
        )
        action_card.pack(side="left", fill="y", padx=(18, 0))
        action_card.pack_propagate(False)

        ttk.Label(config_card, text="Configuration", style="CardTitle.TLabel").pack(
            anchor="w", padx=22, pady=(20, 4)
        )
        ttk.Label(
            config_card,
            text="Select the source file and destination folder before running the distributor.",
            style="Body.TLabel",
        ).pack(anchor="w", padx=22, pady=(0, 14))

        file_row = tk.Frame(config_card, bg=self.colors["surface"])
        file_row.pack(fill="x", padx=22, pady=(0, 12))
        ttk.Button(
            file_row,
            text="Upload Sales File",
            command=self.upload_file,
            style="Primary.TButton",
        ).pack(side="left")
        self.lbl_file = ttk.Label(
            file_row,
            text="No file selected",
            style="Status.TLabel",
        )
        self.lbl_file.pack(side="left", padx=(12, 0), fill="x", expand=True)

        folder_row = tk.Frame(config_card, bg=self.colors["surface"])
        folder_row.pack(fill="x", padx=22, pady=(0, 22))
        ttk.Button(
            folder_row,
            text="Select Output Folder",
            command=self.select_output,
            style="Primary.TButton",
        ).pack(side="left")
        self.lbl_folder = ttk.Label(
            folder_row,
            text="Default: Project Folder",
            style="Status.TLabel",
        )
        self.lbl_folder.pack(side="left", padx=(12, 0), fill="x", expand=True)

        ttk.Label(action_card, text="Run Distributor", style="CardTitle.TLabel").pack(
            anchor="w", padx=22, pady=(20, 6)
        )
        ttk.Label(
            action_card,
            text="Generate the daily sales workbooks once the source file is loaded.",
            style="Body.TLabel",
        ).pack(anchor="w", padx=22)

        self.btn_process = ttk.Button(
            action_card,
            text="Process and Distribute Sales",
            command=self.process_data,
            state="disabled",
            style="Success.TButton",
        )
        self.btn_process.pack(fill="x", padx=22, pady=(20, 14))

        self.progress = ttk.Progressbar(
            action_card,
            orient="horizontal",
            mode="determinate",
            style="Modern.Horizontal.TProgressbar",
        )
        self.progress.pack(fill="x", padx=22)

        self.progress_label = tk.Label(
            action_card,
            text="Waiting for input file",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            font=("Segoe UI", 10),
        )
        self.progress_label.pack(anchor="w", padx=22, pady=(10, 22))

        self.notebook = ttk.Notebook(content, style="Modern.TNotebook")
        self.notebook.pack(fill="both", expand=True)

        self.preview_frame = tk.Frame(
            self.notebook,
            bg=self.colors["surface"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            bd=0,
        )
        self.chart_frame = tk.Frame(
            self.notebook,
            bg=self.colors["surface"],
            highlightbackground=self.colors["border"],
            highlightthickness=1,
            bd=0,
        )

        self.notebook.add(self.preview_frame, text="Data Preview")
        self.notebook.add(self.chart_frame, text="Visualization")

    def format_status_text(self, value, fallback):
        if not value:
            return fallback
        if len(value) <= 52:
            return value
        return f"...{value[-49:]}"

    def upload_file(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel/CSV files", "*.xlsx *.csv")]
        )
        if file_path:
            try:
                if file_path.endswith(".csv"):
                    self.df_monthly = pd.read_csv(file_path)
                else:
                    self.df_monthly = pd.read_excel(file_path)

                self.df_monthly.columns = self.df_monthly.columns.str.strip()
                if "Month" in self.df_monthly.columns:
                    self.df_monthly["Month"] = (
                        self.df_monthly["Month"].astype(str).str.strip()
                    )

                if "Month" not in self.df_monthly.columns or "Sales" not in self.df_monthly.columns:
                    raise ValueError("File must contain 'Month' and 'Sales' columns.")

                self.input_file = file_path
                self.lbl_file.config(
                    text=self.format_status_text(os.path.basename(file_path), "No file selected")
                )
                self.btn_process.config(state="normal")
                self.progress_label.config(text="File loaded. Ready to process.")
                messagebox.showinfo("Success", "File loaded successfully.")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file: {e}")

    def select_output(self):
        folder = filedialog.askdirectory()
        if folder:
            self.output_dir = folder
            self.lbl_folder.config(
                text=self.format_status_text(folder, "Default: Project Folder")
            )
            self.progress_label.config(text="Output folder selected.")

    def distribute_sales(self, month_str, total_sales):
        curr_year = datetime.now().year
        try:
            month_num = list(calendar.month_name).index(month_str.capitalize())
        except ValueError:
            raise ValueError(f"Invalid month name: '{month_str}'")

        num_days = calendar.monthrange(curr_year, month_num)[1]
        dates = [datetime(curr_year, month_num, day) for day in range(1, num_days + 1)]

        df_daily = pd.DataFrame({"Date": dates})
        df_daily["Day"] = df_daily["Date"].dt.day_name()
        df_daily["Is_Working"] = df_daily["Date"].dt.weekday != 6

        working_days_count = df_daily["Is_Working"].sum()
        weights = np.random.rand(working_days_count)
        normalized_sales = (weights / weights.sum()) * total_sales

        sales_column = []
        w_idx = 0
        for is_work in df_daily["Is_Working"]:
            if is_work:
                sales_column.append(round(normalized_sales[w_idx], 2))
                w_idx += 1
            else:
                sales_column.append(0.0)

        df_daily["Daily_Sales"] = sales_column

        diff = total_sales - df_daily["Daily_Sales"].sum()
        if working_days_count > 0:
            first_work_idx = df_daily.index[df_daily["Is_Working"]][0]
            df_daily.at[first_work_idx, "Daily_Sales"] += round(diff, 2)

        return df_daily[["Date", "Day", "Daily_Sales"]]

    def process_data(self):
        if self.df_monthly is None:
            return

        output_path = self.output_dir if self.output_dir else os.getcwd()
        self.progress["maximum"] = len(self.df_monthly)
        self.progress["value"] = 0
        self.progress_label.config(text="Processing sales distribution...")
        last_df = None

        red_fill = PatternFill(
            start_color="FFFFC7CE",
            end_color="FFFFC7CE",
            fill_type="solid",
        )

        try:
            for index, row in self.df_monthly.iterrows():
                month_name = str(row["Month"]).strip().capitalize()
                monthly_total = float(row["Sales"])

                daily_df = self.distribute_sales(month_name, monthly_total)
                filename = os.path.join(output_path, f"{month_name}_sales.xlsx")

                with pd.ExcelWriter(
                    filename,
                    engine="openpyxl",
                    datetime_format="YYYY-MM-DD",
                ) as writer:
                    daily_df.to_excel(writer, index=False, sheet_name="Monthly Sales")

                    worksheet = writer.sheets["Monthly Sales"]

                    for r_idx, val in enumerate(daily_df["Daily_Sales"], start=2):
                        if val == 0:
                            cell = worksheet.cell(row=r_idx, column=3)
                            cell.fill = red_fill

                    for col in worksheet.columns:
                        max_length = 0
                        column = col[0].column_letter
                        for cell in col:
                            try:
                                max_length = max(max_length, len(str(cell.value)))
                            except Exception:
                                pass
                        worksheet.column_dimensions[column].width = max_length + 2

                last_df = daily_df
                self.progress["value"] = index + 1
                self.progress_label.config(
                    text=f"Processing {index + 1} of {len(self.df_monthly)} month(s)..."
                )
                self.root.update_idletasks()

            if last_df is not None:
                self.show_preview(last_df)
            self.progress_label.config(text="Completed successfully. Files are ready.")
            messagebox.showinfo(
                "Success",
                "Files generated successfully. Dates are formatted and Sundays are highlighted in red.",
            )

        except Exception as e:
            self.progress_label.config(text="Processing failed. Review the file and try again.")
            messagebox.showerror("Error", f"Processing failed: {e}")
        finally:
            self.progress["value"] = 0

    def show_preview(self, df):
        for widget in self.preview_frame.winfo_children():
            widget.destroy()
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        preview_header = tk.Frame(self.preview_frame, bg=self.colors["surface"])
        preview_header.pack(fill="x", padx=18, pady=(18, 8))
        tk.Label(
            preview_header,
            text="Preview of Last Generated Month",
            bg=self.colors["surface"],
            fg=self.colors["text"],
            font=("Segoe UI Semibold", 12),
        ).pack(anchor="w")
        tk.Label(
            preview_header,
            text="Review the generated daily distribution before opening the exported workbook.",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(4, 0))

        table_wrap = tk.Frame(self.preview_frame, bg=self.colors["surface"])
        table_wrap.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        columns = ["Date", "Day", "Daily_Sales"]
        tree = ttk.Treeview(
            table_wrap,
            columns=columns,
            show="headings",
            style="Preview.Treeview",
        )
        tree.heading("Date", text="Date")
        tree.heading("Day", text="Day")
        tree.heading("Daily_Sales", text="Daily Sales")
        tree.column("Date", width=180, anchor="center")
        tree.column("Day", width=180, anchor="center")
        tree.column("Daily_Sales", width=180, anchor="e")

        for _, row in df.iterrows():
            tree.insert(
                "",
                "end",
                values=(
                    row["Date"].strftime("%Y-%m-%d"),
                    row["Day"],
                    f"{row['Daily_Sales']:,.2f}",
                ),
            )

        tree_scroll = ttk.Scrollbar(table_wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=tree_scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        tree_scroll.pack(side="right", fill="y")

        chart_header = tk.Frame(self.chart_frame, bg=self.colors["surface"])
        chart_header.pack(fill="x", padx=18, pady=(18, 8))
        tk.Label(
            chart_header,
            text="Sales Distribution Visualization",
            bg=self.colors["surface"],
            fg=self.colors["text"],
            font=("Segoe UI Semibold", 12),
        ).pack(anchor="w")
        tk.Label(
            chart_header,
            text="A quick visual check of the generated daily sales pattern for the last processed month.",
            bg=self.colors["surface"],
            fg=self.colors["muted"],
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(4, 0))

        fig, ax = plt.subplots(figsize=(8, 4.6), dpi=100)
        fig.patch.set_facecolor(self.colors["surface"])
        ax.set_facecolor("#f7f9fd")
        df.plot(
            x="Date",
            y="Daily_Sales",
            kind="line",
            ax=ax,
            color=self.colors["accent"],
            linewidth=2.4,
            marker="o",
            markersize=4,
        )
        ax.set_title("Sales Distribution Preview", color=self.colors["text"], fontsize=13)
        ax.set_xlabel("Date")
        ax.set_ylabel("Daily Sales")
        ax.grid(True, linestyle="--", linewidth=0.6, alpha=0.35)
        for spine in ax.spines.values():
            spine.set_visible(False)
        plt.xticks(rotation=45)
        plt.tight_layout()

        self.chart_canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        self.chart_canvas.draw()
        self.chart_canvas.get_tk_widget().pack(fill="both", expand=True, padx=18, pady=(0, 18))


if __name__ == "__main__":
    root = tk.Tk()
    app = SmartSalesDistributor(root)
    root.mainloop()
