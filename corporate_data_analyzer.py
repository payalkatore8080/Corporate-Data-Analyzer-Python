
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
import matplotlib

matplotlib.use("TkAgg")

import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure


class CorporateDataAnalyzer:

    def __init__(self, root):

        self.root = root
        self.root.title("Corporate Data Analyzer")
        self.root.geometry("1250x900")
        self.root.minsize(1050, 700)

        self.file_path = None
        self.df = None
        self.report_df = None

        self.numeric_columns = []
        self.text_columns = []

        self.chart_canvas = None
        self.chart_figure = None

        self.bg_color = "#F3F6FA"
        self.primary_color = "#1F4E78"
        self.accent_color = "#2878B5"

        self.root.configure(bg=self.bg_color)

        self.setup_styles()
        self.create_interface()

    # ------------------------------------------
    # STYLES
    # ------------------------------------------

    def setup_styles(self):

        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "TFrame",
            background=self.bg_color
        )

        style.configure(
            "TLabel",
            background=self.bg_color,
            foreground="#243447",
            font=("Segoe UI", 10)
        )

        style.configure(
            "TButton",
            font=("Segoe UI", 10, "bold"),
            padding=8
        )

        style.configure(
            "Primary.TButton",
            background=self.accent_color,
            foreground="white"
        )

        style.map(
            "Primary.TButton",
            background=[("active", self.primary_color)]
        )

        style.configure(
            "Treeview",
            rowheight=25,
            font=("Segoe UI", 9)
        )

        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold")
        )

    # ------------------------------------------
    # MAIN INTERFACE
    # ------------------------------------------

    def create_interface(self):

        header = tk.Frame(
            self.root,
            bg=self.primary_color,
            height=65
        )

        header.pack(fill="x")

        tk.Label(
            header,
            text="CORPORATE DATA ANALYZER",
            bg=self.primary_color,
            fg="white",
            font=("Segoe UI", 19, "bold")
        ).pack(side="left", padx=20, pady=15)

        tk.Label(
            header,
            text="Excel & CSV Analytics Platform",
            bg=self.primary_color,
            fg="white",
            font=("Segoe UI", 10)
        ).pack(side="right", padx=20)

        # Scrollable main window
        self.canvas = tk.Canvas(
            self.root,
            bg=self.bg_color,
            highlightthickness=0
        )

        scrollbar = ttk.Scrollbar(
            self.root,
            orient="vertical",
            command=self.canvas.yview
        )

        scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.canvas.configure(
            yscrollcommand=scrollbar.set
        )

        self.main_container = ttk.Frame(self.canvas)

        self.canvas_window = self.canvas.create_window(
            (0, 0),
            window=self.main_container,
            anchor="nw"
        )

        self.main_container.bind(
            "<Configure>",
            self.update_scroll_region
        )

        self.canvas.bind(
            "<Configure>",
            self.resize_main_container
        )

        self.canvas.bind_all(
            "<MouseWheel>",
            self.on_mousewheel
        )

        self.create_file_section()
        self.create_overview_section()
        self.create_report_section()
        self.create_chart_section()
        self.create_output_section()

        self.status_var = tk.StringVar(
            value="Ready | Select a CSV or Excel file."
        )

        tk.Label(
            self.root,
            textvariable=self.status_var,
            bg="#E1EAF3",
            fg=self.primary_color,
            anchor="w",
            padx=12,
            pady=7
        ).pack(side="bottom", fill="x")

    def update_scroll_region(self, event=None):

        self.canvas.configure(
            scrollregion=self.canvas.bbox("all")
        )

    def resize_main_container(self, event):

        self.canvas.itemconfigure(
            self.canvas_window,
            width=event.width
        )

    def on_mousewheel(self, event):

        self.canvas.yview_scroll(
            int(-1 * (event.delta / 120)),
            "units"
        )

    # ------------------------------------------
    # FILE SELECTION
    # ------------------------------------------

    def create_file_section(self):

        frame = ttk.LabelFrame(
            self.main_container,
            text="1. File Selection & Data Import",
            padding=12
        )

        frame.pack(fill="x", padx=15, pady=7)

        self.file_var = tk.StringVar()

        ttk.Entry(
            frame,
            textvariable=self.file_var
        ).pack(
            side="left",
            fill="x",
            expand=True,
            padx=5
        )

        ttk.Button(
            frame,
            text="Browse File",
            command=self.browse_file
        ).pack(side="left", padx=5)

        ttk.Button(
            frame,
            text="Read Data",
            style="Primary.TButton",
            command=self.read_file
        ).pack(side="left", padx=5)

    def browse_file(self):

        path = filedialog.askopenfilename(
            filetypes=[
                ("CSV and Excel", "*.csv *.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("Excel Files", "*.xlsx *.xls")
            ]
        )

        if path:

            self.file_path = path
            self.file_var.set(path)

            self.status_var.set(
                "File selected. Click Read Data."
            )

    # ------------------------------------------
    # READ FILE
    # ------------------------------------------

    def read_file(self):

        path = self.file_var.get().strip()

        if not path:

            messagebox.showwarning(
                "File Required",
                "Please select a file."
            )
            return

        if not os.path.isfile(path):

            messagebox.showerror(
                "File Not Found",
                "Selected file does not exist."
            )
            return

        try:

            extension = os.path.splitext(path)[1].lower()

            if extension == ".csv":

                try:

                    data = pd.read_csv(
                        path,
                        encoding="utf-8-sig"
                    )

                except UnicodeDecodeError:

                    data = pd.read_csv(
                        path,
                        encoding="cp1252"
                    )

            elif extension in [".xlsx", ".xls"]:

                data = pd.read_excel(path)

            else:

                messagebox.showerror(
                    "Invalid File",
                    "Select a CSV or Excel file."
                )
                return

            if data.empty or len(data.columns) == 0:

                messagebox.showwarning(
                    "Empty Dataset",
                    "No usable data was found."
                )
                return

            if not data.columns.is_unique:

                messagebox.showerror(
                    "Invalid Dataset",
                    "Duplicate column headings found. "
                    "Please correct the input file."
                )
                return

            self.df = data
            self.file_path = path

            self.report_df = None

            self.clear_report_table()
            self.clear_chart()

            self.detect_columns()
            self.update_overview()
            self.update_dropdowns()

            self.status_var.set(
                "Data imported successfully."
            )

            messagebox.showinfo(
                "Success",
                f"Data imported successfully!\n\n"
                f"Rows: {len(data)}\n"
                f"Columns: {len(data.columns)}"
            )

        except Exception as error:

            messagebox.showerror(
                "Import Error",
                str(error)
            )

    # ------------------------------------------
    # COLUMN DETECTION
    # ------------------------------------------

    def detect_columns(self):

        self.numeric_columns = []
        self.text_columns = []

        for column in self.df.columns:

            series = self.df[column]

            if (
                pd.api.types.is_numeric_dtype(series)
                and not pd.api.types.is_bool_dtype(series)
            ):

                self.numeric_columns.append(column)

            elif (
                pd.api.types.is_object_dtype(series)
                or pd.api.types.is_string_dtype(series)
                or isinstance(series.dtype, pd.CategoricalDtype)
            ):

                converted = pd.to_numeric(
                    series,
                    errors="coerce"
                )

                non_null = series.notna().sum()

                numeric_count = converted.notna().sum()

                if (
                    non_null > 0
                    and numeric_count / non_null >= 0.80
                ):

                    self.numeric_columns.append(column)

                else:

                    self.text_columns.append(column)

            else:

                self.text_columns.append(column)

    # ------------------------------------------
    # DATASET OVERVIEW
    # ------------------------------------------

    def create_overview_section(self):

        frame = ttk.LabelFrame(
            self.main_container,
            text="2. Dataset Overview",
            padding=12
        )

        frame.pack(fill="x", padx=15, pady=7)

        self.rows_label = ttk.Label(
            frame,
            text="Total Rows: -"
        )
        self.rows_label.grid(
            row=0, column=0, sticky="w", padx=10, pady=5
        )

        self.columns_label = ttk.Label(
            frame,
            text="Total Columns: -"
        )
        self.columns_label.grid(
            row=0, column=1, sticky="w", padx=20, pady=5
        )

        self.text_label = ttk.Label(
            frame,
            text="Text Columns: -",
            wraplength=500
        )
        self.text_label.grid(
            row=1, column=0, sticky="w", padx=10, pady=5
        )

        self.numeric_label = ttk.Label(
            frame,
            text="Numeric Columns: -",
            wraplength=500
        )
        self.numeric_label.grid(
            row=1, column=1, sticky="w", padx=20, pady=5
        )

        self.headings_label = ttk.Label(
            frame,
            text="Column Headings: -",
            wraplength=1100
        )
        self.headings_label.grid(
            row=2,
            column=0,
            columnspan=2,
            sticky="w",
            padx=10,
            pady=5
        )

    def update_overview(self):

        self.rows_label.config(
            text=f"Total Rows: {len(self.df)}"
        )

        self.columns_label.config(
            text=f"Total Columns: {len(self.df.columns)}"
        )

        self.text_label.config(
            text=f"Text Columns: {', '.join(map(str, self.text_columns)) or 'None'}"
        )

        self.numeric_label.config(
            text=f"Numeric Columns: {', '.join(map(str, self.numeric_columns)) or 'None'}"
        )

        self.headings_label.config(
            text=f"Column Headings: {', '.join(map(str, self.df.columns))}"
        )

    # ------------------------------------------
    # REPORT BUILDER
    # ------------------------------------------

    def create_report_section(self):

        frame = ttk.LabelFrame(
            self.main_container,
            text="3. Interactive Report Builder",
            padding=12
        )

        frame.pack(fill="x", padx=15, pady=7)

        ttk.Label(
            frame,
            text="Group By Column:"
        ).grid(row=0, column=0, padx=7)

        self.group_var = tk.StringVar()

        self.group_combo = ttk.Combobox(
            frame,
            textvariable=self.group_var,
            state="readonly",
            width=20
        )

        self.group_combo.grid(row=1, column=0, padx=7, pady=7)

        ttk.Label(
            frame,
            text="Aggregation:"
        ).grid(row=0, column=1, padx=7)

        self.aggregation_var = tk.StringVar()

        self.aggregation_combo = ttk.Combobox(
            frame,
            textvariable=self.aggregation_var,
            state="readonly",
            values=[
                "sum",
                "mean",
                "average",
                "max",
                "min",
                "count",
                "median"
            ],
            width=15
        )

        self.aggregation_combo.grid(row=1, column=1, padx=7, pady=7)

        ttk.Label(
            frame,
            text="Value Column:"
        ).grid(row=0, column=2, padx=7)

        self.value_var = tk.StringVar()

        self.value_combo = ttk.Combobox(
            frame,
            textvariable=self.value_var,
            state="readonly",
            width=20
        )

        self.value_combo.grid(row=1, column=2, padx=7, pady=7)

        ttk.Button(
            frame,
            text="Preview Report",
            style="Primary.TButton",
            command=self.preview_report
        ).grid(row=1, column=3, padx=8)

        self.export_format_var = tk.StringVar(
            value="Excel (.xlsx)"
        )

        ttk.Combobox(
            frame,
            textvariable=self.export_format_var,
            state="readonly",
            values=[
                "Excel (.xlsx)",
                "CSV (.csv)"
            ],
            width=15
        ).grid(row=1, column=4, padx=5)

        ttk.Button(
            frame,
            text="Export Report",
            command=self.export_report
        ).grid(row=1, column=5, padx=7)

    def update_dropdowns(self):

        self.group_combo["values"] = self.text_columns
        self.value_combo["values"] = self.numeric_columns

        self.group_var.set("")
        self.value_var.set("")
        self.aggregation_var.set("")

    # ------------------------------------------
    # REPORT GENERATION
    # ------------------------------------------

    def preview_report(self):

        if self.df is None:

            messagebox.showwarning(
                "Read Data First",
                "Please read a file first."
            )
            return

        group_column = self.group_var.get()
        aggregation = self.aggregation_var.get()
        value_column = self.value_var.get()

        if not group_column or not aggregation or not value_column:

            messagebox.showwarning(
                "Missing Selection",
                "Select all three report options."
            )
            return

        try:

            working_data = self.df[
                [group_column, value_column]
            ].copy()

            working_data[value_column] = pd.to_numeric(
                working_data[value_column],
                errors="coerce"
            )

            if aggregation == "average":
                aggregation = "mean"

            report = (
                working_data
                .groupby(
                    group_column,
                    dropna=False,
                    observed=True
                )[value_column]
                .agg(aggregation)
                .reset_index()
            )

            result_column = f"{aggregation}_{value_column}"

            report.columns = [
                group_column,
                result_column
            ]

            report = report.sort_values(
                by=result_column,
                ascending=False,
                na_position="last"
            ).reset_index(drop=True)

            self.report_df = report

            self.clear_report_table()
            self.clear_chart()

            self.display_report(report)

            self.status_var.set(
                f"Report generated: {len(report)} groups."
            )

        except Exception as error:

            messagebox.showerror(
                "Report Error",
                str(error)
            )

    # ------------------------------------------
    # REPORT PREVIEW TABLE
    # ------------------------------------------

    def create_output_section(self):

        frame = ttk.LabelFrame(
            self.main_container,
            text="4. Report Preview",
            padding=10
        )

        frame.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=7
        )

        # REPORT TABLE AREA
        self.table_frame = ttk.Frame(frame)

        self.table_frame.pack(
            fill="both",
            expand=True
        )

        # SEPARATE CHART AREA
        self.chart_frame = ttk.Frame(frame)

        self.chart_frame.pack(
            fill="both",
            expand=True
        )

        self.report_tree = None

    def clear_report_table(self):

        if self.report_tree is not None:

            self.report_tree.destroy()
            self.report_tree = None

    def display_report(self, report):

        self.clear_report_table()

        columns = list(report.columns)

        self.report_tree = ttk.Treeview(
            self.table_frame,
            columns=columns,
            show="headings",
            height=9
        )

        for column in columns:

            self.report_tree.heading(
                column,
                text=str(column)
            )

            self.report_tree.column(
                column,
                width=250,
                anchor="center"
            )

        for _, row in report.iterrows():

            values = [
                "" if pd.isna(value) else str(value)
                for value in row
            ]

            self.report_tree.insert(
                "",
                "end",
                values=values
            )

        vertical_scroll = ttk.Scrollbar(
            self.table_frame,
            orient="vertical",
            command=self.report_tree.yview
        )

        horizontal_scroll = ttk.Scrollbar(
            self.table_frame,
            orient="horizontal",
            command=self.report_tree.xview
        )

        self.report_tree.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set
        )

        self.report_tree.grid(
            row=0, column=0, sticky="nsew"
        )

        vertical_scroll.grid(
            row=0, column=1, sticky="ns"
        )

        horizontal_scroll.grid(
            row=1, column=0, sticky="ew"
        )

        self.table_frame.rowconfigure(0, weight=1)
        self.table_frame.columnconfigure(0, weight=1)

    # ------------------------------------------
    # EXPORT REPORT
    # ------------------------------------------

    def export_report(self):

        if self.df is None:

            messagebox.showwarning(
                "Read Data First",
                "Please read a file first."
            )
            return

        if self.report_df is None:

            messagebox.showwarning(
                "Report Required",
                "Generate a report first."
            )
            return

        try:

            folder = os.path.dirname(self.file_path)

            if self.export_format_var.get() == "Excel (.xlsx)":

                output_path = os.path.join(
                    folder,
                    "Analysis_Report.xlsx"
                )

                self.report_df.to_excel(
                    output_path,
                    index=False
                )

            else:

                output_path = os.path.join(
                    folder,
                    "Analysis_Report.csv"
                )

                self.report_df.to_csv(
                    output_path,
                    index=False
                )

            messagebox.showinfo(
                "Export Successful",
                f"Report saved at:\n{output_path}"
            )

            self.status_var.set(
                "Report exported successfully."
            )

        except Exception as error:

            messagebox.showerror(
                "Export Error",
                str(error)
            )

    # ------------------------------------------
    # CHART BUILDER
    # ------------------------------------------

    def create_chart_section(self):

        frame = ttk.LabelFrame(
            self.main_container,
            text="5. Chart Builder & Visualization",
            padding=12
        )

        frame.pack(
            fill="x",
            padx=15,
            pady=7
        )

        ttk.Label(
            frame,
            text="Chart Type:"
        ).pack(side="left", padx=8)

        self.chart_type_var = tk.StringVar()

        self.chart_combo = ttk.Combobox(
            frame,
            textvariable=self.chart_type_var,
            state="readonly",
            values=[
                "Bar Chart",
                "Column Chart",
                "Line Chart",
                "Pie Chart"
            ],
            width=18
        )

        self.chart_combo.pack(side="left", padx=8)

        ttk.Button(
            frame,
            text="Preview Chart",
            style="Primary.TButton",
            command=self.preview_chart
        ).pack(side="left", padx=8)

        ttk.Button(
            frame,
            text="Export Chart (PNG)",
            command=self.export_chart
        ).pack(side="left", padx=8)

    # ------------------------------------------
    # CLEAR CHART
    # ------------------------------------------

    def clear_chart(self):

        if self.chart_canvas is not None:

            self.chart_canvas.get_tk_widget().destroy()
            self.chart_canvas = None

        if self.chart_figure is not None:

            plt.close(self.chart_figure)
            self.chart_figure = None

    # ------------------------------------------
    # CHART GENERATION
    # ------------------------------------------

    def preview_chart(self):

        if self.df is None:

            messagebox.showwarning(
                "Read Data First",
                "Please read a file first."
            )
            return

        if self.report_df is None:

            messagebox.showwarning(
                "Report Required",
                "Please generate a report first."
            )
            return

        chart_type = self.chart_type_var.get()

        if not chart_type:

            messagebox.showwarning(
                "Chart Selection",
                "Please select a chart type."
            )
            return

        try:

            self.clear_chart()

            x_column = self.report_df.columns[0]
            y_column = self.report_df.columns[1]

            chart_data = self.report_df.dropna(
                subset=[y_column]
            )

            if chart_data.empty:

                messagebox.showwarning(
                    "No Data",
                    "No valid chart data found."
                )
                return

            if chart_type == "Pie Chart":

                chart_data = chart_data.head(10)

                if (chart_data[y_column] < 0).any():

                    messagebox.showerror(
                        "Invalid Pie Data",
                        "Pie charts cannot contain negative values."
                    )
                    return

                if chart_data[y_column].sum() <= 0:

                    messagebox.showerror(
                        "Invalid Pie Data",
                        "Pie chart requires a positive total."
                    )
                    return

            self.chart_figure = Figure(
                figsize=(8, 4.5),
                dpi=100
            )

            ax = self.chart_figure.add_subplot(111)

            x_values = chart_data[x_column].astype(str)
            y_values = chart_data[y_column]

            if chart_type == "Bar Chart":

                ax.barh(
                    x_values,
                    y_values
                )

                ax.set_xlabel(y_column)
                ax.set_ylabel(x_column)
                ax.invert_yaxis()

            elif chart_type == "Column Chart":

                ax.bar(
                    x_values,
                    y_values
                )

                ax.set_xlabel(x_column)
                ax.set_ylabel(y_column)

                ax.tick_params(
                    axis="x",
                    rotation=45
                )

            elif chart_type == "Line Chart":

                ax.plot(
                    x_values,
                    y_values,
                    marker="o",
                    linewidth=2
                )

                ax.set_xlabel(x_column)
                ax.set_ylabel(y_column)

                ax.tick_params(
                    axis="x",
                    rotation=45
                )

                ax.grid(
                    True,
                    linestyle="--",
                    alpha=0.4
                )

            elif chart_type == "Pie Chart":

                ax.pie(
                    y_values,
                    labels=x_values,
                    autopct="%1.1f%%",
                    startangle=90
                )

                ax.axis("equal")

            ax.set_title(
                f"{chart_type}: {y_column} by {x_column}",
                fontsize=12,
                fontweight="bold"
            )

            self.chart_figure.tight_layout()

            # IMPORTANT: Chart is displayed in chart_frame,
            # NOT in table_frame.

            self.chart_canvas = FigureCanvasTkAgg(
                self.chart_figure,
                master=self.chart_frame
            )

            self.chart_canvas.draw()

            self.chart_canvas.get_tk_widget().pack(
                fill="both",
                expand=True
            )

            self.status_var.set(
                f"{chart_type} generated successfully."
            )

        except Exception as error:

            messagebox.showerror(
                "Chart Error",
                str(error)
            )

    # ------------------------------------------
    # EXPORT CHART
    # ------------------------------------------

    def export_chart(self):

        if self.chart_figure is None:

            messagebox.showwarning(
                "Chart Required",
                "Please preview a chart first."
            )
            return

        try:

            folder = os.path.dirname(self.file_path)

            output_path = os.path.join(
                folder,
                "Analysis_Chart.png"
            )

            self.chart_figure.savefig(
                output_path,
                dpi=300,
                bbox_inches="tight"
            )

            messagebox.showinfo(
                "Chart Exported",
                f"Chart saved at:\n{output_path}"
            )

            self.status_var.set(
                "Chart exported successfully."
            )

        except Exception as error:

            messagebox.showerror(
                "Chart Export Error",
                str(error)
            )


# ------------------------------------------
# APPLICATION START
# ------------------------------------------

def main():

    root = tk.Tk()

    app = CorporateDataAnalyzer(root)

    root.mainloop()


if __name__ == "__main__":

    main()
