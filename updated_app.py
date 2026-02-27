import customtkinter as ctk
import pandas as pd
import numpy as np
from tkinter import messagebox
from datetime import datetime
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import math
import os

# Set customtkinter appearance mode
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# --- CONSTANTS ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "habit_sheets.xlsx")
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]

# --- HELPER FUNCTIONS ---
TARGET_YEAR = 2025  

def sheet_has_any_tracking(status_data) -> bool:
    """True if at least one day cell is not blank (tracked)."""
    for row in status_data:
        for v in row:
            if cell_completed(v) is not None:
                return True
    return False


def is_blank_cell(v) -> bool:
    """True if Excel cell is effectively empty."""
    if v is None:
        return True
    if pd.isna(v):
        return True
    if isinstance(v, str) and v.strip() == "":
        return True
    return False

def cell_completed(v):
    """
    Returns:
      - True  => completed
      - False => not completed
      - None  => not tracked / empty cell

    Handles:
      - booleans (Python + NumPy)
      - numeric checkbox style 1/0 (Python + NumPy)
      - pushup counts (Python + NumPy)
      - TRUE/FALSE strings
    """
    if is_blank_cell(v):
        return None

    # Booleans (Python + NumPy)
    if isinstance(v, (bool, np.bool_)):
        return bool(v)

    # Numeric values (Python + NumPy). NOTE: bool is excluded above.
    if isinstance(v, (int, float, np.integer, np.floating)):
        try:
            return float(v) > 0
        except Exception:
            return False

    # Strings: TRUE/FALSE, 1/0, etc.
    if isinstance(v, str):
        s = v.strip().upper()
        if s in {"TRUE", "T", "YES", "Y", "1", "X", "CHECKED", "DONE", "✔", "✓"}:
            return True
        if s in {"FALSE", "F", "NO", "N", "0"}:
            return False

        # numeric string fallback
        try:
            return float(s) > 0
        except Exception:
            return False

    return False

def get_current_month():
    return MONTHS[datetime.now().month - 1]

def check_month_status(month_name):
    now = datetime.now()

    # Only treat future months as future if you're in the target year
    if now.year == TARGET_YEAR and MONTHS.index(month_name) > (now.month - 1):
        return ("future", None)

    data = load_month_data(EXCEL_PATH, month_name)
    if data is None:
        return ("no_data", None)

    return ("available", None)

def load_month_data(path: str, sheet_name: str):
    """
    Robust reader for your workbook:
    - Works whether the sheet has a day-number header row or not
    - Uses only rows where column 0 (habit name) is non-empty
    - Reads day columns B..end as tracked values
    """
    try:
        df = pd.read_excel(path, sheet_name=sheet_name, header=None)
    except FileNotFoundError:
        messagebox.showerror("File Error", f"The Excel file was not found:\n{os.path.abspath(path)}")
        return None
    except Exception as e:
        messagebox.showerror("Read Error", f"Failed reading sheet '{sheet_name}':\n{e}")
        return None

    df = df.dropna(how="all")
    if df.shape[1] < 2 or df.shape[0] == 0:
        return None

    # ✅ Keep ONLY rows where the first column (habit name) is non-empty
    mask = df.iloc[:, 0].apply(lambda x: not is_blank_cell(x))
    df_hab = df.loc[mask].copy()

    if df_hab.empty:
        return None

    # Limit to your known 17 habit rows (prevents extra junk rows)
    df_hab = df_hab.iloc[:17, :]

    # Habits from col A
    habits = [str(h).strip() for h in df_hab.iloc[:, 0].tolist()]

    # Days are based on the number of day columns present in the sheet
    day_count = df_hab.shape[1] - 1
    days = [str(i) for i in range(1, day_count + 1)]

    # Status data from columns B..end
    status_data = df_hab.iloc[:, 1:1 + day_count].to_numpy()

    # Optional: treat sheet as no-data if literally every day cell is empty
    # (keep this if you want months with all blanks to show "No Data")
    any_tracked = False
    for row in status_data:
        for v in row:
            if cell_completed(v) is not None:
                any_tracked = True
                break
        if any_tracked:
            break
    if not any_tracked:
        return None

    return habits, days, status_data


def calculate_month_stats(habits, days, status_data):
    stats = {}

    for i, habit in enumerate(habits):
        statuses = status_data[i][:len(days)]

        completed = 0
        tracked = 0

        for v in statuses:
            done = cell_completed(v)
            if done is None:
                continue
            tracked += 1
            if done:
                completed += 1

        percentage = (completed / tracked * 100) if tracked > 0 else 0

        stats[habit] = {
            "completed": completed,
            "total": tracked,
            "percentage": percentage
        }

    return stats

def get_habit_stats_for_month(habit_name, habit_index, days, status_data):
    statuses = status_data[habit_index][:len(days)]

    completed = 0
    tracked = 0

    for v in statuses:
        done = cell_completed(v)
        if done is None:
            continue
        tracked += 1
        if done:
            completed += 1

    percentage = (completed / tracked * 100) if tracked > 0 else 0
    return completed, tracked, percentage

# --- DETAIL WINDOW CLASS ---
class HabitDetailsWindow(ctk.CTkToplevel):
    """Popup showing day-by-day habit details."""
    def __init__(self, parent, habit_name, days, statuses, month):
        super().__init__(parent)

        # Load icon
        base_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(base_dir, "assets", "logo_icons", "app_icon.ico")
        if os.path.exists(icon_path):
            self.iconbitmap(icon_path)

        self.title(f"{habit_name} - Details")
        self.geometry("500x700")
        self.resizable(False, False)

        self.transient(parent)
        self.grab_set()

        bg_color = "#1a1a1a"
        header_bg = "#6b2d8f"
        self.configure(fg_color=bg_color)

        # Title
        title_label = ctk.CTkLabel(
            self,
            text=f"{habit_name} - {month[:3]}",
            font=("Poppins", 24, "bold"),
            text_color="#781FA5"
        )
        title_label.pack(pady=20)

        # Calculate completion percentage
        completed, tracked, percentage = self._calculate_completion(statuses)

        # Circular progress bar
        progress_frame = ctk.CTkFrame(self, fg_color=bg_color)
        progress_frame.pack(pady=10)

        self._draw_circular_progress(progress_frame, percentage)

        # Scrollable frame for day/status pairs (2 columns)
        scroll_frame = ctk.CTkScrollableFrame(
            self,
            fg_color=bg_color,
            width=450,
            height=400
        )
        scroll_frame.pack(fill="both", expand=True, padx=20, pady=(10, 20))

        scroll_frame.grid_columnconfigure(0, weight=1)
        scroll_frame.grid_columnconfigure(1, weight=1)

        # Build list of tracked days only
        valid_days = []
        for day, status in zip(days, statuses):
            if cell_completed(status) is None:
                continue
            valid_days.append((day, status))

        mid_point = (len(valid_days) + 1) // 2

        # Left column
        left_frame = ctk.CTkFrame(scroll_frame, fg_color=bg_color)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=5)

        left_header = ctk.CTkFrame(left_frame, fg_color=header_bg, corner_radius=8)
        left_header.pack(fill="x", padx=5, pady=(5, 3))

        ctk.CTkLabel(
            left_header, text="Day", font=("Poppins", 12, "bold"),
            text_color="white", width=80
        ).pack(side="left", padx=10, pady=8)

        ctk.CTkLabel(
            left_header, text="Status", font=("Poppins", 12, "bold"),
            text_color="white", width=120
        ).pack(side="right", padx=10, pady=8)

        # Right column
        right_frame = ctk.CTkFrame(scroll_frame, fg_color=bg_color)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=5)

        right_header = ctk.CTkFrame(right_frame, fg_color=header_bg, corner_radius=8)
        right_header.pack(fill="x", padx=5, pady=(5, 3))

        ctk.CTkLabel(
            right_header, text="Day", font=("Poppins", 12, "bold"),
            text_color="white", width=80
        ).pack(side="left", padx=10, pady=8)

        ctk.CTkLabel(
            right_header, text="Status", font=("Poppins", 12, "bold"),
            text_color="white", width=120
        ).pack(side="right", padx=10, pady=8)

        # Populate rows
        for day, status in valid_days[:mid_point]:
            self._add_day_row(left_frame, day, status, month)

        for day, status in valid_days[mid_point:]:
            self._add_day_row(right_frame, day, status, month)

        # Close button
        ctk.CTkButton(
            self,
            text="Close",
            command=self.destroy,
            width=120,
            height=35,
            font=("Poppins", 13),
            fg_color="#781FA5",
            hover_color="#5C168A"
        ).pack(pady=10)

    def _calculate_completion(self, statuses):
        completed = 0
        tracked = 0

        for v in statuses:
            done = cell_completed(v)
            if done is None:
                continue
            tracked += 1
            if done:
                completed += 1

        percentage = (completed / tracked * 100) if tracked > 0 else 0
        return completed, tracked, percentage

    def _draw_circular_progress(self, parent, percentage):
        from tkinter import Canvas

        canvas = Canvas(parent, width=150, height=150, bg="#1a1a1a", highlightthickness=0)
        canvas.pack()

        canvas.create_oval(10, 10, 140, 140, outline="#3a3a3a", width=12)

        extent = -(percentage / 100) * 360
        color = "#4CAF50" if percentage >= 70 else "#FFA726" if percentage >= 50 else "#EF5350"

        canvas.create_arc(
            10, 10, 140, 140,
            start=90,
            extent=extent,
            outline=color,
            width=12,
            style="arc"
        )

        canvas.create_text(
            75, 75,
            text=f"{percentage:.1f}%",
            font=("Poppins", 24, "bold"),
            fill="white"
        )

    def _add_day_row(self, parent, day, status, month):
        done = cell_completed(status)

        is_numeric = (
            isinstance(status, (int, float, np.integer, np.floating))
            and not isinstance(status, (bool, np.bool_))
            and not pd.isna(status)
        )

        if is_numeric:
            if float(status) > 0:
                display_text = f"✓ ({int(status)})"
                status_color = "#4CAF50"
            else:
                display_text = "✗"
                status_color = "#EF5350"
        else:
            if done:
                display_text = "✓ Completed"
                status_color = "#4CAF50"
            else:
                display_text = "✗ Not Completed"
                status_color = "#EF5350"

        row_frame = ctk.CTkFrame(parent, fg_color="#2a2a2a", corner_radius=6)
        row_frame.pack(fill="x", padx=5, pady=2)

        day_text = f"{month[:3]} {day}"
        ctk.CTkLabel(
            row_frame,
            text=day_text,
            font=("Poppins", 11),
            text_color="white",
            width=80
        ).pack(side="left", padx=10, pady=8)

        ctk.CTkLabel(
            row_frame,
            text=display_text,
            font=("Poppins", 11, "bold"),
            text_color=status_color,
            width=120
        ).pack(side="right", padx=10, pady=8)


# --- MONTHLY REPORT WINDOW CLASS ---
class MonthlyReportWindow(ctk.CTkToplevel):
    """Maximized window showing monthly habit report."""
    def __init__(self, parent, month_name):
        super().__init__(parent)
        self.month_name = month_name
        self.current_data = None

        # Load icon
        base_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(base_dir, "assets", "logo_icons", "app_icon.ico")
        if os.path.exists(icon_path):
            self.iconbitmap(icon_path)

        self.title(f"{month_name} 2025")
        self.after(10, lambda: self.state("zoomed"))

        bg_color = "#1a1a1a"
        self.configure(fg_color=bg_color)

        main_frame = ctk.CTkFrame(self, fg_color=bg_color)
        main_frame.pack(fill="both", expand=True)

        # Back button
        back_btn = ctk.CTkButton(
            main_frame,
            text="◀ Back",
            command=self.destroy,
            width=100,
            height=35,
            font=("Poppins", 14),
            fg_color="#781FA5",
            hover_color="#5C168A",
            corner_radius=8
        )
        back_btn.pack(anchor="nw", padx=20, pady=20)

        # Month title
        title_frame = ctk.CTkFrame(main_frame, fg_color=bg_color)
        title_frame.pack(fill="x", padx=20, pady=(0, 10))

        month_label = ctk.CTkLabel(
            title_frame,
            text=f"{month_name} 2025",
            font=("Poppins", 32, "bold"),
            text_color="#781FA5"
        )
        month_label.pack(side="left")

        # ✅ This MUST exist in this class, same indentation level as __init__
        self.load_and_display_data(main_frame)

    # ✅ ADD THIS METHOD (this is what your error says is missing)
    def load_and_display_data(self, parent):
        """Load and display monthly statistics."""
        data = load_month_data(EXCEL_PATH, self.month_name)

        if data is None:
            self.show_no_data_message(parent)
            return

        habits, days, status_data = data
        self.current_data = (habits, days, status_data)

        # show sheet day columns count
        total_label = ctk.CTkLabel(
            parent,
            text=f"Total Days (sheet columns): {len(days)}",
            font=("Poppins", 16),
            text_color="white"
        )
        total_label.pack(anchor="ne", padx=20, pady=(0, 10))

        stats_frame = ctk.CTkScrollableFrame(parent, fg_color="#1b1b1b")
        stats_frame.pack(fill="both", expand=True, padx=20, pady=(0, 20))

        title = ctk.CTkLabel(
            stats_frame,
            text=f"{self.month_name} Statistics",
            font=("Poppins", 24, "bold"),
            text_color="#781FA5"
        )
        title.pack(pady=15)

        # Header
        header_frame = ctk.CTkFrame(stats_frame, fg_color="#781FA5", corner_radius=10)
        header_frame.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(header_frame, text="Habit", font=("Poppins", 13, "bold"),
                     text_color="white", width=240, anchor="w").grid(row=0, column=0, padx=15, pady=10)
        ctk.CTkLabel(header_frame, text="Completed", font=("Poppins", 13, "bold"),
                     text_color="white", width=100).grid(row=0, column=1, padx=10, pady=10)
        ctk.CTkLabel(header_frame, text="Tracked", font=("Poppins", 13, "bold"),
                     text_color="white", width=100).grid(row=0, column=2, padx=10, pady=10)
        ctk.CTkLabel(header_frame, text="Success Rate", font=("Poppins", 13, "bold"),
                     text_color="white", width=120).grid(row=0, column=3, padx=10, pady=10)
        ctk.CTkLabel(header_frame, text="Progress", font=("Poppins", 13, "bold"),
                     text_color="white", width=200).grid(row=0, column=4, padx=10, pady=10)
        ctk.CTkLabel(header_frame, text="", font=("Poppins", 13, "bold"),
                     text_color="white", width=100).grid(row=0, column=5, padx=10, pady=10)

        total_checks = 0
        total_tracked = 0

        for i, habit in enumerate(habits):
            check_count, tracked, percentage = get_habit_stats_for_month(habit, i, days, status_data)

            # Only show habits with at least 1 tracked day
            if tracked <= 0:
                continue

            row_frame = ctk.CTkFrame(stats_frame, fg_color="#292929", corner_radius=8)
            row_frame.pack(fill="x", padx=10, pady=3)

            ctk.CTkLabel(
                row_frame,
                text=habit,
                font=("Poppins", 12),
                text_color="#D6D9E6",
                width=240,
                anchor="w"
            ).grid(row=0, column=0, padx=15, pady=12)

            ctk.CTkLabel(
                row_frame,
                text=str(check_count),
                font=("Poppins", 12),
                text_color="#D6D9E6",
                width=100
            ).grid(row=0, column=1, padx=10, pady=12)

            ctk.CTkLabel(
                row_frame,
                text=str(tracked),
                font=("Poppins", 12),
                text_color="#D6D9E6",
                width=100
            ).grid(row=0, column=2, padx=10, pady=12)

            color = "#4CAF50" if percentage >= 70 else "#FFA726" if percentage >= 50 else "#EF5350"
            ctk.CTkLabel(
                row_frame,
                text=f"{percentage:.1f}%",
                font=("Poppins", 12, "bold"),
                text_color=color,
                width=120
            ).grid(row=0, column=3, padx=10, pady=12)

            progress = ctk.CTkProgressBar(row_frame, width=200, height=20)
            progress.configure(progress_color="#781FA5")
            progress.set(percentage / 100)
            progress.grid(row=0, column=4, padx=10, pady=12)

            details_btn = ctk.CTkButton(
                row_frame,
                text="Details",
                command=lambda h=habit, idx=i: self.show_habit_details(h, idx),
                width=100,
                height=30,
                font=("Poppins", 11),
                fg_color="#781FA5",
                hover_color="#5C168A"
            )
            details_btn.grid(row=0, column=5, padx=10, pady=12)

            total_checks += check_count
            total_tracked += tracked

        if total_tracked > 0:
            overall_pct = (total_checks / total_tracked) * 100

            summary_frame = ctk.CTkFrame(stats_frame, fg_color="#781FA5", corner_radius=12)
            summary_frame.pack(fill="x", padx=10, pady=20)

            ctk.CTkLabel(
                summary_frame,
                text=f"Overall Performance: {total_checks}/{total_tracked} completed ({overall_pct:.1f}%)",
                font=("Poppins", 16, "bold"),
                text_color="white"
            ).pack(pady=20)

    def show_habit_details(self, habit_name, habit_index):
        """Open details window for specific habit."""
        if self.current_data is None:
            return

        habits, days, status_data = self.current_data
        statuses = status_data[habit_index][:len(days)]
        HabitDetailsWindow(self, habit_name, days, statuses, self.month_name)

    def show_no_data_message(self, parent):
        """Show no data message."""
        message_frame = ctk.CTkFrame(parent, fg_color="transparent")
        message_frame.pack(expand=True)

        ctk.CTkLabel(
            message_frame,
            text="⚠️",
            font=("Poppins", 80)
        ).pack(pady=20)

        ctk.CTkLabel(
            message_frame,
            text="No Data Available",
            font=("Poppins", 28, "bold"),
            text_color="white"
        ).pack(pady=10)

        ctk.CTkLabel(
            message_frame,
            text=f"No habit tracking data exists for {self.month_name}.",
            font=("Poppins", 16),
            text_color="gray"
        ).pack(pady=5)


# --- MAIN APP CLASS ---
class HabitTrackerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.after(10, lambda: self.state("zoomed"))
        self.title("Habit Tracker 2025")
        
        # load icon 
        base_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(base_dir, "assets", "logo_icons", "app_icon.ico")
        if os.path.exists(icon_path):
            self.iconbitmap(icon_path)

        self.current_month = get_current_month()
        self.yearly_stats_data = self._calculate_yearly_stats()
        
        main_container = ctk.CTkFrame(self, fg_color="#1b1b1b")
        main_container.pack(fill="both", expand=True, padx=10, pady=10)
        
        dashboard_frame = ctk.CTkFrame(main_container, fg_color="transparent")
        dashboard_frame.pack(fill="both", expand=True)
        
        self.display_dashboard(dashboard_frame)
    
    def display_dashboard(self, dashboard_frame):
        for widget in dashboard_frame.winfo_children():
            widget.destroy()
        
        dashboard_frame.grid_columnconfigure(0, weight=0, minsize=400)
        dashboard_frame.grid_columnconfigure(1, weight=1)
        dashboard_frame.grid_rowconfigure(0, weight=1)
        
        # LEFT FRAME
        left_frame = ctk.CTkFrame(dashboard_frame, fg_color="#1b1b1b", width=600)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=0)
        
        left_text = ctk.CTkLabel(
            left_frame,
            text="2025 Statistics",
            font=("Poppins", 24, "bold"),
            text_color="#D6D9E6"
        )
        left_text.pack(pady=(20, 10))
        
        scrollable_left_frame = ctk.CTkScrollableFrame(left_frame, fg_color="#1b1b1b", width=450)
        scrollable_left_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        header_frame = ctk.CTkFrame(scrollable_left_frame, fg_color="#5C168A", corner_radius=8)
        header_frame.pack(fill="x", padx=10, pady=(10, 5))
        
        ctk.CTkLabel(
            header_frame,
            text="Month",
            font=("Poppins", 14, "bold"),
            text_color="white",
            width=150
        ).pack(side="left", padx=(20, 10), pady=10)
        
        ctk.CTkLabel(
            header_frame,
            text="Success Rate",
            font=("Poppins", 14, "bold"),
            text_color="white",
            width=150
        ).pack(side="right", padx=(20, 10), pady=10)
        
        for item in self.yearly_stats_data:
            month_frame = ctk.CTkFrame(scrollable_left_frame, fg_color="#292929", corner_radius=6)
            month_frame.pack(fill="x", padx=10, pady=3)
            
            percentage = item['percentage']
            pct_str = "-"
            color = "#7a7a7a"
            
            if item['status'] == 'available':
                pct_str = f"{percentage:.1f}%"
                color = "#4CAF50" if percentage >= 70 else "#FFA726" if percentage >= 50 else "#EF5350"
            elif item['status'] == 'future':
                pct_str = "Future"
                color = "#FFA726"
            elif item['status'] == 'no_data':
                pct_str = "N/A"
                color = "#EF5350"
            
            ctk.CTkLabel(
                month_frame,
                text=item['month'],
                font=("Poppins", 14),
                text_color="#D6D9E6",
                width=150
            ).pack(side="left", padx=(20, 10), pady=8)
            
            ctk.CTkLabel(
                month_frame,
                text=pct_str,
                font=("Poppins", 14, "bold"),
                text_color=color,
                width=150
            ).pack(side="right", padx=(20, 10), pady=8)
        
        # RIGHT FRAME
        right_frame = ctk.CTkFrame(dashboard_frame, fg_color="#1b1b1b")
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(10, 0), pady=0)
        
        right_frame.grid_rowconfigure(0, weight=0, minsize=350)
        right_frame.grid_rowconfigure(1, weight=1)
        right_frame.grid_columnconfigure(0, weight=1)
        
        # TOP: Graph
        right_top_frame = ctk.CTkFrame(right_frame, fg_color="#292929", corner_radius=12)
        right_top_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(0, 10))
        
        ctk.CTkLabel(
            right_top_frame,
            text="Success Rate",
            font=("Poppins", 20, "bold"),
            text_color="#D6D9E6"
        ).pack(pady=10)
        
        self._create_monthly_trend_graph(right_top_frame)
        
        # BOTTOM: Month buttons
        right_bottom_frame = ctk.CTkFrame(right_frame, fg_color="#1b1b1b", corner_radius=12)
        right_bottom_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 0))
        
        nested_rbf_top = ctk.CTkFrame(right_bottom_frame, height=50, fg_color="#292929", corner_radius=10)
        nested_rbf_top.pack(side="top", fill="x", padx=10, pady=(10, 5))
        nested_rbf_top.pack_propagate(False)
        
        ctk.CTkLabel(
            nested_rbf_top,
            text="↓ Select Month for Detailed Report ↓",
            font=("Poppins", 16, "bold"),
            text_color="#D6D9E6"
        ).place(relx=0.5, rely=0.5, anchor="center")
        
        nested_rbf_bottom = ctk.CTkFrame(right_bottom_frame, fg_color="#1b1b1b")
        nested_rbf_bottom.pack(side="bottom", fill="both", expand=True, padx=10, pady=(5, 10))
        
        for i, month in enumerate(MONTHS):
            btn_status = check_month_status(month)[0]
            
            if btn_status == 'available':
                fg_col = "#781FA5"
                hover_col = "#5C168A"
            elif btn_status == 'future':
                fg_col = "#313131"
                hover_col = "#656565"
            else:
                fg_col = "#656565"
                hover_col = "#313131"
            
            btn = ctk.CTkButton(
                nested_rbf_bottom,
                text=month,
                height=60,
                corner_radius=10,
                command=lambda m=month: self.switch_to_monthly_detail(m),
                fg_color=fg_col,
                hover_color=hover_col,
                font=("Poppins", 14, "bold")
            )
            col_count = 4
            btn.grid(row=i//col_count, column=i%col_count, padx=8, pady=8, sticky="nsew")
            nested_rbf_bottom.grid_columnconfigure(i%col_count, weight=1)
            nested_rbf_bottom.grid_rowconfigure(i//col_count, weight=1)
    
    def _create_monthly_trend_graph(self, parent_frame):
        """Generates and embeds the Monthly Success Rate trend graph."""
        months_with_data = [item['month'] for item in self.yearly_stats_data if item['status'] == 'available']
        percentages = [item['percentage'] for item in self.yearly_stats_data if item['status'] == 'available']
        
        if not months_with_data:
            ctk.CTkLabel(
                parent_frame,
                text="No recorded data to plot yet.",
                font=("Poppins", 16),
                text_color="gray"
            ).place(relx=0.5, rely=0.5, anchor="center")
            return
        
        fig = Figure(figsize=(5, 3), dpi=100, facecolor="#292929")
        ax = fig.add_subplot(111)
        ax.set_facecolor("#292929")
        
        ax.plot(months_with_data, percentages, marker='o', color='#781FA5', linewidth=3, markersize=8)
        ax.set_ylim(0, 100)
        ax.grid(axis='y', linestyle='--', alpha=0.5, color='#444444')
        
        text_color = '#D6D9E6'
        ax.tick_params(axis='x', colors=text_color)
        ax.tick_params(axis='y', colors=text_color)
        ax.spines['left'].set_color(text_color)
        ax.spines['bottom'].set_color(text_color)
        ax.spines['right'].set_visible(False)
        ax.spines['top'].set_visible(False)
        
        plt.setp(ax.get_xticklabels(), rotation=30, ha="right")
        fig.tight_layout()
        
        canvas = FigureCanvasTkAgg(fig, parent_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=20, pady=(0, 10))
    
    def switch_to_monthly_detail(self, month_name):
        """Opens a maximized window showing the monthly detail report."""
        status, _ = check_month_status(month_name)
        
        if status == 'no_data':
            messagebox.showinfo("No Data Available", f"No habit tracking data exists for {month_name}.")
            return
        elif status == 'future':
            messagebox.showinfo("Future Month", f"The data for {month_name} is incomplete or in the future.")
            return
        
        MonthlyReportWindow(self, month_name)
    
    def _calculate_yearly_stats(self):
        """Helper to calculate overall success rate for every month."""
        yearly_stats = []
        for month in MONTHS:
            status, _ = check_month_status(month)
            overall_pct = 0.0
            
            if status == 'available':
                data = load_month_data(EXCEL_PATH, month)
                if data:
                    habits, days, status_data = data
                    stats = calculate_month_stats(habits, days, status_data)
                    
                    total_completed = sum(s['completed'] for s in stats.values())
                    total_days = sum(s['total'] for s in stats.values())
                    
                    if total_days > 0:
                        overall_pct = (total_completed / total_days * 100)
            
            yearly_stats.append({
                'month': month,
                'percentage': overall_pct,
                'status': status
            })
        return yearly_stats


if __name__ == "__main__":
    app = HabitTrackerApp()
    app.mainloop()