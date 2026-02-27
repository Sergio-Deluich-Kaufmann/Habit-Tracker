from random import random
import customtkinter as ctk
import pandas as pd

# create window with 3 frames: left, right (splitted into top and bottom)
window = ctk.CTk()
# window set to maximized
window.after(10, lambda: window.state("zoomed"))
window.title("Builder")

# 2025 Statistics Window

# === FRAMES ===
# left frame
left_frame = ctk.CTkFrame(window, width=650)
left_frame.pack(side="left", fill="y")
# right frame
right_frame = ctk.CTkFrame(window)
right_frame.pack(side="right", fill="both", expand=True)

right_top_frame = ctk.CTkFrame(right_frame, height=300)
right_top_frame.pack(side="top", fill="x")

right_bottom_frame = ctk.CTkFrame(right_frame)
right_bottom_frame.pack(side="bottom", fill="both", expand=True)
# nested frames in right bottom frame
nested_rbf_top = ctk.CTkFrame(right_bottom_frame, height=50)
nested_rbf_top.pack(side="top", fill="x")
nested_rbf_bottom = ctk.CTkFrame(right_bottom_frame)
nested_rbf_bottom.pack(side="bottom", fill="both", expand=True)

months = ["January", "February", "March", "April", "May", "June",
          "July", "August", "September", "October", "November", "December"]

# add text to each centered
# === LEFT FRAME ====
left_text = ctk.CTkLabel(left_frame, text="2025 Statistics", font=ctk.CTkFont(size=20, weight="bold"))
left_text.place(relx=0.5, rely=0.1, anchor="center")

# Add scrollable frame on left frame
scrollable_left_frame = ctk.CTkScrollableFrame(left_frame, width=600, height=600)
scrollable_left_frame.place(relx=0.5, rely=0.55, anchor="center")

# ---header frame ---
header_frame = ctk.CTkFrame(scrollable_left_frame, height=50)
header_frame.pack(fill="x", padx=10, pady=10)

ctk.CTkLabel(header_frame, text="Month", font=ctk.CTkFont(size=14, weight="bold")).pack(side="left", padx=10)
ctk.CTkLabel(header_frame, text="Success Rate", font=ctk.CTkFont(size=14, weight="bold")).pack(side="right", padx=10)

# populate scrollable frame with month data from january to december
for month in months:
    month_frame = ctk.CTkFrame(scrollable_left_frame, height=40)
    month_frame.pack(fill="x", padx=10, pady=5)

    ctk.CTkLabel(month_frame, text=month, font=ctk.CTkFont(size=14)).pack(side="left", padx=10)
    success_rate = f"{int(random() * 100)}%"
    ctk.CTkLabel(month_frame, text=success_rate, font=ctk.CTkFont(size=14)).pack(side="right", padx=10)

# === RIGHT FRAME ====
right_top_text = ctk.CTkLabel(right_top_frame, text="Review in detail", font=ctk.CTkFont(size=20, weight="bold"))
right_top_text.place(relx=0.5, rely=0.5, anchor="center")
# --- nested right top frame button ---
nrtf_button = ctk.CTkButton(right_top_frame, text="Show Graph (Feature in Progress)", command=lambda: print("Graph Generated"))
nrtf_button.place(relx=0.5, rely=0.7, anchor="center")
# --- nested right bottom frame top ---
nrbf_top_text = ctk.CTkLabel(nested_rbf_top, text="Months", font=ctk.CTkFont(size=16, weight="bold"))
nrbf_top_text.place(relx=0.5, rely=0.5, anchor="center")
# --- nested right bottom frame bottom ---
for i, month in enumerate(months):
    btn = ctk.CTkButton(nested_rbf_bottom, text=month, width=200, height=100,
                        command=lambda m=month: print(f"{m} data shown"))
    btn.grid(row=i//4, column=i%4, padx=20, pady=20)
    nested_rbf_bottom.grid_columnconfigure(i%4, weight=1)
    nested_rbf_bottom.grid_rowconfigure(i//4, weight=1)

window.mainloop()
