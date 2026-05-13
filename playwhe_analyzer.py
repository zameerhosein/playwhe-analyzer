import customtkinter as ctk
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from datetime import datetime
from collections import Counter
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import os

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

BG      = "#111318"
BG2     = "#1c1f2b"
BG3     = "#252837"
ACCENT  = "#4f7ef7"
TEXT    = "#dde1f0"
TEXT2   = "#7a8099"
GREEN   = "#3dba6f"
YELLOW  = "#e0a030"
BORDER  = "#2a2d3e"

TIMES = ["All", "Morning", "Midday", "Afternoon", "Evening"]
MARKS = {
    1:"Centipede", 2:"Old Lady", 3:"Caraille", 4:"Dead Man", 5:"Parson Man",
    6:"Belly", 7:"Hog", 8:"Tiger", 9:"Cattle", 10:"Monkey", 11:"Corbeau",
    12:"King", 13:"Crapaud", 14:"Money", 15:"Sick Woman", 16:"Jamette",
    17:"Pigeon", 18:"Water Boat", 19:"Horse", 20:"Dog", 21:"Mouth", 22:"Rat",
    23:"House", 24:"Queen", 25:"Morocoy", 26:"Fowl", 27:"Little Snake",
    28:"Red Fish", 29:"Opium Man", 30:"House Cat", 31:"Parrot", 32:"Shrimps",
    33:"Spider", 34:"Blind Man", 35:"Big Snake", 36:"Donkey",
}


def load_data(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        draw, date, day, draw_time, number, mark = r
        if not date or not number:
            continue
        try:
            dt = datetime.strptime(str(date), "%d-%b-%Y")
        except:
            continue
        rows.append({
            "draw":     str(draw) if draw else "",
            "date":     dt,
            "date_str": date,
            "day":      day or "",
            "time":     draw_time or "",
            "number":   int(number),
            "mark":     mark or MARKS.get(int(number), ""),
        })
    rows.sort(key=lambda x: (x["date"], x["time"]))
    return rows


class PlayWheApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Play Whe Analyzer")
        self.geometry("1200x760")
        self.minsize(1000, 640)
        self.configure(fg_color=BG)
        self.data = []
        self.filtered = []
        self._build_ui()
        self._auto_load()

    def _auto_load(self):
        base = os.path.dirname(os.path.abspath(__file__))
        for name in ["playwhe_results_fixed.xlsx", "playwhe_results.xlsx"]:
            path = os.path.join(base, name)
            if os.path.exists(path):
                self._load_file(path)
                return

    def _build_ui(self):
        header = ctk.CTkFrame(self, fg_color=BG2, corner_radius=0, height=50)
        header.pack(fill="x")
        header.pack_propagate(False)

        ctk.CTkLabel(
            header, text="Play Whe Analyzer",
            font=ctk.CTkFont(size=17, weight="bold"),
            text_color=TEXT
        ).pack(side="left", padx=18)

        self.status_lbl = ctk.CTkLabel(
            header, text="No file loaded",
            font=ctk.CTkFont(size=12),
            text_color=TEXT2
        )
        self.status_lbl.pack(side="left", padx=10)

        ctk.CTkButton(
            header, text="Load File", width=95,
            fg_color=ACCENT, hover_color="#3a60c4",
            font=ctk.CTkFont(size=12),
            command=self._browse_file
        ).pack(side="right", padx=18, pady=10)

        self.tabs = ctk.CTkTabview(
            self, fg_color=BG,
            segmented_button_fg_color=BG2,
            segmented_button_selected_color=ACCENT,
            segmented_button_selected_hover_color="#3a60c4",
            segmented_button_unselected_color=BG2,
            segmented_button_unselected_hover_color=BG3,
            text_color=TEXT
        )
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(6, 10))

        for name in ["Search", "Frequency", "Hot and Cold", "Streaks"]:
            self.tabs.add(name)

        self._build_search_tab()
        self._build_freq_tab()
        self._build_hotcold_tab()
        self._build_streak_tab()

    def _build_search_tab(self):
        tab = self.tabs.tab("Search")
        tab.configure(fg_color=BG)

        filters = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        filters.pack(fill="x", padx=2, pady=(2, 8))

        row = ctk.CTkFrame(filters, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(row, text="Number", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.search_num = ctk.CTkEntry(
            row, width=65, placeholder_text="1 to 36",
            fg_color=BG3, border_color=BORDER, text_color=TEXT
        )
        self.search_num.pack(side="left", padx=(6, 18))

        ctk.CTkLabel(row, text="Draw Time", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.search_time = ctk.CTkOptionMenu(
            row, values=TIMES, width=120,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3
        )
        self.search_time.pack(side="left", padx=(6, 18))

        ctk.CTkLabel(row, text="From", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.search_from = ctk.CTkEntry(
            row, width=110, placeholder_text="01-Jan-2024",
            fg_color=BG3, border_color=BORDER, text_color=TEXT
        )
        self.search_from.pack(side="left", padx=(6, 18))

        ctk.CTkLabel(row, text="To", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.search_to = ctk.CTkEntry(
            row, width=110, placeholder_text="31-Dec-2024",
            fg_color=BG3, border_color=BORDER, text_color=TEXT
        )
        self.search_to.pack(side="left", padx=(6, 18))

        ctk.CTkButton(
            row, text="Search", width=85,
            fg_color=ACCENT, hover_color="#3a60c4",
            font=ctk.CTkFont(size=12),
            command=self._do_search
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            row, text="Clear", width=75,
            fg_color=BG3, hover_color=BORDER, text_color=TEXT2,
            font=ctk.CTkFont(size=12),
            command=self._reset_search
        ).pack(side="left")

        self.result_count = ctk.CTkLabel(row, text="", text_color=TEXT2, font=ctk.CTkFont(size=12))
        self.result_count.pack(side="right", padx=4)

        tframe = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        tframe.pack(fill="both", expand=True, padx=2)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("PW.Treeview",
            background=BG2, foreground=TEXT, fieldbackground=BG2,
            borderwidth=0, rowheight=25, font=("Arial", 11))
        style.configure("PW.Treeview.Heading",
            background=BG3, foreground=TEXT2, relief="flat",
            font=("Arial", 11, "bold"))
        style.map("PW.Treeview",
            background=[("selected", ACCENT)],
            foreground=[("selected", "white")])

        cols = ("Draw", "Date", "Day", "Draw Time", "Number", "Mark")
        self.tree = ttk.Treeview(tframe, columns=cols, show="headings", style="PW.Treeview")
        for col, w in zip(cols, [80, 110, 95, 105, 80, 130]):
            self.tree.heading(col, text=col, command=lambda c=col: self._sort_tree(c))
            self.tree.column(col, width=w, anchor="center")

        sb = ttk.Scrollbar(tframe, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True, padx=2, pady=2)
        self.tree.tag_configure("even", background=BG3)
        self.tree.tag_configure("odd", background=BG2)

    def _do_search(self):
        results = self.data[:]
        num = self.search_num.get().strip()
        if num:
            try:
                results = [r for r in results if r["number"] == int(num)]
            except:
                pass
        t = self.search_time.get()
        if t != "All":
            results = [r for r in results if r["time"] == t]
        from_str = self.search_from.get().strip()
        to_str = self.search_to.get().strip()
        if from_str:
            try:
                fd = datetime.strptime(from_str, "%d-%b-%Y")
                results = [r for r in results if r["date"] >= fd]
            except:
                pass
        if to_str:
            try:
                td = datetime.strptime(to_str, "%d-%b-%Y")
                results = [r for r in results if r["date"] <= td]
            except:
                pass
        self.filtered = results
        self._populate_tree(results)
        self.result_count.configure(text=f"{len(results):,} results")

    def _reset_search(self):
        self.search_num.delete(0, "end")
        self.search_time.set("All")
        self.search_from.delete(0, "end")
        self.search_to.delete(0, "end")
        self.filtered = self.data[:]
        self._populate_tree(self.data)
        self.result_count.configure(text=f"{len(self.data):,} results")

    def _populate_tree(self, rows):
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(rows):
            self.tree.insert("", "end", values=(
                r["draw"], r["date_str"], r["day"],
                r["time"], r["number"], r["mark"]
            ), tags=("even" if i % 2 == 0 else "odd",))

    def _sort_tree(self, col):
        data = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]
        try:
            data.sort(key=lambda x: int(x[0]))
        except:
            data.sort()
        for i, (_, k) in enumerate(data):
            self.tree.move(k, "", i)
            self.tree.item(k, tags=("even" if i % 2 == 0 else "odd",))

    def _build_freq_tab(self):
        tab = self.tabs.tab("Frequency")
        tab.configure(fg_color=BG)

        ctrl = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        ctrl.pack(fill="x", padx=2, pady=(2, 8))
        row = ctk.CTkFrame(ctrl, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(row, text="Draw Time", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.freq_time = ctk.CTkOptionMenu(
            row, values=TIMES, width=130,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3,
            command=lambda _: self._update_freq()
        )
        self.freq_time.pack(side="left", padx=(6, 18))

        ctk.CTkLabel(row, text="Show top", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.freq_top = ctk.CTkOptionMenu(
            row, values=["10", "20", "36"], width=80,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3,
            command=lambda _: self._update_freq()
        )
        self.freq_top.set("20")
        self.freq_top.pack(side="left", padx=(6, 0))

        self.freq_frame = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        self.freq_frame.pack(fill="both", expand=True, padx=2)

    def _update_freq(self):
        if not self.data:
            return
        for w in self.freq_frame.winfo_children():
            w.destroy()

        t = self.freq_time.get()
        top = int(self.freq_top.get())
        subset = self.data if t == "All" else [r for r in self.data if r["time"] == t]
        counts = Counter(r["number"] for r in subset)
        top_nums = counts.most_common(top)
        numbers = [str(n) for n, _ in top_nums]
        freqs = [c for _, c in top_nums]

        fig, ax = plt.subplots(figsize=(11, 4.2))
        fig.patch.set_facecolor(BG2)
        ax.set_facecolor(BG2)

        colors = [YELLOW if i == 0 else GREEN if i == 1 else ACCENT for i in range(len(numbers))]
        bars = ax.bar(numbers, freqs, color=colors, edgecolor="none", width=0.65)

        ax.set_xlabel("Number", color=TEXT2, fontsize=11)
        ax.set_ylabel("Times Drawn", color=TEXT2, fontsize=11)
        ax.set_title(f"Top {top} Numbers  ({t})", color=TEXT, fontsize=13, pad=10)
        ax.tick_params(colors=TEXT2)
        for spine in ax.spines.values():
            spine.set_color(BORDER)
            spine.set_linewidth(0.5)
        ax.yaxis.grid(True, color=BORDER, linewidth=0.5)
        ax.set_axisbelow(True)

        for bar, freq in zip(bars, freqs):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1,
                    str(freq), ha="center", va="bottom", color=TEXT, fontsize=8)

        fig.tight_layout()
        canvas = FigureCanvasTkAgg(fig, master=self.freq_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)
        plt.close(fig)

    def _build_hotcold_tab(self):
        tab = self.tabs.tab("Hot and Cold")
        tab.configure(fg_color=BG)

        ctrl = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        ctrl.pack(fill="x", padx=2, pady=(2, 8))
        row = ctk.CTkFrame(ctrl, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(row, text="Draw Time", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.hc_time = ctk.CTkOptionMenu(
            row, values=TIMES, width=130,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3,
            command=lambda _: self._update_hotcold()
        )
        self.hc_time.pack(side="left", padx=(6, 18))

        ctk.CTkLabel(row, text="Last draws", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.hc_n = ctk.CTkOptionMenu(
            row, values=["50", "100", "200", "500"], width=90,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3,
            command=lambda _: self._update_hotcold()
        )
        self.hc_n.set("100")
        self.hc_n.pack(side="left", padx=(6, 0))

        ctk.CTkLabel(
            row, text="Yellow = hot   Blue = cold",
            text_color=TEXT2, font=ctk.CTkFont(size=11)
        ).pack(side="right", padx=8)

        self.hc_frame = ctk.CTkScrollableFrame(tab, fg_color=BG2, corner_radius=8)
        self.hc_frame.pack(fill="both", expand=True, padx=2)

    def _update_hotcold(self):
        if not self.data:
            return
        for w in self.hc_frame.winfo_children():
            w.destroy()

        t = self.hc_time.get()
        n = int(self.hc_n.get())
        subset = self.data if t == "All" else [r for r in self.data if r["time"] == t]
        recent = subset[-n:]
        counts = Counter(r["number"] for r in recent)
        sorted_nums = sorted(range(1, 37), key=lambda x: -counts.get(x, 0))
        hot = set(sorted_nums[:6])
        cold = set(sorted_nums[-6:])

        grid = ctk.CTkFrame(self.hc_frame, fg_color="transparent")
        grid.pack(fill="x", padx=10, pady=8)

        cols = 9
        for idx, num in enumerate(range(1, 37)):
            cnt = counts.get(num, 0)
            if num in hot:
                tile_bg, num_color, border = "#2e2000", YELLOW, YELLOW
            elif num in cold:
                tile_bg, num_color, border = "#0d1a30", "#7aaee8", "#3a6db5"
            else:
                tile_bg, num_color, border = BG3, TEXT, BORDER

            tile = ctk.CTkFrame(
                grid, fg_color=tile_bg, corner_radius=8,
                border_width=1, border_color=border,
                width=98, height=76
            )
            tile.grid(row=idx // cols, column=idx % cols, padx=5, pady=5)
            tile.grid_propagate(False)

            ctk.CTkLabel(
                tile, text=str(num),
                font=ctk.CTkFont(size=19, weight="bold"),
                text_color=num_color
            ).place(relx=0.5, rely=0.28, anchor="center")

            ctk.CTkLabel(
                tile, text=MARKS.get(num, ""),
                font=ctk.CTkFont(size=8),
                text_color=TEXT2
            ).place(relx=0.5, rely=0.60, anchor="center")

            ctk.CTkLabel(
                tile, text=f"{cnt} times",
                font=ctk.CTkFont(size=9),
                text_color=num_color
            ).place(relx=0.5, rely=0.85, anchor="center")

    def _build_streak_tab(self):
        tab = self.tabs.tab("Streaks")
        tab.configure(fg_color=BG)

        ctrl = ctk.CTkFrame(tab, fg_color=BG2, corner_radius=8)
        ctrl.pack(fill="x", padx=2, pady=(2, 8))
        row = ctk.CTkFrame(ctrl, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(row, text="Draw Time", text_color=TEXT2, font=ctk.CTkFont(size=12)).pack(side="left")
        self.streak_time = ctk.CTkOptionMenu(
            row, values=TIMES, width=130,
            fg_color=BG3, button_color=BG3, button_hover_color=BORDER,
            text_color=TEXT, dropdown_fg_color=BG3,
            command=lambda _: self._update_streaks()
        )
        self.streak_time.pack(side="left", padx=(6, 0))

        ctk.CTkLabel(
            row, text="Sorted by longest absence",
            text_color=TEXT2, font=ctk.CTkFont(size=11)
        ).pack(side="right", padx=8)

        self.streak_frame = ctk.CTkScrollableFrame(tab, fg_color=BG2, corner_radius=8)
        self.streak_frame.pack(fill="both", expand=True, padx=2)

    def _update_streaks(self):
        if not self.data:
            return
        for w in self.streak_frame.winfo_children():
            w.destroy()

        t = self.streak_time.get()
        subset = self.data if t == "All" else [r for r in self.data if r["time"] == t]
        if not subset:
            return

        last_seen = {}
        for i, r in enumerate(subset):
            last_seen[r["number"]] = i

        total = len(subset)
        rows_data = []
        for num in range(1, 37):
            if num in last_seen:
                idx = last_seen[num]
                r = subset[idx]
                ago = total - idx - 1
                rows_data.append((num, r["date_str"], r["day"], r["time"], ago))
            else:
                rows_data.append((num, "Never", "", "", total))

        rows_data.sort(key=lambda x: -x[4])

        hdr = ctk.CTkFrame(self.streak_frame, fg_color=BG3, corner_radius=6)
        hdr.pack(fill="x", padx=6, pady=(6, 2))
        for label, w in [("Number", 80), ("Mark", 130), ("Last Drawn", 120),
                         ("Day", 100), ("Draw Time", 110), ("Draws Ago", 100), ("Status", 110)]:
            ctk.CTkLabel(
                hdr, text=label, width=w,
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=TEXT2
            ).pack(side="left", padx=6, pady=6)

        for i, (num, date_str, day, time_str, ago) in enumerate(rows_data):
            if ago > 200:
                status, sc = "Very Cold", "#7aaee8"
            elif ago > 100:
                status, sc = "Cold", "#5585c4"
            elif ago < 10:
                status, sc = "Hot", YELLOW
            elif ago < 30:
                status, sc = "Warm", GREEN
            else:
                status, sc = "Neutral", TEXT2

            row_bg = BG3 if i % 2 == 0 else BG2
            row = ctk.CTkFrame(self.streak_frame, fg_color=row_bg, corner_radius=5)
            row.pack(fill="x", padx=6, pady=1)

            for val, w, color in [
                (str(num), 80, TEXT),
                (MARKS.get(num, ""), 130, TEXT2),
                (date_str, 120, TEXT),
                (day, 100, TEXT2),
                (time_str, 110, TEXT2),
                (str(ago), 100, sc),
                (status, 110, sc),
            ]:
                ctk.CTkLabel(
                    row, text=val, width=w,
                    font=ctk.CTkFont(size=11),
                    text_color=color
                ).pack(side="left", padx=6, pady=5)

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Open Play Whe file",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if path:
            self._load_file(path)

    def _load_file(self, path):
        try:
            self.data = load_data(path)
            self.filtered = self.data[:]
            self.status_lbl.configure(
                text=f"{len(self.data):,} draws   {self.data[0]['date_str']} to {self.data[-1]['date_str']}",
                text_color=TEXT2
            )
            self._populate_tree(self.filtered)
            self.result_count.configure(text=f"{len(self.data):,} results")
            self._update_freq()
            self._update_hotcold()
            self._update_streaks()
        except Exception as e:
            messagebox.showerror("Error", str(e))


if __name__ == "__main__":
    app = PlayWheApp()
    app.mainloop()