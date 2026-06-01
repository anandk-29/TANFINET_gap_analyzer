"""
TANFINET Alarm-to-Incident Gap Analyzer
========================================
Compares Node Down event reports vs ITMS Incident reports
to find node down events for which NO incident ticket was raised.

Usage:
    python tanfinet_gap_analyzer.py

Requirements:
    pip install -r requirements.txt
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from datetime import datetime
import os
import threading

try:
    from tkcalendar import DateEntry
    HAS_CALENDAR = True
except ImportError:
    HAS_CALENDAR = False


# ─────────────────────────────────────────────
#  CORE ANALYSIS LOGIC
# ─────────────────────────────────────────────

def load_node_down(filepath):
    df = pd.read_excel(filepath, header=4, engine="openpyxl")
    df.columns = df.columns.str.strip()
    df['IP Address'] = df['IP Address'].astype(str).str.strip()
    df['Alarm Time'] = pd.to_datetime(df['Alarm Time'], dayfirst=True, errors='coerce')
    return df


def load_incidents(filepath):
    df = pd.read_excel(filepath, engine="openpyxl")
    df.columns = df.columns.str.strip()
    df['IP Address'] = df['IP Address'].astype(str).str.strip()
    return df


def run_analysis(nd_path, inc_path, date_from, date_to, domain_filter):
    df_nd  = load_node_down(nd_path)
    df_inc = load_incidents(inc_path)

    # ── Date filter on Node Down ──
    mask = (df_nd['Alarm Time'] >= date_from) & (df_nd['Alarm Time'] <= date_to)
    df_nd_filtered = df_nd[mask].copy()

    if len(df_nd_filtered) == 0:
        raise ValueError(
            f"No Node Down events found between "
            f"{date_from.strftime('%d-%b-%Y')} and {date_to.strftime('%d-%b-%Y')}.\n\n"
            f"The uploaded Node Down file covers:\n"
            f"  From: {df_nd['Alarm Time'].min().strftime('%d-%b-%Y %H:%M')}\n"
            f"  To:   {df_nd['Alarm Time'].max().strftime('%d-%b-%Y %H:%M')}\n\n"
            f"Please adjust your date range to match the file's data period."
        )

    # ── Domain filter ──
    if domain_filter and domain_filter != "All":
        df_nd_filtered = df_nd_filtered[df_nd_filtered['Domain'] == domain_filter]

    # ── Cross-reference ──
    incident_ips   = set(df_inc['IP Address'].dropna())
    not_transferred = df_nd_filtered[~df_nd_filtered['IP Address'].isin(incident_ips)].copy()

    total   = len(df_nd_filtered)
    with_t  = len(df_nd_filtered[df_nd_filtered['IP Address'].isin(incident_ips)])

    summary = {
        'date_from'               : date_from,
        'date_to'                 : date_to,
        'total_nd_in_range'       : total,
        'unique_ips_in_range'     : df_nd_filtered['IP Address'].nunique(),
        'with_ticket'             : with_t,
        'without_ticket'          : len(not_transferred),
        'unique_ips_without_ticket': not_transferred['IP Address'].nunique(),
        'by_domain'               : not_transferred['Domain'].value_counts().to_dict()
                                    if 'Domain' in not_transferred.columns else {},
        'nd_file_from'            : df_nd['Alarm Time'].min(),
        'nd_file_to'              : df_nd['Alarm Time'].max(),
    }

    return not_transferred, summary


def export_to_excel(not_transferred, summary, output_path):
    date_from = summary['date_from']
    date_to   = summary['date_to']
    total     = summary['total_nd_in_range']
    with_t    = summary['with_ticket']
    without_t = summary['without_ticket']

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # Sheet 1 — Full not-transferred list
        not_transferred.to_excel(writer, sheet_name='No_Ticket_Raised', index=False)

        # Sheet 2 — Summary
        pd.DataFrame([
            ('Report Generated',          datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
            ('Date Range',                f"{date_from.strftime('%d-%b-%Y')} to {date_to.strftime('%d-%b-%Y')}"),
            ('', ''),
            ('Total Node Down Events',    total),
            ('Events WITH Ticket',        with_t),
            ('Events WITHOUT Ticket',     without_t),
            ('Unique IPs WITHOUT Ticket', summary['unique_ips_without_ticket']),
            ('Transfer Rate (%)',         f"{(with_t / total * 100):.1f}%" if total > 0 else 'N/A'),
        ], columns=['Metric', 'Value']).to_excel(writer, sheet_name='Summary', index=False)

        # Sheet 3 — By Domain
        if summary['by_domain']:
            pd.DataFrame(
                list(summary['by_domain'].items()),
                columns=['Domain', 'Events Without Ticket']
            ).to_excel(writer, sheet_name='By_Domain', index=False)

        # Sheet 4 — ALL Blocks (no top-N limit)
        if 'Block' in not_transferred.columns:
            not_transferred['Block'].value_counts().reset_index().rename(
                columns={'index': 'Block', 'Block': 'Count'}
            ).to_excel(writer, sheet_name='By_Block_All', index=False)


# ─────────────────────────────────────────────
#  GUI
# ─────────────────────────────────────────────

BG      = "#1e2a3a"
CARD    = "#253447"
ACCENT  = "#00bcd4"
FG      = "#e8f0fe"
BTN_BG  = "#00838f"
BTN_FG  = "white"
FONT_H  = ("Segoe UI", 11, "bold")
FONT_L  = ("Segoe UI", 10)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("TANFINET — Alarm to Incident Gap Analyzer")
        self.geometry("820x740")
        self.resizable(True, True)
        self.configure(bg=BG)

        self.nd_path   = tk.StringVar()
        self.inc_path  = tk.StringVar()
        self.out_path  = tk.StringVar()
        self.domain_var = tk.StringVar(value="All")
        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()

    # ── UI ──────────────────────────────────

    def _build_ui(self):

        def card(parent, title):
            f = tk.LabelFrame(parent, text=title, bg=CARD, fg=ACCENT,
                              font=FONT_H, padx=12, pady=8, relief="groove", bd=2)
            f.pack(fill="x", padx=18, pady=6)
            return f

        def file_row(parent, label, var, cmd):
            r = tk.Frame(parent, bg=CARD)
            r.pack(fill="x", pady=3)
            tk.Label(r, text=label, bg=CARD, fg=FG, font=FONT_L,
                     width=24, anchor="w").pack(side="left")
            tk.Entry(r, textvariable=var, bg="#0d1b2a", fg=FG,
                     insertbackground=FG, font=FONT_L, width=40,
                     relief="flat", bd=4).pack(side="left", padx=4)
            tk.Button(r, text="Browse", command=cmd, bg=BTN_BG, fg=BTN_FG,
                      font=FONT_L, relief="flat", padx=8,
                      cursor="hand2").pack(side="left")

        # Title
        tk.Label(self, text="🔍  TANFINET  |  Alarm → Incident Gap Analyzer",
                 bg=BG, fg=ACCENT, font=("Segoe UI", 14, "bold")).pack(pady=(16, 2))
        tk.Label(self, text="Find Node Down events with no ITMS ticket raised",
                 bg=BG, fg="#90a4ae", font=("Segoe UI", 9)).pack(pady=(0, 8))

        # Files
        c1 = card(self, "  📂  Input Files")
        file_row(c1, "Node Down Report (.xlsx):",    self.nd_path,  self._browse_nd)
        file_row(c1, "Incident Data Report (.xlsx):", self.inc_path, self._browse_inc)
        file_row(c1, "Output Excel File (.xlsx):",   self.out_path, self._browse_out)

        # ── File period info labels ──
        self.nd_info_var  = tk.StringVar(value="")
        self.inc_info_var = tk.StringVar(value="")
        tk.Label(c1, textvariable=self.nd_info_var,  bg=CARD, fg="#4dd0e1",
                 font=("Segoe UI", 8, "italic")).pack(anchor="w", padx=4)
        tk.Label(c1, textvariable=self.inc_info_var, bg=CARD, fg="#4dd0e1",
                 font=("Segoe UI", 8, "italic")).pack(anchor="w", padx=4)

        # Filters
        c2 = card(self, "  🗓  Date Filter  (must be within the uploaded file's period)")

        # ── From date ──
        r1 = tk.Frame(c2, bg=CARD)
        r1.pack(fill="x", pady=4)
        tk.Label(r1, text="From Date:", bg=CARD, fg=FG,
                 font=FONT_L, width=14, anchor="w").pack(side="left")
        if HAS_CALENDAR:
            self.date_from = DateEntry(r1, width=14, background=BTN_BG,
                                       foreground="white", borderwidth=2,
                                       date_pattern='dd-mm-yyyy',
                                       mindate=None, maxdate=None,
                                       year=2026, month=5, day=18)
        else:
            self.date_from = tk.Entry(r1, width=14, bg="#0d1b2a", fg=FG,
                                      insertbackground=FG, font=FONT_L,
                                      relief="flat", bd=4)
            self.date_from.insert(0, "18-05-2026")
        self.date_from.pack(side="left", padx=6)
        tk.Label(r1, text="  (DD-MM-YYYY)", bg=CARD,
                 fg="#90a4ae", font=("Segoe UI", 8)).pack(side="left")

        # ── To date ──
        r2 = tk.Frame(c2, bg=CARD)
        r2.pack(fill="x", pady=4)
        tk.Label(r2, text="To Date:", bg=CARD, fg=FG,
                 font=FONT_L, width=14, anchor="w").pack(side="left")
        if HAS_CALENDAR:
            self.date_to = DateEntry(r2, width=14, background=BTN_BG,
                                     foreground="white", borderwidth=2,
                                     date_pattern='dd-mm-yyyy',
                                     mindate=None, maxdate=None,
                                     year=2026, month=5, day=23)
        else:
            self.date_to = tk.Entry(r2, width=14, bg="#0d1b2a", fg=FG,
                                    insertbackground=FG, font=FONT_L,
                                    relief="flat", bd=4)
            self.date_to.insert(0, "23-05-2026")
        self.date_to.pack(side="left", padx=6)
        tk.Label(r2, text="  (DD-MM-YYYY)", bg=CARD,
                 fg="#90a4ae", font=("Segoe UI", 8)).pack(side="left")

        # ── Domain filter ──
        r3 = tk.Frame(c2, bg=CARD)
        r3.pack(fill="x", pady=4)
        tk.Label(r3, text="Domain Filter:", bg=CARD, fg=FG,
                 font=FONT_L, width=14, anchor="w").pack(side="left")
        self.domain_cb = ttk.Combobox(r3, textvariable=self.domain_var, width=20,
                                       values=["All","Package-A","Package-B",
                                               "Package-C","Package-D"],
                                       state="readonly")
        self.domain_cb.pack(side="left", padx=6)

        # Run
        tk.Button(self, text="▶   Run Analysis", command=self._run,
                  bg="#00695c", fg="white", font=("Segoe UI", 12, "bold"),
                  relief="flat", padx=24, pady=8,
                  cursor="hand2").pack(pady=10)

        # Results
        c3 = card(self, "  📊  Results")
        self.result_text = tk.Text(c3, height=11, bg="#0d1b2a", fg="#b2dfdb",
                                    font=("Consolas", 10), relief="flat",
                                    bd=4, state="disabled")
        self.result_text.pack(fill="both", expand=True)

        # Progress + status
        self.prog = ttk.Progressbar(self, mode="indeterminate", length=400)
        self.prog.pack(pady=(4, 2))
        tk.Label(self, textvariable=self.status_var, bg=BG, fg="#90a4ae",
                 font=("Segoe UI", 9)).pack(pady=(0, 8))

    # ── Browse ──────────────────────────────

    def _browse_nd(self):
        p = filedialog.askopenfilename(
            title="Select Node Down Report",
            filetypes=[("Excel files", "*.xlsx *.xls")])
        if p:
            self.nd_path.set(p)
            self._peek_nd_period(p)

    def _browse_inc(self):
        p = filedialog.askopenfilename(
            title="Select Incident Data Report",
            filetypes=[("Excel files", "*.xlsx *.xls")])
        if p:
            self.inc_path.set(p)
            self._peek_inc_period(p)

    def _browse_out(self):
        p = filedialog.asksaveasfilename(
            title="Save Output As",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="Gap_Analysis_Result.xlsx")
        if p:
            self.out_path.set(p)

    # ── Peek at file period after loading ───

    def _peek_nd_period(self, path):
        """Show date range from Node Down file — read in background to avoid UI freeze."""
        self.nd_info_var.set("  ℹ  Reading file period…")
        threading.Thread(target=self._peek_nd_worker, args=(path,), daemon=True).start()

    def _peek_nd_worker(self, path):
        try:
            # Read only the Alarm Time column, skip heavy data
            df = pd.read_excel(path, header=4, engine="openpyxl",
                               usecols=["Alarm Time"])
            df['Alarm Time'] = pd.to_datetime(df['Alarm Time'],
                                              dayfirst=True, errors='coerce')
            mn = df['Alarm Time'].min().strftime('%d-%b-%Y')
            mx = df['Alarm Time'].max().strftime('%d-%b-%Y')
            self.after(0, self.nd_info_var.set,
                       f"  ℹ  Node Down file covers: {mn}  →  {mx}")
        except Exception:
            self.after(0, self.nd_info_var.set,
                       "  ℹ  Could not read date range from file.")

    def _peek_inc_period(self, path):
        """Show date range from Incident file — read in background to avoid UI freeze."""
        self.inc_info_var.set("  ℹ  Reading file period…")
        threading.Thread(target=self._peek_inc_worker, args=(path,), daemon=True).start()

    def _peek_inc_worker(self, path):
        try:
            df = pd.read_excel(path, engine="openpyxl",
                               usecols=["Created Date"])
            df['Created Date'] = pd.to_datetime(df['Created Date'],
                                                errors='coerce')
            mn = df['Created Date'].min().strftime('%d-%b-%Y')
            mx = df['Created Date'].max().strftime('%d-%b-%Y')
            self.after(0, self.inc_info_var.set,
                       f"  ℹ  Incident file covers:  {mn}  →  {mx}")
        except Exception:
            self.after(0, self.inc_info_var.set,
                       "  ℹ  Could not read date range from file.")

    # ── Run ─────────────────────────────────

    def _run(self):
        nd  = self.nd_path.get().strip()
        inc = self.inc_path.get().strip()
        out = self.out_path.get().strip()

        if not nd or not os.path.exists(nd):
            messagebox.showerror("Error", "Please select a valid Node Down Report file.")
            return
        if not inc or not os.path.exists(inc):
            messagebox.showerror("Error", "Please select a valid Incident Data Report file.")
            return
        if not out:
            messagebox.showerror("Error", "Please specify an output file path.")
            return

        try:
            if HAS_CALENDAR:
                from datetime import date as dt_date
                d_from = self.date_from.get_date()
                d_to   = self.date_to.get_date()
                date_from = datetime(d_from.year, d_from.month, d_from.day, 0, 0, 0)
                date_to   = datetime(d_to.year,   d_to.month,   d_to.day,  23, 59, 59)
            else:
                date_from = datetime.strptime(
                    self.date_from.get().strip(), "%d-%m-%Y")
                date_to   = datetime.strptime(
                    self.date_to.get().strip(), "%d-%m-%Y").replace(
                    hour=23, minute=59, second=59)
        except Exception as e:
            messagebox.showerror("Date Error",
                f"Invalid date.\nUse DD-MM-YYYY format.\n\n{e}")
            return

        if date_from > date_to:
            messagebox.showerror("Date Error",
                "'From Date' cannot be after 'To Date'.")
            return

        domain = self.domain_var.get()

        self.prog.start(10)
        self.status_var.set("Running analysis, please wait…")
        threading.Thread(
            target=self._worker,
            args=(nd, inc, out, date_from, date_to, domain),
            daemon=True
        ).start()

    def _worker(self, nd, inc, out, date_from, date_to, domain):
        try:
            not_transferred, summary = run_analysis(
                nd, inc, date_from, date_to, domain)
            export_to_excel(not_transferred, summary, out)
            self.after(0, self._show_results, not_transferred, summary, out)
        except Exception as e:
            self.after(0, self._show_error, str(e))

    def _show_results(self, not_transferred, summary, out):
        self.prog.stop()
        total     = summary['total_nd_in_range']
        with_t    = summary['with_ticket']
        without_t = summary['without_ticket']
        rate      = f"{(with_t / total * 100):.1f}%" if total > 0 else "N/A"
        d_from    = summary['date_from'].strftime('%d-%b-%Y')
        d_to      = summary['date_to'].strftime('%d-%b-%Y')

        lines = [
            "=" * 54,
            "  ANALYSIS COMPLETE",
            "=" * 54,
            f"  Period Analyzed               : {d_from} → {d_to}",
            f"  Node Down Events in Range     : {total:,}",
            f"  Unique IPs in Range           : {summary['unique_ips_in_range']:,}",
            f"  ✔  WITH Incident Ticket       : {with_t:,}",
            f"  ✘  WITHOUT Incident Ticket    : {without_t:,}",
            f"  Unique IPs WITHOUT Ticket     : {summary['unique_ips_without_ticket']:,}",
            f"  Transfer Rate                 : {rate}",
            "",
            "  Breakdown by Domain (no ticket):",
        ]
        for domain, count in summary['by_domain'].items():
            lines.append(f"    {domain:<22} {count:>6,} events")

        lines += [
            "",
            f"  ✅ Output saved to:",
            f"     {out}",
            "=" * 54
        ]

        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("end", "\n".join(lines))
        self.result_text.configure(state="disabled")
        self.status_var.set(
            f"Done!  {without_t:,} events without ticket found.")
        messagebox.showinfo("Done",
            f"Analysis complete!\n\n"
            f"Period : {d_from} → {d_to}\n"
            f"Without ticket : {without_t:,} events\n\n"
            f"Saved to:\n{out}")

    def _show_error(self, err):
        self.prog.stop()
        self.status_var.set("Error occurred.")
        messagebox.showerror("Analysis Error",
            f"Something went wrong:\n\n{err}")


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()