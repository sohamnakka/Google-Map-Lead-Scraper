#!/usr/bin/env python3
"""
lead_scraper_gui.py
====================
Desktop interface for scrape_leads.py.

Lets you:
  - Type a search term (e.g. "Industrial Heater Manufacturers")
  - Browse for your cities.csv file
  - Browse for where to save the output leads.xlsx file
  - Set parallel cities, resume, and phone region options
  - Watch live progress (with a Cancel button) in a log window

Must be in the SAME FOLDER as scrape_leads.py.

Run it with:
  python lead_scraper_gui.py
"""

import os
import platform
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from scrape_leads import run as run_scraper, checkpoint_path_for, load_checkpoint


class ConsoleRedirector:
    """Redirects print() output into a thread-safe queue that the GUI polls
    and displays in the log text box."""

    def __init__(self):
        self.queue = queue.Queue()

    def write(self, text):
        if text:
            self.queue.put(text)

    def flush(self):
        pass


class LeadScraperApp:
    def __init__(self, root):
        self.root = root
        root.title("Google Maps Lead Scraper")
        root.geometry("780x640")
        root.minsize(700, 560)

        # Intercept the title-bar close (X) button. If a scrape is running,
        # confirm before closing (to avoid losing progress by accident);
        # otherwise close normally like any other app.
        root.protocol("WM_DELETE_WINDOW", self._on_close_attempt)

        self.is_running = False
        self.cancel_event = threading.Event()
        self.console = ConsoleRedirector()

        pad = {"padx": 10, "pady": 6}

        main = ttk.Frame(root)
        main.pack(fill="both", expand=True)

        # --- Search term -----------------------------------------------
        ttk.Label(main, text="Search Term", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, sticky="w", **pad
        )
        self.search_placeholder = (
            "Type search term. (E.g., Industrial Heater Manufacturers, "
            "Boiler Manufacturers, etc.)"
        )
        self.search_term_var = tk.StringVar(value=self.search_placeholder)
        self.search_term_entry = ttk.Entry(
            main, textvariable=self.search_term_var, width=55, foreground="#888"
        )
        self.search_term_entry.grid(
            row=0, column=1, columnspan=2, sticky="we", **pad
        )
        self.search_term_entry.bind("<FocusIn>", self._clear_search_placeholder)
        self.search_term_entry.bind("<FocusOut>", self._restore_search_placeholder)

        # --- Cities CSV ---------------------------------------------------
        ttk.Label(main, text="Cities CSV File", font=("Segoe UI", 10, "bold")).grid(
            row=1, column=0, sticky="w", **pad
        )
        self.cities_path_var = tk.StringVar()
        ttk.Entry(main, textvariable=self.cities_path_var, width=55).grid(
            row=1, column=1, sticky="we", **pad
        )
        ttk.Button(main, text="Browse...", command=self.browse_cities).grid(
            row=1, column=2, sticky="w", **pad
        )

        # --- Output xlsx ----------------------------------------------
        ttk.Label(main, text="Save Leads To", font=("Segoe UI", 10, "bold")).grid(
            row=2, column=0, sticky="w", **pad
        )
        self.output_path_var = tk.StringVar()
        ttk.Entry(main, textvariable=self.output_path_var, width=55).grid(
            row=2, column=1, sticky="we", **pad
        )
        ttk.Button(main, text="Browse...", command=self.browse_output).grid(
            row=2, column=2, sticky="w", **pad
        )

        # --- Options row ------------------------------------------------
        options = ttk.LabelFrame(main, text="Options")
        options.grid(row=3, column=0, columnspan=3, sticky="we", padx=10, pady=(10, 6))

        ttk.Label(options, text="Max results per city:").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.max_results_var = tk.StringVar(value="20")
        ttk.Entry(options, textvariable=self.max_results_var, width=6).grid(row=0, column=1, sticky="w", pady=6)

        ttk.Label(options, text="Limit to first N cities (blank = all):").grid(
            row=0, column=2, sticky="w", padx=(20, 8), pady=6
        )
        self.limit_cities_var = tk.StringVar(value="")
        ttk.Entry(options, textvariable=self.limit_cities_var, width=6).grid(row=0, column=3, sticky="w", pady=6)

        ttk.Label(options, text="Parallel cities (1-3):").grid(row=1, column=0, sticky="w", padx=8, pady=6)
        self.parallel_cities_var = tk.StringVar(value="1")
        parallel_spin = ttk.Spinbox(options, from_=1, to=3, textvariable=self.parallel_cities_var, width=4)
        parallel_spin.grid(row=1, column=1, sticky="w", pady=6)

        ttk.Label(options, text="Phone region (e.g. IN, US, GB):").grid(
            row=1, column=2, sticky="w", padx=(20, 8), pady=6
        )
        self.region_var = tk.StringVar(value="IN")
        ttk.Entry(options, textvariable=self.region_var, width=6).grid(row=1, column=3, sticky="w", pady=6)

        self.show_browser_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            options, text="Show browser window while scraping", variable=self.show_browser_var
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=8, pady=(0, 6))

        self.resume_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            options, text="Resume from checkpoint if available", variable=self.resume_var
        ).grid(row=2, column=2, columnspan=2, sticky="w", padx=8, pady=(0, 6))

        self.shutdown_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            options, text="Shut down computer after completion", variable=self.shutdown_var
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=8, pady=(0, 6))

        note = ttk.Label(
            options,
            text="Tip: keep Parallel cities at 1-2 unless it's working reliably -- more means faster, but a higher chance Google temporarily blocks you.",
            foreground="#666",
            wraplength=680,
        )
        note.grid(row=4, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 6))

        # --- Run / Cancel buttons ----------------------------------------
        btn_frame = ttk.Frame(main)
        btn_frame.grid(row=4, column=0, columnspan=3, pady=(6, 6))
        self.start_btn = ttk.Button(btn_frame, text="Start Scraping", command=self.start_scrape)
        self.start_btn.pack(side="left", padx=6)
        self.cancel_btn = ttk.Button(btn_frame, text="Cancel", command=self.cancel_scrape, state="disabled")
        self.cancel_btn.pack(side="left", padx=6)

        # --- Progress -------------------------------------------------
        self.progress = ttk.Progressbar(main, mode="determinate", maximum=1, value=0)
        self.progress.grid(row=5, column=0, columnspan=3, sticky="we", padx=10)

        self.progress_label_var = tk.StringVar(value="Idle")
        ttk.Label(main, textvariable=self.progress_label_var, foreground="#444").grid(
            row=6, column=0, columnspan=3, sticky="w", padx=10, pady=(2, 0)
        )

        # --- Log window ---------------------------------------------------
        ttk.Label(main, text="Log", font=("Segoe UI", 10, "bold")).grid(
            row=7, column=0, sticky="w", padx=10, pady=(10, 0)
        )
        log_frame = ttk.Frame(main)
        log_frame.grid(row=8, column=0, columnspan=3, sticky="nsew", padx=10, pady=(0, 10))

        self.log_text = tk.Text(log_frame, height=16, state="disabled", wrap="word", bg="#111", fg="#ddd")
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        main.columnconfigure(1, weight=1)
        main.rowconfigure(8, weight=1)

        # Redirect stdout/stderr so print() statements from scrape_leads.py
        # show up in the log box instead of a console window.
        sys.stdout = self.console
        sys.stderr = self.console
        self.root.after(100, self.poll_console)

    # ------------------------------------------------------------------
    # Window close handling
    # ------------------------------------------------------------------

    def _on_close_attempt(self):
        if not self.is_running:
            self.root.destroy()
            return

        should_close = messagebox.askyesno(
            "Scrape in progress",
            "A scrape is currently running. Closing now will stop it "
            "(partial results are saved, and Resume will pick up from the "
            "last checkpoint).\n\nClose anyway?",
            icon="warning",
        )
        if should_close:
            self.cancel_event.set()
            self.root.destroy()

    # ------------------------------------------------------------------
    # Search term placeholder handling
    # ------------------------------------------------------------------

    def _clear_search_placeholder(self, event=None):
        if self.search_term_var.get() == self.search_placeholder:
            self.search_term_var.set("")
            self.search_term_entry.configure(foreground="black")

    def _restore_search_placeholder(self, event=None):
        if not self.search_term_var.get().strip():
            self.search_term_var.set(self.search_placeholder)
            self.search_term_entry.configure(foreground="#888")

    # ------------------------------------------------------------------
    # Browse dialogs
    # ------------------------------------------------------------------

    def browse_cities(self):
        path = filedialog.askopenfilename(
            title="Select cities CSV file",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if path:
            self.cities_path_var.set(path)

    def browse_output(self):
        path = filedialog.asksaveasfilename(
            title="Choose where to save leads.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="leads.xlsx",
        )
        if path:
            self.output_path_var.set(path)

    # ------------------------------------------------------------------
    # Log polling
    # ------------------------------------------------------------------

    def poll_console(self):
        while not self.console.queue.empty():
            text = self.console.queue.get_nowait()
            self.log_text.configure(state="normal")
            self.log_text.insert("end", text)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.root.after(100, self.poll_console)

    # ------------------------------------------------------------------
    # Progress updates (called from the background thread via root.after)
    # ------------------------------------------------------------------

    def progress_callback(self, done, total, message):
        self.root.after(0, lambda: self._update_progress(done, total, message))

    def _update_progress(self, done, total, message):
        total = max(total, 1)
        self.progress.configure(maximum=total, value=done)
        pct = int((done / total) * 100)
        self.progress_label_var.set(f"{message}   —   {done}/{total} cities ({pct}%)")

    # ------------------------------------------------------------------
    # Auto-closing "Done" dialog
    # ------------------------------------------------------------------

    def _show_auto_close_info(self, title, message, timeout=30):
        """Same as messagebox.showinfo, but closes itself after `timeout`
        seconds if the user doesn't dismiss it first."""
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.resizable(False, False)
        dialog.transient(self.root)

        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=message, justify="left", wraplength=380).pack(anchor="w")

        remaining = {"secs": timeout}
        countdown_var = tk.StringVar(value=f"This will close automatically in {timeout}s...")
        ttk.Label(frame, textvariable=countdown_var, foreground="#666").pack(anchor="w", pady=(10, 0))

        after_id = {"id": None}

        def close():
            if after_id["id"] is not None:
                try:
                    dialog.after_cancel(after_id["id"])
                except Exception:
                    pass
            if dialog.winfo_exists():
                dialog.destroy()

        def tick():
            remaining["secs"] -= 1
            if remaining["secs"] <= 0:
                close()
                return
            countdown_var.set(f"This will close automatically in {remaining['secs']}s...")
            after_id["id"] = dialog.after(1000, tick)

        ttk.Button(frame, text="OK", command=close).pack(anchor="e", pady=(12, 0))
        dialog.protocol("WM_DELETE_WINDOW", close)

        after_id["id"] = dialog.after(1000, tick)

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - (dialog.winfo_width() // 2)
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - (dialog.winfo_height() // 2)
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        dialog.lift()
        dialog.focus_force()

    # ------------------------------------------------------------------
    # Shutdown handling
    # ------------------------------------------------------------------

    SHUTDOWN_DELAY_SECONDS = 60

    def _schedule_shutdown(self):
        """Ask the OS to power off after a short delay, so there's a window
        to cancel it if the checkbox was left on by mistake."""
        system = platform.system()
        delay = self.SHUTDOWN_DELAY_SECONDS
        try:
            if system == "Windows":
                os.system(f"shutdown /s /t {delay}")
                print(
                    f"\n[GUI] Shutdown scheduled in {delay}s. "
                    "To cancel: open Command Prompt and run 'shutdown /a'."
                )
            elif system == "Darwin":
                subprocess.Popen(
                    [
                        "bash", "-c",
                        f"sleep {delay} && "
                        "osascript -e 'tell app \"System Events\" to shut down'",
                    ]
                )
                print(
                    f"\n[GUI] Shutdown scheduled in {delay}s. "
                    "To cancel: quit this application before then."
                )
            else:
                minutes = max(1, delay // 60)
                os.system(f"shutdown -h +{minutes}")
                print(
                    f"\n[GUI] Shutdown scheduled in ~{minutes} min. "
                    "To cancel: run 'sudo shutdown -c' in a terminal."
                )
        except Exception as e:
            print(f"\n[GUI] Could not schedule shutdown: {e}")

    # ------------------------------------------------------------------
    # Run scraping
    # ------------------------------------------------------------------

    def start_scrape(self):
        if self.is_running:
            return

        search_term = self.search_term_var.get().strip()
        if search_term == self.search_placeholder:
            search_term = ""
        cities_path = self.cities_path_var.get().strip()
        output_path = self.output_path_var.get().strip()

        if not search_term:
            messagebox.showerror("Missing info", "Please type a search term.")
            return
        if not cities_path:
            messagebox.showerror("Missing info", "Please choose a cities CSV file.")
            return
        if not output_path:
            messagebox.showerror("Missing info", "Please choose where to save the output Excel file.")
            return

        try:
            max_results = int(self.max_results_var.get() or 20)
        except ValueError:
            messagebox.showerror("Invalid value", "Max results per city must be a number.")
            return

        limit_raw = self.limit_cities_var.get().strip()
        limit_cities = None
        if limit_raw:
            try:
                limit_cities = int(limit_raw)
            except ValueError:
                messagebox.showerror("Invalid value", "Limit to first N cities must be a number.")
                return

        try:
            parallel_cities = max(1, min(3, int(self.parallel_cities_var.get() or 1)))
        except ValueError:
            parallel_cities = 1

        region = (self.region_var.get().strip() or "IN").upper()
        resume = self.resume_var.get()
        headless = not self.show_browser_var.get()

        checkpoint_matches = resume and (load_checkpoint(output_path, cities_path, search_term) is not None)
        starting_fresh = not checkpoint_matches
        output_exists = os.path.exists(output_path)

        if resume and not checkpoint_matches:
            reason = (
                "there's no checkpoint file for this output path yet"
                if not os.path.exists(checkpoint_path_for(output_path))
                else "the existing checkpoint doesn't match this cities file + search term"
            )
            messagebox.showwarning(
                "No checkpoint found",
                f"\"Resume from checkpoint\" is checked, but {reason} -- this will be treated as "
                "a fresh run of every city.\n\nIf you were expecting to resume a previous run, "
                "double-check the cities file, search term, and \"Save Leads To\" path all match "
                "the earlier run exactly.",
            )

        if starting_fresh and output_exists:
            proceed = messagebox.askyesno(
                "Existing output file will be overwritten",
                f"\"{os.path.basename(output_path)}\" already exists, and this run will start "
                "fresh (it isn't resuming from it) -- its current content will be replaced as this "
                "run saves progress after each city.\n\n"
                "A timestamped backup of the existing file will be made automatically before that "
                "happens, but do you want to continue?",
            )
            if not proceed:
                return

        self.is_running = True
        self.cancel_event = threading.Event()
        self.start_btn.configure(state="disabled", text="Scraping...")
        self.cancel_btn.configure(state="normal", text="Cancel")
        self.progress.configure(maximum=1, value=0)
        self.progress_label_var.set("Starting...")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        thread = threading.Thread(
            target=self._run_in_background,
            args=(cities_path, search_term, output_path, limit_cities, max_results,
                  headless, parallel_cities, resume, region),
            daemon=True,
        )
        thread.start()

    def cancel_scrape(self):
        if self.is_running and not self.cancel_event.is_set():
            self.cancel_event.set()
            self.cancel_btn.configure(state="disabled", text="Cancelling...")
            print("\n[GUI] Cancel requested -- finishing in-progress cities, then stopping...")

    def _run_in_background(self, cities_path, search_term, output_path, limit_cities,
                            max_results, headless, parallel_cities, resume, region):
        try:
            run_scraper(
                cities_path=cities_path,
                query=search_term,
                output_path=output_path,
                limit_cities=limit_cities,
                max_results=max_results,
                headless=headless,
                parallel_cities=parallel_cities,
                resume=resume,
                default_region=region,
                progress_callback=self.progress_callback,
                cancel_event=self.cancel_event,
            )
            if self.cancel_event.is_set():
                self.root.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Cancelled",
                        f"Run cancelled. Partial results saved to:\n{output_path}\n\n"
                        "Run again with the same search term, cities file, and output path to resume.",
                    ),
                )
            else:
                shutdown = self.shutdown_var.get()
                msg = f"Saved leads to:\n{output_path}"
                if shutdown:
                    msg += (
                        f"\n\nThis computer will shut down in "
                        f"{self.SHUTDOWN_DELAY_SECONDS}s (see the log for how to cancel)."
                    )
                self.root.after(0, lambda: self._show_auto_close_info("Done", msg))
                if shutdown:
                    self._schedule_shutdown()
        except Exception as e:
            error_msg = str(e)
            self.root.after(0, lambda: messagebox.showerror("Error", f"Scraping failed:\n{error_msg}"))
        finally:
            self.root.after(0, self._reset_ui)

    def _reset_ui(self):
        self.is_running = False
        self.start_btn.configure(state="normal", text="Start Scraping")
        self.cancel_btn.configure(state="disabled", text="Cancel")


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    app = LeadScraperApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
