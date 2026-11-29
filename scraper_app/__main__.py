"""Start Scientific Scraper's desktop app."""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
import webbrowser
from tkinter import messagebox, ttk

from .workspace import Workspace, config, countries, explicit_countries, flattened_terms, has_automatic_countries, terms


BG, WHITE, NAVY = "#EDF2F8", "#FFFFFF", "#172744"
TEXT, MUTED, BORDER = "#18263D", "#51637B", "#D8E3EF"
BLUE, BLUE_DARK, PALE = "#3659CF", "#2847B4", "#E8EFFF"
FONT = "Segoe UI"


def label(parent, value, size=11, color=TEXT, bold=False, bg=WHITE, **kwargs):
    return tk.Label(parent, text=value, font=(FONT, size, "bold" if bold else "normal"),
                    fg=color, bg=bg, anchor="w", justify="left", **kwargs)


def button(parent, title, command, primary=False, **kwargs):
    return tk.Button(parent, text=title, command=command, font=(FONT, 10, "bold"),
                     bg=BLUE if primary else PALE, fg=WHITE if primary else BLUE_DARK,
                     activebackground=BLUE_DARK if primary else "#D6E3FF",
                     activeforeground=WHITE if primary else BLUE_DARK, disabledforeground="#7B89A1",
                     padx=12, pady=7, relief="flat", bd=0, highlightthickness=0, cursor="hand2", **kwargs)


def entry(parent, variable, **kwargs):
    return ttk.Entry(parent, textvariable=variable, font=(FONT, 11), **kwargs)


def field(parent, title, hint=None):
    label(parent, title, bold=True).pack(anchor="w", pady=(10, 2))
    if hint:
        label(parent, hint, color=MUTED, size=10, wraplength=750).pack(anchor="w", pady=(0, 5))


def card(parent):
    return tk.Frame(parent, bg=WHITE, padx=18, pady=12, highlightthickness=1, highlightbackground=BORDER)


def listbox(parent, height):
    frame = tk.Frame(parent, bg=WHITE)
    frame.pack(fill="both", expand=True)
    items = tk.Listbox(frame, selectmode=tk.EXTENDED, exportselection=False, height=height, activestyle="none",
                       font=(FONT, 10), bg="#F6F8FC", fg=TEXT, selectbackground=BLUE,
                       relief="flat", highlightthickness=1, highlightcolor=BLUE, highlightbackground=BORDER)
    scroll = ttk.Scrollbar(frame, command=items.yview)
    items.config(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    items.pack(side="left", fill="both", expand=True)
    return items


class App:
    def __init__(self, root, workspace=None):
        self.root = root
        self.workspace = workspace or Workspace()
        self.root.title("Scientific Scraper")
        self.root.geometry("1130x815")
        self.root.minsize(875, 570)
        self.root.configure(bg=BG)
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.actions, self.logs = [], []
        self.run_rows = {}
        self.messages = queue.Queue()
        self.busy = False
        self.activity_window = None
        self.current = "Professors"
        self.status = tk.StringVar(value="Ready")
        self.load()
        self.layout()
        self.show("Professors")
        self.root.after(100, self.receive)

    def load(self):
        prof = self.workspace.load_professors()
        _, self.selected, _ = config.flatten_topics(prof.get("topics"))
        self.selected = dict(self.selected)
        self.picked_countries = explicit_countries(prof)
        self.auto_countries = has_automatic_countries(prof)
        self.countries_changed = False
        self.fit = tk.StringVar(value=", ".join(flattened_terms(prof.get("fit_terms"))))
        self.core = tk.BooleanVar(value=prof.get("core_journals_only", True))
        self.key = tk.StringVar(value=prof.get("openalex_api_key") or "")
        settings, _, position = self.workspace.load_positions()
        self.workbooks = self.workspace.latest_workbooks(prof, settings)
        self.field_name = tk.StringVar(value=position.get("name") or "")
        self.position_terms = tk.StringVar(value=", ".join(flattened_terms(position.get("keywords"))))
        self.scope = tk.StringVar(value="Europe" if settings.get("country_scope") == "europe" else "Worldwide")
        self.query = tk.StringVar()
        self.topic_status = tk.StringVar(value="Search by subject, then add the topics that fit.")
        self.results = {}

    def layout(self):
        sidebar = tk.Frame(self.root, bg=NAVY, width=220, padx=18, pady=24)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)
        label(sidebar, "SC", 20, "#C9D8FF", True, NAVY).pack(anchor="w")
        label(sidebar, "Scientific\nScraper", 19, WHITE, True, NAVY).pack(anchor="w", pady=(4, 25))
        label(sidebar, "RESEARCH TOOLS", 9, "#BECBE0", True, NAVY).pack(anchor="w", pady=(0, 8))
        self.nav = {}
        for title in ("Professors", "PhD positions"):
            b = tk.Button(sidebar, text=title, command=lambda title=title: self.show(title),
                          font=(FONT, 11, "bold"), anchor="w", relief="flat", cursor="hand2",
                          padx=12, pady=10, bd=0, activebackground="#3B5075", activeforeground=WHITE)
            b.pack(fill="x", pady=3)
            self.nav[title] = b

        main = tk.Frame(self.root, bg=BG, padx=22, pady=16)
        main.pack(side="left", fill="both", expand=True)
        footer = tk.Frame(main, bg=BG, pady=10)
        footer.pack(side="bottom", fill="x")
        self.action_bar = tk.Frame(footer, bg=BG)
        self.action_bar.pack(fill="x", pady=(0, 7))
        status_bar = tk.Frame(footer, bg=BG)
        status_bar.pack(fill="x")
        self.open_button = button(status_bar, "Open workbook", self.open_workbook, primary=True)
        self.open_button.pack(side="right")
        button(status_bar, "Activity log", self.show_activity).pack(side="right", padx=(6, 10))
        self.progress = ttk.Progressbar(status_bar, length=60, mode="indeterminate")
        self.status_label = label(status_bar, "", size=10, color=MUTED, bg=BG, textvariable=self.status, wraplength=275)
        self.status_label.pack(side="left", fill="x")

        scroll = ttk.Scrollbar(main)
        scroll.pack(side="right", fill="y")
        self.canvas = tk.Canvas(main, highlightthickness=0, bg=BG, yscrollcommand=scroll.set)
        self.canvas.pack(fill="both", expand=True)
        scroll.config(command=self.canvas.yview)
        content = tk.Frame(self.canvas, bg=BG)
        content.bind("<Configure>", lambda _: self.canvas.config(scrollregion=self.canvas.bbox("all")))
        window = self.canvas.create_window(0, 0, window=content, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(window, width=e.width))
        self.root.bind_all("<MouseWheel>", self.scroll, add="+")
        self.pages = {
            "Professors": self.professor_page(content),
            "PhD positions": self.position_page(content),
        }

    def scroll(self, event):
        if event.widget.winfo_toplevel() is self.root and event.widget.winfo_class() != "Listbox":
            self.canvas.yview_scroll(-int(event.delta / 120), "units")

    def page(self, parent, title, subtitle):
        page = tk.Frame(parent, bg=BG, padx=2)
        label(page, title, 26, TEXT, True, BG).pack(anchor="w")
        label(page, subtitle, 11, MUTED, bg=BG, wraplength=625).pack(anchor="w", pady=(4, 12))
        return page

    def action(self, parent, title, command, primary=False):
        b = button(parent, title, command, primary)
        self.actions.append(b)
        return b

    def professor_page(self, parent):
        page = self.page(parent, "Find professors", "Choose research topics and countries. The app builds an Excel list of researchers and their work.")
        search = card(page)
        search.pack(fill="x", pady=(0, 10))
        label(search, "1  Choose research topics", 13, TEXT, True).pack(anchor="w", pady=(0, 5))
        search_row = tk.Frame(search, bg=WHITE)
        search_row.pack(fill="x")
        query = entry(search_row, self.query)
        query.pack(side="left", fill="x", expand=True, padx=(0, 8))
        query.bind("<Return>", lambda _: self.search_topics())
        self.action(search_row, "Find topics", self.search_topics, True).pack(side="right")
        label(search, "", size=10, color=MUTED, textvariable=self.topic_status, wraplength=600).pack(anchor="w", pady=5)
        columns = tk.Frame(search, bg=WHITE)
        columns.pack(fill="x")
        columns.columnconfigure((0, 1), weight=1, uniform="topics")
        left = tk.Frame(columns, bg=WHITE)
        right = tk.Frame(columns, bg=WHITE)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        right.grid(row=0, column=1, sticky="nsew", padx=(5, 0))
        label(left, "Search results", size=10, bold=True).pack(anchor="w")
        label(right, "Selected topics", size=10, bold=True).pack(anchor="w")
        self.found_list = listbox(left, 5)
        self.selected_list = listbox(right, 5)
        self.found_list.bind("<Double-Button-1>", lambda _: self.add_topics())
        btn_row = tk.Frame(search, bg=WHITE)
        btn_row.pack(fill="x", pady=(6, 0))
        button(btn_row, "Add selected topics", self.add_topics).pack(side="left")
        button(btn_row, "Remove selected topics", self.remove_topics).pack(side="right")
        self.refresh_topics()

        prefs = card(page)
        prefs.pack(fill="x", pady=(0, 10))
        label(prefs, "2  Set your search preferences", 13, TEXT, True).pack(anchor="w")
        country_row = tk.Frame(prefs, bg=WHITE)
        country_row.pack(fill="x", pady=(5, 0))
        self.country_summary = label(country_row, "", color=MUTED, size=10, wraplength=450)
        self.country_summary.pack(side="left", fill="x", expand=True, padx=(0, 8))
        button(country_row, "Choose countries", self.choose_countries).pack(side="right")
        self.refresh_countries()
        field(prefs, "Fit keywords (optional)", "Add comma-separated terms to score how closely each researcher's papers match your interests.")
        entry(prefs, self.fit).pack(fill="x")
        advanced = ttk.Checkbutton(prefs, text="Limit to OpenAlex core journals", variable=self.core)
        advanced.pack(anchor="w", pady=(7, 0))
        field(prefs, "OpenAlex key (optional)", "Add a key for larger searches.")
        key_row = tk.Frame(prefs, bg=WHITE)
        key_row.pack(fill="x")
        entry(key_row, self.key, show="•").pack(side="left", fill="x", expand=True, padx=(0, 8))
        button(key_row, "Get a key", lambda: webbrowser.open("https://openalex.org/settings/api")).pack(side="right")
        discovery = card(page)
        discovery.pack(fill="x", pady=(0, 10))
        label(discovery, "Search through universities and research institutions", 13, TEXT, True).pack(anchor="w")
        field(discovery, "Research terms", "Include local translations, separated by commas. Uses the countries chosen above.")
        self.discovery_terms = tk.StringVar()
        entry(discovery, self.discovery_terms).pack(fill="x")
        field(discovery, "Institution name (optional)", "Leave blank to search across the selected countries.")
        self.institution_name = tk.StringVar()
        entry(discovery, self.institution_name).pack(fill="x")
        field(discovery, "Registry pages per country", "Each page contains up to 20 institutions.")
        self.registry_pages = tk.StringVar(value=str((self.workspace.load_professors().get("institution_search") or {}).get("pages_per_country", 1)))
        entry(discovery, self.registry_pages).pack(fill="x")
        field(discovery, "Serper API key (optional)", "Leave blank for clickable Google searches. A key runs up to 12 searches by default.")
        self.serper = tk.StringVar()
        entry(discovery, self.serper, show="•").pack(fill="x")
        self.action(discovery, "Search institutions", self.search_institutions).pack(anchor="w", pady=8)
        self.run_buttons("Professors", (("Save settings", self.save_prof), ("Quick run", lambda: self.start_run("quick")),
                                        ("Find professors", lambda: self.start_run("professors"))))
        return page

    def search_institutions(self):
        from professor_finder.institutions import build
        words = terms(self.discovery_terms.get())
        picked = list(self.picked_countries)
        if not words or not picked:
            messagebox.showinfo("Choose your search", "Choose countries and enter research terms in the institution search.", parent=self.root)
            return
        cfg = config.load(self.workspace.prof_file)
        try:
            pages = int(self.registry_pages.get())
            if pages < 1:
                raise ValueError
        except ValueError:
            messagebox.showinfo("Registry pages", "Enter a whole number of at least one.", parent=self.root)
            return
        cfg.setdefault("institution_search", {})["pages_per_country"] = pages
        name, key = self.institution_name.get().strip(), self.serper.get().strip()

        def complete(path):
            self.workbooks["Professors"] = path
            self.update_open()
            self.status.set("Institution workbook ready")

        self.start("Searching institutions…", lambda: build(cfg, picked, words, name, key, self.log), complete)

    def position_page(self, parent):
        page = self.page(parent, "Find PhD positions", "Enter keywords for your field to find relevant doctoral openings and application deadlines.")
        prefs = card(page)
        prefs.pack(fill="x", pady=(0, 10))
        label(prefs, "Your search profile", 13, TEXT, True).pack(anchor="w")
        field(prefs, "Field name", "Example: Medieval history")
        entry(prefs, self.field_name).pack(fill="x")
        field(prefs, "Research keywords", "Separate terms with commas. Include local-language terms where useful.")
        entry(prefs, self.position_terms).pack(fill="x")
        field(prefs, "Location")
        ttk.Combobox(prefs, textvariable=self.scope, values=("Europe", "Worldwide"),
                     state="readonly", width=23).pack(anchor="w")
        self.run_buttons("PhD positions", (("Save settings", self.save_positions),
                                          ("Build site directory", lambda: self.start_run("registry")),
                                          ("Find PhD positions", lambda: self.start_run("positions"))))
        note = card(page)
        note.pack(fill="x", pady=(13, 0))
        label(note, "What comes back", 13, TEXT, True).pack(anchor="w")
        label(note, "Excel shows matching ads, deadlines when available, and search links for boards such as EURAXESS and Arbeitsagentur.",
              size=11, color=MUTED, wraplength=600).pack(anchor="w", pady=(5, 0))
        return page

    def run_buttons(self, page, actions):
        row = tk.Frame(self.action_bar, bg=BG)
        self.run_rows[page] = row
        for index, (title, command) in enumerate(actions):
            self.action(row, title, command, index == len(actions) - 1).pack(side="left", padx=(0, 8))

    def show(self, name):
        self.current = name
        for page in self.pages.values():
            page.pack_forget()
        self.pages[name].pack(fill="x")
        for row in self.run_rows.values():
            row.pack_forget()
        self.run_rows[name].pack(fill="x")
        for title, b in self.nav.items():
            b.config(bg="#2D4570" if title == name else NAVY, fg=WHITE if title == name else "#C9D8F5")
        self.canvas.yview_moveto(0)
        self.update_open()

    def refresh_topics(self):
        self.selected_list.delete(0, tk.END)
        for tid, name in self.selected.items():
            self.selected_list.insert(tk.END, f"{name}  ·  {tid}" if name else tid)

    def add_topics(self):
        for index in self.found_list.curselection():
            tid = list(self.results)[index]
            self.selected[tid] = self.results[tid]
        self.refresh_topics()

    def remove_topics(self):
        ids = list(self.selected)
        for index in self.selected_list.curselection():
            self.selected.pop(ids[index])
        self.refresh_topics()

    def search_topics(self):
        if self.busy:
            return
        query = self.query.get().strip()
        if not query:
            self.topic_status.set("Enter a subject to look up, such as robotics or medieval history.")
            return
        self.topic_status.set("Searching OpenAlex…")
        key = self.key.get().strip()
        self.start("Looking up topics…", lambda: self.workspace.find_topics(query, key), self.show_topics,
                   lambda: self.topic_status.set("Topic search failed. Check the activity log and try again."))

    def show_topics(self, result):
        self.results = result
        self.found_list.delete(0, tk.END)
        for tid, name in result.items():
            self.found_list.insert(tk.END, f"{name}  ·  {tid}")
        if result:
            self.topic_status.set(f"{len(result)} topics found. Select one or more, then choose Add selected topics.")
        else:
            self.topic_status.set("No topics found. Try a shorter or broader subject.")
        self.status.set("Ready")

    def refresh_countries(self):
        names = ", ".join(countries.name(code) for code in self.picked_countries[:4])
        extra = len(self.picked_countries) - 4
        if extra > 0:
            names += f" + {extra} more"
        if self.auto_countries:
            names += (" + " if names else "") + "worldwide discovery"
        self.country_summary.config(text=names or "Choose at least one country.")

    def choose_countries(self):
        dialog = tk.Toplevel(self.root, bg=WHITE, padx=16, pady=14)
        dialog.title("Choose countries")
        dialog.geometry("460x535")
        dialog.transient(self.root)
        dialog.grab_set()
        label(dialog, "Countries to search", 16, TEXT, True).pack(anchor="w")
        label(dialog, "Click a country to select or clear it.", size=10, color=MUTED).pack(anchor="w", pady=(2, 8))
        codes = sorted(set(countries.COUNTRIES) | set(self.picked_countries), key=countries.name)
        row = tk.Frame(dialog, bg=WHITE)
        row.pack(side="bottom", fill="x", pady=(10, 0))
        items = listbox(dialog, 12)
        items.config(selectmode=tk.MULTIPLE)
        for index, code in enumerate(codes):
            items.insert(tk.END, f"{countries.name(code)} ({code})")
            if code in self.picked_countries:
                items.selection_set(index)

        def use_europe():
            items.selection_clear(0, tk.END)
            for index, code in enumerate(codes):
                if countries.region(code) == "Europe":
                    items.selection_set(index)

        def apply():
            chosen = [codes[index] for index in items.curselection()]
            if not chosen:
                messagebox.showinfo("Choose countries", "Choose at least one country.", parent=dialog)
                return
            if set(chosen) != set(self.picked_countries):
                self.picked_countries = [c for c in self.picked_countries if c in chosen]
                self.picked_countries.extend(c for c in chosen if c not in self.picked_countries)
                self.countries_changed, self.auto_countries = True, False
                self.refresh_countries()
            dialog.destroy()

        button(row, "Select Europe", use_europe).pack(side="left")
        button(row, "Clear", lambda: items.selection_clear(0, tk.END)).pack(side="left", padx=5)
        button(row, "Use selection", apply, True).pack(side="right")
        if self.auto_countries:
            label(dialog, "Changing the selection replaces worldwide discovery with your chosen countries.",
                  color=MUTED, size=10, wraplength=410).pack(side="bottom", anchor="w")

    def save_prof(self):
        try:
            self.workspace.save_professors(self.selected, self.picked_countries, terms(self.fit.get()),
                                           self.key.get().strip(), self.core.get(), change_countries=self.countries_changed)
            self.countries_changed = False
        except (OSError, ValueError) as exc:
            messagebox.showerror("Could not save settings", str(exc), parent=self.root)
            return False
        self.status.set("Professor settings saved")
        return True

    def save_positions(self):
        keywords = terms(self.position_terms.get())
        if not keywords:
            messagebox.showinfo("Add your keywords", "Enter at least one research keyword for the position search.", parent=self.root)
            return False
        try:
            self.workspace.save_positions(self.field_name.get().strip(), keywords,
                                          "europe" if self.scope.get() == "Europe" else "all")
        except (OSError, ValueError) as exc:
            messagebox.showerror("Could not save settings", str(exc), parent=self.root)
            return False
        self.status.set("Position profile saved")
        return True

    def start_run(self, action):
        if action in ("quick", "professors"):
            if not self.selected:
                messagebox.showinfo("Choose topics", "Find and add at least one OpenAlex topic first.", parent=self.root)
                return
            if not self.picked_countries and (action == "quick" or not self.auto_countries):
                messagebox.showinfo("Choose countries", "Select at least one country for this search.", parent=self.root)
                return
            if not self.save_prof():
                return
        if action == "positions" and not self.save_positions():
            return
        if action == "registry" and terms(self.position_terms.get()) and not self.save_positions():
            return
        page = self.current
        self.logs.clear()
        if self.activity_window is not None and self.activity_window.winfo_exists():
            self.activity.config(state="normal")
            self.activity.delete("1.0", tk.END)
            self.activity.config(state="disabled")

        def complete(path):
            self.workbooks[page] = path
            self.update_open()
            self.status.set("Workbook ready" if self.current == page else f"{page} workbook ready")

        self.start("Running search…", lambda: self.workspace.run(action, self.log), complete)

    def start(self, message, work, finished, failed=None):
        self.busy = True
        self.status.set(message)
        self.progress.pack(side="left", before=self.status_label, padx=(0, 10))
        self.progress.start(12)
        for b in self.actions:
            b.config(state="disabled")
        self.finished, self.failed = finished, failed

        def worker():
            try:
                self.messages.put(("done", work()))
            except Exception as exc:
                self.messages.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def log(self, line):
        self.messages.put(("log", line))

    def receive(self):
        while True:
            try:
                kind, value = self.messages.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                self.append_log(value)
                if "Reading " in value:
                    self.status.set(value.split(" ", 1)[-1])
                continue
            self.busy = False
            self.progress.stop()
            self.progress.pack_forget()
            for b in self.actions:
                b.config(state="normal")
            if kind == "done":
                self.finished(value)
            else:
                self.append_log(value)
                self.status.set("Could not finish. See the activity log.")
                if self.failed:
                    self.failed()
        self.root.after(100, self.receive)

    def append_log(self, line):
        self.logs.append(line)
        if self.activity_window is not None and self.activity_window.winfo_exists():
            self.activity.config(state="normal")
            self.activity.insert(tk.END, line + "\n")
            self.activity.see(tk.END)
            self.activity.config(state="disabled")

    def show_activity(self):
        if self.activity_window is not None and self.activity_window.winfo_exists():
            self.activity_window.lift()
            return
        self.activity_window = tk.Toplevel(self.root, bg=WHITE, padx=14, pady=14)
        self.activity_window.title("Activity log")
        self.activity_window.geometry("760x410")
        self.activity = tk.Text(self.activity_window, bg="#F6F8FC", fg=TEXT, wrap="word", font=("Consolas", 10))
        scroll = ttk.Scrollbar(self.activity_window, command=self.activity.yview)
        self.activity.config(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.activity.pack(fill="both", expand=True)
        self.activity.insert("1.0", "\n".join(self.logs) or "Search progress will appear here.")
        self.activity.see(tk.END)
        self.activity.config(state="disabled")

    def update_open(self):
        self.open_button.config(state="normal" if self.current in self.workbooks else "disabled")

    def open_workbook(self):
        try:
            os.startfile(self.workbooks[self.current])
        except OSError:
            messagebox.showerror("Could not open workbook", str(self.workbooks[self.current]), parent=self.root)

    def close(self):
        if self.busy:
            messagebox.showinfo("Search in progress", "Wait for the search to finish before closing the app.", parent=self.root)
        else:
            self.root.destroy()


def main():
    root = tk.Tk()
    try:
        App(root)
    except Exception as exc:
        root.withdraw()
        messagebox.showerror("Scientific Scraper could not start", str(exc), parent=root)
        root.destroy()
        return
    root.mainloop()


if __name__ == "__main__":
    main()
