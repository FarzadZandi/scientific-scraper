"""Start Scientific Scraper's desktop app."""
from __future__ import annotations

import os
import queue
import re
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import yaml

from . import field
from .workspace import (Workspace, config, coverage_text, daily_allowance, estimate_text, explicit_countries,
                        flattened_terms, has_automatic_countries, own_keywords, percent, results_summary, results_text,
                        terms, translation_record, usage_text, worklist_text)
from professor_finder import countries


BG, WHITE, NAVY = "#EDF2F8", "#FFFFFF", "#172744"
TEXT, MUTED, BORDER = "#18263D", "#51637B", "#D8E3EF"
BLUE, BLUE_DARK, PALE = "#3659CF", "#2847B4", "#E8EFFF"
OFF = "#8A97AB"
FONT = "Segoe UI"
WRAP = 760
KEY_URL = "https://openalex.org/settings/api"
JOURNAL_LABELS = {"auto": "Automatic", "core": "Core journals only", "all": "All journals"}
ALLOWANCE_LABELS = {"one_day": "Finish in one day", "full": "Full search (may continue tomorrow)"}
KEY_HELP = ("The OpenAlex key is free and needs no payment card. The dollar figures in the activity log count a free "
            "daily allowance ($1 a day with the key), not a charge.")
CATEGORY_LABELS = {"university": "Universities", "research institute": "Research institutes", "hospital": "Hospitals"}
WEB_PROGRESS_RX = re.compile(r"\[(\d+)/(\d+)\] ([A-Z]{2}) (.+?):")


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


def field_title(parent, title, hint=None):
    label(parent, title, bold=True).pack(anchor="w", pady=(10, 2))
    if hint:
        label(parent, hint, color=MUTED, size=10, wraplength=WRAP).pack(anchor="w", pady=(0, 5))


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


def table(parent, columns, height, show="headings", selectmode="browse"):
    """A Treeview with a scrollbar: columns are (name, title, width)."""
    frame = tk.Frame(parent, bg=WHITE)
    view = ttk.Treeview(frame, columns=[c[0] for c in columns], show=show, height=height, selectmode=selectmode)
    for name, title, width in columns:
        view.heading(name, text=title, anchor="w")
        view.column(name, width=width, minwidth=50, stretch=True, anchor="w")
    scroll = ttk.Scrollbar(frame, command=view.yview)
    view.config(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    view.pack(side="left", fill="both", expand=True)
    return frame, view


def progress_text(line, has_key):
    """A short status for a log line of a run, or ''."""
    body = line[9:] if re.match(r"\d\d:\d\d:\d\d ", line or "") else (line or "")
    estimate = estimate_text(body, has_key)
    if estimate:
        return estimate
    match = re.match(r"\[(\d+)/(\d+)\] ([^:]+):", body)
    if match:
        return f"Searching {match.group(3)} ({match.group(1)} of {match.group(2)} countries)…"
    match = WEB_PROGRESS_RX.search(body)
    if match and body.startswith(" "):
        return f"Reading institution websites: {match.group(1)} of {match.group(2)} ({match.group(4)[:50]})…"
    if body.startswith(("Counting field works", "Coverage: ", "Website results merged", "=== Step")):
        return body.strip(" =")
    if body.startswith("Stopped:"):
        return "Stopped early: run the search again (tomorrow, if the allowance is used up) to continue."
    if "Reading " in body:
        return body.strip()
    return ""


class Collapsible:
    def __init__(self, parent, title, opened=False):
        self.title = title
        self.frame = card(parent)
        self.header = tk.Button(self.frame, command=self.flip, font=(FONT, 13, "bold"), bg=WHITE, fg=TEXT, bd=0,
                                relief="flat", anchor="w", cursor="hand2", activebackground=WHITE,
                                activeforeground=BLUE_DARK, highlightthickness=0)
        self.header.pack(fill="x")
        self.body = tk.Frame(self.frame, bg=WHITE)
        self.opened = not opened
        self.flip()

    def flip(self):
        self.opened = not self.opened
        self.header.config(text=("▾  " if self.opened else "▸  ") + self.title)
        if self.opened:
            self.body.pack(fill="x", pady=(6, 0))
        else:
            self.body.pack_forget()


class App:
    def __init__(self, root, workspace=None):
        self.root = root
        self.workspace = workspace or Workspace()
        self.root.title("Scientific Scraper")
        self.root.geometry("1130x815")
        self.root.minsize(875, 570)
        self.root.configure(bg=BG)
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        style = ttk.Style(self.root)
        style.configure("Treeview", font=(FONT, 10), rowheight=24)
        style.configure("Treeview.Heading", font=(FONT, 10, "bold"))
        style.configure("White.TRadiobutton", background=WHITE, font=(FONT, 10))
        style.configure("White.TCheckbutton", background=WHITE, font=(FONT, 10))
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
        self.root.after(400, self.load_results)

    # ------------------------------------------------------------------ state
    def load(self):
        prof = self.workspace.load_professors()
        view = self.workspace.professor_view(prof)
        self.topics = field.saved_topics(prof)
        self.translations = field.translations_from_config(prof)
        self.pending = None
        self.topics_dirty = self.translations_dirty = False
        self.field_details = view["field_workbook"]
        self.field_keywords = tk.StringVar(value=", ".join(view["field_keywords"]))
        self.field_status = tk.StringVar(value=self.saved_field_text(view))
        self.journal_note = tk.StringVar(value="")
        self.picked_countries = explicit_countries(prof)
        self.auto_countries = has_automatic_countries(prof)
        self.countries_changed = False
        self.fit = tk.StringVar(value=", ".join(flattened_terms(prof.get("fit_terms"))))
        self.journals = tk.StringVar(value=JOURNAL_LABELS[view["journals"]])
        self.loaded_people = view["people"]
        self.people = tk.StringVar(value=str(view["people"]))
        self.people_note = tk.StringVar(value=self.people_text(view["varied"]))
        self.allowance_supported = self.workspace.allowance_supported()
        self.allowance = tk.StringVar(value=view["allowance_mode"])
        self.key = tk.StringVar(value=prof.get("openalex_api_key") or "")
        self.usage = self.workspace.last_run_usage()
        self.usage_var = tk.StringVar(value=usage_text(self.usage))
        self.results = None
        self.results_var = tk.StringVar(value="")
        self.trans_title = tk.StringVar(value="")
        self.trans_edit = tk.StringVar(value="")
        settings, _, position = self.workspace.load_positions()
        self.workbooks = self.workspace.latest_workbooks(prof, settings)
        self.field_name = tk.StringVar(value=position.get("name") or "")
        self.position_terms = tk.StringVar(value=", ".join(own_keywords(position)))
        self.use_translations = tk.BooleanVar(value=translation_record(position).get("use", True) is not False)
        self.position_translations = tk.StringVar(value="")
        self.scope = tk.StringVar(value="Europe" if settings.get("country_scope") == "europe" else "Worldwide")
        self.query = tk.StringVar()
        self.topic_status = tk.StringVar(value="Search OpenAlex topics by name, then add the ones that fit.")
        self.found = {}
        self.discovery_terms = tk.StringVar()
        self.local_terms = tk.BooleanVar(value=True)
        chosen = self.workspace.search_categories()
        self.category_vars = {c: tk.BooleanVar(value=c in chosen) for c in CATEGORY_LABELS}
        self.coverage_var = tk.StringVar(value="")
        self.worklist_var = tk.StringVar(value="Your worklist appears here after Find professors (20 institutions per "
                                                 "country at a time).")
        self.saved_supported = self.workspace.saved_pages_supported()
        self.auto_terms = ""
        self.prefill_positions(view["field_keywords"])

    def prefill_positions(self, keywords):
        """A PhD search without keywords starts from the field keywords (saved only when the user saves it)."""
        if keywords and not terms(self.position_terms.get()):
            self.position_terms.set(", ".join(keywords))
            if not self.field_name.get().strip():
                self.field_name.set(", ".join(keywords[:3]))

    def saved_field_text(self, view):
        used = sum(1 for t in self.topics if t.use)
        if view["field_keywords"]:
            return (f"Your saved field: {', '.join(view['field_keywords'])} ({used} topics). Change the keywords and "
                    "choose Build my field to rebuild it.")
        if used:
            return (f"{used} topics chosen by hand are used. Type your keywords and choose Build my field to find "
                    "the topics of your field.")
        return ("Type your keywords and choose Build my field. It takes about a minute and uses about 2% of a day's "
                "free allowance with a free key.")

    @staticmethod
    def people_text(varied):
        if not varied:
            return ""
        return ("Your settings use different numbers per country group (" + ", ".join(f"{n} {c}" for n, c in varied)
                + "). A new number here applies to all of them.")

    def journal_value(self):
        return next((k for k, v in JOURNAL_LABELS.items() if v == self.journals.get()), "auto")

    def has_key(self):
        return bool(self.key.get().strip())

    # ------------------------------------------------------------------ layout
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
        self.status_label = label(status_bar, "", size=10, color=MUTED, bg=BG, textvariable=self.status, wraplength=420)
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
        widget = event.widget
        if not hasattr(widget, "winfo_toplevel") or widget.winfo_toplevel() is not self.root:
            return
        if widget.winfo_class() not in ("Listbox", "Treeview", "Text"):
            self.canvas.yview_scroll(-int(event.delta / 120), "units")

    def page(self, parent, title, subtitle):
        page = tk.Frame(parent, bg=BG, padx=2)
        label(page, title, 26, TEXT, True, BG).pack(anchor="w")
        label(page, subtitle, 11, MUTED, bg=BG, wraplength=700).pack(anchor="w", pady=(4, 12))
        return page

    def action(self, parent, title, command, primary=False):
        b = button(parent, title, command, primary)
        self.actions.append(b)
        return b

    def slot(self, page):
        frame = tk.Frame(page, bg=BG)
        frame.pack(fill="x")
        return frame

    # ------------------------------------------------------------------ professors page
    def professor_page(self, parent):
        page = self.page(parent, "Find professors", "Describe your field in a few keywords and choose countries. The "
                         "app finds the research topics of your field and lists researchers, best potential "
                         "supervisors first.")
        self.field_card(page)
        self.translation_card(self.slot(page))
        self.settings_card(page)
        self.results_card(self.slot(page))
        self.complete_card(page)
        self.advanced_card(page)
        self.institution_card(page)
        self.run_buttons("Professors", (("Save settings", self.save_prof), ("Quick run", lambda: self.start_run("quick")),
                                        ("Find professors", lambda: self.start_run("professors")),
                                        ("Do everything", self.do_everything)))
        self.refresh_topics()
        self.refresh_translations()
        return page

    def field_card(self, page):
        box = card(page)
        box.pack(fill="x", pady=(0, 10))
        label(box, "1  Describe your field", 13, TEXT, True).pack(anchor="w")
        label(box, "Type a few keywords, separated by commas. Phrases of two or three words work best, for example: "
                   "family business, innovation management, medieval history.", size=10, color=MUTED,
              wraplength=WRAP).pack(anchor="w", pady=(2, 6))
        row = tk.Frame(box, bg=WHITE)
        row.pack(fill="x")
        words = entry(row, self.field_keywords)
        words.pack(side="left", fill="x", expand=True, padx=(0, 8))
        words.bind("<Return>", lambda _: self.build_field())
        self.action(row, "Build my field", self.build_field, True).pack(side="right")
        label(box, "", size=10, color=MUTED, textvariable=self.field_status, wraplength=WRAP).pack(anchor="w", pady=(6, 6))
        frame, self.topic_tree = table(box, [("weight", "Weight", 64), ("why", "Why it is in your field", 380)], 12,
                                       show="tree headings")
        self.topic_tree.heading("#0", text="Topic (click to use it or leave it out)", anchor="w")
        self.topic_tree.column("#0", width=340, minwidth=200, stretch=True)
        self.topic_tree.column("weight", anchor="center", stretch=False)
        self.topic_tree.tag_configure("section", font=(FONT, 10, "bold"))
        self.topic_tree.tag_configure("off", foreground=OFF)
        self.topic_tree.bind("<Button-1>", self.topic_click)
        self.topic_tree.bind("<space>", self.topic_key)
        frame.pack(fill="x")
        label(box, "☑ = used in the search. Topics are grouped by OpenAlex subfield: click a group to leave out all its "
                   "topics (for example pharmacy practice when you look for pharmaceutical scientists). Weights run from 1 (the centre of your "
                   "field) to 0.5: every topic finds people, but topics with low weights count less in the Supervisor score.",
              size=9, color=MUTED, wraplength=WRAP).pack(anchor="w", pady=(4, 0))
        label(box, "", size=10, textvariable=self.journal_note, wraplength=WRAP).pack(anchor="w", pady=(2, 0))
        row = tk.Frame(box, bg=WHITE)
        row.pack(fill="x", pady=(8, 0))
        self.action(row, "Save my field", self.save_field).pack(side="left")
        self.details_button = button(row, "Open field details (Excel)", self.open_field_details)
        self.details_button.pack(side="left", padx=8)

    def translation_card(self, slot):
        self.trans_box = box = card(slot)
        label(box, "", 13, TEXT, True, textvariable=self.trans_title).pack(anchor="w")
        label(box, "Wikidata suggests these translations of your keywords. Each one is marked \"check\" until you look at "
                   "it: edit or remove the wrong ones, or select rows and choose Looks right. They are used for the "
                   "institution search and the PhD position search.", size=10, color=MUTED,
              wraplength=WRAP).pack(anchor="w", pady=(2, 6))
        frame, self.trans_tree = table(box, [("keyword", "Keyword", 160), ("language", "Language", 110),
                                             ("translation", "Translation (comma-separated)", 330),
                                             ("status", "Status", 90)], 8, selectmode="extended")
        frame.pack(fill="x")
        self.trans_tree.bind("<<TreeviewSelect>>", self.translation_selected)
        row = tk.Frame(box, bg=WHITE)
        row.pack(fill="x", pady=(6, 0))
        edit = entry(row, self.trans_edit)
        edit.pack(side="left", fill="x", expand=True, padx=(0, 8))
        edit.bind("<Return>", lambda _: self.edit_translation())
        button(row, "Save change", self.edit_translation).pack(side="left")
        button(row, "Looks right", self.approve_translations).pack(side="left", padx=(6, 0))
        button(row, "Remove", self.remove_translations).pack(side="left", padx=(6, 0))

    def settings_card(self, page):
        prefs = card(page)
        prefs.pack(fill="x", pady=(0, 10))
        label(prefs, "2  Countries and settings", 13, TEXT, True).pack(anchor="w")
        country_row = tk.Frame(prefs, bg=WHITE)
        country_row.pack(fill="x", pady=(5, 0))
        self.country_summary = label(country_row, "", color=MUTED, size=10, wraplength=520)
        self.country_summary.pack(side="left", fill="x", expand=True, padx=(0, 8))
        button(country_row, "Choose countries", self.choose_countries).pack(side="right")
        self.refresh_countries()
        field_title(prefs, "People per country on the main list",
                    "The best-scored people in each country go on the sheet \"Professors\"; the next ones go on the "
                    "sheet \"More candidates\". 0 = no limit.")
        row = tk.Frame(prefs, bg=WHITE)
        row.pack(fill="x")
        ttk.Spinbox(row, from_=0, to=5000, increment=50, textvariable=self.people, width=8,
                    font=(FONT, 11)).pack(side="left")
        label(row, "", size=10, color=MUTED, textvariable=self.people_note, wraplength=560).pack(side="left", padx=(10, 0))
        field_title(prefs, "Journals", "Automatic decides per country: core journals where most of the field's papers "
                                       "are in them, all journals where they are not (history and similar fields).")
        ttk.Combobox(prefs, textvariable=self.journals, values=list(JOURNAL_LABELS.values()), state="readonly",
                     width=26).pack(anchor="w")
        if self.allowance_supported:
            field_title(prefs, "Search length",
                        "Finish in one day leaves out what matters least (people with a single paper in the field, topics "
                        "at the edge of it, and the papers of people beyond the main list), so a search of all of Europe "
                        "fits one day's free allowance. A full search reads everything; when the allowance runs out it "
                        "stops, and it continues when you start it again the next day.")
            for value, text in ALLOWANCE_LABELS.items():
                ttk.Radiobutton(prefs, text=text, value=value, variable=self.allowance,
                                style="White.TRadiobutton").pack(anchor="w")
        # HOOK: without allowance_mode in the professor finder (Chat 05) the "Search length" choice is not shown.
        field_title(prefs, "OpenAlex key (free)", KEY_HELP)
        key_row = tk.Frame(prefs, bg=WHITE)
        key_row.pack(fill="x")
        entry(key_row, self.key, show="•").pack(side="left", fill="x", expand=True, padx=(0, 8))
        button(key_row, "Get a free key", lambda: webbrowser.open(KEY_URL)).pack(side="right")
        label(prefs, "", size=10, color=MUTED, textvariable=self.usage_var, wraplength=WRAP).pack(anchor="w", pady=(6, 0))

    def results_card(self, slot):
        self.results_box = box = card(slot)
        label(box, "Results", 13, TEXT, True).pack(anchor="w")
        label(box, "", size=10, color=MUTED, textvariable=self.results_var, wraplength=WRAP).pack(anchor="w", pady=(2, 6))
        frame, self.results_tree = table(box, [("country", "Country", 240), ("main", "Main list", 110),
                                               ("more", "More candidates", 130)], 7)
        for name in ("main", "more"):
            self.results_tree.column(name, anchor="e")
        frame.pack(fill="x")
        button(box, "Open workbook", self.open_results).pack(anchor="w", pady=(8, 0))

    def complete_card(self, page):
        box = card(page)
        box.pack(fill="x", pady=(0, 10))
        label(box, "3  Complete the list", 13, TEXT, True).pack(anchor="w")
        label(box, "OpenAlex misses some people: new hires, and PIs at institutes and hospitals who publish little in "
                   "your topics. This step checks every university (target: 2 confirmed professors) and every research "
                   "institute or hospital (target: 1 PI) that is active in your field, reads the websites of those "
                   "below target, and gives you a worklist for the rest, 20 per country at a time, the most active "
                   "first. It never uses a search engine.",
              size=10, color=MUTED, wraplength=WRAP).pack(anchor="w", pady=(2, 6))
        row = tk.Frame(box, bg=WHITE)
        row.pack(fill="x")
        label(row, "Search on websites:", size=10).pack(side="left", padx=(0, 10))
        for category, text in CATEGORY_LABELS.items():
            ttk.Checkbutton(row, text=text, variable=self.category_vars[category],
                            style="White.TCheckbutton").pack(side="left", padx=(0, 14))
        first = tk.Frame(box, bg=WHITE)
        first.pack(fill="x", pady=(8, 0))
        self.action(first, "Build institution list", self.build_institutions).pack(side="left")
        self.action(first, "Search institution websites", self.search_websites).pack(side="left", padx=(8, 0))
        second = tk.Frame(box, bg=WHITE)
        second.pack(fill="x", pady=(6, 0))
        button(second, "Open my worklist", self.open_worklist).pack(side="left")
        self.action(second, "Read the pages I pasted", self.read_worklist).pack(side="left", padx=(8, 0))
        if self.saved_supported:
            self.action(second, "Read pages I saved", self.read_saved).pack(side="left", padx=(8, 0))
        label(box, "", size=10, textvariable=self.coverage_var, wraplength=WRAP).pack(anchor="w", pady=(8, 0))
        label(box, "", size=10, textvariable=self.worklist_var, wraplength=WRAP).pack(anchor="w", pady=(4, 2))
        frame, self.worklist_tree = table(box, [("country", "Country", 100), ("institution", "Institution", 310),
                                                ("category", "Category", 150), ("works", "Core works", 100),
                                                ("found", "Found / target", 125), ("pasted", "Pasted", 80)], 6)
        for name in ("works", "found"):
            self.worklist_tree.column(name, anchor="e")
        frame.pack(fill="x")
        third = tk.Frame(box, bg=WHITE)
        third.pack(fill="x", pady=(6, 0))
        button(third, "Next 20", lambda: self.page_worklist(1)).pack(side="left")
        button(third, "Back to the first 20", lambda: self.page_worklist(0)).pack(side="left", padx=(8, 0))
        label(box, "Your worklist lists the institutions still below target, each with search links to open in your own "
                   "browser. Paste the address of the right people page in the yellow column"
                   + (" (or save the page with Ctrl+S)" if self.saved_supported else "")
                   + ", save the file, then choose Read the pages I pasted. When you are done with these 20 (or cannot "
                   "find them), Next 20 shows the next ones; what you typed stays. Do everything runs, in this order: "
                   "Build my "
                   "field, Find professors, Build institution list, Search institution websites, then opens your "
                   "worklist. Each step can be run again on its own; a step that stops at the daily allowance keeps "
                   "what it found.", size=9, color=MUTED, wraplength=WRAP).pack(anchor="w", pady=(4, 0))

    def advanced_card(self, page):
        section = Collapsible(page, "Advanced: choose topics by hand")
        section.frame.pack(fill="x", pady=(0, 10))
        body = section.body
        label(body, "Search OpenAlex topics by name and add them to your field. Topics added by hand count fully.",
              size=10, color=MUTED, wraplength=WRAP).pack(anchor="w")
        row = tk.Frame(body, bg=WHITE)
        row.pack(fill="x", pady=(6, 0))
        query = entry(row, self.query)
        query.pack(side="left", fill="x", expand=True, padx=(0, 8))
        query.bind("<Return>", lambda _: self.search_topics())
        self.action(row, "Find topics", self.search_topics).pack(side="right")
        label(body, "", size=10, color=MUTED, textvariable=self.topic_status, wraplength=WRAP).pack(anchor="w", pady=5)
        self.found_list = listbox(body, 6)
        self.found_list.bind("<Double-Button-1>", lambda _: self.add_topics())
        button(body, "Add selected topics", self.add_topics).pack(anchor="w", pady=(6, 0))
        field_title(body, "Fit keywords (optional)", "Comma-separated terms that score how closely each researcher's "
                                                     "papers match your interests. Building a field fills them in.")
        entry(body, self.fit).pack(fill="x")

    def institution_card(self, page):
        discovery = card(page)
        discovery.pack(fill="x", pady=(0, 10))
        label(discovery, "Search through universities and research institutions", 13, TEXT, True).pack(anchor="w")
        field_title(discovery, "Research terms", "Subject phrases separated by commas; your field keywords to start "
                                                 "with. Edit them freely.")
        row = tk.Frame(discovery, bg=WHITE)
        row.pack(fill="x")
        entry(row, self.discovery_terms).pack(side="left", fill="x", expand=True, padx=(0, 8))
        button(row, "Fill from my field", lambda: self.refresh_institution_terms(force=True)).pack(side="right")
        ttk.Checkbutton(discovery, text="Also search each country in its own languages (the reviewed translations of "
                                        "your field keywords)", variable=self.local_terms,
                        style="White.TCheckbutton").pack(anchor="w", pady=(6, 0))
        field_title(discovery, "Institution name (optional)", "Leave blank to search across the selected countries.")
        self.institution_name = tk.StringVar()
        entry(discovery, self.institution_name).pack(fill="x")
        field_title(discovery, "Registry pages per country", "Each page contains up to 20 institutions.")
        self.registry_pages = tk.StringVar(value=str((self.workspace.load_professors().get("institution_search") or {})
                                                     .get("pages_per_country", 1)))
        entry(discovery, self.registry_pages).pack(fill="x")
        self.action(discovery, "Search institutions", self.search_institutions).pack(anchor="w", pady=8)
        optional = Collapsible(discovery, "Advanced, optional")
        optional.frame.pack(fill="x", pady=(0, 4))
        label(optional.body, "The tool never needs a paid key: without one, each institution gets clickable Google "
                             "searches that you open yourself.", size=10, color=MUTED, wraplength=WRAP - 60).pack(anchor="w")
        field_title(optional.body, "Serper API key", "Serper is a paid search service with free trial credits. With a "
                                                     "key, up to 12 searches run automatically.")
        self.serper = tk.StringVar()
        entry(optional.body, self.serper, show="•").pack(fill="x")

    # ------------------------------------------------------------------ topics
    def section_text(self, section):
        title = field.SECTIONS[section][0]
        used, total = field.counts(self.topics).get(section, (0, 0))
        return f"{title} ({used} of {total} used)"

    def topic_values(self, t):
        return (f"{t.weight:.2f}" if t.weight is not None else "", t.why)

    def refresh_topics(self):
        tree = self.topic_tree
        opened = {item: tree.item(item, "open") for item in tree.get_children("")}
        top = tree.yview()[0]
        tree.delete(*tree.get_children(""))
        for section in field.SECTION_ORDER:
            members = [t for t in self.topics if t.section == section]
            if not members:
                continue
            sid = "section:" + section
            tree.insert("", "end", iid=sid, text=self.section_text(section), values=("", field.SECTIONS[section][1]),
                        open=opened.get(sid, True), tags=("section",))
            groups = field.themes(self.topics, section)
            for theme in groups:
                parent = sid
                if theme and (len(groups) > 1 or len(members) > 3):
                    parent = self.theme_iid(section, theme)
                    tree.insert(sid, "end", iid=parent, text=self.theme_text(section, theme), values=("", ""),
                                open=opened.get(parent, True), tags=("section",))
                for t in members:
                    if t.theme == theme:
                        tree.insert(parent, "end", iid="topic:" + t.id, text=f"{'☑' if t.use else '☐'}  {t.name or t.id}",
                                    values=self.topic_values(t), tags=() if t.use else ("off",))
        if not self.topics:
            tree.insert("", "end", iid="empty", text="No topics yet: build your field above.", tags=("off",))
        rows = len(tree.get_children("")) + sum(len(tree.get_children(item)) for item in tree.get_children(""))
        tree.configure(height=max(4, min(14, rows)))
        tree.yview_moveto(top)
        self.details_button.config(state="normal" if self.field_details else "disabled")

    @staticmethod
    def theme_iid(section, theme):
        return f"theme:{section}|{theme}"

    def theme_text(self, section, theme):
        members = [t for t in self.topics if t.section == section and t.theme == theme]
        return f"{theme} ({sum(t.use for t in members)} of {len(members)} used)"

    def update_topic(self, t):
        item = "topic:" + t.id
        if self.topic_tree.exists(item):
            self.topic_tree.item(item, text=f"{'☑' if t.use else '☐'}  {t.name or t.id}", tags=() if t.use else ("off",))
        tid = self.theme_iid(t.section, t.theme)
        if t.theme and self.topic_tree.exists(tid):
            self.topic_tree.item(tid, text=self.theme_text(t.section, t.theme))
        sid = "section:" + t.section
        if self.topic_tree.exists(sid):
            self.topic_tree.item(sid, text=self.section_text(t.section))

    def toggle_item(self, item):
        if item.startswith("section:"):
            section = item.split(":", 1)[1]
            field.toggle_section(self.topics, section)
            for t in self.topics:
                if t.section == section:
                    self.update_topic(t)
        elif item.startswith("theme:"):
            section, theme = item.split(":", 1)[1].split("|", 1)
            field.toggle_theme(self.topics, section, theme)
            for t in self.topics:
                if t.section == section and t.theme == theme:
                    self.update_topic(t)
        elif item.startswith("topic:"):
            tid = item.split(":", 1)[1]
            field.toggle(self.topics, tid)
            for t in self.topics:
                if t.id == tid:
                    self.update_topic(t)
        else:
            return
        self.topics_dirty = True

    def topic_click(self, event):
        if self.busy:
            return "break"
        if "indicator" in str(self.topic_tree.identify_element(event.x, event.y)):
            return None                      # the arrow opens or closes the group
        item = self.topic_tree.identify_row(event.y)
        if item:
            self.toggle_item(item)
        return None

    def topic_key(self, _event):
        if not self.busy:
            for item in self.topic_tree.selection():
                self.toggle_item(item)
        return "break"

    # ------------------------------------------------------------------ field
    def masked_log(self, key):
        return (lambda line: self.log(str(line).replace(key, "[key hidden]"))) if key else self.log

    def build_field(self):
        if self.busy:
            return
        words = terms(self.field_keywords.get())
        if not words:
            self.field_status.set("Type at least one keyword, then choose Build my field.")
            return
        key = self.key.get().strip()
        self.field_status.set("Building your field from OpenAlex and Wikidata. This takes about a minute…")
        self.start("Building your field…", lambda: self.workspace.build_field(words, key, self.masked_log(key)),
                   self.field_built,
                   lambda: self.field_status.set("Could not build the field. See the activity log, then try again."))

    def field_built(self, res):
        if res.get("workbook_path"):
            self.field_details = Path(res["workbook_path"])
        cost = res.get("cost") or {}
        spent = max(float(cost.get("openalex_usd") or 0), float(cost.get("openalex_usd_estimated") or 0))
        used = f" It used {percent(spent / daily_allowance(res.get('had_key')))} of a day's free allowance."
        summary = field.build_summary(res)
        if res.get("stopped") or not res.get("core"):
            self.field_status.set(summary + used)
            self.status.set("The field was not built")
            self.refresh_topics()
            return
        self.pending = res
        self.field_keywords.set(", ".join(res.get("keywords") or []))
        self.topics = field.topics_from_result(res, self.topics)
        self.translations = field.translations_from_result(res)
        self.topics_dirty, self.translations_dirty = True, False
        choice, advice = field.journals_advice(res)
        if choice and self.journal_value() not in ("auto", choice):
            self.journals.set(JOURNAL_LABELS[choice])
            advice += f" The Journals setting below is now {JOURNAL_LABELS[choice]}."
        self.journal_note.set(advice)
        self.field_status.set(summary + used + " Not saved yet.")
        self.refresh_topics()
        self.refresh_translations()
        self.status.set("Your field is ready: check the topics, then choose Save my field")

    def save_field(self):
        if self.busy:
            return False
        if self.pending is None and not self.topics_dirty and not self.translations_dirty:
            self.field_status.set("Nothing new to save. Build a field from keywords, or change topics or translations first.")
            return True
        return self.save_prof()

    def open_field_details(self):
        if self.field_details:
            self.open_path(self.field_details)

    # ------------------------------------------------------------------ translations
    def refresh_translations(self):
        tree = self.trans_tree
        tree.delete(*tree.get_children(""))
        for i, row in enumerate(self.translations):
            tree.insert("", "end", iid=f"tr:{i}", values=(row.keyword, field.language_name(row.lang),
                                                          ", ".join(row.terms), field.STATUS_TEXT.get(row.status, row.status)))
        check = field.to_check(self.translations)
        self.trans_title.set(f"Translations of your keywords ({len(self.translations)} rows, {check} to check)")
        if self.translations:
            self.trans_box.pack(fill="x", pady=(0, 10))
        else:
            self.trans_box.pack_forget()
        self.refresh_position_translations()
        self.refresh_institution_terms()

    def selected_translations(self):
        return [int(item.split(":", 1)[1]) for item in self.trans_tree.selection() if item.startswith("tr:")]

    def translation_selected(self, _event=None):
        rows = self.selected_translations()
        if rows:
            self.trans_edit.set(", ".join(self.translations[rows[0]].terms))

    def edit_translation(self):
        rows = self.selected_translations()
        if not rows:
            return
        index = rows[0]
        names = field.parse_terms(self.trans_edit.get())
        if not names:
            del self.translations[index]
        elif names != self.translations[index].terms:
            self.translations[index].terms = names
            self.translations[index].status = "edited"
        else:
            self.translations[index].status = "checked" if self.translations[index].status == "check" else \
                self.translations[index].status
        self.translations_dirty = True
        self.refresh_translations()
        if index < len(self.translations):
            self.trans_tree.selection_set(f"tr:{index}")

    def approve_translations(self):
        for index in self.selected_translations():
            if self.translations[index].status == "check":
                self.translations[index].status = "checked"
        self.translations_dirty = True
        chosen = self.trans_tree.selection()
        self.refresh_translations()
        self.trans_tree.selection_set([item for item in chosen if self.trans_tree.exists(item)])

    def remove_translations(self):
        for index in sorted(self.selected_translations(), reverse=True):
            del self.translations[index]
        self.translations_dirty = True
        self.trans_edit.set("")
        self.refresh_translations()

    def refresh_position_translations(self):
        count = sum(len(r.terms) for r in self.translations)
        languages = len({r.lang for r in self.translations})
        if count:
            self.position_translations.set(f"Your field has {count} translated terms in {languages} languages "
                                           "(reviewed on the Professors page).")
        else:
            self.position_translations.set("Build your field on the Professors page to add translations of your keywords.")

    def refresh_institution_terms(self, force=False):
        current = self.discovery_terms.get().strip()
        if not force and current and current != self.auto_terms:
            return
        if self.pending:
            words = list(self.pending.get("keywords") or [])
        else:
            words = self.workspace.professor_view(self.workspace.load_professors())["field_keywords"]
        self.auto_terms = ", ".join(words)
        self.discovery_terms.set(self.auto_terms)

    # ------------------------------------------------------------------ results
    def load_results(self):
        path = self.workbooks.get("Professors")
        if not path or not str(path).endswith(".xlsx") or not Path(path).name.startswith("Professors_"):
            return

        def work():
            self.messages.put(("summary", results_summary(path)))
            self.messages.put(("worklist", self.safe_worklist()))

        threading.Thread(target=work, daemon=True).start()

    def show_results(self, summary):
        self.results = summary
        tree = self.results_tree
        tree.delete(*tree.get_children(""))
        cover = (summary or {}).get("coverage")
        self.coverage_var.set(f"{coverage_text(cover)} ({summary['workbook']})" if cover else "")
        if not summary:
            self.results_box.pack_forget()
            return
        self.results_var.set(results_text(summary))
        for name, main, more in summary["countries"]:
            tree.insert("", "end", values=(name, f"{main:,}", f"{more:,}"))
        tree.configure(height=max(3, min(12, len(summary["countries"]))))
        self.results_box.pack(fill="x", pady=(0, 10))

    def open_results(self):
        if self.results:
            self.open_path(Path(self.results["path"]))

    def professors_done(self, result):
        path = result["path"]
        self.workbooks["Professors"] = path
        self.update_open()
        self.show_results(result.get("summary"))
        self.usage = result.get("usage")
        self.usage_var.set(usage_text(self.usage))
        summary = results_text(result.get("summary"))
        self.status.set("Workbook ready" + (f": {summary}" if summary else ""))
        self.open_path(path)

    # ------------------------------------------------------------------ navigation and pages
    def position_page(self, parent):
        page = self.page(parent, "Find PhD positions", "Enter keywords for your field to find relevant doctoral openings and application deadlines.")
        prefs = card(page)
        prefs.pack(fill="x", pady=(0, 10))
        label(prefs, "Your search profile", 13, TEXT, True).pack(anchor="w")
        field_title(prefs, "Field name", "Example: Medieval history")
        entry(prefs, self.field_name).pack(fill="x")
        field_title(prefs, "Research keywords", "Separate terms with commas. Include local-language terms where useful.")
        entry(prefs, self.position_terms).pack(fill="x")
        label(prefs, "", size=10, color=MUTED, textvariable=self.position_translations,
              wraplength=WRAP).pack(anchor="w", pady=(6, 0))
        ttk.Checkbutton(prefs, text="Also match the translations of my field keywords", variable=self.use_translations,
                        style="White.TCheckbutton").pack(anchor="w", pady=(2, 0))
        field_title(prefs, "Location")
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

    # ------------------------------------------------------------------ manual topics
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
        self.found = result
        self.found_list.delete(0, tk.END)
        for tid, name in result.items():
            self.found_list.insert(tk.END, f"{name}  ·  {tid}")
        if result:
            self.topic_status.set(f"{len(result)} topics found. Select one or more, then choose Add selected topics.")
        else:
            self.topic_status.set("No topics found. Try a shorter or broader subject.")
        self.status.set("Ready")

    def add_topics(self):
        ids = list(self.found)
        chosen = {ids[index]: self.found[ids[index]] for index in self.found_list.curselection()}
        if not chosen:
            return
        tiered = self.pending is not None or any(t.tier for t in self.topics)
        added = field.add_manual(self.topics, chosen, tiered)
        self.topics_dirty = self.topics_dirty or bool(added)
        self.refresh_topics()
        self.topic_status.set(f"{added} topic(s) added under Your topics." if added else "Those topics are already used.")

    # ------------------------------------------------------------------ countries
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
                self.refresh_institution_terms()
            dialog.destroy()

        button(row, "Select Europe", use_europe).pack(side="left")
        button(row, "Clear", lambda: items.selection_clear(0, tk.END)).pack(side="left", padx=5)
        button(row, "Use selection", apply, True).pack(side="right")
        if self.auto_countries:
            label(dialog, "Changing the selection replaces worldwide discovery with your chosen countries.",
                  color=MUTED, size=10, wraplength=410).pack(side="bottom", anchor="w")

    # ------------------------------------------------------------------ saving
    def people_value(self):
        try:
            value = int(str(self.people.get()).strip())
            if value < 0:
                raise ValueError
        except ValueError:
            messagebox.showinfo("People per country", "Enter a whole number of 0 or more (0 = no limit).", parent=self.root)
            return None
        return value

    def save_prof(self):
        people = self.people_value()
        if people is None:
            return False
        change_people = people if (people != self.loaded_people or self.countries_changed) else None
        settings = dict(change_countries=self.countries_changed, people=change_people,
                        allowance_mode=self.allowance.get() if self.allowance_supported else None)
        key, journals, fit = self.key.get().strip(), self.journal_value(), terms(self.fit.get())
        message = "Professor settings saved"
        try:
            if self.pending is not None:
                self.workspace.save_professors(None, self.picked_countries, fit, key, journals, **settings)
                info = self.workspace.save_field(self.pending, self.topics, self.translations, journals)
                message = self.field_saved_text(info)
            else:
                self.workspace.save_professors(field.used_topics(self.topics), self.picked_countries, fit, key,
                                               journals, **settings)
                if self.translations_dirty:
                    placed = self.workspace.save_translations(self.translations)
                    message = "Settings and translations saved" + (
                        f"; {placed} translated terms are in your PhD search profile" if placed else "")
        except (OSError, ValueError, yaml.YAMLError) as exc:
            messagebox.showerror("Could not save settings", str(exc), parent=self.root)
            return False
        self.reload_professors()
        self.status.set(message)
        return True

    def field_saved_text(self, info):
        tiers = info.get("tiers") or {}
        text = (f"Field saved: {tiers.get('core', 0)} core, {tiers.get('adjacent', 0)} adjacent and "
                f"{tiers.get('subfield', 0)} subfield topics")
        if info.get("kept_from_before"):
            text += f", plus {info['kept_from_before']} of your earlier topics"
        text += ". A copy of your previous settings (keys left out) is in Professors\\output."
        if info.get("positions"):
            text += f" {info['positions']} translated terms were added to your PhD search profile."
        return text

    def reload_professors(self):
        prof = self.workspace.load_professors()
        view = self.workspace.professor_view(prof)
        self.pending = None
        self.topics = field.saved_topics(prof)
        self.translations = field.translations_from_config(prof)
        self.topics_dirty = self.translations_dirty = self.countries_changed = False
        self.field_details = view["field_workbook"] or self.field_details
        self.field_keywords.set(", ".join(view["field_keywords"]) or self.field_keywords.get())
        self.field_status.set(self.saved_field_text(view))
        self.prefill_positions(view["field_keywords"])
        self.fit.set(", ".join(flattened_terms(prof.get("fit_terms"))))
        self.journals.set(JOURNAL_LABELS[view["journals"]])
        self.loaded_people = view["people"]
        self.people.set(str(view["people"]))
        self.people_note.set(self.people_text(view["varied"]))
        self.allowance.set(view["allowance_mode"])
        self.refresh_topics()
        self.refresh_translations()

    def save_positions(self):
        keywords = terms(self.position_terms.get())
        if not keywords:
            messagebox.showinfo("Add your keywords", "Enter at least one research keyword for the position search.", parent=self.root)
            return False
        try:
            self.workspace.save_positions(self.field_name.get().strip(), keywords,
                                          "europe" if self.scope.get() == "Europe" else "all",
                                          use_translations=self.use_translations.get())
        except (OSError, ValueError, yaml.YAMLError) as exc:
            messagebox.showerror("Could not save settings", str(exc), parent=self.root)
            return False
        self.status.set("Position profile saved")
        return True

    # ------------------------------------------------------------------ runs
    def start_run(self, action):
        if action in ("quick", "professors"):
            if not any(t.use for t in self.topics):
                messagebox.showinfo("Describe your field first", "Type your keywords under Describe your field and choose "
                                    "Build my field, or add topics by hand under Advanced.", parent=self.root)
                return
            if not self.picked_countries and (action == "quick" or not self.auto_countries):
                messagebox.showinfo("Choose countries", "Select at least one country for this search.", parent=self.root)
                return
            if not self.save_prof():
                return
            self.clear_log()
            self.start("Running search…", lambda: self.workspace.run_professors(action, self.log), self.professors_done)
            return
        if action == "positions" and not self.save_positions():
            return
        if action == "registry" and terms(self.position_terms.get()) and not self.save_positions():
            return
        page = self.current
        self.clear_log()

        def complete(path):
            self.workbooks[page] = path
            self.update_open()
            self.status.set("Workbook ready" if self.current == page else f"{page} workbook ready")

        self.start("Running search…", lambda: self.workspace.run(action, self.log), complete)

    def search_institutions(self):
        if not self.discovery_terms.get().strip():
            self.refresh_institution_terms(force=True)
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

        rows, local = list(self.translations), self.local_terms.get()
        self.start("Searching institutions…", lambda: self.workspace.search_institutions(
            cfg, picked, words, rows, local, name, key, self.masked_log(key)), complete)

    # ------------------------------------------------------------------ complete the list
    def chosen_categories(self):
        return [c for c, var in self.category_vars.items() if var.get()]

    def note(self, text):
        """A status line from a step running in the background."""
        self.messages.put(("status", text))

    def with_coverage(self, work):
        """A step, then the coverage sheets of the newest professor workbook rebuilt (when there is one)."""
        def run():
            result = dict(work() or {})
            try:
                result["coverage_update"] = self.workspace.update_coverage(self.log)
            except ValueError as exc:
                result["coverage_note"] = str(exc)
            return result
        return run

    def step_done(self, result, message):
        update = result.get("coverage_update") or {}
        if update.get("path"):
            self.workbooks["Professors"] = update["path"]
            self.update_open()
        if update.get("summary"):
            self.show_results(update["summary"])
        text = coverage_text((update.get("summary") or {}).get("coverage"))
        self.status.set(message + (f" {text}" if text else ""))
        self.show_worklist(self.safe_worklist())

    def countries_ready(self):
        if self.picked_countries or self.auto_countries:
            return True
        messagebox.showinfo("Choose countries", "Choose the countries to search first (step 2).", parent=self.root)
        return False

    def build_institutions(self):
        if self.busy or not self.countries_ready() or not self.save_prof():
            return
        self.clear_log()
        self.start("Building the institution list…", self.with_coverage(
            lambda: self.workspace.build_institution_list(self.log)), self.institutions_built)

    def institutions_built(self, result):
        share = result.get("share")
        message = "Institution list built" + (f": it used {percent(share)} of a day's free allowance."
                                              if share is not None else ".")
        if result.get("stopped"):
            message += " OpenAlex stopped it at the daily allowance: build it again tomorrow to finish."
        self.step_done(result, message)

    def remember_categories(self, chosen):
        try:
            self.workspace.save_search_categories(chosen)
        except (OSError, ValueError, yaml.YAMLError):
            pass

    def search_websites(self):
        if self.busy:
            return
        chosen = self.chosen_categories()
        if not chosen:
            messagebox.showinfo("Choose what to search", "Tick universities, research institutes or hospitals.",
                                parent=self.root)
            return
        self.remember_categories(chosen)
        self.clear_log()
        self.start("Reading institution websites…", self.with_coverage(
            lambda: self.workspace.search_websites(chosen, self.log)), self.websites_done)

    def websites_done(self, result):
        book = result.get("workbook")
        self.step_done(result, f"Website search done ({Path(book).name}). Open my worklist shows what is left."
                       if book else "No institution of the ticked kinds is below target.")

    def open_worklist(self):
        path = self.workspace.open_worklist()
        if path is None:
            messagebox.showinfo("No worklist yet", "Choose Find professors first: it writes your worklist.",
                                parent=self.root)
            return
        self.open_path(path)
        self.status.set(f"Worklist open ({path.name}): paste the people pages in the yellow column, save the file, "
                        "then choose Read the pages I pasted.")

    def safe_worklist(self):
        try:
            return self.workspace.worklist_view()
        except Exception:                          # an unreadable worklist never stops the window
            return None

    def show_worklist(self, view):
        tree = self.worklist_tree
        tree.delete(*tree.get_children(""))
        self.worklist_var.set(worklist_text(view) if view else
                              "Your worklist appears here after Find professors (20 institutions per country at a time).")
        for r in (view or {}).get("rows") or []:
            pasted = "yes" if r.get("Paste the right page address here") or r.get("Saved page file (Ctrl+S)") else ""
            tree.insert("", "end", values=(countries.name(str(r.get("Country") or "")), r.get("Institution") or "",
                                           r.get("Category") or "", r.get("Core-topic works") or 0,
                                           f"{r.get('Found so far') or 0} / {r.get('Target') or ''}", pasted))

    def page_worklist(self, step):
        if self.busy:
            return
        try:
            view = self.workspace.next_worklist(step)
        except ValueError as exc:
            messagebox.showinfo("Worklist", str(exc), parent=self.root)
            return
        except OSError:
            messagebox.showinfo("Worklist", "Close the worklist in Excel first, then try again.", parent=self.root)
            return
        self.show_worklist(view)
        self.status.set(worklist_text(view) + " Open my worklist shows them with their search links.")

    def read_worklist(self):
        if self.busy:
            return
        self.clear_log()
        self.start("Reading the pages you pasted…", self.with_coverage(lambda: self.workspace.read_worklist(self.log)),
                   lambda result: self.step_done(result, "The pages you pasted were read."))

    def read_saved(self):
        if self.busy:
            return
        files = filedialog.askopenfilenames(parent=self.root, title="Choose the web pages you saved (Ctrl+S in your browser)",
                                            filetypes=[("Saved web pages", "*.html *.htm *.mhtml *.mht"),
                                                       ("All files", "*.*")])
        if not files:
            return
        institution = simpledialog.askstring(
            "Which institution?", "The institution these pages belong to (name, ROR or OpenAlex ID).\nLeave it "
                                  "empty to take it from the pages' web address.", parent=self.root)
        if institution is None:
            return
        self.clear_log()
        self.start("Reading the pages you saved…", self.with_coverage(
            lambda: self.workspace.read_saved_pages(list(files), institution.strip(), self.log)),
            lambda result: self.step_done(result, "The pages you saved were read."))

    def do_everything(self):
        """Build my field -> Find professors -> Build institution list -> Search institution websites -> worklist."""
        if self.busy:
            return
        words = terms(self.field_keywords.get())
        has_field = any(t.use for t in self.topics)
        if not words and not has_field:
            messagebox.showinfo("Describe your field first", "Type a few keywords under Describe your field.",
                                parent=self.root)
            return
        if not self.countries_ready():
            return
        chosen = self.chosen_categories()
        if not chosen:
            messagebox.showinfo("Choose what to search", "Tick universities, research institutes or hospitals.",
                                parent=self.root)
            return
        saved = self.workspace.professor_view(self.workspace.load_professors())["field_keywords"]
        build = self.pending is None and bool(words) and (
            not has_field or [w.lower() for w in words] != [str(k).lower() for k in saved])
        if not self.save_prof():
            return
        self.remember_categories(chosen)
        key, journals = self.key.get().strip(), self.journal_value()
        self.clear_log()
        self.start("Doing everything…", lambda: self.workspace.do_everything(
            words if build else None, key, journals, chosen, self.masked_log(key), self.note), self.everything_done)

    def everything_done(self, result):
        if result.get("field"):
            self.reload_professors()
        update = result.get("coverage") or {}
        if update.get("path"):
            self.workbooks["Professors"] = update["path"]
            self.update_open()
        if update.get("summary"):
            self.show_results(update["summary"])
        if result.get("usage"):
            self.usage = result["usage"]
            self.usage_var.set(usage_text(self.usage))
        text = coverage_text((update.get("summary") or {}).get("coverage"))
        self.show_worklist(self.safe_worklist())
        worklist = result.get("worklist")
        if worklist:
            self.open_path(worklist)
        self.status.set("All steps done. " + (f"{text} " if text else "")
                        + ("Your worklist is open: it lists what is left for you." if worklist else ""))

    def clear_log(self):
        self.logs.clear()
        if self.activity_window is not None and self.activity_window.winfo_exists():
            self.activity.config(state="normal")
            self.activity.delete("1.0", tk.END)
            self.activity.config(state="disabled")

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
                text = progress_text(value, self.has_key())
                if text and self.busy:
                    self.status.set(text)
                    if text.startswith("Estimated use"):
                        self.usage_var.set("This search: " + text[0].lower() + text[1:])
                continue
            if kind == "summary":
                self.show_results(value)
                continue
            if kind == "worklist":
                self.show_worklist(value)
                continue
            if kind == "status":
                if self.busy:
                    self.status.set(value)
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

    def open_path(self, path):
        try:
            os.startfile(str(path))
        except (OSError, AttributeError):
            messagebox.showerror("Could not open the file", str(path), parent=self.root)

    def open_workbook(self):
        if self.current in self.workbooks:
            self.open_path(self.workbooks[self.current])

    def close(self):
        if self.busy:
            messagebox.showinfo("Search in progress", "Wait for the search to finish before closing the app.", parent=self.root)
            return
        if self.pending is not None or self.topics_dirty or self.translations_dirty:
            answer = messagebox.askyesnocancel("Save your field?", "Your field has changes that are not saved. "
                                               "Save them before closing?", parent=self.root)
            if answer is None or (answer and not self.save_prof()):
                return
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
