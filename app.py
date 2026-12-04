"""Desktop app: enter website addresses (or pick local .html files) and save them
as plain Excel workbooks (text, font sizes, bold, italic and orange words), with the HTML alongside.
On the Kill Teams layout this is two workbooks - see converter.raw_workbook_path (the "_output" file)
and converter.kill_team_delivery_path (the split sheets, in their own folder with any images).

Run:  python app.py
Needs: pip install -r requirements.txt   (Python 3.10+ with tkinter)
"""
from __future__ import annotations

import os
import queue
import re
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk
from urllib.parse import urlparse

from converter import clean_label, convert_sources
from version import APP_VERSION

GAME_MODES = ("Standard", "Kill Team", "WH40K")
# Layout choices shown in the window, and the converter layout each one means (see converter.LAYOUTS) -
# which choices are offered depends on the Game Mode selected (see _on_mode_change). WH40K's "Rules" is
# Wahapedia's own core rules page (converter "core_rules": one sheet per chapter, with its images); its
# Mission Packs and Crusade layouts have no converter-side support yet - picking one and converting will
# raise converter.convert_sources's own "layout not in LAYOUTS" error until that catches up.
LAYOUT_OPTIONS = {
    "Standard": {"Kill Teams": "kill_teams", "Rules": "rules"},
    "Kill Team": {"Kill Teams": "kill_teams", "Rules": "rules"},
    "WH40K": {"Rules": "core_rules", "Mission Packs": "mission_packs", "Crusade": "crusade", "Factions": "factions"},
}
# Shown only when Layout is "Factions" (WH40K only - see _on_layout_change). No converter-side meaning yet.
FACTION_GROUPS = ("Imperium", "Chaos", "Xenos")
# Source choices shown in the window, and the converter source each one means (see converter.SOURCES).
# "Wahapedia" additionally pins wahapedia's own CSS classes to known sizes (wahapedia_override_css). Shown
# only when Game Mode is "Kill Team" (see _on_mode_change); other modes convert as "General".
SOURCES = {"General": "general", "Wahapedia": "wahapedia"}

DEFAULT_OUTPUT_DIR = os.path.join(os.path.expanduser("~"), "Desktop")


def label_for_source(value: str) -> str:
    """A normal-text stand-in for a source's page name, for naming the output file before it's
    converted: a local file's own name, or a URL's last path segment, with dashes/underscores
    turned into spaces (e.g. ".../kill-teams/nemesis-claw/" -> "Nemesis Claw")."""
    value = value.strip()
    local = os.path.expanduser(value)
    if os.path.isfile(local):
        return clean_label(os.path.splitext(os.path.basename(local))[0])
    url = value if re.match(r"^https?://", value, re.I) else f"https://{value}"
    parsed = urlparse(url)
    segment = next((p for p in reversed(parsed.path.split("/")) if p), parsed.netloc)
    return clean_label(segment)


def looks_like_wahapedia(value: str) -> bool:
    """True when a source (a URL or a local file) looks like one of Wahapedia's own pages, so the right
    Game Mode/Layout/Source can be pre-selected automatically (see _auto_select_settings) instead of
    depending on whoever's using the app remembering to set them by hand before converting. A URL is
    recognised by its host; a local file (no host to read) is recognised by content - cheap to check
    (reads only the first chunk) and independent of which faction's page it is."""
    value = value.strip()
    local = os.path.expanduser(value)
    if os.path.isfile(local):
        try:
            with open(local, "rb") as fh:
                head = fh.read(131072)
        except OSError:
            return False
        return b'id="wahMainContent"' in head or b"id='wahMainContent'" in head
    url = value if re.match(r"^https?://", value, re.I) else f"https://{value}"
    return "wahapedia" in urlparse(url).netloc.lower()


def looks_like_core_rules(value: str) -> bool:
    """True when a source is Wahapedia's own core rules page (the WH40K "Rules" layout), not a faction's page:
    a URL whose path has "core-rules" in it, or a saved file that holds the page's BASIC-RULES heading."""
    value = value.strip()
    local = os.path.expanduser(value)
    if os.path.isfile(local):
        try:
            with open(local, "rb") as fh:
                return b'id="BASIC-RULES"' in fh.read()
        except OSError:
            return False
    url = value if re.match(r"^https?://", value, re.I) else f"https://{value}"
    return "core-rules" in urlparse(url).path.lower()


def faction_name_from_url(value: str) -> str:
    """A guess at the faction's own conventional name, for auto-filling the Faction Name box, read from the
    URL's own "factions/<slug>" segment rather than just its last path segment - a Factions source URL's
    faction slug isn't always the last segment (a unit's own page has its own slug after it, e.g.
    ".../factions/space-marines/Crusader-Squad/", and a faction's collated datasheets page has
    "datasheets.html" after it), so taking the last segment outright would read "Crusader Squad" or
    "Datasheets" as the faction name instead of "Space Marines"/"Adeptus Custodes". Falls back to
    label_for_source's own last-segment guess for anything that isn't a "factions/..." URL at all (a local
    file, say). Just a starting guess (the box stays freely editable): it can't be perfect for every faction
    name (an apostrophe, an acronym like "AdMech" if anyone ever abbreviates a slug that way), but it gets
    most of them right outright."""
    value = value.strip()
    if not os.path.isfile(os.path.expanduser(value)):
        url = value if re.match(r"^https?://", value, re.I) else f"https://{value}"
        segments = [s for s in urlparse(url).path.split("/") if s]
        if "factions" in segments:
            idx = segments.index("factions")
            if idx + 1 < len(segments):
                return " ".join(word.capitalize()
                                for word in re.split(r"[-_]+", segments[idx + 1]) if word)
    label = label_for_source(value)
    return " ".join(word.capitalize() for word in label.split())

# macOS dark appearance palette, using Apple's system colour values: label #FFFFFF, secondary label (grey)
# #98989D, system blue #0A84FF, and the dark window / grouped-content backgrounds.
PALETTE = {
    "window": "#1c1c1e",       # window background
    "panel": "#2c2c2e",        # grouped content (secondary grouped background)
    "field": "#1c1c1e",        # text fields sit darker than the card they are in, as on macOS
    "button": "#48484a",       # bezel buttons
    "button_hover": "#5a5a5d",
    "button_pressed": "#3a3a3c",
    "border": "#3a3a3c",       # separators and control outlines
    "text": "#ffffff",
    "muted": "#98989d",
    "disabled": "#636366",
    "accent": "#0a84ff",       # system blue
    "accent_hover": "#3d9bff",
    "accent_pressed": "#0066d6",
    "accent_disabled": "#1c4d80",
}


def _ui_font_family() -> str | None:
    """The platform's own UI font, so the window looks native: macOS keeps Tk's own system font (San
    Francisco), Windows gets Segoe UI, anything else keeps Tk's default."""
    return "Segoe UI" if sys.platform.startswith("win") else None


def apply_dark_theme(root: tk.Tk) -> None:
    """Style every ttk widget, and set the window background, to the dark palette."""
    P = PALETTE
    size = 13 if sys.platform == "darwin" else 11
    family = _ui_font_family()
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        f = tkfont.nametofont(name)
        f.configure(size=size)
        if family:
            f.configure(family=family)
    base = tkfont.nametofont("TkDefaultFont")
    small = tkfont.Font(root=root, name="AppSmallFont", font=base)
    small.configure(size=size - 2)
    heading = tkfont.Font(root=root, name="AppHeadingFont", font=base)
    heading.configure(weight="bold", size=size + 1)
    title = tkfont.Font(root=root, name="AppTitleFont", font=base)
    title.configure(weight="bold", size=size + 9)
    caption = tkfont.Font(root=root, name="AppCaptionFont", font=base)
    caption.configure(weight="bold", size=size - 2)
    button = tkfont.Font(root=root, name="AppButtonFont", font=base)
    button.configure(weight="normal")
    accent_button = tkfont.Font(root=root, name="AppAccentButtonFont", font=base)
    accent_button.configure(weight="bold")
    # A named Font is deleted from Tk as soon as its Python object is garbage-collected, so every one is
    # kept alive on the window for as long as the app runs (otherwise "named font ... does not already
    # exist" the first time a widget asks for it by name).
    root._app_fonts = [small, heading, title, caption, button, accent_button]
    root.configure(background=P["window"])

    # The drop-down list a Combobox opens is a plain Tk listbox that ttk styles don't reach.
    root.option_add("*TCombobox*Listbox.background", P["panel"])
    root.option_add("*TCombobox*Listbox.foreground", P["text"])
    root.option_add("*TCombobox*Listbox.selectBackground", P["accent"])
    root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
    root.option_add("*TCombobox*Listbox.borderWidth", 0)
    root.option_add("*TCombobox*Listbox.highlightThickness", 0)

    style = ttk.Style(root)
    style.theme_use("clam")  # the only built-in theme that accepts these colours everywhere

    style.configure(
        ".", background=P["window"], foreground=P["text"], bordercolor=P["border"],
        lightcolor=P["window"], darkcolor=P["window"], troughcolor=P["panel"],
        focuscolor=P["accent"], fieldbackground=P["field"], insertcolor=P["text"],
        selectbackground=P["accent"], selectforeground="#ffffff",
    )
    style.map(".", foreground=[("disabled", P["disabled"])])

    style.configure("TFrame", background=P["window"])
    style.configure("Card.TFrame", background=P["panel"], bordercolor=P["border"])
    style.configure("TLabel", background=P["window"], foreground=P["text"])
    style.configure("Card.TLabel", background=P["panel"], foreground=P["text"])
    style.configure("Muted.TLabel", background=P["window"], foreground=P["muted"])
    style.configure("Field.TLabel", background=P["panel"], foreground=P["muted"], font="AppSmallFont")
    style.configure("Heading.TLabel", background=P["window"], foreground=P["muted"], font="AppCaptionFont")
    style.configure("Title.TLabel", background=P["window"], foreground=P["text"], font="AppTitleFont")

    style.configure(
        "TEntry", fieldbackground=P["field"], foreground=P["text"], bordercolor=P["border"],
        lightcolor=P["border"], darkcolor=P["border"], insertcolor=P["text"], padding=(8, 6),
    )
    style.map(
        "TEntry",
        fieldbackground=[("disabled", P["panel"])], foreground=[("disabled", P["disabled"])],
        bordercolor=[("focus", P["accent"])],
        lightcolor=[("focus", P["accent"])],
        darkcolor=[("focus", P["accent"])],
    )

    style.configure(
        "TCombobox", fieldbackground=P["field"], background=P["button"], foreground=P["text"],
        arrowcolor=P["text"], bordercolor=P["border"], lightcolor=P["border"], darkcolor=P["border"],
        padding=(8, 6), arrowsize=14,
    )
    style.map(
        "TCombobox",
        fieldbackground=[("disabled", P["panel"]), ("readonly", P["field"])],
        foreground=[("disabled", P["disabled"]), ("readonly", P["text"])],
        bordercolor=[("focus", P["accent"])], selectbackground=[("readonly", P["field"])],
        selectforeground=[("readonly", P["text"])],
        background=[("active", P["button_hover"])],
    )
    style.configure(
        "TCheckbutton", background=P["window"], foreground=P["text"],
        indicatorbackground=P["field"], indicatorforeground="#ffffff",
        bordercolor=P["border"], focuscolor=P["window"],
    )
    style.map(
        "TCheckbutton",
        background=[("active", P["window"])],
        indicatorbackground=[("selected", P["accent"]), ("disabled", P["panel"])],
    )
    style.configure(
        "Card.TCheckbutton", background=P["panel"], foreground=P["text"],
        indicatorbackground=P["field"], indicatorforeground="#ffffff",
        bordercolor=P["border"], focuscolor=P["panel"],
    )
    style.map(
        "Card.TCheckbutton",
        background=[("active", P["panel"])],
        indicatorbackground=[("selected", P["accent"]), ("disabled", P["panel"])],
    )

    # Slim, arrow-less scrollbars, as on macOS.
    try:
        style.layout("Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {
            "sticky": "ns", "children": [("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
    except tk.TclError:
        pass
    style.configure(
        "Vertical.TScrollbar", background=P["button"], troughcolor=P["panel"],
        bordercolor=P["panel"], arrowcolor=P["muted"], lightcolor=P["button"],
        darkcolor=P["button"], gripcount=0, width=10,
    )
    style.map("Vertical.TScrollbar", background=[("active", P["button_hover"])])

    style.configure(
        "Horizontal.TProgressbar", background=P["accent"], troughcolor=P["panel"],
        bordercolor=P["panel"], lightcolor=P["accent"], darkcolor=P["accent"], thickness=6,
    )


class RoundButton(tk.Canvas):
    """A flat, rounded-corner button drawn on a canvas (ttk can't round its corners): grey by default, blue
    when accent=True, with hover/pressed colours and a dimmed look when disabled. Behaves like the ttk
    Button it replaces for what this app uses: command=, configure(state="disabled"/"normal"), pack()."""

    RADIUS = 10

    def __init__(self, parent, text: str, command=None, accent: bool = False, bg: str | None = None,
                 padx: int = 16, pady: int = 7) -> None:
        P = PALETTE
        font = tkfont.nametofont("AppAccentButtonFont" if accent else "AppButtonFont")
        width = font.measure(text) + 2 * padx
        height = font.metrics("linespace") + 2 * pady
        super().__init__(parent, width=width, height=height, highlightthickness=0, bd=0,
                         background=bg or P["window"], cursor="hand2", takefocus=1)
        self._text, self._command, self._accent, self._font = text, command, accent, font
        self._state, self._hover, self._pressed = "normal", False, False
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Enter>", lambda _e: self._set(hover=True))
        self.bind("<Leave>", lambda _e: self._set(hover=False, pressed=False))
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<space>", lambda _e: self._invoke())
        self.bind("<Return>", lambda _e: self._invoke())
        self.bind("<FocusIn>", lambda _e: self._draw())
        self.bind("<FocusOut>", lambda _e: self._draw())

    def configure(self, cnf=None, **kw):  # noqa: D102 - same signature as tk.Canvas.configure
        if isinstance(cnf, dict):
            kw = {**cnf, **kw}
            cnf = None
        if "state" in kw:
            self._state = kw.pop("state")
            self.configure_cursor()
            self._draw()
        if "text" in kw:
            self._text = kw.pop("text")
            self._draw()
        if "command" in kw:
            self._command = kw.pop("command")
        return super().configure(cnf, **kw) if (kw or cnf) else None

    config = configure

    def configure_cursor(self) -> None:
        super().configure(cursor="arrow" if self._state == "disabled" else "hand2")

    def _set(self, hover=None, pressed=None) -> None:
        if hover is not None:
            self._hover = hover
        if pressed is not None:
            self._pressed = pressed
        self._draw()

    def _on_press(self, _e) -> None:
        if self._state != "disabled":
            self.focus_set()
            self._set(pressed=True)

    def _on_release(self, event) -> None:
        was_pressed = self._pressed
        self._set(pressed=False)
        inside = 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height()
        if was_pressed and inside:
            self._invoke()

    def _invoke(self) -> None:
        if self._state != "disabled" and self._command:
            self._command()

    def _draw(self) -> None:
        P = PALETTE
        self.delete("all")
        w, h, r = max(self.winfo_width(), 2), max(self.winfo_height(), 2), self.RADIUS
        if self._accent:
            colours = (P["accent_disabled"], P["accent_pressed"], P["accent_hover"], P["accent"])
        else:
            colours = (P["panel"], P["button_pressed"], P["button_hover"], P["button"])
        disabled, pressed, hover, normal = colours
        fill = disabled if self._state == "disabled" else pressed if self._pressed else hover if self._hover else normal
        pts = [r, 0, w - r, 0, w, 0, w, r, w, h - r, w, h, w - r, h, r, h, 0, h, 0, h - r, 0, r, 0, 0]
        self.create_polygon(pts, smooth=True, fill=fill, outline="")
        text_colour = P["disabled"] if self._state == "disabled" else "#ffffff"
        if self._accent and self._state == "disabled":
            text_colour = "#8e8e93"
        self.create_text(w / 2, h / 2, text=self._text, fill=text_colour, font=self._font)
        if self.focus_get() is self and self._state != "disabled":
            ring = [2, 2, w - 2, 2, w - 2, h - 2, 2, h - 2, 2, 2]
            self.create_line(ring, fill=P["accent_hover"], width=1)


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Website to Excel")
        self.geometry("1100x900")  # replaced by _fit_window once every control exists
        apply_dark_theme(self)

        self.events: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.cancel_event = threading.Event()

        self._build()
        self._fit_window()

        # Closing the window (or Cmd+Q on macOS) runs on_close, which stops any
        # running conversion and lets the process end.
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        if sys.platform == "darwin":
            self.createcommand("::tk::mac::Quit", self.on_close)

        self.after(100, self._poll_events)

    # ------------------------------------------------------------ layout
    def _card(self, parent, title: str, expand: bool = False, pady=(18, 0)) -> ttk.Frame:
        """A titled, rounded-look group: a heading above a panel-coloured frame. Returns the panel."""
        ttk.Label(parent, text=title.upper(), style="Heading.TLabel").pack(anchor="w", padx=4,
                                                                           pady=(pady[0], 6))
        card = ttk.Frame(parent, style="Card.TFrame", padding=16)
        card.pack(fill="both" if expand else "x", expand=expand)
        return card

    def _field(self, parent, label: str) -> ttk.Frame:
        """One labelled form cell (muted caption above its control) for the two-column options grid."""
        cell = ttk.Frame(parent, style="Card.TFrame")
        ttk.Label(cell, text=label, style="Field.TLabel").pack(anchor="w", pady=(0, 4))
        return cell

    def _build(self) -> None:
        P = PALETTE
        list_font = "TkDefaultFont"

        header = ttk.Frame(self, padding=(28, 22, 28, 0))
        header.pack(fill="x")
        ttk.Label(header, text="Website to Excel", style="Title.TLabel").pack(side="left")
        ttk.Label(header, text=f"Version {APP_VERSION}", style="Muted.TLabel").pack(side="right", anchor="s")

        body = ttk.Frame(self, padding=(28, 0, 28, 0))
        body.pack(fill="both", expand=True)

        # Sources
        src = self._card(body, "Sources", expand=True, pady=(10, 0))
        add_row = ttk.Frame(src, style="Card.TFrame")
        add_row.pack(fill="x", pady=(0, 10))
        self.entry = ttk.Entry(add_row)
        self.entry.pack(side="left", fill="x", expand=True)
        self.entry.bind("<Return>", lambda _e: self.add_source())
        RoundButton(add_row, "Add", self.add_source, bg=P["panel"]).pack(side="left", padx=(10, 0))
        RoundButton(add_row, "Browse HTML files…", self.browse_files, bg=P["panel"]).pack(
            side="left", padx=(8, 0))

        list_row = ttk.Frame(src, style="Card.TFrame")
        list_row.pack(fill="both", expand=True)
        list_frame = ttk.Frame(list_row, style="Card.TFrame")
        list_frame.pack(side="left", fill="both", expand=True)
        self.listbox = tk.Listbox(
            list_frame, selectmode="extended", activestyle="none", font=list_font, height=7,
            background=P["field"], foreground=P["text"], selectbackground=P["accent"],
            selectforeground="#ffffff", highlightthickness=1, highlightbackground=P["border"],
            highlightcolor=P["border"], borderwidth=0, relief="flat",
        )
        scroll = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y", padx=(4, 0))
        side = ttk.Frame(list_row, style="Card.TFrame", padding=(12, 0, 0, 0))
        side.pack(side="left", fill="y")
        RoundButton(side, "Remove selected", self.remove_selected, bg=P["panel"]).pack(fill="x")
        RoundButton(side, "Clear all", self.clear_all, bg=P["panel"]).pack(fill="x", pady=(8, 0))

        # Output
        out = self._card(body, "Save to")
        output = ttk.Frame(out, style="Card.TFrame")
        output.pack(fill="x")
        self.out_var = tk.StringVar(value=os.path.join(DEFAULT_OUTPUT_DIR, "websites.xlsx"))
        # Tracks whether Save To still holds the app's own default name, so adding a source can
        # rename it to that page's name; turns off for good as soon as the user types their own.
        self._auto_out_name = True
        self._programmatic_out_update = False
        self.out_var.trace_add("write", self._on_out_var_changed)
        ttk.Entry(output, textvariable=self.out_var).pack(side="left", fill="x", expand=True)
        RoundButton(output, "Choose…", self.choose_output, bg=P["panel"]).pack(side="left", padx=(10, 0))

        # Options: every drop-down is always on screen, in a fixed two-column grid, so the window never
        # changes shape and nothing is hidden at launch. A field that doesn't apply to the current Game
        # Mode / Layout is greyed out instead of removed (see _refresh_optional_fields); Layout's own
        # choices depend on the Game Mode (see _on_mode_change).
        opt = self._card(body, "Options")
        grid = ttk.Frame(opt, style="Card.TFrame")
        grid.pack(fill="x")
        self.opt_grid = grid
        grid.columnconfigure(0, weight=1, uniform="opt")
        grid.columnconfigure(1, weight=1, uniform="opt")

        def place(cell, row, column):
            cell.grid(row=row, column=column, sticky="ew",
                      padx=(0, 10) if column == 0 else (10, 0), pady=(0, 12))

        game_cell = self._field(grid, "Game Mode")
        place(game_cell, 0, 0)
        self.mode_var = tk.StringVar(value=GAME_MODES[0])
        mode_box = ttk.Combobox(game_cell, textvariable=self.mode_var, values=GAME_MODES, state="readonly")
        mode_box.pack(fill="x")
        mode_box.bind("<<ComboboxSelected>>", self._on_mode_change)

        layout_cell = self._field(grid, "Layout")
        place(layout_cell, 0, 1)
        self.layout_var = tk.StringVar(value="Kill Teams")
        self.layout_box = ttk.Combobox(layout_cell, textvariable=self.layout_var,
                                       values=tuple(LAYOUT_OPTIONS[self.mode_var.get()]), state="readonly")
        self.layout_box.pack(fill="x")
        self.layout_box.bind("<<ComboboxSelected>>", self._on_layout_change)

        # Source: Kill Team game mode only.
        source_cell = self._field(grid, "Source")
        place(source_cell, 1, 0)
        self.source_var = tk.StringVar(value="General")
        self.source_box = ttk.Combobox(source_cell, textvariable=self.source_var, values=tuple(SOURCES),
                                       state="readonly")
        self.source_box.pack(fill="x")

        # Faction Group: Factions layout only.
        group_cell = self._field(grid, "Faction Group")
        place(group_cell, 1, 1)
        self.faction_group_var = tk.StringVar(value=FACTION_GROUPS[0])
        self.faction_group_box = ttk.Combobox(group_cell, textvariable=self.faction_group_var,
                                              values=FACTION_GROUPS, state="readonly")
        self.faction_group_box.pack(fill="x")

        # Faction Name (Factions layout only) auto-fills from the first source's URL (see add_source/
        # browse_files and faction_name_from_url) but stays a plain, freely editable text box - the same
        # auto-until-the-user-types-their-own pattern as Save To (_auto_out_name).
        name_cell = self._field(grid, "Faction Name")
        place(name_cell, 2, 0)
        self.faction_name_var = tk.StringVar()
        self._auto_faction_name = True
        self._programmatic_faction_update = False
        self.faction_name_var.trace_add("write", self._on_faction_name_changed)
        self.faction_entry = ttk.Entry(name_cell, textvariable=self.faction_name_var)
        # Whether Game Mode/Layout/Source are still free to be set automatically for a recognised
        # Wahapedia source (see _auto_select_wahapedia) - turned off for good the moment the user picks
        # either dropdown themselves, the same "auto until overridden" pattern as Save To/Faction Name.
        self._auto_mode_select = True
        self.faction_entry.pack(fill="x")

        self._refresh_optional_fields()

        checks = ttk.Frame(opt, style="Card.TFrame")
        checks.pack(fill="x", pady=(4, 0))
        self.borders_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(checks, text="Draw table cell borders", variable=self.borders_var,
                        style="Card.TCheckbutton").pack(anchor="w", pady=2)
        self.images_var = tk.BooleanVar(value=True)
        self.images_check = ttk.Checkbutton(
            checks, text="Download images for the saved HTML (trimmed copies too)",
            variable=self.images_var, style="Card.TCheckbutton")
        self.images_check.pack(anchor="w", pady=2)
        # Off by default: the workbook is saved on its own, as a single file, not inside a folder. Switching
        # this on additionally saves the page's HTML/CSS (and images) in a folder named after the workbook.
        self.save_html_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(checks, text="Also save the HTML and CSS files (in a folder with the workbook)",
                        variable=self.save_html_var, style="Card.TCheckbutton",
                        command=self._sync_image_option).pack(anchor="w", pady=2)

        self._sync_image_option()

        # Action bar
        bar = ttk.Frame(self, padding=(28, 18, 28, 0))
        bar.pack(fill="x")
        self.convert_btn = RoundButton(bar, "Convert to Excel", self.start_conversion, accent=True,
                                       padx=24, pady=9)
        self.convert_btn.pack(side="left")
        self.progress = ttk.Progressbar(bar, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(16, 0))

        # Log
        log_wrap = ttk.Frame(self, padding=(28, 0, 28, 24))
        log_wrap.pack(fill="both")
        log_card = self._card(log_wrap, "Log")
        self.log = tk.Text(
            log_card, height=7, state="disabled", wrap="word", font=list_font,
            background=P["field"], foreground=P["text"], insertbackground=P["text"],
            highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["border"],
            borderwidth=0, relief="flat", padx=8, pady=6,
        )
        log_scroll = ttk.Scrollbar(log_card, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y", padx=(4, 0))

    def _fit_window(self) -> None:
        """Opens the window big enough to show every control at once - all of them are always on screen
        (see the Options grid), so the requested size is the whole story - then centres it. If the screen is
        too short for that, the Sources list and the Log give up rows (down to a few) before anything else is
        allowed to be cut off. The window can't be dragged smaller than what keeps every button visible."""
        self.update_idletasks()
        screen_w, screen_h = self.winfo_screenwidth(), self.winfo_screenheight()
        limit = screen_h - 110  # room for the menu bar / taskbar and the title bar
        list_rows, log_rows = int(self.listbox.cget("height")), int(self.log.cget("height"))
        while self.winfo_reqheight() > limit and (list_rows > 3 or log_rows > 3):
            if list_rows >= log_rows and list_rows > 3:
                list_rows -= 1
                self.listbox.configure(height=list_rows)
            else:
                log_rows -= 1
                self.log.configure(height=log_rows)
            self.update_idletasks()
        width = max(min(self.winfo_reqwidth() + 40, screen_w - 40), 900)
        height = min(self.winfo_reqheight() + 8, limit)
        x, y = max((screen_w - width) // 2, 0), max((screen_h - height) // 3, 0)
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.minsize(min(self.winfo_reqwidth(), width), height)

    # ------------------------------------------------------------ game mode / layout
    def _on_mode_change(self, _event=None) -> None:
        """Layout's own choices depend on the Game Mode just picked - swap them in, and fall back to the
        new mode's first option if the old Layout selection doesn't exist there (e.g. "Factions" isn't a
        choice outside WH40K). Source only applies to Kill Team, so this is also where it shows/hides.
        A real user pick (the Combobox binding passes an event; our own auto-selection below never does)
        turns off auto-selecting Game Mode/Layout/Source for good, the same as typing into Save To does
        for its own auto-fill."""
        if _event is not None:
            self._auto_mode_select = False
        options = tuple(LAYOUT_OPTIONS[self.mode_var.get()])
        self.layout_box["values"] = options
        if self.layout_var.get() not in options:
            self.layout_var.set(options[0])
        self._refresh_optional_fields()

    def _on_layout_change(self, _event=None) -> None:
        """Faction Name/Group only apply when Layout is "Factions" (WH40K only)."""
        if _event is not None:
            self._auto_mode_select = False
        self._refresh_optional_fields()

    def _auto_select_wahapedia(self, value: str) -> None:
        """Pre-selects Game Mode "WH40K", Layout "Factions" and Source "Wahapedia" the moment the first
        source added is recognised as one of Wahapedia's own pages (see looks_like_wahapedia) - whether
        it's a pasted URL or a saved HTML file, and whatever Game Mode/Layout the window happened to open
        on. Without this, converting such a page while some other Layout is selected still "succeeds" (no
        error - it just runs the generic Kill Teams/Rules reader instead of the one that understands a
        Wahapedia page's own Abilities/Detachments/Stratagems structure), producing a workbook that looks
        nothing like it should with no sign of why. Backs off for good as soon as the user picks either
        dropdown themselves (_auto_mode_select)."""
        if not self._auto_mode_select or not looks_like_wahapedia(value):
            return
        self.mode_var.set("WH40K")
        self._on_mode_change()
        self.layout_var.set("Rules" if looks_like_core_rules(value) else "Factions")
        self._on_layout_change()
        self.source_var.set("Wahapedia")

    def _refresh_optional_fields(self) -> None:
        """Source (Kill Team only), Faction Group and Faction Name (Factions layout only) stay on screen
        but are greyed out - not removed - when they don't apply, so the window never changes shape."""
        factions = self.layout_var.get() == "Factions"
        kill_team = self.mode_var.get() == "Kill Team"
        self.source_box.configure(state="readonly" if kill_team else "disabled")
        self.faction_group_box.configure(state="readonly" if factions else "disabled")
        self.faction_entry.configure(state="normal" if factions else "disabled")

    def _sync_image_option(self) -> None:
        """Images are only downloaded for the saved HTML, so that option is greyed out while saving HTML
        is off."""
        self.images_check.configure(state="normal" if self.save_html_var.get() else "disabled")

    # ------------------------------------------------------------ output naming
    def _on_out_var_changed(self, *_args) -> None:
        if not self._programmatic_out_update:
            self._auto_out_name = False

    def _set_output_default_name(self, label: str) -> None:
        """Renames Save To after the page being converted, unless the user already typed
        their own output name."""
        if not self._auto_out_name or not label:
            return
        directory = os.path.dirname(self.out_var.get()) or DEFAULT_OUTPUT_DIR
        self._programmatic_out_update = True
        try:
            self.out_var.set(os.path.join(directory, f"{label}.xlsx"))
        finally:
            self._programmatic_out_update = False

    # ------------------------------------------------------------ faction naming
    def _on_faction_name_changed(self, *_args) -> None:
        if not self._programmatic_faction_update:
            self._auto_faction_name = False
        # On the Factions layout, Save To follows Faction Name instead of the page label below - whether
        # the name just got auto-filled from a source's URL or the user typed it in themselves, since
        # typing one in is exactly when they want the saved file named after it (see _set_output_default_
        # name's own "unless the user already typed their own" rule - this still backs off once they do).
        if self.layout_var.get() == "Factions":
            self._set_output_default_name(self.faction_name_var.get().strip())

    def _set_faction_name_default(self, name: str) -> None:
        """Fills Faction Name in from the first source's own URL, unless the user already typed
        their own (see faction_name_from_url) - same auto-until-overridden pattern as Save To above."""
        if not self._auto_faction_name or not name:
            return
        self._programmatic_faction_update = True
        try:
            self.faction_name_var.set(name)
        finally:
            self._programmatic_faction_update = False

    # ------------------------------------------------------------ list editing
    def add_source(self) -> None:
        value = self.entry.get().strip()
        if value:
            was_empty = self.listbox.size() == 0
            self.listbox.insert("end", value)
            self.entry.delete(0, "end")
            if was_empty:
                self._auto_select_wahapedia(value)
                self._set_output_default_name(label_for_source(value))
                self._set_faction_name_default(faction_name_from_url(value))

    def browse_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Choose saved HTML files",
            filetypes=[("HTML files", "*.html *.htm"), ("All files", "*.*")],
        )
        was_empty = self.listbox.size() == 0
        for path in paths:
            self.listbox.insert("end", path)
        if was_empty and paths:
            self._auto_select_wahapedia(paths[0])
            self._set_output_default_name(label_for_source(paths[0]))
            self._set_faction_name_default(faction_name_from_url(paths[0]))

    def remove_selected(self) -> None:
        for index in reversed(self.listbox.curselection()):
            self.listbox.delete(index)

    def clear_all(self) -> None:
        self.listbox.delete(0, "end")

    def choose_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save workbook as",
            defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
            initialfile=os.path.basename(self.out_var.get() or "websites.xlsx"),
        )
        if path:
            self.out_var.set(path)

    # ------------------------------------------------------------ conversion
    def start_conversion(self) -> None:
        sources = list(self.listbox.get(0, "end"))
        if not sources:
            messagebox.showinfo("Nothing to convert", "Add at least one website or HTML file first.")
            return
        out_path = self.out_var.get().strip()
        if not out_path:
            messagebox.showinfo("No output file", "Choose where to save the workbook.")
            return
        if not out_path.lower().endswith(".xlsx"):
            out_path += ".xlsx"
            self.out_var.set(out_path)

        self._set_busy(True)
        self._clear_log()
        self.cancel_event = threading.Event()
        self.worker = threading.Thread(
            target=self._worker,
            args=(sources, out_path, self.borders_var.get(), self.images_var.get(),
                  self.save_html_var.get(), self.mode_var.get(),
                  LAYOUT_OPTIONS[self.mode_var.get()][self.layout_var.get()],
                  SOURCES[self.source_var.get()]),
            daemon=True,
        )
        self.worker.start()

    def _worker(self, sources: list[str], out_path: str, borders: bool,
                images: bool, save_html: bool, game_mode: str, layout: str, source: str) -> None:
        try:
            self.events.put(("log", f"Game mode: {game_mode}"))
            self.events.put(("log", f"Layout: {layout}"))
            self.events.put(("log", f"Source: {source}"))
            results = convert_sources(
                sources, out_path, log=lambda msg: self.events.put(("log", msg)),
                borders=borders, cancel=self.cancel_event, include_images=images,
                save_html=save_html, layout=layout, source=source,
            )
            self.events.put(("done", (out_path, results)))
        except Exception as exc:  # reported to the user in the UI thread
            self.events.put(("error", str(exc)))

    def _poll_events(self) -> None:
        try:
            while True:
                kind, payload = self.events.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "done":
                    self._finish(*payload)
                elif kind == "error":
                    self._set_busy(False)
                    messagebox.showerror("Conversion failed", payload)
        except queue.Empty:
            pass
        self.after(100, self._poll_events)

    def _finish(self, out_path: str, results) -> None:
        self._set_busy(False)
        ok = sum(r.ok for r in results)
        failed = len(results) - ok
        # With HTML export, the workbook(s) and HTML/CSS files share one folder. Otherwise the
        # Kill Teams layout still saves two workbooks (see converter.split_workbook_path) next to
        # each other, so the folder is shown rather than either file by name.
        folder = next((os.path.dirname(r.html_path) for r in results if r.html_path), None)
        location = folder or os.path.dirname(out_path) or "."
        text = f"Saved {ok} of {len(results)} page(s) to:\n{location}"
        if failed:
            text += f"\n\n{failed} page(s) could not be converted; see the log."
        messagebox.showinfo("Done", text)

    def _set_busy(self, busy: bool) -> None:
        if busy:
            self.convert_btn.configure(state="disabled")
            self.progress.start(12)
        else:
            self.progress.stop()
            self.convert_btn.configure(state="normal")

    def _append_log(self, message: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    # ------------------------------------------------------------ closing
    def on_close(self) -> None:
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(
                "Conversion in progress",
                "A conversion is still running. Quit now and stop it?",
                parent=self,
            ):
                return
            self.cancel_event.set()
        self.destroy()


if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception as exc:  # no console window, so show the error instead
        try:
            messagebox.showerror("Website to Excel", f"The app stopped with an error:\n\n{exc}")
        except Exception:
            pass
    # The window is gone. Exit the whole process, including any background
    # conversion thread that is still running.
    sys.stdout.flush()
    sys.stderr.flush()
    os._exit(0)
