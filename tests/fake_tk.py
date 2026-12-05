"""A tiny stand-in for tkinter so the window logic can be tested headlessly.

It implements exactly the API build_reports.py (App) uses; a wrong widget/method name
raises AttributeError just like the real thing.  It is only used by the
tests, never by the report builder itself.
"""
import os
import sys
import types

EVENTS = {"info": [], "error": [], "open": [], "dialogs": []}
PENDING = []


class Widget:
    def __init__(self, master=None, **kw):
        self.master = master
        self._kw = dict(kw)
        self._state = []

    # geometry / layout
    def pack(self, *a, **k):
        return None
    def grid(self, *a, **k):
        return None
    def place(self, *a, **k):
        return None
    def pack_propagate(self, *a, **k):
        return None
    def pack_forget(self, *a, **k):
        return None
    def rowconfigure(self, *a, **k):
        return None
    def columnconfigure(self, *a, **k):
        return None
    def protocol(self, *a, **k):
        return None
    def winfo_screenwidth(self):
        return 1920
    def winfo_screenheight(self):
        return 1080

    # config
    def configure(self, *a, **k):
        self._kw.update(k)
    config = configure

    def cget(self, key):
        return self._kw.get(key, "")

    def bind(self, *a, **k):
        return None

    def destroy(self):
        return None

    def state(self, spec=None):
        if spec:
            self._kw["state"] = list(spec)
        return self._kw.get("state", [])

    def after(self, ms, func=None, *args):
        # like the real thing: run later, not now (tests call Tk.pump)
        if func:
            PENDING.append((func, args))
        return "after#1"

    def update_idletasks(self):
        return None


class Tk(Widget):
    def pump(self, rounds=50):
        """Run the callbacks scheduled with after(), a few rounds' worth."""
        for _ in range(rounds):
            if not PENDING:
                return
            batch, PENDING[:] = list(PENDING), []
            for func, args in batch:
                func(*args)

    def title(self, text=None):
        if text is not None:
            self._kw["title"] = text
        return self._kw.get("title")

    def geometry(self, spec=None):
        if spec is not None:
            self._kw["geometry"] = spec
        return self._kw.get("geometry", "")

    def minsize(self, *a):
        return None

    def mainloop(self):
        return None


class Variable:
    def __init__(self, master=None, value=None, **kw):
        self._v = value

    def get(self):
        return self._v

    def set(self, value):
        self._v = value

    def trace_add(self, *a, **k):
        return "trace"


StringVar = BooleanVar = IntVar = Variable


class Treeview(Widget):
    def __init__(self, master=None, **kw):
        super().__init__(master, **kw)
        self.items = {}
        self._focus = ""
        self._selection = ()
        self._seq = 0

    def heading(self, col, **kw):
        return None

    def column(self, col, **kw):
        return None

    def tag_configure(self, tag, **kw):
        return None

    def insert(self, parent, index, iid=None, text="", values=(), tags=(), open=False):
        if iid is None:
            self._seq += 1
            iid = "iid{}".format(self._seq)
        self.items[iid] = {"parent": parent, "text": text, "values": tuple(values),
                           "tags": tuple(tags), "open": open}
        return iid

    def get_children(self, parent=""):
        return [iid for iid, it in self.items.items() if it["parent"] == parent]

    def parent(self, iid):
        return self.items[iid]["parent"]

    def item(self, iid, option=None, **kw):
        it = self.items[iid]
        if kw:
            it.update(kw)
            return None
        if option:
            return it.get(option)
        return dict(it)

    def exists(self, iid):
        return iid in self.items

    def delete(self, *iids):
        for iid in iids:
            for child in self.get_children(iid):
                self.delete(child)
            self.items.pop(iid, None)

    def focus(self, iid=None):
        if iid is not None:
            self._focus = iid
        return self._focus

    def selection(self):
        return tuple(self._selection)

    def selection_set(self, items):
        if isinstance(items, str):
            items = (items,)
        self._selection = tuple(items)
        if self._selection:
            self._focus = self._selection[0]

    def selection_remove(self, items):
        if isinstance(items, str):
            items = (items,)
        self._selection = tuple(i for i in self._selection if i not in items)

    def see(self, *a):
        return None

    def yview(self, *a):
        return None

    def identify_row(self, y):
        return self._kw.get("_identify_row", "")

    def identify_column(self, x):
        return self._kw.get("_identify_col", "")

    def identify_region(self, x, y):
        return self._kw.get("_region", "cell")


class Combobox(Widget):
    def __init__(self, master=None, textvariable=None, **kw):
        super().__init__(master, **kw)
        self.var = textvariable

    def get(self):
        return self.var.get() if self.var else self._kw.get("value", "")

    def current(self, index=None):
        return 0

    def set(self, value):
        if self.var:
            self.var.set(value)


class Entry(Widget):
    def __init__(self, master=None, textvariable=None, **kw):
        super().__init__(master, **kw)
        self.var = textvariable

    def get(self):
        return self.var.get() if self.var else ""

    def insert(self, index, text):
        if self.var:
            self.var.set(text)

    def delete(self, *a):
        if self.var:
            self.var.set("")


class Progressbar(Widget):
    def start(self, interval=None):
        self._kw["running"] = True

    def stop(self):
        self._kw["running"] = False


class Text(Widget):
    def __init__(self, master=None, **kw):
        super().__init__(master, **kw)
        self.content = ""
        self._state = kw.get("state", "normal")

    def insert(self, index, text, *tags):
        self.content += text

    def delete(self, *args):
        self.content = ""

    def see(self, index):
        return None

    def tag_add(self, *a):
        return None

    def tag_configure(self, *a, **k):
        return None

    def yview(self, *a):
        return None


class Font:
    def __init__(self, *a, **kw):
        self._kw = dict(kw)

    def actual(self, key=None):
        if key == "family":
            return "Fake Sans"
        return self._kw.get(key)

    def configure(self, **kw):
        self._kw.update(kw)


def nametofont(name):
    return Font(family="Fake Sans")


class Label(Widget):
    pass


class Frame(Widget):
    pass


class LabelFrame(Widget):
    pass


class Button(Widget):
    pass


class Checkbutton(Widget):
    pass


class Scrollbar(Widget):
    def set(self, *a):
        return None


class Panedwindow(Widget):
    def __init__(self, master=None, **kw):
        super().__init__(master, **kw)
        self.panes = []

    def add(self, child, weight=1):
        self.panes.append((child, weight))


class Separator(Widget):
    pass


def _install():
    tk = types.ModuleType("tkinter")
    tk.Tk = Tk
    tk.StringVar = StringVar
    tk.BooleanVar = BooleanVar
    tk.IntVar = IntVar
    tk.Text = Text

    ttk = types.ModuleType("tkinter.ttk")
    ttk.Frame, ttk.Label, ttk.Button = Frame, Label, Button
    ttk.Checkbutton, ttk.Combobox = Checkbutton, Combobox
    ttk.Entry, ttk.Progressbar = Entry, Progressbar
    ttk.Scrollbar, ttk.Treeview = Scrollbar, Treeview
    ttk.LabelFrame = LabelFrame
    ttk.Panedwindow, ttk.Separator = Panedwindow, Separator
    ttk.Style = lambda *a, **k: types.SimpleNamespace(
        theme_use=lambda *a: None, configure=lambda *a, **k: None)

    font = types.ModuleType("tkinter.font")
    font.nametofont = nametofont
    font.Font = Font

    filedialog = types.ModuleType("tkinter.filedialog")
    filedialog.askopenfilenames = lambda *a, **k: ()
    filedialog.askdirectory = lambda *a, **k: ""
    filedialog.askopenfilename = lambda *a, **k: ""

    messagebox = types.ModuleType("tkinter.messagebox")
    messagebox.showinfo = lambda *a, **k: EVENTS["info"].append(a)
    messagebox.showerror = lambda *a, **k: EVENTS["error"].append(a)
    messagebox.showwarning = lambda *a, **k: EVENTS["info"].append(a)

    tk.ttk = ttk
    tk.filedialog = filedialog
    tk.messagebox = messagebox
    tk.font = font

    sys.modules["tkinter"] = tk
    sys.modules["tkinter.ttk"] = ttk
    sys.modules["tkinter.font"] = font
    sys.modules["tkinter.filedialog"] = filedialog
    sys.modules["tkinter.messagebox"] = messagebox
    return tk, ttk, filedialog, messagebox, font


def install():
    return _install()
