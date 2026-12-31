"""仓库列表的桌面视图。所有操作交给 Desk，不打开文件、不写入业务数据。"""

import ctypes
import os
import tkinter as tk
from ctypes import wintypes
from functools import lru_cache
from pathlib import Path
from tkinter import ttk
from tkinter.font import Font

from PIL import Image, ImageDraw, ImageFont, ImageTk

RAIL = "#304156"
SELECTED = "#24354C"
ACCENT = "#1890FF"
BLUE = "#1276DC"
SKY = "#77BEFF"
PALE = "#DDEAF8"
MUTED = "#61738B"
INK = "#243852"
SUB = "#4C607A"
EDGE = "#D9E1EB"
BORDER = "#E4EAF1"
WHITE = "#FFFFFF"
BG = "#F2F5F9"
HEAD = "#F5F7FA"
GAIN = "#08765E"
LOSS = "#C23F36"
FONT = "Microsoft YaHei UI"
AA = 3


def pxfont(size, bold=False):
    return (FONT, -int(size), "bold" if bold else "normal")


@lru_cache(maxsize=32)
def face(size, bold=False, numeric=False):
    name = (
        ("seguisb.ttf" if bold else "segoeui.ttf")
        if numeric
        else ("msyhbd.ttc" if bold else "msyh.ttc")
    )
    fonts = Path(os.environ["WINDIR"]) / "Fonts"
    for candidate in (name, "msyh.ttc", "simhei.ttf", "simsun.ttc", "segoeui.ttf"):
        if (fonts / candidate).is_file():
            return ImageFont.truetype(str(fonts / candidate), round(size * AA))
    return ImageFont.load_default(size=round(size * AA))


class Artwork:
    """高分屏小图形。抗锯齿只用于图标和按钮，数据仍以原生文本显示。"""

    def __init__(self, width, height, color):
        self.image = Image.new("RGB", (AA * width, AA * height), color)
        self.pen = ImageDraw.Draw(self.image)

    def photo(self, widget):
        w, h = self.image.size
        return ImageTk.PhotoImage(
            self.image.resize((w // AA, h // AA), Image.Resampling.LANCZOS),
            master=widget,
        )

    def box(self, x, y, w, h, r, fill, edge=None):
        self.pen.rounded_rectangle(
            (x * AA, y * AA, (x + w) * AA - 1, (y + h) * AA - 1),
            radius=r * AA,
            fill=fill,
            outline=edge,
            width=AA,
        )

    def text(self, x, y, value, size, color, bold=False, anchor="m", numeric=False):
        f = face(size, bold, numeric)
        a, b, c, d = self.pen.textbbox((0, 0), value, font=f)
        left = {"m": (a + c) / 2, "l": a, "r": c}[anchor]
        self.pen.text(
            (round(x * AA - left), round(y * AA - (b + d) / 2)),
            value,
            font=f,
            fill=color,
        )

    def icon(self, name, x, y, size, color):
        p = self.pen

        def pt(a, b):
            return (round(AA * (x + size * a / 24)), round(AA * (y + size * b / 24)))

        line = max(3, round(AA * size * 0.072))

        def path(*nodes, width=line):
            points = [pt(*n) for n in nodes]
            p.line(points, fill=color, width=width, joint="curve")
            for u, v in (points[0], points[-1]):
                r = (width - 1) / 2
                p.ellipse((u - r, v - r, u + r, v + r), fill=color)

        def ring(a, b, c, d):
            p.ellipse([pt(a, b), pt(c, d)], outline=color, width=line)

        def block(a, b, c, d):
            p.rounded_rectangle(
                [pt(a, b), pt(c, d)], radius=line, outline=color, width=line
            )

        if name == "logo":
            self.box(x, y, size, size, size * 0.28, ACCENT)
            for nodes, shade in (
                ([(5, 8), (12, 4), (19, 8), (12, 12)], WHITE),
                ([(5, 9.4), (11.4, 13), (11.4, 20), (5, 16.4)], "#C8E4FF"),
                ([(19, 9.4), (12.6, 13), (12.6, 20), (19, 16.4)], "#79BFFF"),
            ):
                p.polygon([pt(*n) for n in nodes], fill=shade)
            path((13.7, 16), (15.3, 17.4), (19.2, 13.2))
        elif name == "all":
            for a in (3, 13):
                for b in (3, 13):
                    block(a, b, a + 8, b + 8)
        elif name in ("clock", "check", "alert", "info"):
            ring(2.4, 2.4, 21.6, 21.6)
            if name == "clock":
                path((12, 7), (12, 12), (15.5, 14.5))
            if name == "check":
                path((7.5, 12), (10.4, 15), (16.5, 9))
            if name in ("alert", "info"):
                path(
                    (12, 7 if name == "alert" else 11),
                    (12, 13 if name == "alert" else 17),
                )
                k = 16.6 if name == "alert" else 7.3
                path((12, k), (12, k + 0.2), width=line + 1)
        elif name == "history":
            p.arc([pt(3, 3), pt(21, 21)], start=205, end=520, fill=color, width=line)
            path((2.8, 3.2), (2.8, 9), (8.3, 9))
            path((12, 7), (12, 12), (15.5, 14.5))
        elif name == "sheets":
            block(7, 3, 21, 17)
            path((7, 8), (20, 8))
            path((12, 8), (12, 17))
            path((3, 7), (3, 21), (17, 21))
        elif name == "folder":
            path((3, 19), (3, 5), (10, 5), (12, 8), (20, 8), (20, 11))
            path((3, 19), (6, 11), (22, 11), (19, 19), (3, 19))
        elif name == "exit":
            path((10, 4), (4, 4), (4, 20), (10, 20))
            path((10, 12), (21, 12))
            path((16, 7), (21, 12), (16, 17))
        elif name == "search":
            ring(3, 3, 18, 18)
            path((16.4, 16.4), (21, 21))
        elif name == "clip":
            # 将三条同心弧与直线连成回形针。
            import math

            nodes = [(5, 6), (5, 16)]

            def arc(cx, cy, r, a, b):
                nodes.extend(
                    (
                        cx + r * math.cos(math.radians(t)),
                        cy + r * math.sin(math.radians(t)),
                    )
                    for t in range(a, b + (1 if b > a else -1), 10 if b > a else -10)
                )

            arc(11, 16, 6, 180, 0)
            nodes.append((17, 6))
            arc(13, 6, 4, 0, -180)
            nodes.append((9, 15.5))
            arc(11, 15.5, 2, 180, 0)
            nodes.append((13, 7))
            path(*[(12 + 0.707 * (a + b - 24), 12 + 0.707 * (a - b)) for a, b in nodes])
        elif name == "file":
            path((5, 21), (5, 3), (14, 3), (20, 9), (20, 21), (5, 21))
            path((14, 3), (14, 9), (20, 9))
            for a, b in ((9, 15), (12, 12), (15, 14)):
                path((a, b), (a, 17))
        elif name == "calendar":
            block(3, 5, 21, 21)
            path((3, 10), (21, 10))
            path((8, 3), (8, 7))
            path((16, 3), (16, 7))
            for a, b in ((8, 14), (12, 14), (16, 14), (8, 17), (12, 17)):
                path((a, b), (a + 0.3, b))
        elif name == "down":
            path((6, 9), (12, 15), (18, 9))
        elif name == "play":
            p.polygon([pt(6, 3), pt(21, 12), pt(6, 21)], fill=color)
        elif name == "pause":
            for a in (8, 16):
                path((a, 5), (a, 19), width=line * 2)


class Action(tk.Button):
    """带图标的原生按钮，保留点击、Tab 焦点、空格键及 invoke 行为。"""

    def __init__(self, parent, title, icon, command, kind="tool"):
        self.surface = parent["bg"]
        super().__init__(
            parent,
            text=title,
            command=command,
            bg=self.surface,
            activebackground=self.surface,
            relief="flat",
            bd=0,
            highlightthickness=0,
            padx=0,
            pady=0,
            cursor="hand2",
            takefocus=True,
            compound="none",
        )
        self.kind, self.symbol = kind, icon
        self.num = None
        self.selected = self.hover = self.focused = False
        self._signature = None
        for seq, field, value in (
            ("<Enter>", "hover", True),
            ("<Leave>", "hover", False),
            ("<FocusIn>", "focused", True),
            ("<FocusOut>", "focused", False),
        ):
            self.bind(seq, lambda e, k=field, v=value: self.change(**{k: v}))
        self.bind("<Return>", lambda e: self.invoke())
        self.bind("<Configure>", lambda e: self.draw())
        self._photo = None

    def change(self, **attrs):
        text = attrs.pop("text", None)
        if text is not None and self["text"] != text:
            self.configure(text=text)
        for k, v in attrs.items():
            setattr(self, k, v)
        self.draw()

    def draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        title = self["text"]
        state = (
            w,
            h,
            title,
            self.symbol,
            self.num,
            self.selected,
            self.hover,
            self.focused,
        )
        if min(w, h) < 8 or self._signature == state:
            return
        self._signature = state
        pic = Artwork(w, h, self.surface)
        side = self.kind == "side"
        main = self.kind == "main"
        period = self.kind == "month"
        run = self.kind == "run"
        if side:
            fill = SELECTED if self.selected else ("#2D3D51" if self.hover else RAIL)
            fg = WHITE if self.selected or self.hover else PALE
            border = None
        elif main:
            fill, fg, border = ("#0D64BD" if self.hover else BLUE), WHITE, None
        elif period:
            fill, fg, border = WHITE, (BLUE if self.hover else INK), None
        else:
            fill = "#EAF4FF" if self.hover else WHITE
            fg = BLUE if run or self.hover else INK
            border = ACCENT if self.hover else ("#A9CDF2" if run else EDGE)
        if self.focused:
            border = SKY if side else ACCENT
        pic.box(0, 0, w, h, round(h * 0.18), fill, border)
        y = h / 2
        if side:
            size = min(round(h * 0.37), round(w * 0.115))
            pad = round(w * 0.073)
            ico = round(size * 1.22)
            if self.selected:
                pic.box(
                    0,
                    round(h * 0.22),
                    max(3, round(h * 0.065)),
                    round(h * 0.56),
                    1,
                    ACCENT,
                )
            pic.icon(
                self.symbol, pad, y - ico / 2, ico, SKY if self.selected else "#BFCBD9"
            )
            pic.text(
                pad + ico + round(size * 0.6), y, title, size, fg, self.selected, "l"
            )
            if self.num is not None:
                count_color = (
                    "#FFD284"
                    if self.symbol == "alert" and self.num
                    else (SKY if self.selected else "#BFCBD9")
                )
                pic.text(w - pad, y, str(self.num), size, count_color, True, "r", True)
        else:
            size = round(h * (0.48 if period else 0.38 if run else 0.355))
            while (
                size > 11
                and face(size, True).getlength(title) / AA
                + size * (3.8 if period else 2.25)
                > w
            ):
                size -= 1
            ico = round(size * (1.15 if period else 1.26))
            space = round(size * 0.5)
            tw = face(size, True).getlength(title) / AA
            left = round((w - ico - space - tw) / 2) if not period else 2
            pic.icon(self.symbol, left, y - ico / 2, ico, BLUE if period else fg)
            pic.text(left + ico + space, y, title, size, fg, True, "l")
            if period:
                pic.icon(
                    "down",
                    left + ico + 2 * space + tw,
                    y - size * 0.42,
                    size * 0.84,
                    SUB,
                )
        self._photo = pic.photo(self)
        self.configure(image=self._photo)


class WarehouseTable(ttk.Treeview):
    """用原生 Treeview 管理表项、列宽、键盘和滚动；可见行单独着色。"""

    def __init__(self, parent, desk, headers):
        super().__init__(
            parent,
            columns=headers,
            show="headings",
            height=6,
            selectmode="browse",
            style="Warehouse.Treeview",
            takefocus=True,
        )
        self.desk = desk
        self.cols = headers
        self.normal = Font(font=pxfont(14))
        self.small = Font(font=pxfont(13))
        self.status = Font(font=pxfont(13))
        self.hover = ""
        self.pad = 9
        self.empty = tk.Label(
            self, bg=WHITE, fg=MUTED, bd=0, padx=0, pady=0, font=pxfont(14)
        )
        self._pending = None
        self._width = None
        self._metrics = None
        self._top = 0
        self._style = ttk.Style(self)
        for i, col in enumerate(headers):
            anchor = "w" if i in (0, 6) else "center" if i == 1 else "e"
            self.heading(col, text=col, anchor=anchor)
            self.column(col, width=80, minwidth=45, anchor=anchor, stretch=False)
        self.body = tk.Canvas(
            self,
            bg=WHITE,
            bd=0,
            highlightthickness=0,
            takefocus=False,
            width=1,
            height=1,
        )
        self.body.bind("<Motion>", self.point)
        self.body.bind("<Leave>", lambda e: self.highlight(""))
        self.body.bind("<Button-1>", self.pick)
        self.body.bind("<B1-Motion>", self.pick)
        self.body.bind("<Double-1>", self.open)
        self.body.bind("<MouseWheel>", self.wheel)
        self.bind("<Double-1>", desk.detail)
        self.bind("<Return>", desk.detail)
        self.bind("<<TreeviewSelect>>", self.schedule)
        self.bind("<B1-Motion>", self.schedule)
        self.bind("<ButtonRelease-1>", self.after_drag)
        self.bind("<Configure>", self.reflow)
        self.bind("<Map>", self.schedule)
        self.bind("<Destroy>", self.dispose)
        self.bind("<FocusIn>", self.schedule)
        self.bind("<FocusOut>", self.schedule)
        self.scroll = ttk.Scrollbar(
            parent,
            orient="vertical",
            command=self.yview,
            style="List.Vertical.TScrollbar",
        )
        self.scroll.pack(side="right", fill="y")
        self.scroll.bind("<MouseWheel>", self.wheel)
        self.configure(yscrollcommand=self.scrolled)
        self.pack(fill="both", expand=True)

    def dispose(self, event):
        if self._pending is not None:
            self.after_cancel(self._pending)

    def scrolled(self, first, last):
        self.scroll.set(first, last)
        self.schedule()

    def schedule(self, event=None):
        if self._pending is None:
            self._pending = self.after_idle(self.paint)

    def row_at(self, event):
        return self.identify_row(event.y + self._top)

    def highlight(self, iid):
        if iid != self.hover:
            self.hover = iid
            self.schedule()

    def point(self, event):
        self.highlight(self.row_at(event))

    def pick(self, event):
        iid = self.row_at(event)
        if iid:
            self.focus_set()
            self.focus(iid)
            self.selection_set(iid)
            self.highlight(iid)

    def open(self, event):
        if self.row_at(event):
            self.pick(event)
            self.desk.detail()

    def wheel(self, event):
        if event.delta:
            self.highlight("")
            step = max(1, round(abs(event.delta) / 120 * 3))
            self.yview_scroll(-step if event.delta > 0 else step, "units")
        return "break"

    def after_drag(self, event):
        if self.identify_region(event.x, event.y) in ("separator", "heading"):
            self.desk.resize(event)
        self.schedule()

    def reflow(self, event):
        w = event.width
        if w < 200 or (w, event.height) == self._width:
            self.schedule()
            return
        self._width = w, event.height
        scale = max(0.96, min(self.desk.ui.scale, w / 875))
        small = w < 790 * scale
        normal = max(12, round((13 if small else 14) * scale))
        minor = max(12, round((12 if small else 13) * scale))
        desired = max(36, round(46 * min(scale, self.desk.ui.k)))
        # 留出表头和分隔线，缩放后优先显示完整行。
        available = max(desired, event.height - round(39 * scale) - 2)
        row = max(33, available // max(1, round(available / desired)))
        pad = max(4, round((5 if small else 9) * scale))
        self.pad = pad
        self.row = row
        spec = (normal, minor, row, pad)
        if spec != self._metrics:
            self._metrics = spec
            self.normal.configure(size=-normal)
            self.small.configure(size=-minor)
            self.status.configure(size=-minor)
            style = self._style
            style.configure("Warehouse.Treeview", font=pxfont(normal), rowheight=row)
            style.configure(
                "Warehouse.Treeview.Heading",
                font=pxfont(minor, True),
                padding=(pad, round(10 * scale)),
            )
        ratios = (0.201, 0.098, 0.12, 0.12, 0.11, 0.11)
        widths = [round(w * r) for r in ratios]
        widths.append(w - sum(widths))
        for i, (col, amount) in enumerate(zip(self.cols, widths)):
            minimum = round((80 if i in (0, 6) else 52 if i == 1 else 61) * scale)
            self.column(col, width=amount, minwidth=minimum, stretch=(i == 6))
        self.desk.resize(event)
        self.schedule()

    def paint(self):
        self._pending = None
        if self._metrics is None or not self.winfo_ismapped():
            return
        children = self.get_children()
        if not children:
            self.body.place_forget()
            if self.desk.entries:
                msg = (
                    "未找到匹配的仓库"
                    if self.desk.search.get().strip()
                    else (
                        "已收仓库的分表已齐全"
                        if self.desk.sel == "缺分表"
                        else "暂无符合条件的仓库"
                    )
                )
                self.empty.configure(text=msg)
                self.empty.place(relx=0.5, rely=0.52, anchor="center")
            return
        self.empty.place_forget()
        first = round(self.yview()[0] * len(children))
        if first >= len(children):
            return
        bounds = [self.bbox(children[first], c) for c in self.cols]
        if not all(bounds):
            return
        self._top = bounds[0][1]
        area = self.winfo_height() - self._top
        if area <= 0:
            return
        canvas = self.body
        canvas.place(x=0, y=self._top, relwidth=1, height=area)
        canvas.delete("all")
        selected = set(self.selection())
        header_pad = self.pad
        w = self.winfo_width()
        h = self.row
        for index, iid in enumerate(children[first : first + area // h]):
            values = self.item(iid, "values")
            y = index * h
            center = y + h // 2
            fill = (
                "#E2F0FF"
                if iid in selected
                else "#F2F8FE"
                if iid == self.hover
                else WHITE
            )
            canvas.create_rectangle(0, y, w, y + h, outline="", fill=fill)
            canvas.create_line(0, y + h - 1, w, y + h - 1, fill=BORDER)
            if iid in selected:
                canvas.create_rectangle(0, y, 3, y + h - 1, outline="", fill=ACCENT)
            for col, (value, rect) in enumerate(zip(values, bounds)):
                left, _, width, _ = rect
                s = str(value).strip()
                color = INK
                font = self.normal
                anchor = "e"
                x = left + width - header_pad
                if col == 1:
                    color = {"已收": GAIN, "待确认": "#AD590A", "缺分表": LOSS}.get(
                        s, MUTED
                    )
                    radius = max(3, round(h * 0.073))
                    gap = 2 * radius
                    text_width = self.status.measure(s)
                    x = left + (width - text_width - gap - 2 * radius) // 2
                    canvas.create_oval(
                        x,
                        center - radius,
                        x + 2 * radius,
                        center + radius,
                        fill="#95A7BC" if s == "待收" else color,
                        outline="",
                    )
                    x += 2 * radius + gap
                    anchor, font = "w", self.status
                elif col in (0, 6):
                    x = left + header_pad + max(3, header_pad // 2)
                    anchor = "w"
                    if col == 6 or values[1] == "待收":
                        color = SUB
                    if col == 6:
                        font = self.small
                    s = self.desk.ui.fit(s, font, left + width - x - 4)
                elif s == "—":
                    color = "#95A7BC"
                elif col == 4 and s not in ("0", "", "0.0"):
                    color = GAIN
                elif col == 5 and s not in ("0", "", "0.0"):
                    color = LOSS
                if col in (2, 3, 4, 5) and font.measure(s) > width - header_pad - 2:
                    font = self.small
                    s = self.desk.ui.fit(s, font, width - header_pad - 2)
                canvas.create_text(
                    x, center, text=s, anchor=anchor, font=font, fill=color
                )


class Dashboard:
    """只负责主窗口的布局和视觉状态，数据及操作由现有 Desk 提供。"""

    def __init__(self, desk, headers, open_inbox, open_home):
        self.desk = desk
        desk.ui = self
        self.w = w = desk.w
        self.scale = min(
            1.55, max(1.0, w.winfo_fpixels("1i") / 96), w.winfo_screenheight() / 862
        )
        self.scale = max(0.96, self.scale)
        self._geometry = None
        self._counts = (0, 0, 0)
        self._state = ""
        self._message = ""
        self._tip = None
        self._tip_event = None
        self.buttons = {}
        w.configure(bg=BG)
        work = wintypes.RECT()
        if not ctypes.windll.user32.SystemParametersInfoW(48, 0, ctypes.byref(work), 0):
            work = wintypes.RECT(0, 0, w.winfo_screenwidth(), w.winfo_screenheight())
        available_w = work.right - work.left
        available_h = work.bottom - work.top
        width = min(round(1135 * self.scale), available_w - 36)
        height = min(round(780 * self.scale), available_h - round(58 * self.scale))
        w.minsize(min(885, width), min(570, height))
        x = work.left + max(0, (available_w - width) // 2 - 8)
        y = work.top + max(0, (available_h - height - round(38 * self.scale)) // 2)
        w.geometry(f"{width}x{height}+{x}+{y}")
        style = ttk.Style(w)
        style.theme_use("clam")
        style.configure("TEntry", padding=6)
        style.configure("TCombobox", padding=5)
        style.layout("Warehouse.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.configure(
            "Warehouse.Treeview",
            background=WHITE,
            fieldbackground=WHITE,
            foreground=INK,
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "Warehouse.Treeview.Heading",
            background=HEAD,
            foreground=SUB,
            borderwidth=0,
            bordercolor=HEAD,
            lightcolor=HEAD,
            darkcolor=HEAD,
            relief="flat",
        )
        style.map("Warehouse.Treeview.Heading", background=[("active", HEAD)])
        style.map(
            "Warehouse.Treeview",
            background=[("selected", "#E2F0FF")],
            foreground=[("selected", INK)],
        )
        style.layout(
            "List.Vertical.TScrollbar",
            [
                (
                    "Vertical.Scrollbar.trough",
                    {
                        "sticky": "ns",
                        "children": [
                            (
                                "Vertical.Scrollbar.thumb",
                                {"expand": "1", "sticky": "nswe"},
                            )
                        ],
                    },
                )
            ],
        )
        style.configure(
            "List.Vertical.TScrollbar",
            width=max(9, round(self.scale * 9)),
            arrowsize=11,
            gripcount=0,
            troughcolor=HEAD,
            background="#B1C2D6",
            bordercolor=HEAD,
            darkcolor="#B1C2D6",
            lightcolor="#B1C2D6",
            relief="flat",
            borderwidth=0,
        )
        style.map("List.Vertical.TScrollbar", background=[("active", "#93A9C1")])
        self.side = tk.Frame(w, bg=RAIL)
        self.brand = tk.Label(self.side, bg=RAIL, bd=0, padx=0, pady=0)
        self.meter = tk.Label(self.side, bg=RAIL, bd=0, padx=0, pady=0)
        self.separator = tk.Frame(self.side, bg="#526174")
        self.top = tk.Frame(w, bg=WHITE)
        self.line = tk.Frame(w, bg=BORDER)
        self.period = desk.period = Action(
            self.top, "", "calendar", desk.switch, "month"
        )
        desk.btnrun = Action(self.top, "暂停监听", "pause", desk.toggle, "run")
        self.dot = desk.dot = tk.Label(self.top, bg=WHITE, bd=0, padx=0, pady=0)
        self.tray = tk.Frame(w, bg=BG)
        for key, text, sym, cmd in [
            ("report", "打开月报", "file", desk.show_report),
            ("inbox", "打开待汇总", "folder", open_inbox),
        ]:
            self.buttons[key] = Action(
                self.tray, text, sym, cmd, "main" if key == "report" else "tool"
            )
        desk.filters = {}
        for name, sym in [
            ("全部", "all"),
            ("待收", "clock"),
            ("已收", "check"),
            ("缺分表", "sheets"),
        ]:
            desk.filters[name] = Action(
                self.side, name, sym, lambda k=name: desk.filter(k), "side"
            )
        desk.reviewbtn = Action(self.side, "待确认", "alert", desk.review, "side")
        self.options = (*desk.filters.values(), desk.reviewbtn)
        self.foot_buttons = (
            Action(self.side, "处理记录", "history", desk.events, "side"),
            Action(self.side, "工作目录", "folder", open_home, "side"),
            Action(self.side, "退出监听", "exit", desk.exit_all, "side"),
        )
        self.search_box = tk.Label(self.tray, bd=0, padx=0, pady=0, bg=BG)
        desk.search = tk.StringVar(w)
        self.entry = tk.Entry(
            self.search_box,
            textvariable=desk.search,
            bg=WHITE,
            fg=INK,
            insertbackground=INK,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.hint = tk.Label(
            self.search_box,
            text="查找仓库",
            anchor="w",
            bg=WHITE,
            fg=MUTED,
            bd=0,
            padx=0,
            pady=0,
        )
        for widget in (self.search_box, self.hint):
            widget.bind("<Button-1>", lambda e: self.entry.focus_set())
            widget.configure(cursor="xterm")
        self.entry.bind("<FocusIn>", lambda e: self.paint_search(True))
        self.entry.bind("<FocusOut>", lambda e: self.paint_search(False))
        self.pane = tk.Frame(w, bg=BORDER, highlightthickness=0, bd=0, padx=1, pady=1)
        desk.tree = WarehouseTable(self.pane, desk, headers)
        desk.note_font = desk.tree.small
        desk.search.trace_add("write", self.searched)
        self.info = tk.Label(w, bg=BG, bd=0, padx=0, pady=0, cursor="question_arrow")
        self.message = desk.message = tk.Label(
            w,
            text="",
            fg=MUTED,
            bg=BG,
            anchor="w",
            justify="left",
            bd=0,
            padx=0,
            pady=0,
        )
        self.explanation = (
            "关闭此窗口后继续监听。月报打开时会等待，保存并关闭月报后自动续填。"
        )
        for widget in (self.info, self.message):
            widget.bind("<Enter>", self.queue_help)
            widget.bind("<Leave>", self.hide_help)
        self.info.bind("<Button-1>", self.show_help)
        w.bind("<Configure>", self.layout, add="+")
        w.bind("<Unmap>", self.hide_help, add="+")
        w.bind("<Control-f>", self.focus_search, add="+")
        w.bind("<F1>", self.show_help, add="+")
        w.bind("<Escape>", self.hide_help, add="+")

    @staticmethod
    def fit(text, font, width):
        if font.measure(text) <= width:
            return text
        lo, hi = 0, len(text)
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if font.measure(text[:mid] + "…") <= width:
                lo = mid
            else:
                hi = mid - 1
        return text[:lo] + "…"

    def focus_search(self, event):
        self.entry.focus_set()
        self.entry.selection_range(0, tk.END)
        return "break"

    def searched(self, *_):
        self.paint_search(self.w.focus_get() == self.entry)
        self.desk.render()
        self.desk.tree.yview_moveto(0)

    def queue_help(self, event):
        self.hide_help()
        self._tip_event = self.w.after(400, self.show_help)

    def hide_help(self, event=None):
        if (
            event is not None
            and event.type == tk.EventType.Unmap
            and event.widget is not self.w
        ):
            return
        if self._tip_event:
            self.w.after_cancel(self._tip_event)
            self._tip_event = None
        if self._tip:
            tip = self._tip
            self._tip = None
            tip.destroy()

    def show_help(self, event=None):
        self.hide_help()
        tip = self._tip = tk.Toplevel(self.w)
        tip.withdraw()
        tip.overrideredirect(True)
        tip.configure(background=EDGE)
        tk.Label(
            tip,
            text=self.message["text"] + "\n" + self.explanation,
            bg=WHITE,
            fg=INK,
            padx=12,
            pady=9,
            justify="left",
            wraplength=510,
            font=pxfont(round(13 * self.scale)),
        ).pack(padx=1, pady=1)
        tip.update_idletasks()
        left = max(
            0,
            min(
                self.info.winfo_rootx(),
                self.w.winfo_screenwidth() - tip.winfo_reqwidth() - 8,
            ),
        )
        top = self.info.winfo_rooty() - tip.winfo_reqheight() - 6
        tip.geometry(f"+{left}+{max(0, top)}")
        tip.deiconify()
        self._tip_event = self.w.after(6500, self.hide_help)

    @staticmethod
    def put(widget, pic):
        widget._photo = pic.photo(widget)
        widget.configure(image=widget._photo)

    def layout(self, event):
        if event.widget is not self.w:
            return
        w, h = event.width, event.height
        if (w, h) == self._geometry or w < 640 or h < 500:
            return
        self._geometry = w, h
        self.hide_help()
        # 窄窗口优先保留表格、全部筛选和底部三个操作。
        sx = min(self.scale, w / 860)
        sy = min(self.scale, h / 725)
        k = max(0.72, min(sx, sy))
        self.k = k
        P = lambda v: round(k * v)
        slim = w < 960 * sx
        side = round((156 if slim else 178) * min(sx, k * 1.12))
        side = max(144, side)
        margin = P(10 if slim else 15)
        head = P(64)
        tools = P(71)
        self.side.place(x=0, y=0, width=side, height=h)
        self.top.place(x=side, y=0, width=w - side, height=head)
        self.line.place(x=side, y=head - 1, width=w - side, height=1)
        self.period.place(x=margin, y=(head - P(38)) // 2, width=P(192), height=P(38))
        runwidth = P(109)
        self.desk.btnrun.place(
            x=w - side - margin - runwidth,
            y=(head - P(35)) // 2,
            width=runwidth,
            height=P(35),
        )
        self.dotw, self.doth = P(78), P(26)
        self.dot.place(
            x=w - side - margin - runwidth - P(13) - self.dotw,
            y=(head - self.doth) // 2,
            width=self.dotw,
            height=self.doth,
        )
        self.status(self._state, force=True)
        left = side + margin
        available = w - side - 2 * margin
        self.tray.place(x=left, y=head, width=available, height=tools)
        bh = P(37)
        bx = available
        for name, length in (("report", 106), ("inbox", 120)):
            bw = P(length)
            bx -= bw
            self.buttons[name].place(x=bx, y=(tools - bh) // 2, width=bw, height=bh)
            bx -= P(9)
        self.search_size = (
            max(100, min(max(P(163), round(available * 0.26)), P(315), bx - P(8))),
            bh,
        )
        self.search_box.place(
            x=0, y=(tools - bh) // 2, width=self.search_size[0], height=bh
        )
        self.paint_search(self.w.focus_get() == self.entry)
        # 进度环、统计、所有入口都随可用高度布局。
        pad = P(10 if slim else 13)
        inner = side - 2 * pad
        logo = Artwork(inner, head, RAIL)
        ic = P(32)
        logo.icon("logo", P(4), (head - ic) // 2, ic, WHITE)
        logo.text(
            ic + P(13),
            head / 2,
            "盘点助手",
            min(P(19), round((inner - ic - P(14)) / 4)),
            WHITE,
            True,
            "l",
        )
        self.brand.place(x=pad, y=0, width=inner, height=head)
        self.put(self.brand, logo)
        action_h = P(41)
        gap = P(5)
        limit = h - P(12) - 3 * action_h - P(14)
        bottom = limit
        for i, button in enumerate(self.foot_buttons):
            if i == 1:
                self.separator.place(x=pad, y=bottom + P(7), width=inner, height=1)
                bottom += P(14)
            button.place(x=pad, y=bottom, width=inner, height=action_h)
            bottom += action_h
        meter_h = max(P(150), min(P(212), limit - head - 5 * (action_h + gap) - P(21)))
        self.meter_size = inner, meter_h
        self.meter.place(x=pad, y=head, width=inner, height=meter_h)
        self.paint_meter()
        y = head + meter_h + P(16)
        for control in self.options:
            control.place(x=pad, y=y, width=inner, height=action_h)
            y += action_h + gap
        self.inset = (left, head + tools, available, h)
        icon = P(16)
        image = Artwork(icon, icon, BG)
        image.icon("info", 0, 0, icon, MUTED)
        self.put(self.info, image)
        self.set_message(self._message, force=True)

    def set_message(self, text, force=False):
        if self._message == text and not force:
            return
        self._message = text
        if not self._geometry:
            self.message.configure(text=text)
            return
        left, top, width, h = self.inset
        icon = round(self.k * 16)
        margin = round(self.k * 8)
        self.message.configure(
            text=text,
            font=pxfont(round(12.5 * self.k)),
            wraplength=width - icon - margin - 5,
        )
        foot = max(round(self.k * 46), self.message.winfo_reqheight() + margin * 2)
        self.pane.place(x=left, y=top, width=width, height=h - top - foot)
        self.info.place(x=left, y=h - (foot + icon) // 2, width=icon, height=icon)
        self.message.place(
            x=left + icon + margin, y=h - foot, width=width - icon - margin, height=foot
        )

    def paint_search(self, focus):
        if not self._geometry:
            return
        w, h = self.search_size
        pic = Artwork(w, h, BG)
        pic.box(0, 0, w, h, round(h * 0.18), WHITE, ACCENT if focus else EDGE)
        s = round(h * 0.47)
        pic.icon("search", round(h * 0.28), (h - s) / 2, s, MUTED)
        self.put(self.search_box, pic)
        spec = dict(x=h, y=3, width=w - h - 8, height=h - 6)
        for widget in (self.entry, self.hint):
            widget.configure(font=pxfont(round(13.5 * self.k)))
        self.entry.place(**spec)
        if focus or self.desk.search.get():
            self.hint.place_forget()
        else:
            self.hint.place(**spec)

    def select(self, name):
        for label, b in self.desk.filters.items():
            b.change(selected=label == name)

    def counts(self, received, total, missing):
        self._counts = received, total, missing
        for b, n in zip(
            self.desk.filters.values(), (total, total - received, received, missing)
        ):
            b.change(num=n)
        self.paint_meter()

    def paint_meter(self):
        if not self._geometry:
            return
        n, total, _ = self._counts
        w, h = self.meter_size
        P = lambda v: round(self.k * v)
        ratio = n / total if total else 0
        pic = Artwork(w, h, RAIL)
        pic.box(0, 0, w, 1, 0, "#526174")
        pic.box(0, h - 1, w, 1, 0, "#526174")
        d = max(P(62), min(P(106), w - P(4), h - P(99)))
        y = max(4, (h - d - P(68)) // 2)
        x = (w - d) // 2
        rect = (x * AA, y * AA, (x + d) * AA - 1, (y + d) * AA - 1)
        pic.pen.ellipse(rect, outline="#485B71", width=P(7) * AA)
        if n:
            pic.pen.arc(rect, -90, -90 + 360 * ratio, fill=SKY, width=P(7) * AA)
        number = str(round(ratio * 100))
        sz = round(d * 0.27)
        a = face(sz, True, True).getlength(number) / AA
        b = face(round(sz * 0.58), True, True).getlength("%") / AA
        pic.text((w - a - b) / 2, y + d * 0.405, number, sz, WHITE, True, "l", True)
        pic.text(
            (w + a - b) / 2 + 1,
            y + d * 0.448,
            "%",
            round(sz * 0.58),
            WHITE,
            True,
            "l",
            True,
        )
        pic.text(w / 2, y + d * 0.675, "收表进度", min(P(12), round(d * 0.14)), PALE)
        pad = max(4, round(w * 0.059))
        for i, (name, num, suffix) in enumerate(
            (("已收", n, f" / {total} 仓"), ("待收", total - n, " 仓"))
        ):
            cy = h - P(55 if i == 0 else 27)
            fs = min(P(13), round(w * 0.1))
            pic.text(pad, cy, name, fs, PALE, anchor="l")
            pic.text(w - pad, cy, suffix, fs, PALE, anchor="r")
            off = face(fs).getlength(suffix) / AA
            pic.text(
                w - pad - off - 1,
                cy,
                str(num),
                P(16),
                WHITE if i else SKY,
                True,
                "r",
                True,
            )
        self.put(self.meter, pic)

    def status(self, state, force=False):
        if self._state == state and not force:
            return
        self._state = state
        active = state == "监听中"
        self.desk.btnrun.change(
            text="暂停监听" if active else "启动监听",
            symbol="pause" if active else "play",
        )
        if not self._geometry:
            return
        color, fill = (GAIN, "#E5F7EE") if active else ("#9E5408", "#FFF3DC")
        w, h = self.dotw, self.doth
        pic = Artwork(w, h, WHITE)
        pic.box(0, 0, w, h, h // 2, fill)
        pic.icon("check" if active else "pause", w * 0.12, h * 0.22, h * 0.56, color)
        pic.text(w * 0.61, h * 0.5, state or "准备中", round(h * 0.46), color, True)
        self.dot.configure(text=state)
        self.put(self.dot, pic)
