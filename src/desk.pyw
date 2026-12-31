"""盘点助手。从虚拟环境启动桌面窗口。"""

import os
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ctypes
import json
import shutil
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, simpledialog, ttk

from books import (
    APP,
    BASE,
    complete,
    digest,
    dump,
    inbox,
    load,
    paths,
    reports,
    snapshot,
    stamp,
    validate_month,
    workdir,
)
from dashboard import BG, WHITE, Dashboard
from dashboard import BLUE as TEAL
from dashboard import INK as DARK
from dashboard import MUTED as FADE
from dashboard import RAIL as NAV
from inbound import KEYS, number
from pages import source_titles, tabname
from timing import readable
from worker import current, heartbeat, incoming, paused, queue, review_records, running

FONT = "Microsoft YaHei UI"


def font(n, b=False):
    return (FONT, n, "bold" if b else "normal")


def label(p, s, size=10, color=DARK, b=False, **kw):
    return tk.Label(
        p, text=s, fg=color, bg=p.cget("bg"), font=font(size, b), bd=0, **kw
    )


def btn(p, s, cmd, style="light", small=False):
    a, b = {
        "light": ("#E6EEF9", DARK),
        "teal": (TEAL, WHITE),
        "nav": (NAV, WHITE),
        "white": (WHITE, DARK),
        "gold": ("#FFEBC6", "#754700"),
    }[style]
    widget = tk.Button(
        p,
        text=s,
        font=font(9 if small else 10, True),
        relief="flat",
        overrelief="flat",
        bd=0,
        bg=a,
        fg=b,
        activebackground="#D5E9FF",
        activeforeground=NAV,
        padx=12 if small else 16,
        pady=6 if small else 8,
        cursor="hand2",
        command=cmd,
    )
    return widget


def money(x):
    return (
        f"{x:,}" if isinstance(x, (float, int)) else (str(x) if x is not None else "—")
    )


def run_service(root):
    stop = root / "记录" / "停止"
    stop.unlink(missing_ok=True)
    if running(root):
        return
    interpreter = Path(sys.executable).with_name("pythonw.exe")
    subprocess.Popen(
        [str(interpreter), "-I", "-B", str(APP / "worker.py")],
        cwd=APP,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=subprocess.CREATE_NO_WINDOW | subprocess.CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
    )


def open_path(p):
    try:
        os.startfile(str(p))
    except OSError as e:
        messagebox.showerror("打开失败", str(e))


class Desk:
    def __init__(self, window, root=BASE, testing=False):
        self.w, self.root, self.testing = window, root, testing
        self.summary_rows = []
        self.titles = set()
        self.review_names = set()
        self.review_month = None
        self.review_rows = {}
        self.sync_dialog = None
        self.entries = {}
        self.sel = "全部"
        self.ticket = None
        self.mark = None
        self.waiting = []
        self.month = current(root)
        w = self.w
        w.title("盘点助手")
        w.configure(bg=BG)
        w.option_add("*Font", font(10))
        self.w.report_callback_exception = self.trap
        Dashboard(
            self,
            ("仓库", "状态", *KEYS, "差异分析"),
            lambda: open_path(inbox(root)),
            lambda: open_path(workdir(root)),
        )
        w.bind("<Destroy>", self.release_timers, add="+")
        if not testing:
            run_service(root)
        self.filter("全部")
        self.refresh()

    def release_timers(self, event):
        if event.widget is self.w:
            for key in ("refresh_timer", "pending_resize"):
                token = getattr(self, key, None)
                if token:
                    self.w.after_cancel(token)

    def trap(self, typ, exc, tb):
        messagebox.showerror("未完成", str(exc), parent=self.w)

    def show_report(self):
        open_path(paths(self.root, self.month))

    def filter(self, key):
        self.sel = key
        self.ui.select(key)
        self.render()
        self.tree.yview_moveto(0)

    def resize(self, event):
        if hasattr(self, "pending_resize"):
            self.w.after_cancel(self.pending_resize)
        self.pending_resize = self.w.after(120, self.render)

    def short_note(self, value):
        width = max(40, self.tree.column("差异分析", "width") - 3 * self.tree.pad)
        return self.ui.fit(value, self.note_font, width)

    def render(self):
        position = self.tree.yview()
        selected = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for name, r in self.entries.items():
            done = complete(r)
            missing = done and tabname(name) not in self.titles
            if self.sel == "缺分表" and not missing:
                continue
            if self.sel == "已收" and not done or self.sel == "待收" and done:
                continue
            if self.search.get().strip().casefold() not in name.casefold():
                continue
            note = self.short_note("  ".join(r["note"].splitlines()))
            state = (
                "待确认"
                if name in self.review_names
                else ("缺分表" if missing else ("已收" if done else "待收"))
            )
            self.tree.insert(
                "",
                tk.END,
                iid=name,
                values=(
                    "  " + name,
                    state,
                    *map(money, r["values"]),
                    "     " + (note or ""),
                ),
                tags=("done" if done else "waiting",),
            )
        if selected and self.tree.exists(selected[0]):
            self.tree.selection_set(selected)
            self.tree.focus(selected[0])
        if position:
            self.tree.yview_moveto(position[0])
        self.tree.schedule()

    def detail(self, event=None):
        selected = self.tree.selection()
        if not selected:
            return
        rec = self.entries[selected[0]]
        nums = "    ".join(k + "  " + money(v) for k, v in zip(KEYS, rec["values"]))
        memo = rec["note"] or ""
        if rec["name"] in self.review_names:
            memo += "\n\n该仓有待确认的附件，当前显示月报原值。"
        title = tabname(rec["name"])
        sheet_text = (
            "月报分表    " + title if title in self.titles else "月报中尚无该仓库分表"
        )
        values = self.summary_rows[rec["row"] - 1]

        def display(v, fmt):
            if hasattr(v, "strftime"):
                return v.strftime(fmt)
            return str(v or "未填写")

        title_info = (
            "盘点日期  "
            + display(values[8], "%Y-%m-%d")
            + "     开始  "
            + display(values[5], "%H:%M")
            + "     结束  "
            + display(values[6], "%H:%M")
        )
        messagebox.showinfo(
            rec["name"],
            title_info + "\n\n" + nums + "\n\n" + sheet_text + "\n\n差异分析\n" + memo,
            parent=self.w,
        )

    def refresh_reviews(self):
        month = self.month
        rows = {
            p: row for p, row, absent in review_records(self.root, month) if not absent
        }
        if self.review_month == month and self.review_rows == rows:
            return
        self.review_month = month
        self.review_rows = rows
        self.waiting = list(rows)
        self.review_names = {
            item.get("name") for row in rows.values() for item in row.get("items", [])
        }
        self.reviewbtn.change(num=len(rows))
        if self.sync_dialog:
            self.sync_dialog()
        self.render()

    def refresh(self):
        try:
            root = self.root
            self.month = current(root)
            m = self.month
            self.period.change(text=m[:4] + " 年 " + str(int(m[-2:])) + " 月")
            self.refresh_reviews()
            report = paths(root, m)
            marker = (m, report.stat().st_mtime_ns, report.stat().st_size)
            if self.mark != marker:
                self.entries, self.summary_rows, layout = snapshot(report.read_bytes())
                self.titles = {k for k, state in layout if state == "visible"}
                n = sum(complete(x) for x in self.entries.values())
                total = len(self.entries)
                nmiss = sum(
                    complete(r) and tabname(name) not in self.titles
                    for name, r in self.entries.items()
                )
                self.ui.counts(n, total, nmiss)
                self.mark = marker
                self.render()
            live = running(root) if not self.testing else False
            hold = paused(root).exists()
            self.ui.status(
                "监听中" if live and not hold else ("已暂停" if hold else "未启动")
            )
            try:
                status = load(heartbeat(root), {})
                msg = status.get("msg", "正在启动监听")
            except OSError:
                msg = "监听中，暂时无法读取状态，稍后自动刷新。"
            if hold:
                msg = "自动汇总已暂停，已下载的附件将在恢复后处理。"
            elif not live:
                msg = "可点击右上角的启动监听按钮。"
            elif msg.startswith("监听中，等待"):
                msg = "按明细逐行复算四项，汇总和仓库分表同步更新。待确认的仓库暂保留原记录。"
            if self.ticket:
                reply = load(root / "记录" / "回复.json", {})
                if reply.get("id") == self.ticket:
                    self.ticket = None
                    (messagebox.showinfo if reply["ok"] else messagebox.showwarning)(
                        "盘点助手", reply["msg"], parent=self.w
                    )
                else:
                    msg = "正在处理请求，请稍候…"
            self.ui.set_message(msg[:160])
        except Exception as e:
            self.ui.set_message(
                "读取月报时遇到问题，请确认工作副本仍在月度报告目录。" + str(e)[:112]
            )
        finally:
            self.refresh_timer = self.w.after(1800, self.refresh)

    def add(self):
        names = filedialog.askopenfilenames(
            title="选择仓库盘点附件（保留原文件）",
            parent=self.w,
            filetypes=[("Excel 附件", "*.xlsx *.xls *.xlsm")],
        )
        if not names:
            return
        for p in map(Path, names):
            if (
                p.name.startswith(("~", "."))
                or p.parent.resolve() == inbox(self.root).resolve()
            ):
                continue
            if p.parent.resolve() in (reports(self.root).resolve(), APP.resolve()):
                messagebox.showwarning("请选仓库附件", "不能把月度报告作为仓库附件。")
                continue
            dest = inbox(self.root) / p.name
            if dest.exists():
                dest = dest.with_name(stamp() + " " + p.name)
            tmp = dest.with_name("." + stamp() + ".tmp")
            try:
                shutil.copyfile(p, tmp)
                os.rename(tmp, dest)
            finally:
                tmp.unlink(missing_ok=True)
        self.ui.set_message("已复制到待汇总，等待文件读取。")

    def toggle(self):
        p = paused(self.root)
        if p.exists() or not running(self.root):
            p.unlink(missing_ok=True)
            run_service(self.root)
        else:
            p.touch()

    def exit_all(self):
        if messagebox.askyesno(
            "退出监听",
            "当前写入完成后停止监听。下次打开盘点助手即可恢复。",
            parent=self.w,
        ):
            (self.root / "记录" / "停止").touch()
            self.w.destroy()

    def submit(self, **kw):
        if self.ticket or queue(self.root).exists():
            raise ValueError("请先等待上一项请求完成")
        if not running(self.root):
            run_service(self.root)
        token = stamp()
        dump(queue(self.root), dict(month=self.month, ticket=token, **kw))
        self.ticket = token
        self.ui.set_message("正在处理请求，请稍候…")

    def switch(self):
        if incoming(self.root):
            messagebox.showinfo(
                "收件夹还有文件", "请等当前附件处理完成后再切换月份。", parent=self.w
            )
            return
        y, m = map(int, self.month.split("-"))
        nextmonth = f"{y + (m == 12):04d}-{(m % 12) + 1:02d}"
        target = simpledialog.askstring(
            "选择月份",
            "输入年和月，如 2030-01。已有月报会直接打开，未建月份从空白模板新建。",
            initialvalue=nextmonth,
            parent=self.w,
        )
        if not target:
            return
        target = validate_month(target.strip())
        exists = paths(self.root, target).exists()
        text = (
            "切换到已有月报，保留全部数据。"
            if exists
            else "新月保留汇总页版式、仓库清单。按本月新收件逐仓生成分表。"
        )
        if messagebox.askokcancel(
            target, text + "\n此前月报不会被清空或覆盖。", parent=self.w
        ):
            self.submit(action="month", target=target)

    def dialog(self, title, size):
        t = tk.Toplevel(self.w)
        t.title(title)
        t.geometry(size)
        t.configure(bg=BG, padx=18, pady=16)
        t.transient(self.w)
        t.grab_set()
        return t

    def events(self):
        t = self.dialog("本月处理记录", "830x430")
        log = self.root / "记录" / (self.month + ".jsonl")
        box = tk.Text(
            t,
            font=font(10),
            relief="flat",
            padx=9,
            pady=9,
            wrap="word",
            fg=DARK,
            bg=WHITE,
        )
        box.pack(fill="both", expand=1)
        if log.exists():
            for line in reversed(log.read_text(encoding="utf-8").splitlines()[-250:]):
                rec = json.loads(line)
                box.insert(
                    "end",
                    f"{rec['time']}   {rec['kind']}   {rec['text']}\n{rec['file']}\n\n",
                )
        else:
            box.insert("end", "该月尚未通过助手导入新附件。")
        box.configure(state="disabled")
        foot = tk.Frame(t, bg=BG)
        foot.pack(fill="x", pady=(12, 0))
        for k in ("备份", "已处理", "待确认", "记录"):
            btn(foot, k, lambda d=k: open_path(self.root / d), "white", True).pack(
                side="left", padx=(0, 6)
            )
        btn(foot, "关闭", t.destroy, "teal", True).pack(side="right")

    def review(self):
        self.refresh_reviews()
        if not self.waiting:
            messagebox.showinfo("待确认", "当前月份没有需要确认的附件。", parent=self.w)
            return
        m = self.month
        shown = self.entries
        t = self.dialog("待确认附件   " + m, "820x580")
        items = list(self.waiting)
        rows = self.review_rows
        asking = False
        box = ttk.Combobox(
            t, state="readonly", values=[rows[p]["file"] for p in items], font=font(10)
        )
        box.pack(fill="x")
        box.current(0)
        reason = label(t, "", 10, "#905D00", True, wraplength=730, justify="left")
        reason.pack(anchor="w", pady=10)
        tabs = ttk.Notebook(t)
        tabs.pack(fill="both", expand=1)
        forms = []

        def show(event=None):
            for child in tabs.winfo_children():
                child.destroy()
            forms.clear()
            row = rows[items[box.current()]]
            reason.config(text=row["why"])
            if row["why"].startswith("【请分仓补交】"):
                panel = tk.Frame(tabs, bg=WHITE, padx=18, pady=14)
                tabs.add(panel, text="整份待处理")
                label(
                    panel,
                    "这份附件没有写入月报。请用“查看原附件”核对各页，补齐表头或按仓库分开后重新放入待汇总。确认新版各仓都已入表后，再将这份附件归档。",
                    11,
                    DARK,
                    wraplength=650,
                    justify="left",
                ).pack(anchor="w", pady=16)
                return
            for item in row["items"] or [dict(name="", values=[None] * 4, note="")]:
                panel = tk.Frame(tabs, bg=WHITE, padx=18, pady=14)
                tabs.add(panel, text=item["name"] or "指定仓库")
                line0 = tk.Frame(panel, bg=WHITE)
                line0.pack(fill="x")
                wh = ttk.Combobox(
                    line0, values=list(shown), state="readonly", width=20, font=font(10)
                )
                wh.set(item["name"])
                wh.pack(side="left")
                label(line0, "   复制原表页  ", 9, FADE).pack(side="left")
                orig = item.get("sheet")
                if orig:
                    choices = [orig]
                else:
                    try:
                        choices = source_titles(
                            (self.root / "待确认" / m / row["file"]).read_bytes()
                        )
                    except Exception:
                        choices = []
                source = ttk.Combobox(
                    line0, values=choices, state="readonly", width=22, font=font(10)
                )
                if len(choices) == 1:
                    source.current(0)
                source.pack(side="left")
                old = label(panel, "", 9, FADE, wraplength=700, justify="left")
                old.pack(anchor="w", pady=8)

                def refresh_old(event=None, c=wh, lab=old):
                    r = shown.get(c.get(), {})
                    lab.config(
                        text="月报原值    "
                        + "     ".join(map(money, r.get("values", [])))
                        + "    "
                        + str(r.get("note", ""))[:75].replace("\n", " ")
                    )

                wh.bind("<<ComboboxSelected>>", refresh_old)
                refresh_old()
                mt = readable(item.get("timing"))
                if mt:
                    label(
                        panel,
                        "盘点信息    " + mt,
                        9,
                        TEAL,
                        wraplength=730,
                        justify="left",
                    ).pack(anchor="w", pady=(0, 7))
                if item.get("submitted"):
                    original = "     ".join(map(money, item["submitted"]))
                    label(
                        panel,
                        "仓库原填    "
                        + original
                        + "     ·     已复算 "
                        + str(item.get("rows_count", 0))
                        + " 行，空白项待核实",
                        9,
                        FADE,
                        anchor="w",
                    ).pack(fill="x", pady=(0, 6))
                line = tk.Frame(panel, bg=WHITE)
                line.pack(fill="x")
                quantities = []
                for k, v in zip(KEYS, item["values"]):
                    col = tk.Frame(line, bg=WHITE)
                    col.pack(side="left", padx=(0, 12))
                    label(col, k, 9, FADE).pack(anchor="w")
                    e = ttk.Entry(col, width=15, font=font(11))
                    e.pack()
                    if v is not None:
                        e.insert(0, str(v))
                        if item.get("cells"):
                            e.configure(state="readonly")
                    quantities.append(e)
                label(
                    panel,
                    "差异分析   ·   取差异行的原因、差异原因和备注，无有效说明时留空",
                    9,
                    FADE,
                ).pack(anchor="w", pady=(14, 4))
                memo = tk.Text(
                    panel,
                    font=font(10),
                    height=4,
                    bg=BG,
                    relief="flat",
                    padx=8,
                    pady=6,
                    wrap="word",
                )
                memo.pack(fill="both", expand=1)
                memo.insert("1.0", "" if item["note"] == "无" else item["note"])
                if item.get("cells") and not item.get("issue"):
                    memo.configure(state="disabled")
                forms.append((wh, quantities, memo, source))

        box.bind("<<ComboboxSelected>>", show)
        show()

        def sync():
            nonlocal rows
            if asking or not t.winfo_exists():
                return
            if self.month != m or not self.waiting:
                t.destroy()
                return
            if rows is self.review_rows:
                return
            # 按记录编号保留选中项。其他附件增减时不重建当前表单，以免丢失输入。
            selected = items[box.current()]
            keep = (
                selected in self.review_rows
                and rows[selected] == self.review_rows[selected]
            )
            rows = self.review_rows
            items[:] = self.waiting
            box.configure(values=[rows[p]["file"] for p in items])
            box.current(items.index(selected) if keep else 0)
            if not keep:
                show()

        def release(event):
            if event.widget is t and self.sync_dialog is sync:
                self.sync_dialog = None

        self.sync_dialog = sync
        t.bind("<Destroy>", release, add="+")

        def still_current(key, record):
            self.refresh_reviews()
            sync()
            return (
                t.winfo_exists()
                and self.month == m
                and items[box.current()] == key
                and rows[key] == record
            )

        def confirm(title, msg, key, record):
            # 系统询问框也会处理刷新事件，不能让原确认操作转到下一份附件。
            nonlocal asking
            asking = True
            try:
                ok = messagebox.askyesno(title, msg, parent=t)
            finally:
                asking = False
                sync()
            return ok and still_current(key, record)

        def view_source():
            key = items[box.current()]
            report = rows[key]
            if still_current(key, report):
                open_path(self.root / "待确认" / m / report["file"])

        def act(skip):
            key = items[box.current()]
            report = rows[key]
            if not still_current(key, report):
                return
            payload = []
            if skip:
                src = self.root / "待确认" / m / report["file"]
                if not src.is_file() or digest(src.read_bytes()) != report["sha"]:
                    if confirm(
                        "清理失效记录",
                        "原附件已被修改。只关闭这条记录，保留现有文件和月报？",
                        key,
                        report,
                    ):
                        self.submit(action="dismiss", id=key.stem)
                        t.destroy()
                    return
            if not skip:
                if not forms:
                    messagebox.showwarning(
                        "请分仓补交",
                        "多仓未全部识别，请先补齐各页或分仓投递。",
                        parent=t,
                    )
                    return
                for wh, nums, note, source in forms:
                    values = [number(q.get()) for q in nums]
                    if not wh.get() or None in values:
                        raise ValueError("请选仓库并填完整四个整数。空白不会当成零。")
                    if not source.get():
                        raise ValueError(
                            "请选择原附件中的盘点报告页，文件损坏时请重新投递。"
                        )
                    payload.append(
                        dict(
                            name=wh.get(),
                            values=values,
                            note=note.get("1.0", "end-1c").strip(),
                            sheet=source.get(),
                        )
                    )
            msg = (
                "保留月报内容不变，并归档本附件？"
                if skip
                else "确认用同一组四项数值更新汇总和分表？同名分表会先备份再替换。\n"
                + "\n".join(x["name"] + "  ←  " + x["sheet"] for x in payload)
            )
            if not confirm("请核对", msg, key, report):
                return
            data = paths(self.root, m).read_bytes()
            sha = digest(data)
            if not skip and snapshot(data)[0] != shown:
                raise ValueError("月报已有变化，请重新打开待确认")
            self.submit(
                action="skip" if skip else "apply", items=payload, id=key.stem, sha=sha
            )
            t.destroy()

        bottom = tk.Frame(t, bg=BG)
        bottom.pack(fill="x", pady=(14, 0))
        btn(bottom, "查看原附件", view_source, "white").pack(side="left")
        btn(bottom, "确认写入", lambda: act(False), "teal").pack(side="right")
        btn(bottom, "保留原值并归档", lambda: act(True)).pack(side="right", padx=8)


if __name__ == "__main__":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    try:
        from setup_data import initialize

        initialize(BASE)
        view = tk.Tk()
        Desk(view)
        view.mainloop()
    except Exception as error:
        try:
            (BASE / "记录").mkdir(exist_ok=True, parents=True)
            (BASE / "记录" / "窗口问题.log").write_text(
                traceback.format_exc(), encoding="utf-8"
            )
        except OSError:
            pass
        messagebox.showerror("盘点助手", str(error))
