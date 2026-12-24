"""Run plain file operations outside Tk, without touching widgets from the worker."""
from queue import Queue
import gc
from threading import Thread
from tkinter import ttk
import tkinter as tk


def run_job(parent, title, task):
    if not isinstance(parent, tk.Misc):
        return task()
    # Collect any retired dialogs in the Tk thread before parsing allocates many objects.
    gc.collect(1)
    queue = Queue()
    ready = tk.BooleanVar(parent)
    panel = None

    def run():
        try:
            queue.put((True, task()))
        except BaseException as exc:
            queue.put((False, exc))

    def show():
        nonlocal panel
        if not queue.empty() or not parent.winfo_viewable():
            return
        owner = parent.winfo_toplevel()
        panel = tk.Toplevel(owner)
        panel.title("BOM 工具箱")
        panel.transient(owner)
        panel.resizable(False, False)
        panel.protocol("WM_DELETE_WINDOW", lambda: None)
        ttk.Label(panel, text=title).pack(padx=22, pady=(15, 6), anchor="w")
        progress = ttk.Progressbar(panel, mode="indeterminate", length=310)
        progress.pack(padx=22, pady=(0, 18))
        panel.geometry(f"+{owner.winfo_rootx()+max(0, (owner.winfo_width()-354)//2)}"
                       f"+{owner.winfo_rooty()+max(0, (owner.winfo_height()-104)//2)}")
        progress.start(12)
        panel.grab_set()

    # A withdrawn modal owner prevents a second click during short jobs.
    guard = tk.Toplevel(parent)
    guard.withdraw()
    previous = parent.grab_current()
    guard.grab_set()
    timer = parent.after(220, show)
    try:
        Thread(target=run, daemon=True).start()
        while queue.empty():
            parent.after(25, ready.set, True)
            parent.wait_variable(ready)
        answer = queue.get()
    finally:
        parent.after_cancel(timer)
        if panel is not None:
            panel.destroy()
        guard.destroy()
        if previous is not None and previous.winfo_exists():
            previous.grab_set()
    ok, value = answer
    if not ok:
        raise value
    return value

