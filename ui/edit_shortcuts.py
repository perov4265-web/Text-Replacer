# -*- coding: utf-8 -*-
"""Layout-independent editing shortcuts for Tk and ttk text fields."""

import tkinter as tk
import weakref


_history = weakref.WeakKeyDictionary()


def _is_entry(widget):
    try:
        return widget.winfo_class() in {
            "TEntry", "Entry", "TCombobox", "Spinbox", "TSpinbox"
        }
    except tk.TclError:
        return False


def _remember(widget):
    if not _is_entry(widget):
        return
    try:
        value = widget.get()
    except tk.TclError:
        return
    state = _history.setdefault(widget, {"undo": [], "redo": []})
    if not state["undo"] or state["undo"][-1] != value:
        state["undo"].append(value)
        del state["undo"][:-100]
        state["redo"].clear()


def _set_value(widget, value):
    widget.delete(0, tk.END)
    widget.insert(0, value)
    widget.icursor(tk.END)


def _undo(widget):
    _remember(widget)
    state = _history.get(widget)
    if not state or len(state["undo"]) < 2:
        return
    state["redo"].append(state["undo"].pop())
    _set_value(widget, state["undo"][-1])


def _redo(widget):
    state = _history.get(widget)
    if not state or not state["redo"]:
        return
    value = state["redo"].pop()
    _set_value(widget, value)
    state["undo"].append(value)


def _control_key(event):
    """Use Windows virtual-key codes, which do not change with the layout."""
    widget = event.widget
    keycode = getattr(event, "keycode", None)
    shift = bool(getattr(event, "state", 0) & 0x0001)

    if keycode == 65:  # Ctrl+A
        try:
            if widget.winfo_class() == "Text":
                widget.tag_add(tk.SEL, "1.0", "end-1c")
                widget.mark_set(tk.INSERT, "end-1c")
            else:
                widget.selection_range(0, tk.END)
                widget.icursor(tk.END)
        except tk.TclError:
            pass
        return "break"
    if keycode == 67:  # Ctrl+C
        widget.event_generate("<<Copy>>")
        return "break"
    if keycode == 86:  # Ctrl+V
        widget.event_generate("<<Paste>>")
        widget.after_idle(lambda w=widget: _remember(w))
        return "break"
    if keycode == 88:  # Ctrl+X
        widget.event_generate("<<Cut>>")
        widget.after_idle(lambda w=widget: _remember(w))
        return "break"
    if keycode == 90:  # Ctrl+Z / Ctrl+Shift+Z
        if _is_entry(widget):
            _redo(widget) if shift else _undo(widget)
        else:
            widget.event_generate("<<Redo>>" if shift else "<<Undo>>")
        return "break"
    if keycode == 89:  # Ctrl+Y
        _redo(widget) if _is_entry(widget) else widget.event_generate("<<Redo>>")
        return "break"
    return None


def install_edit_shortcuts(root):
    """Install Ctrl+A/C/V/X/Z/Y for Latin and Cyrillic keyboard layouts."""
    def focus_in(event):
        _remember(event.widget)

    def key_release(event):
        if not (getattr(event, "state", 0) & 0x0004):
            _remember(event.widget)

    for widget_class in (
        "TEntry", "Entry", "Text", "TCombobox", "Spinbox", "TSpinbox"
    ):
        root.bind_class(
            widget_class, "<Control-KeyPress>", _control_key, add="+"
        )
        root.bind_class(widget_class, "<FocusIn>", focus_in, add="+")
        root.bind_class(widget_class, "<KeyRelease>", key_release, add="+")
