"""
Small always-on-top window that shows CommerceHub and SPS Commerce separately.

Used when two browsers run at once, so the command window lines do not have to be
read in mixed order. If the window cannot open, the run continues with console text only.
"""

from __future__ import annotations

import queue
import threading
from typing import Any

_BOARD: "StatusBoard | None" = None
_BOARD_LOCK = threading.Lock()


def explain_failure(lane: str, step: str, detail: str) -> str:
    """Plain sentence naming the lane, the step, and what happened."""
    where = (lane or "").strip() or "The run"
    what = (step or "").strip() or "an unknown step"
    why = (detail or "").strip() or "The step stopped without a message."
    return f"{where} failed.\nStep: {what}\nWhat happened: {why}"


def last_failure_line(lines: list[str]) -> str:
    """Pick the most useful failure line from a step's output."""
    cleaned = [ln.strip() for ln in lines if ln and ln.strip()]
    if not cleaned:
        return ""
    for ln in reversed(cleaned):
        low = ln.lower()
        if low.startswith("traceback"):
            continue
        if "error" in low or "failed" in low or "exception" in low or "timed out" in low:
            return ln[:240]
    return cleaned[-1][:240]


class StatusBoard:
    def __init__(self) -> None:
        self._q: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._ready = threading.Event()
        self._failed_to_start = False

    def start(self) -> None:
        if self._thread is not None:
            return
        self._thread = threading.Thread(target=self._run, name="workflow-status", daemon=True)
        self._thread.start()
        self._ready.wait(timeout=4)

    def note(self, lane: str, line: str, *, step: str = "") -> None:
        if self._failed_to_start or self._thread is None:
            return
        self._q.put(("note", (lane, line, step)))

    def fail(self, lane: str, step: str, detail: str) -> None:
        if self._failed_to_start or self._thread is None:
            return
        self._q.put(("fail", (lane, step, detail)))

    def close(self) -> None:
        if self._thread is None or self._failed_to_start:
            return
        self._q.put(("close", None))
        self._thread.join(timeout=3)

    def _run(self) -> None:
        try:
            import tkinter as tk
        except Exception:
            self._failed_to_start = True
            self._ready.set()
            return
        try:
            root = tk.Tk()
        except Exception:
            self._failed_to_start = True
            self._ready.set()
            return

        root.title("Run status")
        root.attributes("-topmost", True)
        root.geometry("640x280+40+40")
        root.configure(bg="#f4f4f4")

        lanes = ("CommerceHub", "SPS Commerce")
        labels: dict[str, dict[str, Any]] = {}
        frame = tk.Frame(root, bg="#f4f4f4")
        frame.pack(fill="both", expand=True, padx=10, pady=8)
        for col, lane in enumerate(lanes):
            box = tk.LabelFrame(frame, text=lane, font=("Segoe UI", 11, "bold"), bg="#f4f4f4", padx=8, pady=6)
            box.grid(row=0, column=col, sticky="nsew", padx=6)
            frame.columnconfigure(col, weight=1)
            step_lbl = tk.Label(box, text="Waiting", anchor="w", justify="left", wraplength=280, bg="#f4f4f4", font=("Segoe UI", 10, "bold"))
            step_lbl.pack(fill="x")
            line_lbl = tk.Label(box, text="", anchor="w", justify="left", wraplength=280, bg="#f4f4f4", font=("Segoe UI", 9))
            line_lbl.pack(fill="x", pady=(4, 0))
            labels[lane] = {"step": step_lbl, "line": line_lbl}

        fail_lbl = tk.Label(
            root,
            text="",
            anchor="w",
            justify="left",
            wraplength=600,
            bg="#f4f4f4",
            fg="#8a1c1c",
            font=("Segoe UI", 10),
        )
        fail_lbl.pack(fill="x", padx=16, pady=(0, 10))

        def lane_key(name: str) -> str:
            low = (name or "").lower()
            if "sps" in low or "tractor" in low or "grainger" in low:
                return "SPS Commerce"
            if "commerce" in low or "depot" in low or "lowe" in low or "rithum" in low:
                return "CommerceHub"
            return ""

        def poll() -> None:
            try:
                while True:
                    kind, payload = self._q.get_nowait()
                    if kind == "close":
                        root.destroy()
                        return
                    if kind == "note":
                        lane, line, step = payload
                        key = lane_key(lane) or lane_key(line)
                        if not key or key not in labels:
                            continue
                        if step:
                            labels[key]["step"].configure(text=step[:120])
                        text = (line or "").strip()
                        if text:
                            labels[key]["line"].configure(text=text[:160])
                    elif kind == "fail":
                        lane, step, detail = payload
                        key = lane_key(lane)
                        if key in labels:
                            labels[key]["step"].configure(text="Failed")
                        fail_lbl.configure(text=explain_failure(lane, step, detail))
            except queue.Empty:
                pass
            root.after(200, poll)

        self._ready.set()
        root.after(200, poll)
        try:
            root.mainloop()
        except Exception:
            pass


def start_board() -> StatusBoard:
    global _BOARD
    with _BOARD_LOCK:
        if _BOARD is None:
            _BOARD = StatusBoard()
            _BOARD.start()
        return _BOARD


def note_board(lane: str, line: str, *, step: str = "") -> None:
    board = _BOARD
    if board is not None:
        board.note(lane, line, step=step)


def fail_board(lane: str, step: str, detail: str) -> None:
    board = _BOARD
    if board is not None:
        board.fail(lane, step, detail)


def close_board() -> None:
    global _BOARD
    with _BOARD_LOCK:
        board = _BOARD
        _BOARD = None
    if board is not None:
        board.close()
