# -*- coding: utf-8 -*-
"""หน้าตรวจและแก้ไขผลถอดเสียง
- รายการช่วงทั้งหมด / เฉพาะจุดที่ควรตรวจ (เรียงจุดสำคัญก่อน) / ที่ยังไม่ตรวจ
- กดที่ช่วงไหน เสียงช่วงนั้นเล่นทันที แก้ข้อความ ตั้งชื่อผู้พูด แล้วกด "ตรวจแล้ว" ไปช่วงถัดไป
- ค้นหาและแทนที่ คำเฉพาะ (แก้อัตโนมัติทุกไฟล์) เปลี่ยนคำอ่านตัวเลขเป็นตัวเลข เลิกทำ
- บันทึกงานอัตโนมัติ (ไฟล์ .arunlab.json) เปิดกลับมาแก้ต่อได้ ส่งออก Word / ข้อความ / ซับไตเติล
"""
from __future__ import annotations

import copy
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import customtkinter as ctk

import asr_core as core
import textfix
from player import Player, SR

ACCENT = ("#0F766E", "#2DD4BF")
ACCENT_HOVER = ("#115E59", "#14B8A6")
BG = ("#F4F6F8", "#0F1417")
CARD = ("#FFFFFF", "#182024")
CARD2 = ("#EEF2F4", "#1F2A2F")
BORDER = ("#DDE3E7", "#2A363C")
MUTED = ("#5B6B73", "#93A4AC")
TEXT = ("#14212B", "#E6EEF1")
OK = ("#15803D", "#4ADE80")
WARN = ("#B45309", "#FBBF24")
ERR = ("#B91C1C", "#F87171")
SPEEDS = {"0.75×": 0.75, "1×": 1.0, "1.25×": 1.25, "1.5×": 1.5}
NO_SPK = "(ไม่ระบุ)"


def _dark() -> bool:
    return ctk.get_appearance_mode() == "Dark"


def _c(pair):
    return pair[1] if _dark() else pair[0]


class ReviewWindow(ctk.CTkToplevel):
    def __init__(self, master, item, fonts, on_change=None, resave=None, stamps=True):
        super().__init__(master)
        self.item, self.res = item, item.result
        self.F, self.on_change, self.resave, self.stamps = fonts, on_change, resave, stamps
        self.player = Player()
        self.idx = 0
        self._shown = None          # ช่วงที่แสดงในช่องแก้ข้อความอยู่ตอนนี้
        self.order: list[int] = []
        self.undo_stack: list[list] = []
        self._save_job = None
        self._play_seq = 0
        self._loading = False
        self.extra_speakers: list[str] = []
        self.title(f"ตรวจและแก้ไข — {item.path.name}")
        self.geometry("1240x780")
        self.minsize(1000, 640)
        self.configure(fg_color=BG)
        try:
            self.iconphoto(False, master._icon)
        except Exception:  # noqa: BLE001
            pass
        self._build()
        self._fill_tree()
        first = self.res.review_order()
        self.go(first[0] if first else 0, play=False)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.after(120, self._tick)
        self.after(50, self.lift)
        self.after(80, self.focus_force)

    # ================================================================ UI
    def _build(self):
        F = self.F
        self.grid_columnconfigure(0, weight=2, minsize=430)
        self.grid_columnconfigure(1, weight=3)
        self.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0)
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        top.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(top, text="ตรวจและแก้ไข", font=F["title"], text_color=TEXT).grid(
            row=0, column=0, sticky="w", padx=(20, 12), pady=(10, 0))
        self.lbl_prog = ctk.CTkLabel(top, text="", font=F["b"], text_color=MUTED, anchor="w")
        self.lbl_prog.grid(row=0, column=1, sticky="w", pady=(10, 0))
        ctk.CTkLabel(top, text=self.item.path.name, font=F["s"], text_color=MUTED, anchor="w").grid(
            row=1, column=0, columnspan=2, sticky="w", padx=20, pady=(0, 10))
        btns = ctk.CTkFrame(top, fg_color="transparent")
        btns.grid(row=0, column=2, rowspan=2, padx=16)
        pill = dict(height=32, corner_radius=16, font=F["s"], fg_color=CARD2, text_color=TEXT,
                    hover_color=BORDER, border_width=1, border_color=BORDER)
        self.v_mark = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(btns, text="เน้นจุดที่ยังไม่ตรวจ", variable=self.v_mark, font=F["s"],
                        checkbox_width=18, checkbox_height=18, fg_color=ACCENT,
                        hover_color=ACCENT_HOVER).grid(row=0, column=0, padx=(0, 10))
        for k, (ext, lab) in enumerate((("docx", "Word"), ("txt", "ข้อความ"), ("srt", ".srt"), ("vtt", ".vtt"))):
            ctk.CTkButton(btns, text=lab, width=64, command=lambda e=ext: self.export(e), **pill).grid(
                row=0, column=k + 1, padx=(0, 6))
        if self.resave and self.item.outputs:
            ctk.CTkButton(btns, text="บันทึกทับไฟล์ผลเดิม", width=140, command=self._resave,
                          **{**pill, "fg_color": ACCENT, "hover_color": ACCENT_HOVER,
                             "text_color": ("#FFFFFF", "#04211E"), "border_width": 0}).grid(row=0, column=6, padx=(4, 0))

        # ---------------- ซ้าย: รายการช่วง
        left = ctk.CTkFrame(self, fg_color=CARD, corner_radius=16)
        left.grid(row=1, column=0, sticky="nsew", padx=(16, 8), pady=16)
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(1, weight=1)
        self.filter = ctk.CTkSegmentedButton(left, values=["ควรตรวจ", "ยังไม่ตรวจ", "ทั้งหมด"], font=F["s"], height=30,
                                             selected_color=("#BFE9E3", "#134E4A"),
                                             selected_hover_color=("#A7DFD7", "#115E59"), unselected_color=CARD2,
                                             unselected_hover_color=BORDER, text_color=TEXT,
                                             command=lambda v: self._fill_tree())
        self.filter.set("ควรตรวจ" if self.res.n_check else "ทั้งหมด")
        self.filter.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 8))
        holder = tk.Frame(left, bd=0, highlightthickness=0)
        holder.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 6))
        holder.grid_columnconfigure(0, weight=1)
        holder.grid_rowconfigure(0, weight=1)
        self._style_tree()
        self.tree = ttk.Treeview(holder, columns=("t", "spk", "text", "st"), show="headings",
                                 style="Review.Treeview", selectmode="browse")
        for c, lab, w, anc in (("t", "เวลา", 64, "w"), ("spk", "ผู้พูด", 80, "w"), ("text", "ข้อความ", 260, "w"),
                               ("st", "", 70, "center")):
            self.tree.heading(c, text=lab, anchor=anc)
            self.tree.column(c, width=w, minwidth=40, anchor=anc, stretch=(c == "text"))
        sb = ctk.CTkScrollbar(holder, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", self._on_tree)
        self.lbl_hint_l = ctk.CTkLabel(left, text="", font=F["s"], text_color=MUTED, anchor="w", justify="left")
        self.lbl_hint_l.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 10))

        # ---------------- ขวา: ฟังและแก้
        right = ctk.CTkFrame(self, fg_color=CARD, corner_radius=16)
        right.grid(row=1, column=1, sticky="nsew", padx=(8, 16), pady=16)
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(3, weight=1)

        pl = ctk.CTkFrame(right, fg_color=CARD2, corner_radius=14)
        pl.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 8))
        pl.grid_columnconfigure(4, weight=1)
        self.btn_play = ctk.CTkButton(pl, text="▶  ฟังช่วงนี้", width=130, height=36, corner_radius=18, font=F["bb"],
                                      fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color=("#FFFFFF", "#04211E"),
                                      command=self.toggle_play)
        self.btn_play.grid(row=0, column=0, padx=(10, 6), pady=10)
        ctk.CTkButton(pl, text="⟲ 5 วิ", width=70, height=32, corner_radius=16, font=F["s"], fg_color=CARD,
                      text_color=TEXT, hover_color=BORDER, command=self.replay5).grid(row=0, column=1, padx=(0, 8))
        self.speed = ctk.CTkSegmentedButton(pl, values=list(SPEEDS), font=F["s"], height=30,
                                            selected_color=("#BFE9E3", "#134E4A"),
                                            selected_hover_color=("#A7DFD7", "#115E59"), unselected_color=CARD,
                                            unselected_hover_color=BORDER, text_color=TEXT)
        self.speed.set("1×")
        self.speed.grid(row=0, column=2, padx=(0, 8))
        self.v_auto = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(pl, text="เล่นเองเมื่อเปลี่ยนช่วง", variable=self.v_auto, font=F["s"], checkbox_width=18,
                        checkbox_height=18, fg_color=ACCENT, hover_color=ACCENT_HOVER).grid(row=0, column=3, padx=4)
        self.lbl_time = ctk.CTkLabel(pl, text="", font=F["b"], text_color=TEXT, anchor="e")
        self.lbl_time.grid(row=0, column=4, sticky="e", padx=12)
        self.pos_bar = ctk.CTkProgressBar(pl, height=5, progress_color=ACCENT, corner_radius=3)
        self.pos_bar.set(0)
        self.pos_bar.grid(row=1, column=0, columnspan=5, sticky="ew", padx=12, pady=(0, 10))

        meta = ctk.CTkFrame(right, fg_color="transparent")
        meta.grid(row=1, column=0, sticky="ew", padx=18)
        meta.grid_columnconfigure(0, weight=1)
        self.lbl_meta = ctk.CTkLabel(meta, text="", font=F["s"], text_color=MUTED, anchor="w")
        self.lbl_meta.grid(row=0, column=0, sticky="w")
        self.lbl_state = ctk.CTkLabel(meta, text="", font=F["bb"], text_color=WARN, anchor="e")
        self.lbl_state.grid(row=0, column=1, sticky="e")

        spk = ctk.CTkFrame(right, fg_color="transparent")
        spk.grid(row=2, column=0, sticky="ew", padx=18, pady=(6, 6))
        ctk.CTkLabel(spk, text="ผู้พูด", font=F["b"], text_color=TEXT).grid(row=0, column=0, padx=(0, 8))
        self.cb_spk = ctk.CTkComboBox(spk, values=self._speaker_values(), width=200, font=F["b"],
                                      dropdown_font=F["b"], command=self._spk_selected, button_color=ACCENT,
                                      button_hover_color=ACCENT_HOVER, border_color=BORDER)
        self.cb_spk.grid(row=0, column=1)
        try:
            self.cb_spk._entry.bind("<Return>", lambda e: self._spk_selected(self.cb_spk.get()))
            self.cb_spk._entry.bind("<FocusOut>", lambda e: self._spk_selected(self.cb_spk.get()))
        except Exception:  # noqa: BLE001
            pass
        ctk.CTkButton(spk, text="ใช้ชื่อนี้กับช่วงถัดไปทั้งหมด", width=10, height=30, font=F["s"], fg_color=CARD2,
                      text_color=TEXT, hover_color=BORDER, command=self._spk_fill_down).grid(row=0, column=2, padx=6)
        ctk.CTkButton(spk, text="เปลี่ยนชื่อผู้พูดทั้งไฟล์…", width=10, height=30, font=F["s"], fg_color=CARD2,
                      text_color=TEXT, hover_color=BORDER, command=self._spk_rename).grid(row=0, column=3)

        self.txt = ctk.CTkTextbox(right, font=ctk.CTkFont(family=F["text"].cget("family"), size=19), wrap="word",
                                  fg_color=CARD2, corner_radius=12, border_width=0, text_color=TEXT, spacing1=6,
                                  spacing3=6, undo=True)
        self.txt.grid(row=3, column=0, sticky="nsew", padx=14, pady=(2, 8))
        self.txt.bind("<KeyRelease>", self._on_edit)
        self.txt.bind("<<Paste>>", lambda e: self.after(10, self._on_edit))
        self.txt.bind("<Return>", lambda e: "break")            # ข้อความหนึ่งช่วง = บรรทัดเดียว
        self.txt.bind("<Control-Return>", lambda e: (self.mark_and_next(), "break")[1])
        self._tag_colors()

        nav = ctk.CTkFrame(right, fg_color="transparent")
        nav.grid(row=4, column=0, sticky="ew", padx=14)
        nav.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(nav, text="◀ ก่อนหน้า", width=100, height=40, corner_radius=20, font=F["b"], fg_color=CARD2,
                      text_color=TEXT, hover_color=BORDER, command=lambda: self.step(-1)).grid(row=0, column=0)
        self.btn_ok = ctk.CTkButton(nav, text="✓  ตรวจแล้ว ไปช่วงถัดไป", height=40, corner_radius=20, font=F["bb"],
                                    fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color=("#FFFFFF", "#04211E"),
                                    command=self.mark_and_next)
        self.btn_ok.grid(row=0, column=1, sticky="ew", padx=8)
        ctk.CTkButton(nav, text="ถัดไป ▶", width=100, height=40, corner_radius=20, font=F["b"], fg_color=CARD2,
                      text_color=TEXT, hover_color=BORDER, command=lambda: self.step(1)).grid(row=0, column=2)

        tools = ctk.CTkFrame(right, fg_color="transparent")
        tools.grid(row=5, column=0, sticky="ew", padx=14, pady=(10, 4))
        tp = dict(height=30, corner_radius=15, font=F["s"], fg_color=CARD2, text_color=TEXT, hover_color=BORDER,
                  border_width=1, border_color=BORDER)
        ctk.CTkButton(tools, text="ค้นหาและแทนที่…", width=10, command=self.find_replace, **tp).grid(row=0, column=0, padx=(0, 6))
        ctk.CTkButton(tools, text="คำเฉพาะ…", width=10, command=self.edit_dictionary, **tp).grid(row=0, column=1, padx=(0, 6))
        ctk.CTkButton(tools, text="เปลี่ยนคำอ่านตัวเลขเป็นตัวเลข", width=10, command=self.convert_numbers,
                      **tp).grid(row=0, column=2, padx=(0, 6))
        self.btn_undo = ctk.CTkButton(tools, text="เลิกทำ", width=70, command=self.undo, state="disabled", **tp)
        self.btn_undo.grid(row=0, column=3, padx=(0, 6))
        self.btn_uncheck = ctk.CTkButton(tools, text="ยกเลิก \"ตรวจแล้ว\"", width=10, command=self.uncheck, **tp)
        self.btn_uncheck.grid(row=0, column=4)

        foot = ctk.CTkFrame(right, fg_color="transparent")
        foot.grid(row=6, column=0, sticky="ew", padx=18, pady=(4, 12))
        foot.grid_columnconfigure(0, weight=1)
        self.lbl_status = ctk.CTkLabel(foot, text="", font=F["s"], text_color=MUTED, anchor="w")
        self.lbl_status.grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(foot, text="Ctrl+Enter ตรวจแล้วไปต่อ · Ctrl+Space ฟัง/หยุด · Ctrl+R ฟังซ้ำ 5 วิ · Alt+↑↓ เลื่อนช่วง",
                     font=F["s"], text_color=MUTED, anchor="w").grid(row=1, column=0, sticky="ew")

        for seq, fn in (("<Control-Return>", self.mark_and_next), ("<Control-space>", self.toggle_play),
                        ("<Control-r>", self.replay5), ("<Control-R>", self.replay5), ("<Alt-Up>", lambda: self.step(-1)),
                        ("<Alt-Down>", lambda: self.step(1)), ("<Control-z>", None), ("<Escape>", self.player.stop)):
            if fn:
                self.bind(seq, lambda e, f=fn: (f(), "break")[1])
        for n in range(1, 10):
            self.bind(f"<Alt-Key-{n}>", lambda e, n=n: self._spk_by_number(n))
        if self.tk.call("tk", "windowingsystem") == "aqua":   # Mac: ใช้ปุ่ม ⌘ ได้ด้วย
            self.txt.bind("<Command-Return>", lambda e: (self.mark_and_next(), "break")[1])
            for seq, fn in (("<Command-Return>", self.mark_and_next), ("<Command-r>", self.replay5)):
                self.bind(seq, lambda e, f=fn: (f(), "break")[1])

    def _style_tree(self):
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        fam = self.F["b"].cget("family")
        f = (fam, 12)
        lh = ctk.CTkFont(family=fam, size=12).metrics("linespace")
        bg, fg, sel = (_c(CARD2), _c(TEXT), "#134E4A" if _dark() else "#BFE9E3")
        st.configure("Review.Treeview", background=bg, fieldbackground=bg, foreground=fg, font=f,
                     rowheight=int(lh * 1.7), borderwidth=0, relief="flat")
        st.map("Review.Treeview", background=[("selected", sel)], foreground=[("selected", fg)])
        st.configure("Review.Treeview.Heading", background=_c(CARD), foreground=_c(MUTED), font=(fam, 11),
                     relief="flat", borderwidth=0)
        st.layout("Review.Treeview", [("Review.Treeview.treearea", {"sticky": "nswe"})])

    def _tag_colors(self):
        self.txt.tag_config("low", background="#713F12" if _dark() else "#FDE68A")
        self.txt.tag_config("unclear", background="#7C2D12" if _dark() else "#FED7AA")
        if hasattr(self, "tree"):
            self.tree.tag_configure("check", foreground=_c(WARN))
            self.tree.tag_configure("done", foreground=_c(OK))

    # ================================================================ ข้อมูล
    def _speaker_values(self):
        names = self.res.speakers + [s for s in self.extra_speakers if s not in self.res.speakers]
        if not names:
            names = ["ผู้พูด 1", "ผู้พูด 2"]
        return [NO_SPK] + names

    def _row_values(self, i):
        p = self.res.pieces[i]
        if p.needs_check:
            st = "⚠ ไม่ชัด" if p.unclear else f"⚠ {len(p.flag_spans()) or 1} จุด"
        else:
            st = "✓" if p.checked else ""
        txt = p.text if len(p.text) <= 90 else p.text[:88] + "…"
        return core.fmt_clock(p.start), p.speaker, txt, st

    def _row_tag(self, i):
        p = self.res.pieces[i]
        return ("check",) if p.needs_check else (("done",) if p.checked else ())

    def _fill_tree(self):
        mode = self.filter.get()
        if mode == "ควรตรวจ":
            self.order = self.res.review_order()
        elif mode == "ยังไม่ตรวจ":
            self.order = [i for i, p in enumerate(self.res.pieces) if not p.checked]
        else:
            self.order = list(range(len(self.res.pieces)))
        self.tree.delete(*self.tree.get_children())
        for i in self.order:
            self.tree.insert("", "end", iid=str(i), values=self._row_values(i), tags=self._row_tag(i))
        self._tag_colors()
        if str(self.idx) in self.tree.get_children():
            self._loading = True
            self.tree.selection_set(str(self.idx))
            self.tree.see(str(self.idx))
            self._loading = False
        self._update_progress()

    def _refresh_row(self, i):
        if self.tree.exists(str(i)):
            self.tree.item(str(i), values=self._row_values(i), tags=self._row_tag(i))

    def _update_progress(self):
        n = len(self.res.pieces)
        done = sum(1 for p in self.res.pieces if p.checked)
        need = self.res.n_check
        self.lbl_prog.configure(text=f"ตรวจแล้ว {done}/{n} ช่วง · ควรตรวจอีก {need} ช่วง")
        mode = self.filter.get()
        tip = {"ควรตรวจ": "เรียงจุดสำคัญก่อน: เสียงไม่ชัดทั้งช่วง → มีตัวเลข/จำนวนเงิน/วันที่ → มั่นใจต่ำสุด",
               "ยังไม่ตรวจ": "ทุกช่วงที่ยังไม่ได้กด \"ตรวจแล้ว\" เรียงตามเวลา",
               "ทั้งหมด": "ทุกช่วงเรียงตามเวลา"}[mode]
        if mode == "ควรตรวจ" and not need:
            tip = "ไม่มีจุดที่โปรแกรมไม่แน่ใจเหลือแล้ว ดูช่วงอื่นได้ที่ \"ทั้งหมด\""
        self.lbl_hint_l.configure(text=tip)

    # ================================================================ เลือกช่วง
    def _on_tree(self, _e=None):
        if self._loading:
            return
        sel = self.tree.selection()
        if sel and int(sel[0]) != self.idx:     # เลือกจากโค้ดเอง (selection_set) ไม่ต้องทำซ้ำ
            self.go(int(sel[0]), play=True, from_tree=True)

    def go(self, i, play=None, from_tree=False):
        if not self.res.pieces:
            self.lbl_meta.configure(text="ไม่พบเสียงพูดในไฟล์นี้")
            return
        self._commit_text()
        i = max(0, min(len(self.res.pieces) - 1, i))
        self.idx = i
        p = self.res.pieces[i]
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", p.text)
        self._shown = i
        try:
            self.txt._textbox.edit_reset()       # เลิกทำ (Ctrl+Z) ไม่ย้อนข้ามไปช่วงอื่น
        except Exception:  # noqa: BLE001
            pass
        self._highlight()
        self.cb_spk.configure(values=self._speaker_values())
        self.cb_spk.set(p.speaker or NO_SPK)
        self._show_meta()
        if not from_tree and self.tree.exists(str(i)):
            self._loading = True
            self.tree.selection_set(str(i))
            self.tree.see(str(i))
            self._loading = False
        if play is None:
            play = self.v_auto.get()
        if play:
            self.play(p.start, p.end)
        else:
            self.player.stop()
        self.txt.focus_set()

    def _show_meta(self):
        p = self.res.pieces[self.idx]
        n = len(self.res.pieces)
        self.lbl_meta.configure(text=f"ช่วงที่ {self.idx + 1}/{n} · {core.fmt_clock(p.start)}–{core.fmt_clock(p.end)}"
                                     f" · โปรแกรมมั่นใจ {p.conf * 100:.0f}%")
        if p.checked:
            self.lbl_state.configure(text="✓ ตรวจแล้ว", text_color=OK)
        elif p.unclear:
            self.lbl_state.configure(text="⚠ เสียงไม่ชัดทั้งช่วง ควรฟังทวน", text_color=WARN)
        elif p.flag_spans():
            self.lbl_state.configure(text=f"⚠ ไม่แน่ใจ {len(p.flag_spans())} จุด (ไฮไลต์สีเหลือง)", text_color=WARN)
        else:
            self.lbl_state.configure(text="", text_color=MUTED)
        self.btn_uncheck.configure(state="normal" if p.checked else "disabled")

    def _highlight(self):
        p = self.res.pieces[self.idx]
        self.txt.tag_remove("low", "1.0", "end")
        self.txt.tag_remove("unclear", "1.0", "end")
        if p.checked:
            return
        if p.unclear:
            self.txt.tag_add("unclear", "1.0", "end-1c")
            return
        for a, b in p.flag_spans():
            self.txt.tag_add("low", f"1.0+{a}c", f"1.0+{b}c")

    def step(self, d):
        if not self.order:
            return
        try:
            k = self.order.index(self.idx)
        except ValueError:
            k = -1 if d > 0 else len(self.order)
        k = max(0, min(len(self.order) - 1, k + d))
        self.go(self.order[k])

    # ================================================================ แก้ข้อความ
    def _commit_text(self):
        if not self.res.pieces or not hasattr(self, "txt") or self._shown is None:
            return
        if self._shown >= len(self.res.pieces):
            return
        p = self.res.pieces[self._shown]
        new = " ".join(self.txt.get("1.0", "end-1c").split())
        if new != p.text:
            p.text = new
            p.edited = True
            self._refresh_row(self._shown)
            self._changed()

    def _on_edit(self, _e=None):
        self._commit_text()
        self._highlight()
        self._show_meta()

    def mark_and_next(self):
        if not self.res.pieces:
            return
        self._commit_text()
        p = self.res.pieces[self.idx]
        p.checked = True
        self._refresh_row(self.idx)
        self._changed()
        mode = self.filter.get()
        if mode in ("ควรตรวจ", "ยังไม่ตรวจ"):           # รายการนี้ไม่แสดงช่วงที่ตรวจแล้ว: ไปช่วงถัดไปในลำดับเดิม
            try:
                k = self.order.index(self.idx)
            except ValueError:
                k = 0
            rest = [i for i in self.order[k + 1:] + self.order[:k] if not self.res.pieces[i].checked]
            self._fill_tree()
            if rest:
                self.go(rest[0])
            else:
                self._show_meta()
                self.player.stop()
                self.lbl_status.configure(text="ตรวจครบทุกช่วงในรายการนี้แล้ว", text_color=OK)
        else:
            self._show_meta()
            self._highlight()
            self.step(1)
        self._update_progress()

    def uncheck(self):
        p = self.res.pieces[self.idx]
        p.checked = False
        self._refresh_row(self.idx)
        self._highlight()
        self._show_meta()
        self._update_progress()
        self._changed()

    # ---------------- ผู้พูด
    def _spk_selected(self, name):
        name = (name or "").strip()
        name = "" if name == NO_SPK else name
        p = self.res.pieces[self.idx]
        if name and name not in self.res.speakers and name not in self.extra_speakers:
            self.extra_speakers.append(name)
        if p.speaker != name:
            p.speaker = name
            self._refresh_row(self.idx)
            self._changed()
        self.cb_spk.configure(values=self._speaker_values())

    def _spk_by_number(self, n):
        vals = self._speaker_values()[1:]
        if n <= len(vals):
            self.cb_spk.set(vals[n - 1])
            self._spk_selected(vals[n - 1])
        return "break"

    def _spk_fill_down(self):
        name = self.res.pieces[self.idx].speaker
        self._snapshot()
        for p in self.res.pieces[self.idx + 1:]:
            p.speaker = name
        self._fill_tree()
        self._changed()
        self.lbl_status.configure(text=f"ตั้งผู้พูด \"{name or NO_SPK}\" ให้ช่วงถัดไปทั้งหมดแล้ว (กด เลิกทำ ได้)",
                                  text_color=MUTED)

    def _spk_rename(self):
        old = self.res.pieces[self.idx].speaker
        if not old:
            self.lbl_status.configure(text="เลือกช่วงที่มีชื่อผู้พูดก่อน แล้วค่อยเปลี่ยนชื่อ", text_color=WARN)
            return
        d = ctk.CTkInputDialog(title="เปลี่ยนชื่อผู้พูด", text=f"เปลี่ยน \"{old}\" ทุกช่วงเป็น:")
        new = (d.get_input() or "").strip()
        if not new or new == old:
            return
        self._snapshot()
        for p in self.res.pieces:
            if p.speaker == old:
                p.speaker = new
        self.extra_speakers = [new if s == old else s for s in self.extra_speakers]
        self.cb_spk.configure(values=self._speaker_values())
        self.cb_spk.set(new)
        self._fill_tree()
        self._changed()

    # ---------------- เครื่องมือทั้งไฟล์
    def _reload(self):
        """ข้อความถูกแก้จากเครื่องมือทั้งไฟล์: แสดงใหม่โดยไม่เอาข้อความเก่าในช่องแก้ไปทับ"""
        self._shown = None
        self._fill_tree()
        self.go(self.idx, play=False)

    def _snapshot(self):
        self._commit_text()
        self.undo_stack.append(copy.deepcopy(self.res.pieces))
        self.undo_stack = self.undo_stack[-20:]
        self.btn_undo.configure(state="normal")

    def undo(self):
        if not self.undo_stack:
            return
        self.res.pieces[:] = self.undo_stack.pop()
        self.btn_undo.configure(state="normal" if self.undo_stack else "disabled")
        self._reload()
        self._changed()
        self.lbl_status.configure(text="เลิกทำแล้ว", text_color=MUTED)

    def convert_numbers(self):
        self._snapshot()
        n = core.apply_text_fix(self.res, textfix.numbers_to_digits)
        if not n:
            self.undo_stack.pop()
            self.btn_undo.configure(state="normal" if self.undo_stack else "disabled")
            self.lbl_status.configure(text="ไม่พบคำอ่านตัวเลขที่เปลี่ยนได้", text_color=MUTED)
            return
        self._reload()
        self._changed()
        self.lbl_status.configure(text=f"เปลี่ยนเป็นตัวเลขแล้ว {n} จุด ตรวจดูอีกครั้ง (กด เลิกทำ ได้)", text_color=OK)

    def find_replace(self):
        w = ctk.CTkToplevel(self)
        w.title("ค้นหาและแทนที่")
        w.geometry("460x250")
        w.configure(fg_color=CARD)
        w.transient(self)
        w.grid_columnconfigure(1, weight=1)
        F = self.F
        ctk.CTkLabel(w, text="คำที่ถอดผิด", font=F["b"], text_color=TEXT).grid(row=0, column=0, padx=16, pady=(18, 6), sticky="w")
        e1 = ctk.CTkEntry(w, font=F["b"])
        e1.grid(row=0, column=1, padx=(0, 16), pady=(18, 6), sticky="ew")
        try:
            sel = self.txt.get("sel.first", "sel.last")
            e1.insert(0, sel)
        except tk.TclError:
            pass
        ctk.CTkLabel(w, text="แก้เป็น", font=F["b"], text_color=TEXT).grid(row=1, column=0, padx=16, pady=6, sticky="w")
        e2 = ctk.CTkEntry(w, font=F["b"])
        e2.grid(row=1, column=1, padx=(0, 16), pady=6, sticky="ew")
        v_rem = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(w, text="จำไว้ แก้ให้อัตโนมัติทุกไฟล์ต่อไป (คำเฉพาะ)", variable=v_rem, font=F["s"],
                        fg_color=ACCENT, hover_color=ACCENT_HOVER).grid(row=2, column=0, columnspan=2, padx=16,
                                                                      pady=8, sticky="w")
        info = ctk.CTkLabel(w, text="", font=F["s"], text_color=MUTED)
        info.grid(row=3, column=0, columnspan=2, padx=16, sticky="w")

        def count(_e=None):
            a = e1.get()
            n = sum(p.text.count(a) for p in self.res.pieces) if a else 0
            info.configure(text=f"พบ {n} จุดในไฟล์นี้" if a else "")
        e1.bind("<KeyRelease>", count)
        count()

        def go():
            a, b = e1.get(), e2.get()
            if not a or a == b:
                return
            self._snapshot()
            n = core.apply_text_fix(self.res, lambda t: textfix.replace_all(t, [(a, b)]), [a])
            if v_rem.get():
                pairs = [x for x in textfix.get_replacements() if x[0] != a] + [(a, b)]
                textfix.set_replacements(pairs)
            self._reload()
            self._changed()
            self.lbl_status.configure(text=f"แทนที่แล้ว {n} จุด" + (" และจำไว้ในคำเฉพาะ" if v_rem.get() else ""),
                                      text_color=OK)
            w.destroy()
        ctk.CTkButton(w, text="แทนที่ทั้งหมด", font=F["bb"], fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      text_color=("#FFFFFF", "#04211E"), command=go).grid(row=4, column=1, padx=16, pady=14, sticky="e")
        e2.bind("<Return>", lambda e: go())
        w.after(100, lambda: (w.lift(), e1.focus_set()))

    def edit_dictionary(self):
        w = ctk.CTkToplevel(self)
        w.title("คำเฉพาะ — แก้ให้อัตโนมัติทุกไฟล์")
        w.geometry("520x460")
        w.configure(fg_color=CARD)
        w.transient(self)
        w.grid_columnconfigure(0, weight=1)
        w.grid_rowconfigure(1, weight=1)
        F = self.F
        ctk.CTkLabel(w, text="บรรทัดละคู่: คำที่ถอดผิด => คำที่ถูก\nเช่น  สปสช => สปสช.   หรือชื่อคน ชื่อหน่วยงาน "
                             "ที่โปรแกรมถอดผิดประจำ", font=F["s"], text_color=MUTED, justify="left").grid(
            row=0, column=0, padx=16, pady=(14, 6), sticky="w")
        box = ctk.CTkTextbox(w, font=F["b"], fg_color=CARD2, text_color=TEXT, corner_radius=10)
        box.grid(row=1, column=0, padx=16, sticky="nsew")
        box.insert("1.0", textfix.format_pairs(textfix.get_replacements()))
        row = ctk.CTkFrame(w, fg_color="transparent")
        row.grid(row=2, column=0, padx=16, pady=12, sticky="e")

        def save(apply_now):
            pairs = textfix.parse_pairs(box.get("1.0", "end"))
            textfix.set_replacements(pairs)
            msg = f"บันทึกคำเฉพาะ {len(pairs)} คู่แล้ว ใช้กับไฟล์ที่ถอดต่อจากนี้"
            if apply_now and pairs:
                self._snapshot()
                n = core.apply_text_fix(self.res, lambda t: textfix.replace_all(t, pairs), [x[0] for x in pairs])
                self._reload()
                self._changed()
                msg += f" · แก้ในไฟล์นี้ {n} จุด"
            self.lbl_status.configure(text=msg, text_color=OK)
            w.destroy()
        ctk.CTkButton(row, text="บันทึก", width=90, font=F["b"], fg_color=CARD2, text_color=TEXT,
                      hover_color=BORDER, command=lambda: save(False)).grid(row=0, column=0, padx=(0, 8))
        ctk.CTkButton(row, text="บันทึกและแก้ไฟล์นี้เลย", font=F["bb"], fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      text_color=("#FFFFFF", "#04211E"), command=lambda: save(True)).grid(row=0, column=1)
        w.after(100, w.lift)

    # ================================================================ เสียง
    def play(self, start, end):
        if not self.res.path.exists():
            self.lbl_status.configure(text=f"ไม่พบไฟล์เสียงต้นฉบับ {self.res.path.name} — กด \"ฟังช่วงนี้\" เพื่อเลือกไฟล์",
                                      text_color=WARN)
            return
        self._play_seq += 1
        seq = self._play_seq
        speed = SPEEDS.get(self.speed.get(), 1.0)
        self.player.stop()
        self._play_range = (start, end)

        def work():
            try:
                x = core.read_clip(self.res.path, start, end, SR)
            except Exception as e:  # noqa: BLE001
                msg = f"อ่านเสียงไม่ได้: {e}"  # e ถูกลบหลังจบ except จึงต้องเก็บข้อความไว้ก่อน
                self.after(0, lambda: self.lbl_status.configure(text=msg, text_color=ERR))
                return
            if seq != self._play_seq:
                return
            self.player.play_samples(x, start, speed)
            if self.player.error:
                self.after(0, lambda: self.lbl_status.configure(text=self.player.error, text_color=ERR))
        threading.Thread(target=work, daemon=True).start()

    def toggle_play(self):
        if self.player.playing:
            self.player.stop()
            return
        if not self.res.pieces:
            return
        if not self.res.path.exists():
            from tkinter import filedialog
            f = filedialog.askopenfilename(parent=self, title=f"หาไฟล์เสียง {self.res.path.name}")
            if not f:
                return
            self.res.path = Path(f)
            self._changed()
        p = self.res.pieces[self.idx]
        self.play(p.start, p.end)

    def replay5(self):
        p = self.res.pieces[self.idx]
        pos = self.player.position if self.player.playing else p.end
        self.play(max(p.start, pos - 5), p.end)

    def _tick(self):
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        p = self.res.pieces[self.idx] if self.res.pieces else None
        if p is not None:
            dur = max(0.1, p.end - p.start)
            if self.player.playing:
                pos = min(p.end, self.player.position)
                self.lbl_time.configure(text=f"{core.fmt_clock(pos - p.start)} / {core.fmt_clock(dur)}")
                self.pos_bar.set(max(0.0, min(1.0, (pos - p.start) / dur)))
                self.btn_play.configure(text="■  หยุด")
            else:
                self.lbl_time.configure(text=f"ความยาว {core.fmt_clock(dur)}")
                self.btn_play.configure(text="▶  ฟังช่วงนี้")
                self.pos_bar.set(0)
        self.after(100, self._tick)

    # ================================================================ บันทึก
    def _changed(self):
        if self._save_job:
            self.after_cancel(self._save_job)
        self._save_job = self.after(1200, self.autosave)
        self._update_progress()

    def autosave(self):
        self._save_job = None
        pj = getattr(self.item, "project", None)
        if not pj:
            return
        try:
            core.save_project(self.res, pj)
            self.lbl_status.configure(text=f"บันทึกงานอัตโนมัติแล้ว {time.strftime('%H:%M')} · เปิดไฟล์ {pj.name} "
                                           "เพื่อแก้ต่อได้", text_color=MUTED)
        except Exception as e:  # noqa: BLE001
            self.lbl_status.configure(text=f"บันทึกงานไม่ได้: {e}", text_color=ERR)
        if self.on_change:
            self.on_change(self.item)

    def export(self, ext):
        self._commit_text()
        from tkinter import filedialog, messagebox
        names = {"srt": "ซับไตเติล SRT", "vtt": "ซับไตเติล WebVTT", "txt": "ข้อความ", "docx": "Word"}
        init = self.item.outputs[0].parent if self.item.outputs else self.item.path.parent
        p = filedialog.asksaveasfilename(parent=self, title=f"บันทึกเป็น {names[ext]}", defaultextension=f".{ext}",
                                         initialdir=str(init), initialfile=f"{self.item.path.stem}.{ext}",
                                         filetypes=[(names[ext], f"*.{ext}")])
        if not p:
            return
        out = Path(p)
        try:
            self._write(ext, out)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("บันทึกไม่ได้", f"{out.name}\n\n{e}\n\nไฟล์อาจเปิดค้างอยู่ หรือไม่มีสิทธิ์เขียนโฟลเดอร์นี้",
                                 parent=self)
            return
        if out not in self.item.outputs:
            self.item.outputs.append(out)
        self.lbl_status.configure(text=f"บันทึกแล้ว: {out}", text_color=OK)

    def _write(self, ext, out):
        mark = self.v_mark.get()
        if ext == "docx":
            core.write_docx(self.res, out, self.stamps, mark)
        elif ext == "txt":
            core.write_txt(self.res, out, self.stamps, mark)
        elif ext == "srt":
            core.write_srt(self.res, out)
        else:
            core.write_vtt(self.res, out)

    def _resave(self):
        self._commit_text()
        from tkinter import messagebox
        bad = []
        for out in list(self.item.outputs):
            ext = out.suffix.lower().lstrip(".")
            if ext not in ("docx", "txt", "srt", "vtt"):
                continue
            try:
                self._write(ext, out)
            except Exception as e:  # noqa: BLE001
                bad.append(f"{out.name}: {e}")
        if bad:
            messagebox.showerror("บันทึกบางไฟล์ไม่ได้", "\n".join(bad) + "\n\nไฟล์อาจเปิดค้างอยู่ใน Word", parent=self)
        else:
            self.lbl_status.configure(text=f"บันทึกทับไฟล์ผลเดิมแล้ว {len(self.item.outputs)} ไฟล์", text_color=OK)

    def close(self):
        self._commit_text()
        self.player.stop()
        if self._save_job:
            self.after_cancel(self._save_job)
            self.autosave()
        if self.on_change:
            self.on_change(self.item)
        self.destroy()
