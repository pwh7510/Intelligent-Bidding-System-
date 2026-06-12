# -*- coding: utf-8 -*-
"""
投标助手主窗口（Tkinter GUI）。

包含：本地文件库、公司信息、招标文件导入、章节目录编辑、
大模型两阶段生成、模板库、Word 导出等界面逻辑。
长耗时 API 调用通过后台线程 + after 轮询，避免阻塞主线程。
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sqlite3
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk

from bid_app.company import (
    load_company_info,
    migrate_legacy_company_info,
    save_company_info,
)
from bid_app.config import (
    BACKEND_LLM_CONFIG_PATH,
    DB_PATH,
    FILES_DIR,
    LLM_PROVIDERS,
    TEMPLATE_CATEGORIES,
    ensure_dirs,
)
from bid_app.database import LocalDB
from bid_app.document_export import (
    append_chapter_body_to_doc,
    configure_bid_document,
    add_chapter_title_paragraph,
    strip_leading_chapter_title,
)
from bid_app.document_reader import read_text_from_file
from bid_app.llm_client import (
    generate_bid_content,
    generate_chapter_directory,
    load_llm_backend_config,
    regenerate_single_chapter,
    test_llm_connectivity,
)
from bid_app.templates import load_template_library, save_template_library


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("投标助手")
        self.geometry("1180x780")
        self.minsize(980, 640)
        self._apply_ui_scaling()

        ensure_dirs()
        self.db = LocalDB(DB_PATH)
        self.status_var = tk.StringVar(value="就绪")
        self._row_map: dict[str, int] = {}
        self._selected_file_id: Optional[int] = None
        self._generated_text: str = ""
        self._chapter_items: List[tuple[str, str]] = []
        self._chapter_content_map: dict[str, str] = {}
        self._current_chapter_title: Optional[str] = None
        self.template_library, self.template_categories = load_template_library()
        self._error_logs: List[dict] = []

        self._build_ui()
        self._refresh_file_tree()
        self._refresh_tender_source()
        self._refresh_context_list()

    def _apply_ui_scaling(self) -> None:
        # 根据系统 DPI 自动调整 tkinter 缩放，避免高分屏字体发虚/过小
        try:
            dpi = float(self.winfo_fpixels("1i"))
            scale = max(1.0, min(2.0, dpi / 96.0))
            self.tk.call("tk", "scaling", scale)
        except Exception:
            pass

        base_font_size = 12
        if sys.platform.startswith("win"):
            try:
                dpi = float(self.winfo_fpixels("1i"))
                base_font_size = 13 if dpi >= 120 else 12
            except Exception:
                base_font_size = 13

        default_font = tkfont.nametofont("TkDefaultFont")
        text_font = tkfont.nametofont("TkTextFont")
        fixed_font = tkfont.nametofont("TkFixedFont")
        default_font.configure(family="Microsoft YaHei UI", size=base_font_size)
        text_font.configure(family="Microsoft YaHei UI", size=base_font_size)
        fixed_font.configure(family="Consolas", size=base_font_size)

        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except Exception:
            pass
        style.configure(".", font=("Microsoft YaHei UI", base_font_size))
        style.configure("Header.TLabel", font=("Microsoft YaHei UI", base_font_size + 2, "bold"))
        style.configure("SubHeader.TLabel", foreground="#444444")
        style.configure("TLabelframe", padding=8)
        style.configure("TLabelframe.Label", font=("Microsoft YaHei UI", base_font_size, "bold"))
        style.configure("Treeview", rowheight=34)
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", base_font_size, "bold"))
        style.configure("TButton", padding=(12, 8))
        style.configure("TEntry", padding=(8, 6))
        style.configure("TNotebook.Tab", padding=(16, 8))

    def _build_ui(self) -> None:
        outer = ttk.Frame(self, padding=10)
        outer.pack(fill=tk.BOTH, expand=True)

        nb = ttk.Notebook(outer)
        nb.pack(fill=tk.BOTH, expand=True)

        tab_db = ttk.Frame(nb, padding=10)
        tab_gen = ttk.Frame(nb, padding=10)
        tab_company = ttk.Frame(nb, padding=10)
        nb.add(tab_db, text="本地数据库")
        nb.add(tab_company, text="公司固定信息")
        nb.add(tab_gen, text="生成投标文件")

        self._build_db_tab(tab_db)
        self._build_company_tab(tab_company)
        self._build_gen_tab(tab_gen)

        footer = ttk.Frame(outer)
        footer.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(footer, textvariable=self.status_var, anchor=tk.W).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(footer, text="异常日志", command=self._open_error_log_window).pack(
            side=tk.RIGHT
        )

    def _set_status(self, text: str) -> None:
        self.status_var.set(text)

    def _record_error(self, title: str, err_obj) -> None:
        msg = str(err_obj)
        detail = traceback.format_exc()
        if not detail or detail.strip() == "NoneType: None":
            detail = msg
        self._error_logs.append(
            {
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "title": title,
                "message": msg,
                "detail": detail,
            }
        )

    def _show_error(self, title: str, err_obj) -> None:
        self._record_error(title, err_obj)
        messagebox.showerror(title, f"{err_obj}\n\n可点击底部“异常日志”查看详情。")

    def _show_progress_dialog(
        self, title: str, message: str, sub: str = ""
    ) -> None:
        self._close_progress_dialog()
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("520x200")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        self._progress_msg_var = tk.StringVar(value=message)
        self._progress_sub_var = tk.StringVar(value=sub)
        ttk.Label(frm, textvariable=self._progress_msg_var, wraplength=480).pack(
            anchor=tk.W, pady=(0, 4)
        )
        ttk.Label(
            frm,
            textvariable=self._progress_sub_var,
            wraplength=480,
            foreground="#333333",
        ).pack(anchor=tk.W, pady=(0, 8))
        bar = ttk.Progressbar(frm, mode="indeterminate")
        bar.pack(fill=tk.X)
        bar.start(10)
        self._progress_win = win
        self._progress_bar = bar
        self._center_progress_dialog()
        win.update_idletasks()
        win.lift()
        self.update_idletasks()

    def _close_progress_dialog(self) -> None:
        win = getattr(self, "_progress_win", None)
        bar = getattr(self, "_progress_bar", None)
        if bar is not None:
            try:
                bar.stop()
            except Exception:
                pass
        if win is not None:
            try:
                win.grab_release()
            except Exception:
                pass
            try:
                win.destroy()
            except Exception:
                pass
        self._progress_win = None
        self._progress_bar = None
        self._progress_msg_var = None
        self._progress_sub_var = None

    def _center_progress_dialog(self) -> None:
        win = getattr(self, "_progress_win", None)
        if win is None:
            return
        try:
            self.update_idletasks()
            win.update_idletasks()
            root_x = self.winfo_rootx()
            root_y = self.winfo_rooty()
            root_w = self.winfo_width()
            root_h = self.winfo_height()
            win_w = win.winfo_width()
            win_h = win.winfo_height()
            x = root_x + max(0, (root_w - win_w) // 2)
            y = root_y + max(0, (root_h - win_h) // 2)
            win.geometry(f"{win_w}x{win_h}+{x}+{y}")
        except Exception:
            pass

    def _update_progress_dialog(self, message: str, sub: Optional[str] = None) -> None:
        msg_var = getattr(self, "_progress_msg_var", None)
        if msg_var is not None:
            msg_var.set(message)
        if sub is not None:
            sub_var = getattr(self, "_progress_sub_var", None)
            if sub_var is not None:
                sub_var.set(sub)
        self._center_progress_dialog()
        self.update_idletasks()

    def _run_background_task(
        self,
        title: str,
        message: str,
        work_fn,
        success_fn,
        fail_title: str,
        fail_status: str,
    ) -> None:
        self._set_working_state(True)
        self._show_progress_dialog(title, message)
        holder = {"result": None, "error": None}

        def _worker() -> None:
            try:
                holder["result"] = work_fn()
            except Exception as e:
                holder["error"] = e

        th = threading.Thread(target=_worker, daemon=True)
        th.start()

        def _poll() -> None:
            if th.is_alive():
                self._center_progress_dialog()
                self.after(120, _poll)
                return
            self._close_progress_dialog()
            self._set_working_state(False)
            if holder["error"] is not None:
                self._show_error(fail_title, holder["error"])
                self._set_status(fail_status)
                return
            success_fn(holder["result"])

        self.after(120, _poll)

    def _set_working_state(self, working: bool) -> None:
        state = "disabled" if working else "normal"
        for name in ("btn_generate", "btn_regen", "btn_export_docx", "btn_auto_dir"):
            btn = getattr(self, name, None)
            if btn is not None:
                try:
                    btn.configure(state=state)
                except Exception:
                    pass
        try:
            self.configure(cursor="watch" if working else "")
        except Exception:
            pass

    def _open_error_log_window(self) -> None:
        win = tk.Toplevel(self)
        win.title("异常日志")
        win.geometry("820x520")
        win.transient(self)

        root = ttk.Frame(win, padding=10)
        root.pack(fill=tk.BOTH, expand=True)
        left = ttk.Frame(root)
        right = ttk.Frame(root)
        left.pack(side=tk.LEFT, fill=tk.Y)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0))

        ttk.Label(left, text="错误记录").pack(anchor=tk.W)
        lst = tk.Listbox(left, width=42, height=24, exportselection=False)
        lst.pack(fill=tk.Y, expand=True, pady=(6, 0))

        ttk.Label(right, text="详细信息").pack(anchor=tk.W)
        txt = scrolledtext.ScrolledText(right, wrap=tk.WORD)
        txt.pack(fill=tk.BOTH, expand=True, pady=(6, 0))

        def refresh() -> None:
            lst.delete(0, tk.END)
            for item in reversed(self._error_logs):
                lst.insert(tk.END, f"{item['time']} | {item['title']} | {item['message'][:36]}")
            if self._error_logs:
                lst.selection_set(0)
                on_pick(None)

        def on_pick(_event) -> None:
            sel = lst.curselection()
            if not sel:
                return
            idx = len(self._error_logs) - 1 - sel[0]
            item = self._error_logs[idx]
            txt.delete("1.0", tk.END)
            txt.insert(
                tk.END,
                f"时间：{item['time']}\n标题：{item['title']}\n消息：{item['message']}\n\n{item['detail']}",
            )

        def copy_detail() -> None:
            detail = txt.get("1.0", tk.END).strip()
            if not detail:
                return
            self.clipboard_clear()
            self.clipboard_append(detail)
            self.update_idletasks()
            messagebox.showinfo("成功", "异常详情已复制。", parent=win)

        lst.bind("<<ListboxSelect>>", on_pick)
        btns = ttk.Frame(right)
        btns.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(btns, text="复制详情", command=copy_detail).pack(side=tk.LEFT)
        ttk.Button(btns, text="关闭", command=win.destroy).pack(side=tk.RIGHT)
        refresh()

    def _build_company_tab(self, parent: ttk.Frame) -> None:
        info = migrate_legacy_company_info(load_company_info())
        save_company_info(info)
        frm = ttk.LabelFrame(parent, text="公司固定信息", padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="公司名称").grid(row=0, column=0, sticky=tk.W, pady=4)
        self.ent_company_name = ttk.Entry(frm, width=80)
        self.ent_company_name.grid(row=0, column=1, sticky=tk.EW, pady=4)
        self.ent_company_name.insert(0, info.get("company_name", ""))

        ttk.Label(frm, text="投标人").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.ent_bidder_name = ttk.Entry(frm, width=80)
        self.ent_bidder_name.grid(row=1, column=1, sticky=tk.EW, pady=4)
        self.ent_bidder_name.insert(0, info.get("bidder_name", ""))

        ttk.Label(frm, text="单位地址").grid(row=2, column=0, sticky=tk.W, pady=4)
        self.ent_address = ttk.Entry(frm, width=80)
        self.ent_address.grid(row=2, column=1, sticky=tk.EW, pady=4)
        self.ent_address.insert(0, info.get("address", ""))

        ttk.Label(frm, text="联系人").grid(row=3, column=0, sticky=tk.W, pady=4)
        self.ent_contact_name = ttk.Entry(frm, width=40)
        self.ent_contact_name.grid(row=3, column=1, sticky=tk.W, pady=4)
        self.ent_contact_name.insert(0, info.get("contact_name", ""))

        ttk.Label(frm, text="联系电话").grid(row=4, column=0, sticky=tk.W, pady=4)
        self.ent_contact_phone = ttk.Entry(frm, width=40)
        self.ent_contact_phone.grid(row=4, column=1, sticky=tk.W, pady=4)
        self.ent_contact_phone.insert(0, info.get("contact_phone", ""))

        ttk.Label(frm, text="邮政编码").grid(row=5, column=0, sticky=tk.W, pady=4)
        self.ent_postal_code = ttk.Entry(frm, width=40)
        self.ent_postal_code.grid(row=5, column=1, sticky=tk.W, pady=4)
        self.ent_postal_code.insert(0, info.get("postal_code", ""))

        ttk.Label(frm, text="许可证信息").grid(row=6, column=0, sticky=tk.W, pady=4)
        self.ent_license = ttk.Entry(frm, width=80)
        self.ent_license.grid(row=6, column=1, sticky=tk.EW, pady=4)
        self.ent_license.insert(0, info.get("license_info", ""))

        ttk.Label(frm, text="补充说明").grid(row=7, column=0, sticky=tk.NW, pady=4)
        self.txt_company_extra = scrolledtext.ScrolledText(frm, height=8, wrap=tk.WORD)
        self.txt_company_extra.grid(row=7, column=1, sticky=tk.NSEW, pady=4)
        self.txt_company_extra.insert(tk.END, info.get("extra_notes", ""))

        btns = ttk.Frame(frm)
        btns.grid(row=8, column=1, sticky=tk.W, pady=(8, 0))
        ttk.Button(btns, text="修改公司信息", command=self._enable_company_edit).pack(
            side=tk.LEFT
        )
        ttk.Button(btns, text="保存公司信息", command=self._save_company_info_ui).pack(
            side=tk.LEFT, padx=(12, 0)
        )
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(7, weight=1)
        self._company_editing = False
        self._set_company_fields_editable(False)

    def _set_company_fields_editable(self, editable: bool) -> None:
        state = "normal" if editable else "readonly"
        self.ent_company_name.configure(state=state)
        self.ent_bidder_name.configure(state=state)
        self.ent_address.configure(state=state)
        self.ent_contact_name.configure(state=state)
        self.ent_contact_phone.configure(state=state)
        self.ent_postal_code.configure(state=state)
        self.ent_license.configure(state=state)
        self.txt_company_extra.configure(state="normal" if editable else "disabled")

    def _enable_company_edit(self) -> None:
        self._company_editing = True
        self._set_company_fields_editable(True)
        self.ent_company_name.focus_set()
        self._set_status("已开启公司信息编辑")

    def _save_company_info_ui(self) -> None:
        if not getattr(self, "_company_editing", False):
            messagebox.showwarning("提示", "请先点击“修改公司信息”再编辑保存。")
            return
        data = {
            "company_name": self.ent_company_name.get().strip(),
            "bidder_name": self.ent_bidder_name.get().strip(),
            "address": self.ent_address.get().strip(),
            "contact_name": self.ent_contact_name.get().strip(),
            "contact_phone": self.ent_contact_phone.get().strip(),
            "postal_code": self.ent_postal_code.get().strip(),
            "license_info": self.ent_license.get().strip(),
            "extra_notes": self.txt_company_extra.get("1.0", tk.END).strip(),
        }
        save_company_info(data)
        self._company_editing = False
        self._set_company_fields_editable(False)
        messagebox.showinfo("成功", "公司固定信息已保存。")
        self._set_status("公司固定信息已保存")

    def _company_info_text(self) -> str:
        data = {
            "company_name": self.ent_company_name.get().strip(),
            "bidder_name": self.ent_bidder_name.get().strip(),
            "address": self.ent_address.get().strip(),
            "contact_name": self.ent_contact_name.get().strip(),
            "contact_phone": self.ent_contact_phone.get().strip(),
            "postal_code": self.ent_postal_code.get().strip(),
            "license_info": self.ent_license.get().strip(),
            "extra_notes": self.txt_company_extra.get("1.0", tk.END).strip(),
        }
        save_company_info(data)
        return (
            f"公司名称：{data['company_name']}\n"
            f"投标人：{data['bidder_name']}\n"
            f"单位地址：{data['address']}\n"
            f"联系人：{data['contact_name']}\n"
            f"联系电话：{data['contact_phone']}\n"
            f"邮政编码：{data['postal_code']}\n"
            f"许可证信息：{data['license_info']}\n"
            f"补充说明：{data['extra_notes'] or '无'}"
        )

    # ---------------------- 本地数据库 ----------------------
    def _build_db_tab(self, parent: ttk.Frame) -> None:
        top = ttk.Frame(parent)
        top.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(top, text="上传文件", command=self._upload_file).pack(side=tk.LEFT)
        ttk.Button(top, text="刷新列表", command=self._refresh_file_tree).pack(
            side=tk.LEFT, padx=(8, 0)
        )

        middle = ttk.Panedwindow(parent, orient=tk.HORIZONTAL)
        middle.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(middle)
        right = ttk.Frame(middle)
        middle.add(left, weight=3)
        middle.add(right, weight=2)

        cols = ("name", "ext", "uploaded")
        self.tree = ttk.Treeview(left, columns=cols, show="headings")
        self.tree.heading("name", text="文件名")
        self.tree.heading("ext", text="格式")
        self.tree.heading("uploaded", text="上传时间")
        self.tree.column("name", width=420, anchor=tk.W)
        self.tree.column("ext", width=100, anchor=tk.CENTER)
        self.tree.column("uploaded", width=170, anchor=tk.W)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree.bind("<<TreeviewSelect>>", self._on_select_file)
        ysb = ttk.Scrollbar(left, orient=tk.VERTICAL, command=self.tree.yview)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=ysb.set)

        ttk.Label(right, text="文件情况说明（可编辑）").pack(anchor=tk.W)
        self.txt_desc = scrolledtext.ScrolledText(right, height=14, wrap=tk.WORD)
        self.txt_desc.pack(fill=tk.BOTH, expand=True, pady=(6, 8))
        btns = ttk.Frame(right)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="保存说明", command=self._save_desc).pack(side=tk.LEFT)
        ttk.Button(btns, text="打开原文件", command=self._open_selected_file).pack(
            side=tk.LEFT, padx=(8, 0)
        )

    def _upload_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择数据文件", filetypes=[("所有文件", "*.*")]
        )
        if not path:
            return
        src = Path(path)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        dst = FILES_DIR / f"{ts}_{src.name}"
        try:
            shutil.copy2(str(src), str(dst))
            self.db.add_file(src.name, str(dst), src.suffix.lower(), "")
        except Exception as e:
            self._show_error("上传失败", e)
            return
        self._refresh_file_tree()
        self._refresh_tender_source()
        self._refresh_context_list()
        self._set_status(f"上传成功：{src.name}")

    def _refresh_file_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._row_map.clear()
        rows = self.db.list_files()
        for r in rows:
            iid = self.tree.insert(
                "",
                tk.END,
                values=(r["original_name"], r["ext"], r["uploaded_at"]),
            )
            self._row_map[iid] = int(r["id"])

    def _on_select_file(self, _event: tk.Event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        file_id = self._row_map.get(sel[0])
        if file_id is None:
            return
        self._selected_file_id = file_id
        row = self.db.get_file(file_id)
        if row is None:
            return
        self.txt_desc.delete("1.0", tk.END)
        self.txt_desc.insert(tk.END, row["description"] or "")

    def _save_desc(self) -> None:
        if self._selected_file_id is None:
            messagebox.showwarning("提示", "请先在左侧选择一个文件。")
            return
        desc = self.txt_desc.get("1.0", tk.END).strip()
        self.db.update_description(self._selected_file_id, desc)
        messagebox.showinfo("成功", "文件情况说明已保存。")
        self._refresh_context_list()
        self._set_status("文件情况说明已保存")

    def _open_selected_file(self) -> None:
        if self._selected_file_id is None:
            messagebox.showwarning("提示", "请先选择文件。")
            return
        row = self.db.get_file(self._selected_file_id)
        if row is None:
            return
        p = Path(row["stored_path"])
        if not p.exists():
            self._show_error("失败", RuntimeError("文件不存在。"))
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(p))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                import subprocess

                subprocess.Popen(["open", str(p)])
            else:
                import subprocess

                subprocess.Popen(["xdg-open", str(p)])
        except Exception as e:
            self._show_error("失败", e)
            self._set_status("打开文件失败")
            return
        self._set_status(f"已打开：{p.name}")

    # ---------------------- 大模型生成 ----------------------
    def _build_gen_tab(self, parent: ttk.Frame) -> None:
        sources = ttk.LabelFrame(parent, text="输入招标文件", padding=8)
        sources.pack(fill=tk.X, pady=(0, 8))
        row1 = ttk.Frame(sources)
        row1.pack(fill=tk.X)
        ttk.Label(row1, text="文件库招标文件").grid(row=0, column=0, sticky=tk.W)
        self.combo_tender_source = ttk.Combobox(row1, state="readonly")
        self.combo_tender_source.grid(row=0, column=1, sticky=tk.EW, padx=(8, 8))
        self.combo_tender_source.bind(
            "<<ComboboxSelected>>", lambda _e: self._load_tender_file_to_input()
        )
        ttk.Button(row1, text="浏览电脑文件", command=self._pick_local_tender_file).grid(
            row=0, column=2, sticky=tk.W
        )
        row1.columnconfigure(1, weight=1)

        row2 = ttk.Frame(sources)
        row2.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(row2, text="检测模型连接", command=self._test_qwen_connection).pack(
            side=tk.LEFT
        )
        ttk.Button(row2, text="后端模型设置", command=self._open_backend_model_settings).pack(
            side=tk.LEFT, padx=(8, 0)
        )
        self.tender_loading_bar = ttk.Progressbar(
            sources, mode="indeterminate", length=280
        )
        self.tender_loading_bar.pack(fill=tk.X, pady=(8, 0))
        self.tender_loading_bar.pack_forget()
        ttk.Label(sources, text="招标文件内容").pack(anchor=tk.W, pady=(8, 0))
        self.txt_tender_input = scrolledtext.ScrolledText(sources, height=7, wrap=tk.WORD)
        self.txt_tender_input.pack(fill=tk.X, pady=(4, 0))

        ttk.Label(parent, text="新的招标要求要点").pack(anchor=tk.W)
        self.txt_req = scrolledtext.ScrolledText(parent, height=4, wrap=tk.WORD)
        self.txt_req.pack(fill=tk.X, pady=(4, 8))

        chapter_box = ttk.LabelFrame(parent, text="章节目录（左可调序，右可编辑内容）", padding=8)
        chapter_box.pack(fill=tk.BOTH, expand=True, pady=(0, 8))
        paned = ttk.Panedwindow(chapter_box, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)
        left = ttk.Frame(paned)
        right = ttk.Frame(paned)
        paned.add(left, weight=2)
        paned.add(right, weight=5)

        self.lst_chapters = tk.Listbox(left, height=12, exportselection=False)
        self.lst_chapters.pack(fill=tk.BOTH, expand=True)
        self.lst_chapters.bind("<<ListboxSelect>>", self._on_select_chapter)
        self.lst_chapters.bind("<Double-Button-1>", self._rename_selected_chapter)
        for t in ("第一章 商务部分", "第二章 价格部分", "第三章 技术部分"):
            self.lst_chapters.insert(tk.END, t)
            self._chapter_content_map[t] = ""

        left_btns = ttk.Frame(left)
        left_btns.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(left_btns, text="上移", command=lambda: self._move_chapter(-1)).pack(side=tk.LEFT)
        ttk.Button(left_btns, text="下移", command=lambda: self._move_chapter(1)).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(left_btns, text="新增", command=self._add_chapter).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(left_btns, text="删除", command=self._delete_chapter).pack(side=tk.LEFT, padx=(6, 0))
        self.btn_auto_dir = ttk.Button(left_btns, text="自动生成目录", command=self._auto_generate_chapter_directory)
        self.btn_auto_dir.pack(
            side=tk.LEFT, padx=(6, 0)
        )

        ttk.Label(right, text="章节内容").pack(anchor=tk.W)
        self.txt_chapter_content = scrolledtext.ScrolledText(right, wrap=tk.WORD)
        self.txt_chapter_content.pack(fill=tk.BOTH, expand=True, pady=(4, 0))

        template_box = ttk.LabelFrame(parent, text="模板章节库（可插入）", padding=8)
        template_box.pack(fill=tk.X, pady=(0, 8))
        row_tpl1 = ttk.Frame(template_box)
        row_tpl1.pack(fill=tk.X)
        ttk.Label(row_tpl1, text="分类").pack(side=tk.LEFT)
        self.combo_template_filter = ttk.Combobox(
            row_tpl1, state="readonly", values=TEMPLATE_CATEGORIES, width=8
        )
        self.combo_template_filter.pack(side=tk.LEFT, padx=(6, 8))
        self.combo_template_filter.set("全部")
        self.combo_template_filter.bind(
            "<<ComboboxSelected>>", lambda _e: self._refresh_template_combo()
        )
        ttk.Label(row_tpl1, text="搜索").pack(side=tk.LEFT)
        self.ent_template_search = ttk.Entry(row_tpl1, width=16)
        self.ent_template_search.pack(side=tk.LEFT, padx=(6, 8))
        self.ent_template_search.bind("<KeyRelease>", lambda _e: self._refresh_template_combo())
        ttk.Label(row_tpl1, text="模板").pack(side=tk.LEFT)
        self.combo_template = ttk.Combobox(
            row_tpl1, state="readonly", values=[], width=24
        )
        self.combo_template.pack(side=tk.LEFT, padx=(8, 8))
        self._refresh_template_combo()
        row_tpl2 = ttk.Frame(template_box)
        row_tpl2.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(
            row_tpl2, text="插入到当前章节", command=self._insert_template_to_selected_chapter
        ).pack(side=tk.LEFT)
        ttk.Button(
            row_tpl2, text="管理模板库", command=self._open_template_manager
        ).pack(side=tk.LEFT, padx=(8, 0))

        act = ttk.Frame(parent)
        act.pack(fill=tk.X, pady=(0, 8))
        act1 = ttk.Frame(act)
        act1.pack(fill=tk.X)
        self.btn_generate = ttk.Button(act1, text="生成投标文件", command=self._generate_bid)
        self.btn_generate.pack(side=tk.LEFT)
        self.btn_regen = ttk.Button(act1, text="按章单独重生", command=self._regenerate_selected_chapter)
        self.btn_regen.pack(
            side=tk.LEFT, padx=(8, 0)
        )
        act2 = ttk.Frame(act)
        act2.pack(fill=tk.X, pady=(6, 0))
        self.btn_export_docx = ttk.Button(act2, text="导出 DOCX", command=self._export_docx)
        self.btn_export_docx.pack(
            side=tk.LEFT
        )

        self._refresh_tender_source()
        self.lst_chapters.selection_set(0)
        self._on_select_chapter(None)

    def _move_chapter(self, delta: int) -> None:
        sel = self.lst_chapters.curselection()
        if not sel:
            return
        self._save_current_chapter_content()
        i = sel[0]
        j = i + delta
        if j < 0 or j >= self.lst_chapters.size():
            return
        text = self.lst_chapters.get(i)
        self.lst_chapters.delete(i)
        self.lst_chapters.insert(j, text)
        self._renumber_chapters()
        self.lst_chapters.selection_set(j)
        self._on_select_chapter(None)

    def _reset_chapters(self) -> None:
        self._save_current_chapter_content()
        self.lst_chapters.delete(0, tk.END)
        self.lst_chapters.insert(tk.END, "第一章 商务部分")
        self.lst_chapters.insert(tk.END, "第二章 价格部分")
        self.lst_chapters.insert(tk.END, "第三章 技术部分")
        for t in ("第一章 商务部分", "第二章 价格部分", "第三章 技术部分"):
            self._chapter_content_map.setdefault(t, "")
        self.lst_chapters.selection_set(0)
        self._on_select_chapter(None)

    def _chapter_suffix(self, title: str) -> str:
        m = re.match(r"^第[零一二三四五六七八九十壹贰叁肆伍陆柒捌玖拾0-9]+章\s*(.*)$", title.strip())
        suffix = m.group(1).strip() if m else title.strip()
        return suffix or "新章节"

    def _to_cn_num(self, n: int) -> str:
        digits = "零一二三四五六七八九"
        if n <= 0:
            return str(n)
        if n < 10:
            return digits[n]
        if n < 20:
            return "十" + (digits[n % 10] if n % 10 else "")
        if n < 100:
            tens = digits[n // 10] + "十"
            ones = digits[n % 10] if n % 10 else ""
            return tens + ones
        return str(n)

    def _renumber_chapters(self) -> None:
        old_titles = [self.lst_chapters.get(i) for i in range(self.lst_chapters.size())]
        old_map = dict(self._chapter_content_map)
        new_titles: List[str] = []
        new_map: dict[str, str] = {}
        for idx, old in enumerate(old_titles, start=1):
            suffix = self._chapter_suffix(old)
            new_title = f"第{self._to_cn_num(idx)}章 {suffix}"
            new_titles.append(new_title)
            new_map[new_title] = old_map.get(old, "")
        self.lst_chapters.delete(0, tk.END)
        for t in new_titles:
            self.lst_chapters.insert(tk.END, t)
        self._chapter_content_map = new_map

    def _current_chapter_titles(self) -> List[str]:
        titles = [self.lst_chapters.get(i) for i in range(self.lst_chapters.size())]
        return [t.strip() for t in titles if t.strip()]

    def _selected_chapter_title(self) -> Optional[str]:
        sel = self.lst_chapters.curselection()
        if not sel:
            return None
        return self.lst_chapters.get(sel[0]).strip()

    def _save_current_chapter_content(self) -> None:
        if not self._current_chapter_title:
            return
        self._chapter_content_map[self._current_chapter_title] = self.txt_chapter_content.get(
            "1.0", tk.END
        ).strip()

    def _on_select_chapter(self, _event: Optional[tk.Event]) -> None:
        self._save_current_chapter_content()
        title = self._selected_chapter_title()
        self._current_chapter_title = title
        self.txt_chapter_content.delete("1.0", tk.END)
        if title:
            self.txt_chapter_content.insert(
                tk.END, self._chapter_content_map.get(title, "")
            )

    def _add_chapter(self) -> None:
        name = "新章节"
        self.lst_chapters.insert(tk.END, name)
        self._chapter_content_map[name] = ""
        self._renumber_chapters()
        self.lst_chapters.selection_clear(0, tk.END)
        self.lst_chapters.selection_set(self.lst_chapters.size() - 1)
        self._on_select_chapter(None)

    def _delete_chapter(self) -> None:
        sel = self.lst_chapters.curselection()
        if not sel:
            return
        idx = sel[0]
        title = self.lst_chapters.get(idx)
        self.lst_chapters.delete(idx)
        self._chapter_content_map.pop(title, None)
        self._renumber_chapters()
        if self.lst_chapters.size() > 0:
            new_idx = min(idx, self.lst_chapters.size() - 1)
            self.lst_chapters.selection_set(new_idx)
            self._on_select_chapter(None)
        else:
            self._current_chapter_title = None
            self.txt_chapter_content.delete("1.0", tk.END)

    def _auto_generate_chapter_directory(self) -> None:
        tender_text = self.txt_tender_input.get("1.0", tk.END).strip()
        if not tender_text:
            messagebox.showwarning("提示", "请先输入或加载招标文件内容。")
            return
        self._save_current_chapter_content()
        self._set_status("正在自动生成投标文件目录...")

        def _work():
            return generate_chapter_directory(tender_text)

        def _on_success(generated):
            old_map = dict(self._chapter_content_map)
            self.lst_chapters.delete(0, tk.END)
            self._chapter_content_map = {}
            for i, raw in enumerate(generated, start=1):
                suffix = self._chapter_suffix(raw)
                title = f"第{self._to_cn_num(i)}章 {suffix}"
                self.lst_chapters.insert(tk.END, title)
                self._chapter_content_map[title] = old_map.get(title, "")
            if self.lst_chapters.size() > 0:
                self.lst_chapters.selection_set(0)
            self._on_select_chapter(None)
            self._set_status("目录生成完成，可继续修改")

        self._run_background_task(
            title="目录生成中",
            message="正在通过大模型分析招标文件并生成章节目录，请稍候...",
            work_fn=_work,
            success_fn=_on_success,
            fail_title="目录生成失败",
            fail_status="目录生成失败",
        )

    def _rename_selected_chapter(self, _event: tk.Event) -> None:
        title = self._selected_chapter_title()
        if not title:
            return
        suffix = self._chapter_suffix(title)
        new_suffix = simpledialog.askstring("修改章节名称", "请输入章节名称：", initialvalue=suffix)
        if new_suffix is None:
            return
        new_suffix = new_suffix.strip()
        if not new_suffix:
            return
        idx = self.lst_chapters.curselection()[0]
        self.lst_chapters.delete(idx)
        self.lst_chapters.insert(idx, new_suffix)
        self._renumber_chapters()
        self.lst_chapters.selection_set(idx)
        self._on_select_chapter(None)

    def _refresh_template_combo(self) -> None:
        cat = getattr(self, "combo_template_filter", None)
        kw = getattr(self, "ent_template_search", None)
        selected_cat = cat.get().strip() if cat else "全部"
        keyword = kw.get().strip().lower() if kw else ""
        names = sorted(self.template_library.keys())
        if selected_cat and selected_cat != "全部":
            names = [n for n in names if self.template_categories.get(n, "通用") == selected_cat]
        if keyword:
            names = [n for n in names if keyword in n.lower() or keyword in self.template_library.get(n, "").lower()]
        self.combo_template["values"] = names
        if names:
            current = self.combo_template.get().strip()
            if current in names:
                return
            self.combo_template.current(0)
        else:
            self.combo_template.set("")

    def _insert_template_to_selected_chapter(self) -> None:
        chapter = self._selected_chapter_title()
        if not chapter:
            messagebox.showwarning("提示", "请先在章节列表中选中一个章节。")
            return
        template_name = self.combo_template.get().strip()
        if not template_name:
            messagebox.showwarning("提示", "请先选择模板。")
            return
        tpl = self.template_library.get(template_name, "").strip()
        if not tpl:
            messagebox.showwarning("提示", "模板内容为空。")
            return
        old = self._chapter_content_map.get(chapter, "")
        self._chapter_content_map[chapter] = f"{old}\n\n{tpl}".strip()
        if self._current_chapter_title == chapter:
            self.txt_chapter_content.delete("1.0", tk.END)
            self.txt_chapter_content.insert(tk.END, self._chapter_content_map[chapter])
        messagebox.showinfo("成功", f"已插入模板到：{chapter}")
        self._set_status(f"模板已插入：{template_name} -> {chapter}")

    def _open_template_manager(self) -> None:
        win = tk.Toplevel(self)
        win.title("模板库管理")
        win.geometry("860x560")
        win.transient(self)

        root = ttk.Frame(win, padding=10)
        root.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(root)
        right = ttk.Frame(root)
        left.pack(side=tk.LEFT, fill=tk.Y)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0))

        ttk.Label(left, text="模板列表").pack(anchor=tk.W)
        lst = tk.Listbox(left, width=28, height=24, exportselection=False)
        lst.pack(fill=tk.Y, expand=True, pady=(6, 6))

        name_row = ttk.Frame(right)
        name_row.pack(fill=tk.X)
        ttk.Label(name_row, text="模板名称").pack(side=tk.LEFT)
        ent_name = ttk.Entry(name_row)
        ent_name.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 0))

        ttk.Label(right, text="模板内容").pack(anchor=tk.W, pady=(8, 0))
        txt_content = scrolledtext.ScrolledText(right, wrap=tk.WORD)
        txt_content.pack(fill=tk.BOTH, expand=True, pady=(6, 0))

        def refresh_list(select_name: str = "") -> None:
            lst.delete(0, tk.END)
            current_cat = combo_cat.get().strip()
            keyword = ent_search.get().strip().lower()
            names = sorted(self.template_library.keys())
            if current_cat and current_cat != "全部":
                names = [
                    n
                    for n in names
                    if self.template_categories.get(n, "通用") == current_cat
                ]
            if keyword:
                names = [
                    n
                    for n in names
                    if keyword in n.lower() or keyword in self.template_library.get(n, "").lower()
                ]
            for n in names:
                lst.insert(tk.END, n)
            if not names:
                ent_name.delete(0, tk.END)
                combo_item_cat.set("通用")
                txt_content.delete("1.0", tk.END)
                return
            idx = 0
            if select_name in names:
                idx = names.index(select_name)
            lst.selection_clear(0, tk.END)
            lst.selection_set(idx)
            lst.event_generate("<<ListboxSelect>>")

        def on_pick(_event: tk.Event) -> None:
            sel = lst.curselection()
            if not sel:
                return
            name = lst.get(sel[0]).strip()
            ent_name.delete(0, tk.END)
            ent_name.insert(0, name)
            combo_item_cat.set(self.template_categories.get(name, "通用"))
            txt_content.delete("1.0", tk.END)
            txt_content.insert(tk.END, self.template_library.get(name, ""))

        lst.bind("<<ListboxSelect>>", on_pick)

        btns = ttk.Frame(right)
        btns.pack(fill=tk.X, pady=(8, 0))

        filter_row = ttk.Frame(left)
        filter_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(filter_row, text="分类").pack(side=tk.LEFT)
        combo_cat = ttk.Combobox(
            filter_row, state="readonly", values=TEMPLATE_CATEGORIES, width=8
        )
        combo_cat.pack(side=tk.LEFT, padx=(6, 6))
        combo_cat.set("全部")
        ttk.Label(filter_row, text="搜索").pack(side=tk.LEFT)
        ent_search = ttk.Entry(filter_row, width=10)
        ent_search.pack(side=tk.LEFT, padx=(6, 0))
        combo_cat.bind("<<ComboboxSelected>>", lambda _e: refresh_list())
        ent_search.bind("<KeyRelease>", lambda _e: refresh_list())

        item_cat_row = ttk.Frame(right)
        item_cat_row.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(item_cat_row, text="模板分类").pack(side=tk.LEFT)
        combo_item_cat = ttk.Combobox(
            item_cat_row, state="readonly", values=TEMPLATE_CATEGORIES[1:], width=8
        )
        combo_item_cat.pack(side=tk.LEFT, padx=(8, 0))
        combo_item_cat.set("通用")

        def on_new() -> None:
            ent_name.delete(0, tk.END)
            txt_content.delete("1.0", tk.END)
            ent_name.focus_set()

        def on_save() -> None:
            name = ent_name.get().strip()
            content = txt_content.get("1.0", tk.END).strip()
            if not name:
                messagebox.showwarning("提示", "模板名称不能为空。", parent=win)
                return
            if not content:
                messagebox.showwarning("提示", "模板内容不能为空。", parent=win)
                return
            category = combo_item_cat.get().strip() or "通用"
            if category not in TEMPLATE_CATEGORIES:
                category = "通用"
            self.template_library[name] = content
            self.template_categories[name] = category
            save_template_library(self.template_library, self.template_categories)
            self._refresh_template_combo()
            refresh_list(select_name=name)
            messagebox.showinfo("成功", "模板已保存。", parent=win)

        def on_delete() -> None:
            sel = lst.curselection()
            if not sel:
                messagebox.showwarning("提示", "请先选择一个模板。", parent=win)
                return
            name = lst.get(sel[0]).strip()
            if not name:
                return
            ok = messagebox.askyesno("确认", f"确定删除模板：{name}？", parent=win)
            if not ok:
                return
            if name in self.template_library:
                del self.template_library[name]
            if name in self.template_categories:
                del self.template_categories[name]
            save_template_library(self.template_library, self.template_categories)
            self._refresh_template_combo()
            refresh_list()

        def on_close() -> None:
            self._refresh_template_combo()
            win.destroy()

        ttk.Button(btns, text="新建", command=on_new).pack(side=tk.LEFT)
        ttk.Button(btns, text="保存/更新", command=on_save).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(btns, text="删除", command=on_delete).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(btns, text="关闭", command=on_close).pack(side=tk.RIGHT)

        refresh_list()

    def _parse_generated_by_chapters(self, text: str) -> List[tuple[str, str]]:
        lines = text.splitlines()
        sections: List[tuple[str, List[str]]] = []
        current_title = "投标文件草稿"
        current_body: List[str] = []
        for ln in lines:
            s = ln.strip()
            if (s.startswith("第") and "章" in s[:8]) or s.startswith("##"):
                if current_body:
                    sections.append((current_title, current_body))
                current_title = s.replace("##", "").strip()
                current_body = []
            else:
                current_body.append(ln)
        if current_body:
            sections.append((current_title, current_body))
        return [(t, "\n".join(b).strip()) for t, b in sections]

    def _extract_by_expected_titles(
        self, text: str, expected_titles: List[str]
    ) -> dict[str, str]:
        raw_lines = [ln.rstrip() for ln in text.splitlines()]
        title_set = set(expected_titles)
        pos: List[tuple[int, str]] = []
        for i, ln in enumerate(raw_lines):
            s = ln.strip()
            if not s:
                continue
            # 兼容 markdown 标题写法
            norm = s.replace("#", "").strip()
            if norm in title_set:
                pos.append((i, norm))
        out: dict[str, str] = {t: "" for t in expected_titles}
        if not pos:
            if expected_titles:
                out[expected_titles[0]] = text.strip()
            return out
        for idx, (start, title) in enumerate(pos):
            end = pos[idx + 1][0] if idx + 1 < len(pos) else len(raw_lines)
            body = "\n".join(raw_lines[start + 1 : end]).strip()
            out[title] = body
        return out

    def _ordered_output_text(self) -> str:
        self._save_current_chapter_content()
        chapters = self._current_chapter_titles()
        parts: List[str] = []
        for t in chapters:
            body = self._chapter_content_map.get(t, "").strip()
            parts.append(f"{t}\n{body}".strip())
        return "\n\n".join([p for p in parts if p]).strip()

    def _refresh_tender_source(self) -> None:
        rows = self.db.list_files()
        self._tender_map: dict[str, int] = {}
        values: List[str] = []
        for r in rows:
            label = f"{r['id']} - {r['original_name']}"
            values.append(label)
            self._tender_map[label] = int(r["id"])
        if hasattr(self, "combo_tender_source"):
            self.combo_tender_source["values"] = values
            self.combo_tender_source.set("")

    def _refresh_context_list(self) -> None:
        return

    def _selected_tender_row(self) -> Optional[sqlite3.Row]:
        label = self.combo_tender_source.get().strip()
        if not label:
            return None
        fid = self._tender_map.get(label)
        if fid is None:
            return None
        return self.db.get_file(fid)

    def _show_tender_loading(self) -> None:
        if not hasattr(self, "tender_loading_bar"):
            return
        self.tender_loading_bar.pack(fill=tk.X, pady=(8, 0))
        self.tender_loading_bar.start(10)
        self.update_idletasks()

    def _hide_tender_loading(self) -> None:
        if not hasattr(self, "tender_loading_bar"):
            return
        self.tender_loading_bar.stop()
        self.tender_loading_bar.pack_forget()
        self.update_idletasks()

    def _load_tender_file_to_input(self) -> None:
        row = self._selected_tender_row()
        if row is None:
            messagebox.showwarning("提示", "请先选择文件库中的招标文件。")
            return
        self._show_tender_loading()
        try:
            text = read_text_from_file(row["stored_path"], max_chars=200000)
            self.txt_tender_input.delete("1.0", tk.END)
            self.txt_tender_input.insert(tk.END, text)
            self._set_status(f"已加载招标文件：{row['original_name']}")
        finally:
            self._hide_tender_loading()

    def _pick_local_tender_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择招标文件",
            filetypes=[
                ("Word 文档", "*.docx"),
                ("PDF 文档", "*.pdf"),
                ("文本文件", "*.txt *.md"),
                ("所有文件", "*.*"),
            ],
        )
        if not path:
            return
        self._show_tender_loading()
        try:
            text = read_text_from_file(path, max_chars=200000)
            if (
                text.startswith("暂不支持")
                or text.startswith("读取 Word 失败")
                or text.startswith("读取 PDF 失败")
            ):
                messagebox.showwarning("读取提示", text)
                self._set_status("招标文件读取失败，请更换为可解析格式")
                return
            self.txt_tender_input.delete("1.0", tk.END)
            self.txt_tender_input.insert(tk.END, text)
            self._set_status(f"已加载本地招标文件：{Path(path).name}")
        finally:
            self._hide_tender_loading()

    def _test_qwen_connection(self) -> None:
        self._set_status("正在检测模型连接...")
        self.update_idletasks()
        try:
            result = test_llm_connectivity()
        except Exception as e:
            self._show_error("连接失败", e)
            self._set_status("模型连接失败")
            return
        messagebox.showinfo("连接成功", f"模型连通正常。\n返回：{result}")
        self._set_status("模型连接成功")

    def _open_backend_model_settings(self) -> None:
        try:
            cfg = load_llm_backend_config()
        except Exception:
            cfg = {
                "provider": "qwen",
                "api_key": "",
                "model": "qwen-plus",
                "timeout_seconds": 600,
                "timeout_connect_seconds": 30,
                "max_retries": 3,
            }
        win = tk.Toplevel(self)
        win.title("后端模型设置")
        win.geometry("580x340")
        win.transient(self)
        frm = ttk.Frame(win, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        provider_ids = list(LLM_PROVIDERS.keys())
        provider_labels = [LLM_PROVIDERS[p]["label"] for p in provider_ids]
        current_provider = str(cfg.get("provider", "qwen"))
        if current_provider not in LLM_PROVIDERS:
            current_provider = "qwen"

        ttk.Label(frm, text="模型提供商").grid(row=0, column=0, sticky=tk.W, pady=6)
        combo_provider = ttk.Combobox(
            frm, state="readonly", values=provider_labels, width=36
        )
        combo_provider.grid(row=0, column=1, sticky=tk.W, pady=6)
        combo_provider.current(provider_ids.index(current_provider))

        ttk.Label(frm, text="模型名称").grid(row=1, column=0, sticky=tk.W, pady=6)
        combo_model = ttk.Combobox(frm, state="readonly", width=28)
        combo_model.grid(row=1, column=1, sticky=tk.W, pady=6)

        def _provider_id_from_label(label: str) -> str:
            for pid, meta in LLM_PROVIDERS.items():
                if meta["label"] == label:
                    return pid
            return "qwen"

        def _refresh_models(*_args) -> None:
            pid = _provider_id_from_label(combo_provider.get())
            models = LLM_PROVIDERS[pid]["models"]
            combo_model["values"] = models
            current = str(cfg.get("model", ""))
            if current in models:
                combo_model.set(current)
            else:
                combo_model.set(LLM_PROVIDERS[pid]["default_model"])

        combo_provider.bind("<<ComboboxSelected>>", _refresh_models)
        _refresh_models()

        ttk.Label(frm, text="连接超时(秒)").grid(row=2, column=0, sticky=tk.W, pady=6)
        ent_tconn = ttk.Entry(frm, width=12)
        ent_tconn.grid(row=2, column=1, sticky=tk.W, pady=6)
        ent_tconn.insert(0, str(cfg.get("timeout_connect_seconds", 30)))

        ttk.Label(frm, text="读取超时(秒)").grid(row=3, column=0, sticky=tk.W, pady=6)
        ent_timeout = ttk.Entry(frm, width=12)
        ent_timeout.grid(row=3, column=1, sticky=tk.W, pady=6)
        ent_timeout.insert(0, str(cfg.get("timeout_seconds", 600)))

        ttk.Label(frm, text="失败重试次数").grid(row=4, column=0, sticky=tk.W, pady=6)
        ent_retry = ttk.Entry(frm, width=12)
        ent_retry.grid(row=4, column=1, sticky=tk.W, pady=6)
        ent_retry.insert(0, str(cfg.get("max_retries", 3)))

        ttk.Label(frm, text="API Key").grid(row=5, column=0, sticky=tk.W, pady=6)
        ent_key = ttk.Entry(frm, width=40, show="*")
        ent_key.grid(row=5, column=1, sticky=tk.W, pady=6)
        ent_key.insert(0, str(cfg.get("api_key", "")))

        def on_save() -> None:
            pid = _provider_id_from_label(combo_provider.get())
            default_model = LLM_PROVIDERS[pid]["default_model"]
            data = {
                "provider": pid,
                "api_key": ent_key.get().strip(),
                "model": combo_model.get().strip() or default_model,
                "timeout_connect_seconds": int(ent_tconn.get().strip() or "30"),
                "timeout_seconds": int(ent_timeout.get().strip() or "600"),
                "max_retries": int(ent_retry.get().strip() or "3"),
            }
            BACKEND_LLM_CONFIG_PATH.write_text(
                json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            messagebox.showinfo("成功", "后端模型设置已保存。", parent=win)
            self._set_status("后端模型设置已保存")
            win.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=1, sticky=tk.W, pady=(12, 0))
        ttk.Button(btns, text="保存", command=on_save).pack(side=tk.LEFT)
        ttk.Button(btns, text="取消", command=win.destroy).pack(side=tk.LEFT, padx=(8, 0))

    def _generate_bid(self) -> None:
        tender_text = self.txt_tender_input.get("1.0", tk.END).strip()
        if not tender_text:
            messagebox.showwarning("提示", "请先输入或加载招标文件内容。")
            return
        req = self.txt_req.get("1.0", tk.END).strip()
        company_info_text = self._company_info_text()
        self._save_current_chapter_content()
        self._set_status("正在生成投标文件（两阶段）…")

        char_len = len(tender_text)
        req_len = len(req)
        co_len = len(company_info_text)
        sub_phase1 = (
            f"• 招标文件长度：约 {char_len} 字符\n"
            f"• 「新的招标要求要点」：{req_len} 字符（可为空）\n"
            f"• 公司固定信息：约 {co_len} 字符（已注入后续步骤）\n"
            "• 当前子任务：调用大模型，根据招标条款生成「投标章节目录」\n"
            "• 说明：模型会通读招标书并拆分商务/技术/资质等结构，请稍候…"
        )
        self._set_working_state(True)
        self._show_progress_dialog(
            "生成投标文件中",
            "步骤 1 / 2  ｜ 正在生成投标章节目录",
            sub_phase1,
        )

        holder1 = {"result": None, "error": None}

        def _worker_dir() -> None:
            try:
                holder1["result"] = generate_chapter_directory(tender_text)
            except Exception as e:
                holder1["error"] = e

        th1 = threading.Thread(target=_worker_dir, daemon=True)
        th1.start()

        def _poll_phase1() -> None:
            if th1.is_alive():
                self._center_progress_dialog()
                self.after(120, _poll_phase1)
                return
            if holder1["error"] is not None:
                self._close_progress_dialog()
                self._set_working_state(False)
                self._show_error("目录生成失败", holder1["error"])
                self._set_status("目录生成失败")
                return

            generated = holder1["result"]
            self.lst_chapters.delete(0, tk.END)
            self._chapter_content_map = {}
            for i, raw in enumerate(generated, start=1):
                suffix = self._chapter_suffix(raw)
                title = f"第{self._to_cn_num(i)}章 {suffix}"
                self.lst_chapters.insert(tk.END, title)
                self._chapter_content_map[title] = ""

            chapter_titles = self._current_chapter_titles()
            chapter_req_parts = [
                f"{t}\n要求：按招标文件要求撰写，并结合公司固定信息"
                for t in chapter_titles
            ]
            chapter_requirements_text = "\n\n".join(chapter_req_parts).strip()

            n = len(chapter_titles)
            lines = [f"  {i + 1}. {chapter_titles[i]}" for i in range(min(8, n))]
            preview = "\n".join(lines)
            if n > 8:
                preview += f"\n  … 共 {n} 章（仅预览前 8 章标题）"
            sub_phase2 = (
                f"• 目录已就绪：共 {n} 章\n"
                f"{preview}\n"
                "• 当前子任务：调用大模型，按上述目录逐章生成「投标正文」\n"
                "• 已携带：招标文件全文 + 公司固定信息 + 各章编写要求\n"
                "• 正文较长时等待时间可能达到数十秒至数分钟，请勿关闭窗口…"
            )
            self._update_progress_dialog(
                "步骤 2 / 2  ｜ 正在生成各章投标正文",
                sub_phase2,
            )
            self._set_status(f"目录已生成（{n} 章），正在生成正文…")

            holder2 = {"result": None, "error": None}

            def _worker_content() -> None:
                try:
                    holder2["result"] = generate_bid_content(
                        tender_text=tender_text,
                        new_requirements=req,
                        company_info_text=company_info_text,
                        chapter_titles=chapter_titles,
                        chapter_requirements_text=chapter_requirements_text,
                    )
                except Exception as e:
                    holder2["error"] = e

            th2 = threading.Thread(target=_worker_content, daemon=True)
            th2.start()

            def _poll_phase2() -> None:
                if th2.is_alive():
                    self._center_progress_dialog()
                    self.after(120, _poll_phase2)
                    return
                self._close_progress_dialog()
                self._set_working_state(False)
                if holder2["error"] is not None:
                    self._show_error("生成失败", holder2["error"])
                    self._set_status("生成失败")
                    return
                out = holder2["result"]
                self._generated_text = out
                mapped = self._extract_by_expected_titles(out, chapter_titles)
                for t in chapter_titles:
                    body = mapped.get(t, "").strip()
                    if body:
                        self._chapter_content_map[t] = body
                if self.lst_chapters.size() > 0:
                    self.lst_chapters.selection_clear(0, tk.END)
                    self.lst_chapters.selection_set(0)
                self._on_select_chapter(None)
                self._set_status("生成完成，可预览并导出")

            self.after(120, _poll_phase2)

        self.after(120, _poll_phase1)

    def _regenerate_selected_chapter(self) -> None:
        title = self._selected_chapter_title()
        if not title:
            messagebox.showwarning("提示", "请先在左侧选择一个章节。")
            return
        tender_text = self.txt_tender_input.get("1.0", tk.END).strip()
        if not tender_text:
            messagebox.showwarning("提示", "请先输入或加载招标文件内容。")
            return
        self._save_current_chapter_content()
        chapter_req = self._chapter_content_map.get(title, "").strip()
        req = self.txt_req.get("1.0", tk.END).strip()
        company_info_text = self._company_info_text()
        chapter_titles = self._current_chapter_titles()
        self._set_status(f"正在重生章节：{title}")
        self.update_idletasks()

        def _work():
            return regenerate_single_chapter(
                tender_text=tender_text,
                new_requirements=req,
                company_info_text=company_info_text,
                chapter_titles=chapter_titles,
                chapter_title=title,
                chapter_requirement=chapter_req,
            )

        def _on_success(body):
            self._chapter_content_map[title] = body
            self.txt_chapter_content.delete("1.0", tk.END)
            self.txt_chapter_content.insert(tk.END, body)
            self._set_status(f"章节重生完成：{title}")

        self._run_background_task(
            title="章节重生中",
            message=f"正在通过大模型生成 {title} 的内容，请稍候...",
            work_fn=_work,
            success_fn=_on_success,
            fail_title="重生失败",
            fail_status="按章重生失败",
        )

    def _export_docx(self) -> None:
        text = self._ordered_output_text()
        if not text:
            messagebox.showwarning("提示", "没有可导出的内容。")
            return
        try:
            from docx import Document  # type: ignore
        except Exception:
            messagebox.showerror("失败", "请先安装 python-docx：pip install python-docx")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
            initialfile="投标文件草稿.docx",
        )
        if not path:
            return
        doc = Document()
        configure_bid_document(doc)
        self._save_current_chapter_content()
        chapters = self._current_chapter_titles()
        for idx, title in enumerate(chapters):
            body = self._chapter_content_map.get(title, "").strip()
            body = strip_leading_chapter_title(body, title)
            add_chapter_title_paragraph(doc, title)
            if not body:
                continue
            append_chapter_body_to_doc(doc, body)
            if idx < len(chapters) - 1:
                doc.add_paragraph()
        doc.save(path)
        messagebox.showinfo("成功", f"已导出：\n{path}")
        self._set_status("已导出 DOCX")

