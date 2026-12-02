"""功能中心 —— 注册表驱动的通用功能 UI（B1 接入「文件名称」7 功能）。

左侧功能树（分类→功能，ttk.Treeview）+ 右侧自动生成参数表单，
执行走 core.task_engine（进度/取消/三态汇总），失败明细可导出 TXT/CSV，
成功后记录到 core.undo.UndoManager 支持撤销。
"""

import os
import queue as _queue
import threading
import tkinter as tk
import customtkinter as ctk
from tkinter import messagebox, ttk, filedialog

from features.registry import (
    MODE_FILES, MODE_FOLDERS, MODE_PARAMS,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
    PARAM_TEXTAREA,
)
from core.task_engine import run_task, export_results
from core.undo import UndoManager


def build_tab(app):
    if not hasattr(app, "undo_manager"):
        app.undo_manager = UndoManager(max_steps=50)

    # 工作线程→主线程的安全消息队列（Tk 非线程安全，UI 更新必须回主线程）
    if not hasattr(app, "_feature_queue"):
        app._feature_queue = _queue.Queue()

        def _poll():
            try:
                while True:
                    fn = app._feature_queue.get_nowait()
                    try:
                        fn()
                    except Exception:
                        pass  # 单个消息失败（如控件已重建）不杀轮询器
            except _queue.Empty:
                pass
            app.after(50, _poll)

        _poll()

    # ── 功能说明 ──
    ctk.CTkLabel(app.rule_frame, text="选择一个功能（分类 → 功能）：",
                 font=("Microsoft YaHei", 10, "bold"),
                 text_color=app.COLORS["text_primary"]
                 ).pack(anchor=tk.W, pady=(0, 2))

    # ── 功能树 ──
    tree = ttk.Treeview(app.rule_frame, show="tree", height=6,
                        selectmode="browse")
    tree.pack(fill=tk.X, pady=(0, 4))

    from features.registry import features_by_category
    by_cat = features_by_category()
    _iid_map = {}  # iid -> feature
    for cat, feats in by_cat.items():
        cat_iid = tree.insert("", "end", text=f"📁 {cat}", open=True)
        for f in feats:
            suffix = "（规划中）" if f.status == "planned" else ""
            iid = tree.insert(cat_iid, "end", text=f"🔧 {f.name}{suffix}")
            _iid_map[iid] = f

    style = ttk.Style()
    try:
        style.configure("Features.Treeview", font=("Microsoft YaHei", 10),
                        rowheight=24)
        tree.configure(style="Features.Treeview")
    except Exception:
        pass

    # ── 动态内容区（表单 + 执行区） ──
    detail = ctk.CTkFrame(app.rule_frame, fg_color="transparent")
    detail.pack(fill=tk.BOTH, expand=True)

    def on_select(_e=None):
        sel = tree.selection()
        if not sel or sel[0] not in _iid_map:
            return
        _render_feature(app, detail, _iid_map[sel[0]])

    tree.bind("<<TreeviewSelect>>", on_select)
    app.log("🧩 功能中心已加载（%d 个功能）" % sum(len(v) for v in by_cat.values()))


def _render_feature(app, parent, feature):
    """渲染选中功能的参数表单与执行区。"""
    for w in parent.winfo_children():
        w.destroy()

    ctk.CTkLabel(parent, text=f"{feature.name}",
                 font=("Microsoft YaHei", 12, "bold"),
                 text_color=app.COLORS["primary"]).pack(anchor=tk.W)
    ctk.CTkLabel(parent, text=feature.desc, font=("Microsoft YaHei", 9),
                 text_color=app.COLORS["text_secondary"], wraplength=420,
                 justify=tk.LEFT).pack(anchor=tk.W, pady=(0, 4))

    # 规划中功能：展示原因，不给执行入口
    if getattr(feature, "status", "ready") == "planned":
        ctk.CTkLabel(parent, text="⛔ 规划中：执行入口已禁用（详见上方说明）",
                     font=("Microsoft YaHei", 10, "bold"),
                     text_color=app.COLORS["danger"],
                     wraplength=420, justify=tk.LEFT).pack(anchor=tk.W, pady=(4, 0))
        return

    # ── 参数表单 ──
    form = ctk.CTkFrame(parent, fg_color="#F8FAFC", corner_radius=6)
    form.pack(fill=tk.X, pady=(0, 4))
    widgets = []
    for p in feature.params:
        row = ctk.CTkFrame(form, fg_color="transparent")
        row.pack(fill=tk.X, padx=8, pady=2)
        ctk.CTkLabel(row, text=f"{p.label}：", font=("Microsoft YaHei", 9),
                     text_color=app.COLORS["text_primary"], width=90,
                     anchor=tk.W).pack(side=tk.LEFT)
        w = _make_widget(app, row, p)
        widgets.append((p, w))
        if p.help:
            ctk.CTkLabel(row, text=p.help, font=("Microsoft YaHei", 8),
                         text_color=app.COLORS["text_hint"]
                         ).pack(side=tk.LEFT, padx=4)

    # ── 来源提示 ──
    if feature.input_mode == MODE_FILES:
        src_text = "来源：左侧预览区勾选的文件（未勾选则使用全部已加载文件）"
    elif feature.input_mode == MODE_FOLDERS:
        src_text = "来源：所选文件夹的直接子文件夹"
    else:
        src_text = "来源：参数中指定的 Excel 文件"
    ctk.CTkLabel(parent, text=src_text, font=("Microsoft YaHei", 8),
                 text_color=app.COLORS["text_hint"]).pack(anchor=tk.W)

    # ── 执行 / 取消 ──
    btn_row = ctk.CTkFrame(parent, fg_color="transparent")
    btn_row.pack(fill=tk.X, pady=(4, 0))
    cancel_event = threading.Event()

    ctk.CTkButton(btn_row, text="✅ 执行", font=("Microsoft YaHei", 10, "bold"),
                  fg_color=app.COLORS["primary"],
                  hover_color=app.COLORS["primary_hover"],
                  corner_radius=5, height=30, width=120,
                  command=lambda: _execute(app, feature, widgets, cancel_event)
                  ).pack(side=tk.LEFT, padx=(0, 6))
    ctk.CTkButton(btn_row, text="⛔ 取消", font=("Microsoft YaHei", 10),
                  fg_color=app.COLORS["danger"],
                  hover_color=app.COLORS["danger_hover"],
                  corner_radius=5, height=30, width=90,
                  command=cancel_event.set).pack(side=tk.LEFT)

    # ── 进度条 ──
    progress = ttk.Progressbar(parent, mode="determinate", maximum=100)
    progress.pack(fill=tk.X, pady=(4, 0))

    # ── 结果区 ──
    _build_result_area(app, parent)


def _make_widget(app, row, p):
    """按 Param 定义生成控件，返回取值器（getter）。"""
    if p.type == PARAM_BOOL:
        var = tk.BooleanVar(value=bool(p.default))
        ctk.CTkCheckBox(row, text="", variable=var, width=24,
                        checkbox_width=16, checkbox_height=16,
                        corner_radius=3).pack(side=tk.LEFT)
        return var.get
    if p.type == PARAM_CHOICE:
        # options: [(value, label), ...] 或纯字符串；var 存标签，getter 映射回值
        opts = p.options or [""]
        labels = [o[1] if isinstance(o, tuple) else o for o in opts]
        values = [o[0] if isinstance(o, tuple) else o for o in opts]
        var = ctk.StringVar(value=labels[0])
        try:
            var.set(labels[values.index(p.default)])
        except ValueError:
            pass
        menu = ctk.CTkOptionMenu(row, variable=var, values=labels,
                                 font=("Microsoft YaHei", 9),
                                 dropdown_font=("Microsoft YaHei", 9),
                                 corner_radius=5, width=180)
        menu.pack(side=tk.LEFT)
        def get_choice():
            return values[labels.index(var.get())]
        return get_choice
    if p.type == PARAM_INT:
        var = tk.StringVar(value=str(p.default))
        ctk.CTkEntry(row, textvariable=var, width=90,
                     font=("Microsoft YaHei", 9),
                     corner_radius=5).pack(side=tk.LEFT)
        def get_int():
            try:
                return int(float(var.get()))
            except (ValueError, TypeError):
                raise ValueError(f"「{p.label}」需要数字")
        return get_int
    if p.type == PARAM_FILE:
        var = tk.StringVar(value=str(p.default or ""))
        ctk.CTkEntry(row, textvariable=var, font=("Microsoft YaHei", 9),
                     corner_radius=5).pack(side=tk.LEFT, fill=tk.X,
                                           expand=True, padx=(0, 4))
        ctk.CTkButton(row, text="📂 浏览", width=70, height=26,
                      font=("Microsoft YaHei", 9),
                      fg_color="#E8F0FE", hover_color="#DBE5F5",
                      text_color=app.COLORS["primary"], corner_radius=5,
                      command=lambda: _pick_excel(var)
                      ).pack(side=tk.LEFT)
        return var.get
    if p.type == PARAM_TEXTAREA:
        box = ctk.CTkTextbox(row, height=80, font=("Microsoft YaHei", 9),
                             corner_radius=5)
        if p.default:
            box.insert("1.0", str(p.default))
        box.pack(side=tk.LEFT, fill=tk.X, expand=True)
        return lambda: box.get("1.0", "end-1c")
    # PARAM_TEXT 及未知类型
    var = tk.StringVar(value=str(p.default or ""))
    ctk.CTkEntry(row, textvariable=var, font=("Microsoft YaHei", 9),
                 corner_radius=5).pack(side=tk.LEFT, fill=tk.X, expand=True)
    return var.get


def _pick_excel(var):
    path = filedialog.askopenfilename(
        title="选择 Excel 文件",
        filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
    if path:
        var.set(path)


def _collect_paths(app, feature):
    """按 input_mode 收集待处理路径。返回 (paths, err)。"""
    if feature.input_mode == MODE_PARAMS:
        return [], None
    folder = app.path_display.get().strip()
    if feature.input_mode == MODE_FOLDERS:
        if not folder or not os.path.isdir(folder):
            return None, "请先在左侧选择一个文件夹"
        subs = [os.path.join(folder, n) for n in sorted(os.listdir(folder))
                if os.path.isdir(os.path.join(folder, n))]
        if not subs:
            return None, "所选文件夹中没有子文件夹"
        return subs, None
    # MODE_FILES
    checked = [it["path"] for it in app.file_items if it["var"].get()]
    if checked:
        return checked, None
    if app.file_items:
        return [it["path"] for it in app.file_items], None
    return None, "请先选择文件夹加载文件，并在预览区勾选"


def _execute(app, feature, widgets, cancel_event):
    # 收集参数
    params = {}
    try:
        for p, getter in widgets:
            params[p.key] = getter()
    except ValueError as e:
        return messagebox.showwarning("参数错误", str(e))

    paths, err = _collect_paths(app, feature)
    if err:
        return messagebox.showwarning("提示", err)

    # 目标格式标了「规划中」→ 执行入口直接拦下（双保险，run 内也会拒）
    target = str(params.get("target", "") or "")
    if target:
        from features.format_convert import PLANNED_TARGETS
        reason = PLANNED_TARGETS.get((feature.id, target))
        if reason:
            return messagebox.showwarning(
                "目标格式规划中", f"「{target}」暂不可转换：{reason}")

    params["_op_desc"] = feature.name

    _clear_result_area(app)
    app.set_processing(f"⏳ 正在执行: {feature.name}...")
    app.log(f"▶ 开始: {feature.name}（{len(paths) if paths else 'Excel 数据'} 项）")

    progress = _find_progress(app)
    expected = max(1, len(paths) if paths else 1)
    counter = {"n": 0}

    def on_report(r):
        # 工作线程内：只做纯内存操作（Tk 调用必须在主线程），进度更新投递到主线程队列
        counter["n"] += 1
        n = counter["n"]
        if progress:
            app._feature_queue.put(
                lambda: progress.configure(maximum=expected, value=min(n, expected))
                if progress.winfo_exists() else None)

    def do():
        from core.task_engine import run_task as _rt
        ctx, summary = _rt(feature, paths or [], params,
                           report=on_report, cancel_event=cancel_event)
        return ctx, summary

    def done(payload):
        app._feature_queue.put(lambda: _finish_execute(app, feature, payload))

    def error(e):
        def _show_err():
            app.clear_processing()
            app.log(f"❌ 执行异常: {e}")
            messagebox.showerror("执行失败", str(e))
        app._feature_queue.put(_show_err)

    from utils import run_in_background
    run_in_background(do, done, on_error=error)


def _finish_execute(app, feature, payload):
    ctx, summary = payload
    app.clear_processing()
    _show_results(app, feature, ctx, summary)


def _find_progress(app):
    """当前功能页的进度条（最近创建的 Progressbar）。"""
    widgets = []
    for w in app.rule_frame.winfo_children():
        for c in w.winfo_children():
            if isinstance(c, ttk.Progressbar):
                widgets.append(c)
    return widgets[-1] if widgets else None


def _build_result_area(app, parent):
    area = ctk.CTkFrame(parent, fg_color="transparent")
    area.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
    app._feature_result_area = area

    app._feature_summary = ctk.CTkLabel(
        area, text="结果将显示在这里", font=("Microsoft YaHei", 9),
        text_color=app.COLORS["text_secondary"])
    app._feature_summary.pack(anchor=tk.W)

    # 结果表
    table_frame = ctk.CTkFrame(area, fg_color="transparent")
    table_frame.pack(fill=tk.BOTH, expand=True)
    cols = ("status", "path", "detail")
    table = ttk.Treeview(table_frame, columns=cols, show="headings", height=7)
    table.heading("status", text="状态")
    table.heading("path", text="路径")
    table.heading("detail", text="详情")
    table.column("status", width=60, anchor=tk.CENTER)
    table.column("path", width=260)
    table.column("detail", width=220)
    vsb = ttk.Scrollbar(table_frame, orient="vertical", command=table.yview)
    table.configure(yscrollcommand=vsb.set)
    table.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    vsb.pack(side=tk.RIGHT, fill=tk.Y)
    app._feature_table = table

    # 底部按钮行
    btn_row = ctk.CTkFrame(area, fg_color="transparent")
    btn_row.pack(fill=tk.X, pady=(3, 0))
    ctk.CTkButton(btn_row, text="📤 导出失败明细", width=130, height=26,
                  font=("Microsoft YaHei", 9),
                  fg_color="#0891B2", hover_color="#0E7490", corner_radius=5,
                  command=lambda: _export_failures(app)
                  ).pack(side=tk.LEFT)
    ctk.CTkButton(btn_row, text="↩ 撤销上一步", width=110, height=26,
                  font=("Microsoft YaHei", 9),
                  fg_color=app.COLORS["warning"],
                  hover_color=app.COLORS["warning_hover"], corner_radius=5,
                  command=lambda: _undo_last(app)
                  ).pack(side=tk.LEFT, padx=6)


def _clear_result_area(app):
    table = getattr(app, "_feature_table", None)
    if table:
        for iid in table.get_children():
            table.delete(iid)
    summary = getattr(app, "_feature_summary", None)
    if summary:
        summary.configure(text="执行中...", text_color=app.COLORS["text_secondary"])


def _show_results(app, feature, ctx, summary):
    table = app._feature_table
    for r in ctx.results:
        icon = {"成功": "✅", "失败": "❌", "跳过": "⚠"}.get(r.status, "•")
        table.insert("", "end", values=(
            f"{icon}{r.status}", r.path, r.detail))

    color = (app.COLORS["success"] if summary["fail"] == 0
             else app.COLORS["danger"])
    text = (f"完成：成功 {summary['ok']} · 失败 {summary['fail']} · "
            f"跳过 {summary['skip']}")
    if summary["cancelled"]:
        text += " · 已取消"
    app._feature_summary.configure(text=text, text_color=color)
    app.log(f"✔ {feature.name}: {text}")

    # 记录撤销
    op = getattr(ctx, "undo_op", None)
    if op:
        app.undo_manager.record(op)
        app.log("📝 已记录，可撤销")


def _export_failures(app):
    table = getattr(app, "_feature_table", None)
    if not table or not table.get_children():
        return messagebox.showinfo("提示", "暂无结果可导出")
    rows = []
    for iid in table.get_children():
        vals = table.item(iid, "values")
        rows.append((vals[0], vals[1], vals[2]))
    path = filedialog.asksaveasfilename(
        title="导出失败明细", defaultextension=".csv",
        filetypes=[("CSV 文件", "*.csv"), ("TXT 文件", "*.txt")])
    if not path:
        return
    n = export_results(
        [type("R", (), {"status": s, "path": p, "detail": d}) for s, p, d in rows],
        path)
    app.log(f"📤 已导出 {n} 条明细到 {path}")
    messagebox.showinfo("完成", f"已导出 {n} 条明细")


def _undo_last(app):
    desc, count = app.undo_manager.undo_last()
    if desc is None:
        return messagebox.showinfo("提示", "没有可撤销的操作")
    app.log(f"↩ 撤销: {desc}，已还原 {count} 项")
    messagebox.showinfo("撤销完成", f"{desc}\n已还原 {count} 项")
    # 刷新预览列表
    folder = app.path_display.get().strip()
    if folder and os.path.isdir(folder):
        app.load_folder(folder)
