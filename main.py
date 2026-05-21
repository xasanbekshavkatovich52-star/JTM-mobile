# -*- coding: utf-8 -*-
"""
JTM Mobile — Android APK (Flet).
Ishga tushirish: flet run main.py
APK: flet build apk
"""
from __future__ import annotations

import json
from pathlib import Path

import flet as ft

from engine import DEFAULT_PASSWORD, MASTER_PASSWORD, JTMEngine
from exports import (
    DOCX_OK,
    XLSX_OK,
    default_export_name,
    export_excel,
    export_html,
    export_word,
)
from ui_theme import (
    ACCENT,
    GOLD,
    NAVY,
    SURFACE,
    WHITE,
    accent_button,
    glass_card,
    gradient_appbar_title,
    hero_stack,
    logo_widget,
    metric_card,
    page_bg,
)

PRIMARY = ACCENT
CARD = WHITE


class JTMApp:
    def __init__(self, page: ft.Page):
        self.page = page
        self.engine = JTMEngine()
        self.selected_rows: set[int] = set()
        self.password_path = Path(page.get_application_documents_directory() or ".") / "password.txt"
        self._load_password()
        self._pick_save = ft.FilePicker(on_result=self._on_save_picked)
        self._pick_open = ft.FilePicker(on_result=self._on_open_picked)
        self._pick_export = ft.FilePicker(on_result=self._on_export_picked)
        self._export_kind = ""
        self._pending_export: tuple | None = None
        page.overlay.extend([self._pick_save, self._pick_open, self._pick_export])

    def _load_password(self):
        if self.password_path.exists():
            self.engine.password = self.password_path.read_text(encoding="utf-8").strip()
        else:
            self.engine.password = DEFAULT_PASSWORD

    def _save_password(self, p: str):
        self.engine.password = p
        self.password_path.write_text(p, encoding="utf-8")

    def start(self):
        self.page.title = "JTM — Jismoniy Tayyorgarlik"
        self.page.theme_mode = ft.ThemeMode.LIGHT
        self.page.theme = ft.Theme(color_scheme_seed=NAVY, use_material3=True)
        self.page.bgcolor = NAVY
        self.page.padding = 0
        self._show_splash()

    def _show_splash(self):
        self.page.clean()
        pb = ft.ProgressBar(width=280, color=GOLD, bgcolor="#ffffff33")
        self.page.add(
            ft.Container(
                content=ft.Column(
                    [
                        hero_stack(220),
                        ft.Container(height=20),
                        logo_widget(100),
                        ft.Text("USTYURT 2026", size=28, weight=ft.FontWeight.BOLD, color=GOLD),
                        ft.Text("Yuklanmoqda...", color="#b0c4de", size=13),
                        pb,
                    ],
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    spacing=14,
                ),
                expand=True,
                gradient=page_bg(),
                alignment=ft.alignment.center,
            )
        )
        self.page.update()

        def tick(step=0):
            pb.value = min(1.0, step / 10)
            self.page.update()
            if step >= 10:
                self._show_login()
            else:
                self.page.after(150, lambda: tick(step + 1))

        self.page.after(400, lambda: tick(0))

    def _show_login(self):
        self.page.clean()
        pwd = ft.TextField(
            label="Kirish paroli",
            password=True,
            can_reveal_password=True,
            text_align=ft.TextAlign.CENTER,
            width=300,
            border_color=GOLD,
            focused_border_color=GOLD,
            label_style=ft.TextStyle(color="#b0c4de"),
            on_submit=lambda e: self._try_login(pwd),
        )

        def try_login(_=None):
            self._try_login(pwd)

        form = glass_card(
            ft.Column(
                [
                    logo_widget(72),
                    ft.Text(
                        "JISMONIY TAYYORGARLIK\nMONITORINGI",
                        size=17,
                        weight=ft.FontWeight.BOLD,
                        text_align=ft.TextAlign.CENTER,
                        color=NAVY,
                    ),
                    ft.Text(
                        "O'zbekiston Respublikasi Mudofaa vazirligi",
                        size=11,
                        text_align=ft.TextAlign.CENTER,
                        color="#5c6b7a",
                    ),
                    ft.Divider(color="#dee2e6"),
                    pwd,
                    ft.FilledButton(
                        "KIRISH",
                        icon=ft.Icons.LOGIN_ROUNDED,
                        on_click=try_login,
                        width=300,
                        style=ft.ButtonStyle(
                            bgcolor=GOLD,
                            color=NAVY,
                            padding=16,
                            shape=ft.RoundedRectangleBorder(radius=14),
                        ),
                    ),
                    ft.Text(
                        "Dasturchi: Xudoynazarov Xasan Shavkat o'g'li",
                        size=11,
                        color="#e67e22",
                        text_align=ft.TextAlign.CENTER,
                    ),
                    ft.Row(
                        [ft.Icon(ft.Icons.PHONE, color=ACCENT, size=18), ft.Text("+998 99 038 83 48", color=ACCENT, weight=ft.FontWeight.W_600)],
                        alignment=ft.MainAxisAlignment.CENTER,
                    ),
                ],
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                spacing=10,
            ),
            width=360,
        )

        self.page.add(
            ft.Column(
                [
                    hero_stack(180),
                    ft.Container(content=form, alignment=ft.alignment.center, expand=True, padding=16),
                ],
                expand=True,
                spacing=0,
            )
        )
        self.page.update()

    def _try_login(self, pwd_field: ft.TextField):
        if pwd_field.value in (self.engine.password, MASTER_PASSWORD):
            self._show_main()
        else:
            self._snack("Parol noto'g'ri!", error=True)

    def _show_main(self):
        self.page.clean()
        self.selected_rows = set()
        self.page.appbar = ft.AppBar(
            title=gradient_appbar_title(),
            bgcolor=NAVY,
            actions=[
                ft.IconButton(ft.Icons.LOCK, tooltip="Parol", on_click=self._change_password),
                ft.PopupMenuButton(
                    icon=ft.Icons.MORE_VERT,
                    items=[
                        ft.PopupMenuItem(text="Saqlash (JSON)", icon=ft.Icons.SAVE, on_click=self._save_dialog),
                        ft.PopupMenuItem(text="Yuklash (JSON)", icon=ft.Icons.FOLDER_OPEN, on_click=self._open_dialog),
                    ],
                ),
            ],
        )
        self.page.navigation_bar = ft.NavigationBar(
            destinations=[
                ft.NavigationBarDestination(icon=ft.Icons.TABLE_CHART, label="Jadval"),
                ft.NavigationBarDestination(icon=ft.Icons.PEOPLE, label="Ro'yxat"),
                ft.NavigationBarDestination(icon=ft.Icons.BAR_CHART, label="Statistika"),
            ],
            on_change=self._nav_change,
            selected_index=0,
            bgcolor=CARD,
            indicator_color=GOLD,
            label_behavior=ft.NavigationBarLabelBehavior.ALWAYS_SHOW,
        )
        self.page.bgcolor = SURFACE
        self._nav_index = 0
        self._body = ft.Container(expand=True)
        self._toolbar = self._build_toolbar()
        self._exercise_bar = self._build_exercise_bar()
        self.page.add(
            ft.Column(
                [
                    self._toolbar,
                    self._exercise_bar,
                    self._body,
                ],
                expand=True,
                spacing=0,
            )
        )
        self._refresh_body()
        self.page.update()

    def _build_toolbar(self) -> ft.Container:
        row = ft.Row(
            [
                accent_button("Qator +", ft.Icons.ADD, lambda e: self._add_row()),
                accent_button("Mashq +", ft.Icons.FITNESS_CENTER, lambda e: self._add_ex()),
                accent_button("Mashq -", ft.Icons.REMOVE, lambda e: self._rem_ex()),
                accent_button("O'chirish", ft.Icons.DELETE_OUTLINE, lambda e: self._del_rows()),
                accent_button("Orqaga", ft.Icons.UNDO, lambda e: self._undo()),
                accent_button("Word", ft.Icons.DESCRIPTION, lambda e: self._export("word"), True),
                accent_button("Excel", ft.Icons.TABLE_VIEW, lambda e: self._export("excel"), True),
                accent_button("HTML", ft.Icons.PRINT, lambda e: self._export("html"), True),
            ],
            scroll=ft.ScrollMode.AUTO,
            spacing=8,
        )
        return ft.Container(
            content=row,
            bgcolor=WHITE,
            padding=12,
            border_radius=ft.border_radius.only(bottom_left=16, bottom_right=16),
            shadow=ft.BoxShadow(blur_radius=8, color="#00000018"),
        )

    def _build_exercise_bar(self) -> ft.Container:
        self._ex_dd: list[ft.Dropdown] = []
        row_controls = [
            ft.Icon(ft.Icons.SPORTS, color=GOLD, size=20),
            ft.Text("MASHQLAR", weight=ft.FontWeight.BOLD, color=NAVY),
        ]
        for i in range(self.engine.exercise_count):
            dd = ft.Dropdown(
                value=self.engine.exercises[i],
                options=[ft.dropdown.Option(x) for x in self.engine.mashq_list],
                width=200,
                text_size=12,
                on_change=self._on_exercise_change,
                data=i,
            )
            self._ex_dd.append(dd)
            row_controls.append(dd)
        return ft.Container(
            content=ft.Row(row_controls, scroll=ft.ScrollMode.AUTO, spacing=8),
            bgcolor="#e8eef7",
            padding=ft.padding.symmetric(horizontal=14, vertical=10),
            margin=ft.margin.symmetric(horizontal=8, vertical=6),
            border_radius=12,
        )

    def _rebuild_exercise_bar(self):
        idx = self.page.controls.index(self.page.controls[0])  # fragile
        # Re-find exercise bar in column
        col = self.page.controls[0]
        if isinstance(col, ft.Column) and len(col.controls) >= 2:
            col.controls[1] = self._build_exercise_bar()
        self.page.update()

    def _on_exercise_change(self, e: ft.ControlEvent):
        i = e.control.data
        self.engine.exercises[i] = e.control.value
        self.engine.recalc_all()
        self._refresh_body()

    def _nav_change(self, e: ft.ControlEvent):
        self._nav_index = e.control.selected_index
        self._refresh_body()

    def _refresh_body(self):
        if self._nav_index == 0:
            self._body.content = self._build_table_view()
        elif self._nav_index == 1:
            self._body.content = self._build_list_view()
        else:
            self._body.content = self._build_stats_view()
        self.page.update()

    def _headers(self) -> list[str]:
        h = ["№", "Unvon", "F.I.SH", "Sana", "Yosh", "Bib"]
        for i in range(1, self.engine.exercise_count + 1):
            h += [f"{i}-Nat", "Ball"]
        h += ["Jami", "Baho", "O'rin", "Guruh", "G.B", "G.O", "Bo'linma", "B.B", "Sabab"]
        return h

    def _build_table_view(self) -> ft.Control:
        headers = self._headers()
        cols = [ft.DataColumn(ft.Text(h, size=11, weight=ft.FontWeight.BOLD)) for h in headers]

        data_rows = []
        for ri, v in enumerate(self.engine.rows):
            v = self.engine.pad_row(v)
            if not v[2]:
                continue
            cells = [ft.DataCell(ft.Text(str(x).replace("\n", " "), size=10)) for x in v[: len(headers)]]
            data_rows.append(
                ft.DataRow(
                    cells=cells,
                    on_select_changed=lambda e, r=ri: self._toggle_select(r),
                )
            )

        dt = ft.DataTable(
            columns=cols,
            rows=data_rows,
            heading_row_color=NAVY,
            heading_text_style=ft.TextStyle(color=ft.Colors.WHITE, size=11),
            border=ft.border.all(1, "#dee2e6"),
            column_spacing=14,
            horizontal_margin=8,
        )
        hint = ft.Text("Qatorni tanlash: bosing. Tahrirlash: Ro'yxat bo'limi.", size=12, color="#6c757d", italic=True)
        return ft.Column(
            [hint, ft.Container(content=ft.Row([dt], scroll=ft.ScrollMode.ALWAYS), expand=True)],
            expand=True,
            scroll=ft.ScrollMode.AUTO,
        )

    def _build_list_view(self) -> ft.Control:
        cards = []
        for ri, v in enumerate(self.engine.rows):
            v = self.engine.pad_row(v)
            if not v[2]:
                continue
            idx_jami = 6 + self.engine.exercise_count * 2
            baho = v[idx_jami + 1]
            jami = v[idx_jami]
            baho_c = GOLD if str(baho) == "5" else ("#dc3545" if str(baho) == "2" else "#198754")
            cards.append(
                ft.Container(
                    content=ft.Row(
                        [
                            ft.Checkbox(value=ri in self.selected_rows, on_change=lambda e, r=ri: self._toggle_select(r)),
                            ft.Column(
                                [
                                    ft.Text(str(v[2]), weight=ft.FontWeight.BOLD, color=NAVY, size=15),
                                    ft.Text(f"{v[1]}  •  {v[3]}", size=12, color="#6c757d"),
                                    ft.Row(
                                        [
                                            ft.Container(
                                                content=ft.Text(f"Jami: {jami}", color=WHITE, size=11),
                                                bgcolor=ACCENT,
                                                padding=ft.padding.symmetric(6, 4),
                                                border_radius=8,
                                            ),
                                            ft.Container(
                                                content=ft.Text(f"Baho: {baho}", color=WHITE, size=11, weight=ft.FontWeight.BOLD),
                                                bgcolor=baho_c,
                                                padding=ft.padding.symmetric(6, 4),
                                                border_radius=8,
                                            ),
                                        ],
                                        spacing=8,
                                    ),
                                ],
                                expand=True,
                                spacing=4,
                            ),
                            ft.IconButton(
                                ft.Icons.EDIT_NOTE,
                                icon_color=NAVY,
                                style=ft.ButtonStyle(bgcolor="#e7f1ff"),
                                on_click=lambda e, r=ri: self._edit_row_dialog(r),
                            ),
                        ],
                        alignment=ft.MainAxisAlignment.START,
                    ),
                    padding=14,
                    bgcolor=WHITE,
                    border_radius=16,
                    border=ft.border.all(1, "#e9ecef"),
                    shadow=ft.BoxShadow(blur_radius=6, color="#00000012"),
                )
            )
        if not cards:
            cards = [ft.Text("Ma'lumot yo'q. Qator qo'shing yoki yuklang.", color="#6c757d")]
        return ft.ListView(cards, expand=True, spacing=6, padding=12)

    def _build_stats_view(self) -> ft.Control:
        self.engine.force_fix()
        st = self.engine.collect_stats()
        tc = st["total_checked"]

        def row(label, val, pct=""):
            return ft.DataRow(cells=[ft.DataCell(ft.Text(label)), ft.DataCell(ft.Text(val)), ft.DataCell(ft.Text(pct))])

        rows = [
            row("Ro'yxat bo'yicha", f"{st['total_list']} ta"),
            row("Jami tekshirildi", f"{tc} ta"),
            row("A'lo (5)", f"{st['c5']} ta", f"{(st['c5']/tc*100):.1f}%" if tc else "0%"),
            row("Yaxshi (4)", f"{st['c4']} ta", f"{(st['c4']/tc*100):.1f}%" if tc else "0%"),
            row("Qoniqarli (3)", f"{st['c3']} ta", f"{(st['c3']/tc*100):.1f}%" if tc else "0%"),
            row("Qoniqarsiz (2)", f"{st['c2']} ta", f"{(st['c2']/tc*100):.1f}%" if tc else "0%"),
            row(
                "Ijobiy (3+4+5)",
                f"{st['c5']+st['c4']+st['c3']} ta",
                f"{((st['c5']+st['c4']+st['c3'])/tc*100):.1f}%" if tc else "0%",
            ),
            row("Topshirmagan", f"{st['not_sub']} ta"),
        ]
        def pct(c):
            return f"{(c / tc * 100):.1f}%" if tc else "0%"

        grid = ft.Row(
            [
                metric_card("A'lo (5)", f"{st['c5']} ta", pct(st["c5"]), GOLD),
                metric_card("Yaxshi (4)", f"{st['c4']} ta", pct(st["c4"]), "#198754"),
            ],
            spacing=10,
        )
        grid2 = ft.Row(
            [
                metric_card("Qoniqarli (3)", f"{st['c3']} ta", pct(st["c3"]), ACCENT),
                metric_card("Qoniqarsiz (2)", f"{st['c2']} ta", pct(st["c2"]), "#dc3545"),
            ],
            spacing=10,
        )
        return ft.Container(
            content=ft.Column(
                [
                    ft.Row([ft.Icon(ft.Icons.INSIGHTS, color=GOLD), ft.Text("Yakuniy statistika", size=22, weight=ft.FontWeight.BOLD, color=NAVY)]),
                    ft.Text(f"Tekshirildi: {tc} / Ro'yxat: {st['total_list']}", color="#6c757d"),
                    grid,
                    grid2,
                    ft.DataTable(
                        columns=[ft.DataColumn(ft.Text("Batafsil")), ft.DataColumn(ft.Text("Soni")), ft.DataColumn(ft.Text("Foiz"))],
                        rows=rows,
                        border=ft.border.all(1, "#dee2e6"),
                        heading_row_color=NAVY,
                        heading_text_style=ft.TextStyle(color=WHITE),
                    ),
                ],
                spacing=14,
                scroll=ft.ScrollMode.AUTO,
            ),
            padding=16,
            expand=True,
        )

    def _toggle_select(self, ri: int):
        if ri in self.selected_rows:
            self.selected_rows.discard(ri)
        else:
            self.selected_rows.add(ri)
        self._refresh_body()

    def _edit_row_dialog(self, ri: int):
        v = self.engine.pad_row(self.engine.rows[ri])
        ec = self.engine.exercise_count
        fields: dict[str, ft.TextField] = {}

        def tf(label, val="", width=280):
            return ft.TextField(label=label, value=str(val) if val is not None else "", width=width)

        content_controls = [
            tf("Unvon", v[1]),
            tf("F.I.SH", v[2]),
            tf("Sana (DD.MM.YYYY)", v[3]),
            tf("K-Raqam", v[5]),
        ]
        fields["unvon"] = content_controls[0]
        fields["fish"] = content_controls[1]
        fields["sana"] = content_controls[2]
        fields["bib"] = content_controls[3]

        for i in range(ec):
            content_controls.append(tf(f"Mashq {i+1} natija", v[6 + i * 2]))
            fields[f"m{i}"] = content_controls[-1]

        content_controls += [
            tf("Guruh", v[6 + ec * 2 + 3]),
            tf("Bo'linma", v[6 + ec * 2 + 6]),
            tf("Topshirmaganlik sababi", v[6 + ec * 2 + 8], 320),
        ]
        fields["guruh"] = content_controls[-3]
        fields["bolinma"] = content_controls[-2]
        fields["sabab"] = content_controls[-1]

        def save(_=None):
            self.engine.save_state()
            nv = list(v)
            nv[1] = fields["unvon"].value
            nv[2] = fields["fish"].value
            nv[3] = fields["sana"].value
            nv[5] = fields["bib"].value
            for i in range(ec):
                nv[6 + i * 2] = fields[f"m{i}"].value
            nv[6 + ec * 2 + 3] = fields["guruh"].value
            nv[6 + ec * 2 + 6] = fields["bolinma"].value
            nv[6 + ec * 2 + 8] = fields["sabab"].value
            self.engine.rows[ri] = nv
            self.engine.upd_row(ri)
            self.engine.upd_ranks()
            dlg.open = False
            self._refresh_body()

        dlg = ft.AlertDialog(
            title=ft.Text("Qatorni tahrirlash"),
            content=ft.Container(
                content=ft.Column(content_controls, scroll=ft.ScrollMode.AUTO, tight=True),
                width=340,
                height=420,
            ),
            actions=[
                ft.TextButton("Bekor", on_click=lambda e: setattr(dlg, "open", False) or self.page.update()),
                ft.FilledButton("Saqlash", on_click=save),
            ],
        )
        self.page.dialog = dlg
        dlg.open = True
        self.page.update()

    def _add_row(self):
        self.engine.add_row()
        self._refresh_body()

    def _add_ex(self):
        self.engine.add_exercise()
        col = self.page.controls[0]
        col.controls[1] = self._build_exercise_bar()
        self._refresh_body()

    def _rem_ex(self):
        if not self.engine.remove_exercise():
            self._snack("Kamida 1 ta mashq qolishi kerak!", error=True)
            return
        col = self.page.controls[0]
        col.controls[1] = self._build_exercise_bar()
        self._refresh_body()

    def _del_rows(self):
        if not self.selected_rows:
            self._snack("Qator tanlanmagan")
            return
        self.engine.delete_rows(list(self.selected_rows))
        self.selected_rows = set()
        self._refresh_body()

    def _undo(self):
        if self.engine.undo():
            self._refresh_body()
        else:
            self._snack("Orqaga qaytarish yo'q")

    def _change_password(self, _=None):
        old_f = ft.TextField(label="Eski parol", password=True)
        new_f = ft.TextField(label="Yangi parol", password=True)

        def apply(_e):
            if old_f.value not in (self.engine.password, MASTER_PASSWORD):
                self._snack("Eski parol noto'g'ri!", error=True)
                return
            if new_f.value:
                self._save_password(new_f.value)
                self._snack("Parol o'zgartirildi")
            dlg.open = False
            self.page.update()

        dlg = ft.AlertDialog(
            title=ft.Text("Parolni o'zgartirish"),
            content=ft.Column([old_f, new_f], tight=True),
            actions=[ft.FilledButton("Saqlash", on_click=apply)],
        )
        self.page.dialog = dlg
        dlg.open = True
        self.page.update()

    def _save_dialog(self, _=None):
        self._pick_save.save_file(file_name="jtm_loyiha.json", allowed_extensions=["json"])

    def _open_dialog(self, _=None):
        self._pick_open.pick_files(allowed_extensions=["json"])

    def _on_save_picked(self, e: ft.FilePickerResultEvent):
        if not e.path:
            return
        path = Path(e.path)
        path.write_text(json.dumps(self.engine.to_json_obj(), ensure_ascii=False, indent=2), encoding="utf-8")
        self._snack(f"Saqlandi: {path.name}")

    def _on_open_picked(self, e: ft.FilePickerResultEvent):
        if not e.files:
            return
        path = Path(e.files[0].path)
        obj = json.loads(path.read_text(encoding="utf-8"))
        self.engine.from_json_obj(obj)
        col = self.page.controls[0]
        col.controls[1] = self._build_exercise_bar()
        self.selected_rows = set()
        self._refresh_body()
        self._snack("Loyiha yuklandi")

    def _export(self, kind: str):
        self.engine.force_fix()
        headers, rows = self.engine.get_export_data(exclude_groups=False)
        if not rows:
            self._snack("Eksport uchun ma'lumot yo'q", error=True)
            return
        stats = self.engine.collect_stats()
        self._export_kind = kind
        self._pending_export = (headers, rows, stats)
        ext = {"word": "docx", "excel": "xlsx", "html": "html"}[kind]
        if kind == "word" and not DOCX_OK:
            self._snack("python-docx kerak", error=True)
            return
        if kind == "excel" and not XLSX_OK:
            self._snack("openpyxl kerak", error=True)
            return
        self._pick_export.save_file(file_name=default_export_name(kind), allowed_extensions=[ext])

    def _on_export_picked(self, e: ft.FilePickerResultEvent):
        if not e.path or not self._pending_export:
            return
        path = Path(e.path)
        headers, rows, stats = self._pending_export
        try:
            if self._export_kind == "word":
                export_word(path, headers, rows, stats)
            elif self._export_kind == "excel":
                export_excel(path, headers, rows, stats)
            else:
                export_html(path, headers, rows, stats)
            self._snack(f"Eksport: {path.name}")
            try:
                self.page.share_files([str(path)])
            except Exception:
                pass
        except Exception as ex:
            self._snack(str(ex), error=True)
        self._pending_export = None

    def _snack(self, msg: str, error: bool = False):
        self.page.snack_bar = ft.SnackBar(ft.Text(msg), bgcolor="#dc3545" if error else "#198754")
        self.page.snack_bar.open = True
        self.page.update()


def main(page: ft.Page):
    JTMApp(page).start()


if __name__ == "__main__":
    ft.app(target=main)
