# -*- coding: utf-8 -*-
from pathlib import Path

import flet as ft

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "assets"

NAVY = "#0a1628"
NAVY_LIGHT = "#132238"
GOLD = "#c9a227"
GOLD_LIGHT = "#e8c547"
ACCENT = "#1e88e5"
SURFACE = "#f0f4fa"
CARD_GLASS = "#ffffffdd"
WHITE = "#ffffff"


def asset_uri(name: str) -> str | None:
    p = ASSETS / name
    return str(p) if p.exists() else None


def page_bg() -> ft.LinearGradient:
    return ft.LinearGradient(
        begin=ft.alignment.top_left,
        end=ft.alignment.bottom_right,
        colors=[NAVY, "#0d2847", "#122a50"],
    )


def hero_stack(height: int = 200) -> ft.Control:
    layers: list[ft.Control] = []
    bg = asset_uri("bg_pattern.png")
    if bg:
        layers.append(
            ft.Image(src=bg, fit=ft.ImageFit.COVER, opacity=0.35, height=height, expand=True)
        )
    splash = asset_uri("splash_hero.png")
    if splash:
        layers.append(
            ft.Image(src=splash, fit=ft.ImageFit.COVER, height=height, border_radius=ft.border_radius.only(bottom_left=24, bottom_right=24))
        )
    else:
        layers.append(
            ft.Container(
                height=height,
                gradient=ft.LinearGradient(colors=["#1a3a5c", NAVY]),
                border_radius=ft.border_radius.only(bottom_left=24, bottom_right=24),
            )
        )
    return ft.Stack(layers, height=height)


def logo_widget(size: int = 88) -> ft.Control:
    src = asset_uri("logo_emblem.png")
    if src:
        return ft.Container(
            content=ft.Image(src=src, width=size, height=size, fit=ft.ImageFit.CONTAIN),
            shadow=ft.BoxShadow(blur_radius=18, color="#00000055", offset=ft.Offset(0, 6)),
        )
    return ft.Icon(ft.Icons.SHIELD, size=size, color=GOLD)


def glass_card(content: ft.Control, width: int | None = 400) -> ft.Container:
    return ft.Container(
        content=content,
        width=width,
        padding=24,
        border_radius=20,
        bgcolor=CARD_GLASS,
        border=ft.border.all(1, "#ffffff44"),
        shadow=ft.BoxShadow(blur_radius=24, color="#00000033", offset=ft.Offset(0, 8)),
    )


def gradient_appbar_title() -> ft.Row:
    return ft.Row(
        [
            logo_widget(40),
            ft.Column(
                [
                    ft.Text("JTM Monitoring", size=18, weight=ft.FontWeight.BOLD, color=WHITE),
                    ft.Text("USTYURT 2026", size=11, color=GOLD_LIGHT),
                ],
                spacing=0,
            ),
        ],
        spacing=10,
    )


def metric_card(title: str, value: str, pct: str, color: str) -> ft.Container:
    return ft.Container(
        content=ft.Column(
            [
                ft.Text(title, size=12, color="#6c757d"),
                ft.Text(value, size=22, weight=ft.FontWeight.BOLD, color=color),
                ft.Text(pct, size=11, color="#495057"),
            ],
            spacing=4,
        ),
        padding=16,
        border_radius=16,
        bgcolor=WHITE,
        border=ft.border.all(1, "#e9ecef"),
        expand=True,
    )


def accent_button(text: str, icon, on_click, gold: bool = False) -> ft.ElevatedButton:
    return ft.ElevatedButton(
        text,
        icon=icon,
        on_click=on_click,
        style=ft.ButtonStyle(
            bgcolor=GOLD if gold else "#e7f1ff",
            color=NAVY if gold else ACCENT,
            padding=ft.padding.symmetric(horizontal=12, vertical=10),
            shape=ft.RoundedRectangleBorder(radius=12),
        ),
    )
