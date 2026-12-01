#!/usr/bin/env python3
"""
gui_builder.py — Генератор простых и понятных презентаций для студенческого доклада (СПбГУТ).
Делает разнообразный визуал по слайдам и держит текст предельно ясным, чтобы не поймать
неудобный вопрос из-за заумных формулировок или лишних деталей.
"""

import os
import re
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from google import genai
from google.genai import types
from google.genai.errors import APIError, ServerError

from html_to_pptx import convert_html_to_pptx


def _runtime_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


WORK_DIR = _runtime_dir()
DEFAULT_API_KEY = ""
OUTPUT_HTML_PATH = WORK_DIR / "presentation_ready.html"

FIXED_AUTHOR = "Рассказов Сергей Алексеевич, ИКТР-2511"
FIXED_SPEAKER = "Рассказов Сергей Алексеевич"
FIXED_TAG = "Доклад"
FIXED_DATE = "Санкт-Петербург • 2026"

FALLBACK_MODELS = [
    "gemini-3.7-flash",
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-2.5-pro",
    "gemini-2.5-flash",
]

SYSTEM_PROMPT = """
Ты делаешь 10-слайдовую HTML-презентацию для короткого студенческого доклада в СПбГУТ им. проф. М.А. Бонч-Бруевича.
Верни ТОЛЬКО готовый HTML-документ (от <!DOCTYPE html> до </html>), без ```html и без текста вокруг.

ГЛАВНАЯ ЗАДАЧА — ПРОСТОТА И БЕЗОПАСНОСТЬ НА ЗАЩИТЕ:
1. Пиши простым, живым, разговорным но аккуратным студенческим языком — как человек, который сам разобрался и объясняет одногруппникам.
2. Никакой заумной терминологии, редких дат, спорных цитат, сложных классификаций с десятком пунктов или того, на чём преподаватель легко поймает на уточняющем вопросе.
3. Только базовый, бесспорный смысл темы: что это такое простыми словами, зачем нужно, из чего состоит, как выглядит на простом примере из жизни/учёбы и какой главный вывод.
4. Короткие фразы и воздух на слайде — без длинных абзацев и мелкого текста.

РАЗНООБРАЗИЕ ДИЗАЙНА ПО СЛАЙДАМ:
- Каждый слайд — `<section class="slide">` размером строго `width: 1280px; height: 720px; overflow: hidden;`.
- Чередуй разные композиции и фоны внутри фирменной палитры СПбГУТ (`#3D5873` глубокий сине-стальной, `#243647` тёмный акцент, `#F7941D` оранжевый, `#F4F6F8` светлый фон, `#FFFFFF` карточки, `#1E2B38` текст):
  * Слайд 1 (титульный): тёмно-синий/сине-стальной фон, крупный заголовок темы, подзаголовок простыми словами, автор `Рассказов Сергей Алексеевич, ИКТР-2511`, метка `Доклад`, дата `Санкт-Петербург • 2026`.
  * Слайд 2 (суть простыми словами): крупная левая колонка с определением без заумностей + правый оранжевый/тёмный акцентный блок с главной мыслью.
  * Слайд 3 (горизонтальные ступени / ленты): 3–4 шага или части темы в виде горизонтальных полос с крупными номерами `01`, `02`, `03`, `04`.
  * Слайд 4 (схема «центр и 4 луча/блока»): центральный круг/карточка с главным понятием и 4 простых блока вокруг него.
  * Слайд 5 (сравнение «обычно / по уму»): две контрастные колонки (светлая и с тёмной шапкой), короткие понятные пункты.
  * Слайд 6 (пример из жизни / учёбы): крупный сценарий-пример с чётким разбором «ситуация -> что происходит -> почему так».
  * Слайд 7 (сетка 2×2 с разными акцентами): 4 коротких карточек-аспекта с цветными верхними или левыми полосками.
  * Слайд 8 (вертикальная шкала / уровни): ступенчатые плашки разной ширины от простого/базового к более широкому смыслу.
  * Слайд 9 (практика и частые ошибки): 3–4 простых примера применения или частых промаха простыми словами и как их избежать.
  * Слайд 10 (итог): акцентный сине-стальной слайд с 3 короткими выводами, `Рассказов Сергей Алексеевич` и `Санкт-Петербург • 2026`.
- На слайдах 2–9 внизу должен быть аккуратный колонтитул с темой и `СПбГУТ • 2026`.
- Шрифт: `'Fira Sans', 'DejaVu Sans', sans-serif`. Никаких наложений и выхода элементов за `1280×720`.
""".strip()

BG_BASE = "#182430"
BG_FIELD = "#121C26"
BG_CARD = "#3D5873"
ACCENT = "#F7941D"
ACCENT_HOVER = "#FFAA42"
TEXT_PRIMARY = "#F5F8FA"
TEXT_SECONDARY = "#A9BACB"
SUCCESS = "#4CD97B"
ERROR = "#FF6B6B"


def _extract_html(raw: str) -> str:
    text = (raw or "").strip()
    fenced = re.search(r"```(?:html)?\s*(.*?)\s*```", text, flags=re.DOTALL | re.IGNORECASE)
    if fenced:
        text = fenced.group(1).strip()
    start = text.find("<!DOCTYPE")
    if start == -1:
        start = text.find("<html")
    if start > 0:
        text = text[start:]
    return text


def _enforce_branding(html: str, topic: str) -> str:
    if FIXED_TAG not in html:
        html = html.replace("</body>", f"<!-- {FIXED_TAG} --></body>")
    if FIXED_DATE not in html:
        html = html.replace("</body>", f"<!-- {FIXED_DATE} --></body>")
    if FIXED_AUTHOR not in html:
        html = html.replace("</body>", f"<!-- {FIXED_AUTHOR} | {topic} --></body>")
    return html


def fetch_api_models(api_key: str) -> list[str]:
    skip = ("image", "embedding", "imagen", "veo", "audio", "tts", "live", "aqa")
    client = genai.Client(api_key=api_key)
    models: list[str] = []
    for m in client.models.list():
        supported = getattr(m, "supported_actions", None) or getattr(
            m, "supported_generation_methods", None
        )
        if supported and all(
            act not in ("generateContent", "generate_content") for act in supported
        ):
            continue
        name = (m.name or "").removeprefix("models/")
        low = name.lower()
        if "gemini" in low and not any(tok in low for tok in skip) and name not in models:
            models.append(name)
    return models


def pick_model(client: genai.Client, on_step, candidates: list[str] | None = None) -> str:
    ordered = list(candidates or FALLBACK_MODELS)
    try:
        for m in fetch_api_models(client._api_client.api_key):
            if m not in ordered:
                ordered.append(m)
    except Exception:
        pass

    last_err: Exception | None = None
    for model_name in ordered:
        on_step(f"Проверка модели · {model_name}")
        try:
            res = client.models.generate_content(
                model=model_name,
                contents="ping",
                config=types.GenerateContentConfig(temperature=0.0, max_output_tokens=8),
            )
            if res.text is not None:
                on_step(f"Выбрана модель · {model_name}")
                return model_name
        except (ServerError, APIError, Exception) as err:
            last_err = err
            continue

    raise RuntimeError(f"Не удалось подключиться ни к одной модели ({last_err})")


def generate_html_presentation(topic: str, api_key: str, selected_model: str, on_step) -> Path:
    client = genai.Client(api_key=api_key)

    if selected_model and selected_model != "AUTO":
        model = selected_model
        on_step(f"Модель · {model}")
    else:
        model = pick_model(client, on_step)

    on_step("Собираю простые слайды...")
    prompt = (
        f"Сделай простую и понятную 10-слайдовую HTML-презентацию для студенческого доклада "
        f"на тему: «{topic}».\n"
        f"Автор: {FIXED_AUTHOR} (на 10-м слайде: {FIXED_SPEAKER}).\n"
        f"Метка: {FIXED_TAG}. Подпись: {FIXED_DATE}.\n"
        f"Объясни тему простыми словами без сложных терминов и скользких деталей, "
        f"с разными макетами на слайдах и готовыми короткими ответами на возможные вопросы."
    )

    last_err: Exception | None = None
    for attempt in range(2):
        try:
            response = client.models.generate_content(
                model=model,
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    temperature=0.55,
                    max_output_tokens=16384,
                ),
            )
            html = _enforce_branding(_extract_html(response.text or ""), topic)
            if "<section" not in html and 'class="slide"' not in html and "class='slide'" not in html:
                raise ValueError("Модель вернула неполный HTML без слайдов")
            OUTPUT_HTML_PATH.write_text(html, encoding="utf-8")
            return OUTPUT_HTML_PATH
        except Exception as err:
            last_err = err
            if attempt == 0:
                time.sleep(1.5)
                continue

    raise RuntimeError(f"Не удалось сгенерировать презентацию ({last_err})")


class MinimalApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Презентации")
        self.root.geometry("580x310")
        self.root.minsize(480, 270)
        self.root.configure(bg=BG_BASE)

        self.model_var = tk.StringVar(value="AUTO")
        self.status_var = tk.StringVar(value="")
        self._model_options: list[str] = ["AUTO"] + FALLBACK_MODELS

        self._build_ui()
        self.root.after(100, self._refresh_models)

    def _build_ui(self) -> None:
        tk.Frame(self.root, bg=ACCENT, height=3).pack(fill="x")

        wrap = tk.Frame(self.root, bg=BG_BASE, padx=28, pady=22)
        wrap.pack(fill="both", expand=True)

        tk.Label(wrap, text="Тема", bg=BG_BASE, fg=TEXT_SECONDARY, font=("Sans", 10)).pack(anchor="w")

        topic_box = tk.Frame(wrap, bg=BG_FIELD, highlightbackground=BG_CARD, highlightthickness=1)
        topic_box.pack(fill="x", pady=(4, 12))

        self.topic_input = tk.Entry(
            topic_box,
            bg=BG_FIELD,
            fg=TEXT_PRIMARY,
            insertbackground=ACCENT,
            relief="flat",
            font=("Sans", 11),
        )
        self.topic_input.pack(fill="x", padx=12, pady=9)
        self.topic_input.focus_set()
        self.topic_input.bind("<Return>", lambda _e: self._start())

        meta_row = tk.Frame(wrap, bg=BG_BASE)
        meta_row.pack(fill="x")
        meta_row.columnconfigure(0, weight=1)
        meta_row.columnconfigure(1, weight=1)

        key_col = tk.Frame(meta_row, bg=BG_BASE)
        key_col.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        tk.Label(key_col, text="API ключ", bg=BG_BASE, fg=TEXT_SECONDARY, font=("Sans", 9)).pack(anchor="w")

        key_box = tk.Frame(key_col, bg=BG_FIELD, highlightbackground=BG_CARD, highlightthickness=1)
        key_box.pack(fill="x", pady=(4, 0))

        self.api_input = tk.Entry(
            key_box,
            bg=BG_FIELD,
            fg=TEXT_PRIMARY,
            insertbackground=ACCENT,
            relief="flat",
            font=("Sans", 10),
        )
        self.api_input.insert(0, DEFAULT_API_KEY)
        self.api_input.pack(fill="x", padx=10, pady=7)

        model_col = tk.Frame(meta_row, bg=BG_BASE)
        model_col.grid(row=0, column=1, sticky="ew", padx=(8, 0))

        tk.Label(model_col, text="Модель", bg=BG_BASE, fg=TEXT_SECONDARY, font=("Sans", 9)).pack(anchor="w")

        model_bar = tk.Frame(model_col, bg=BG_BASE)
        model_bar.pack(fill="x", pady=(4, 0))

        menu_wrap = tk.Frame(model_bar, bg=BG_FIELD, highlightbackground=BG_CARD, highlightthickness=1)
        menu_wrap.pack(side="left", fill="x", expand=True)

        self.model_menu = tk.OptionMenu(menu_wrap, self.model_var, *self._model_options)
        self.model_menu.config(
            bg=BG_FIELD,
            fg=TEXT_PRIMARY,
            activebackground=ACCENT,
            activeforeground=BG_FIELD,
            highlightthickness=0,
            bd=0,
            relief="flat",
            font=("Sans", 10),
            anchor="w",
            padx=10,
            pady=5,
        )
        self._style_menu()
        self.model_menu.pack(fill="x")

        self.refresh_btn = tk.Button(
            model_bar,
            text="↻",
            command=self._refresh_models,
            bg=BG_FIELD,
            fg=ACCENT,
            activebackground=BG_CARD,
            activeforeground=TEXT_PRIMARY,
            highlightbackground=BG_CARD,
            highlightthickness=1,
            relief="flat",
            bd=0,
            padx=10,
            pady=5,
            font=("Sans", 11, "bold"),
            cursor="hand2",
        )
        self.refresh_btn.pack(side="left", padx=(6, 0))

        action_row = tk.Frame(wrap, bg=BG_BASE)
        action_row.pack(fill="x", pady=(18, 0))

        self.submit_btn = tk.Button(
            action_row,
            text="Создать",
            command=self._start,
            bg=ACCENT,
            fg=BG_FIELD,
            activebackground=ACCENT_HOVER,
            activeforeground=BG_FIELD,
            relief="flat",
            bd=0,
            padx=24,
            pady=10,
            font=("Sans", 10, "bold"),
            cursor="hand2",
        )
        self.submit_btn.pack(side="left")

        self.status_label = tk.Label(
            action_row,
            textvariable=self.status_var,
            bg=BG_BASE,
            fg=TEXT_SECONDARY,
            font=("Sans", 10),
        )
        self.status_label.pack(side="left", padx=(14, 0))

    def _style_menu(self) -> None:
        menu = self.model_menu["menu"]
        menu.config(
            bg=BG_FIELD,
            fg=TEXT_PRIMARY,
            activebackground=ACCENT,
            activeforeground=BG_FIELD,
            bd=0,
            font=("Sans", 10),
        )

    def _rebuild_model_menu(self, options: list[str]) -> None:
        current = self.model_var.get()
        menu = self.model_menu["menu"]
        menu.delete(0, "end")
        for opt in options:
            menu.add_command(label=opt, command=lambda value=opt: self.model_var.set(value))
        if current not in options:
            self.model_var.set("AUTO")

    def _refresh_models(self) -> None:
        api_key = self.api_input.get().strip()
        if not api_key:
            return
        self._set_status("Обновление списка моделей...", ACCENT)

        def _fetch() -> None:
            try:
                api_models = fetch_api_models(api_key)
                merged = ["AUTO"]
                for m in FALLBACK_MODELS + api_models:
                    if m not in merged:
                        merged.append(m)

                def _apply() -> None:
                    self._model_options = merged
                    self._rebuild_model_menu(merged)
                    self._set_status("")

                self.root.after(0, _apply)
            except Exception as err:
                self._set_status(f"Ошибка моделей: {err}", ERROR)

        threading.Thread(target=_fetch, daemon=True).start()

    def _set_status(self, text: str, color: str = TEXT_SECONDARY) -> None:
        def _update() -> None:
            self.status_label.config(fg=color)
            self.status_var.set(text)

        self.root.after(0, _update)

    def _set_busy(self, busy: bool) -> None:
        def _toggle() -> None:
            state = "disabled" if busy else "normal"
            self.submit_btn.config(state=state)
            self.topic_input.config(state=state)
            self.api_input.config(state=state)
            self.refresh_btn.config(state=state)
            self.model_menu.config(state=state)

        self.root.after(0, _toggle)

    def _start(self) -> None:
        if str(self.submit_btn["state"]) == "disabled":
            return

        topic = self.topic_input.get().strip()
        api_key = self.api_input.get().strip()
        selected_model = self.model_var.get().strip()

        if not topic:
            self._set_status("Укажите тему", ERROR)
            return
        if not api_key:
            self._set_status("Укажите API ключ", ERROR)
            return

        self._set_busy(True)
        self._set_status("Подготовка...", ACCENT)
        threading.Thread(
            target=self._run,
            args=(topic, api_key, selected_model),
            daemon=True,
        ).start()

    def _run(self, topic: str, api_key: str, selected_model: str) -> None:
        html_file: Path | None = None
        try:
            html_file = generate_html_presentation(
                topic=topic,
                api_key=api_key,
                selected_model=selected_model,
                on_step=lambda msg: self._set_status(msg, ACCENT),
            )
            self._set_status("Формирование презентации PPTX...", ACCENT)
            pptx_file = convert_html_to_pptx(
                html_path=str(html_file),
                topic=topic,
                output_dir=str(WORK_DIR),
            )
            html_file.unlink(missing_ok=True)
            self._set_status(f"Готово · {pptx_file.name}", SUCCESS)
        except Exception as err:
            self._set_status(f"Ошибка: {err}", ERROR)
        finally:
            self._set_busy(False)


if __name__ == "__main__":
    root = tk.Tk()
    MinimalApp(root)
    root.mainloop()
