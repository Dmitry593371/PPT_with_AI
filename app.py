import io
import json
import time
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.util import Inches, Pt
from pydantic import BaseModel, Field
from pypdf import PdfReader


# --- Схема строгого вывода (Structured Output) ---
class SlideData(BaseModel):
    title: str = Field(description="Короткий и емкий заголовок слайда")
    bullets: list[str] = Field(description="От 3 до 5 ключевых тезисов (до 15 слов каждый)")
    speaker_notes: str = Field(description="Развернутый комментарий для докладчика")


class PresentationData(BaseModel):
    presentation_title: str = Field(description="Общее название презентации")
    subtitle: str = Field(description="Подзаголовок для титульного слайда")
    slides: list[SlideData]


# --- Функции парсинга источников ---
def parse_url(url: str) -> str:
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(url.strip(), headers=headers, timeout=10)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "header"]):
            tag.decompose()
        text = " ".join(soup.get_text(separator=" ").split())
        return f"\n--- ИСТОЧНИК URL: {url} ---\n{text[:15000]}\n"
    except Exception as e:
        return f"\n--- ОШИБКА ЗАГРУЗКИ URL ({url}): {e} ---\n"


def parse_file(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    content = ""
    try:
        if name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            pages = [p.extract_text() or "" for p in reader.pages]
            content = "\n".join(pages)
        elif name.endswith(".pptx"):
            prs = Presentation(uploaded_file)
            slides_text = []
            for i, slide in enumerate(prs.slides, 1):
                texts = [shape.text for shape in slide.shapes if shape.has_text_frame]
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                    texts.append("Заметки: " + slide.notes_slide.notes_text_frame.text)
                slides_text.append(f"[Слайд {i}]: " + " | ".join(texts))
            content = "\n".join(slides_text)
        elif name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
            content = f"Таблица ({len(df)} строк, колонки: {list(df.columns)}):\n{df.head(50).to_string()}"
        elif name.endswith((".xlsx", ".xls")):
            df = pd.read_excel(uploaded_file)
            content = f"Таблица Excel ({len(df)} строк, колонки: {list(df.columns)}):\n{df.head(50).to_string()}"
        else: # .txt, .md и др.
            content = uploaded_file.getvalue().decode("utf-8", errors="ignore")
    except Exception as e:
        return f"\n--- ОШИБКА ЧТЕНИЯ ФАЙЛА ({uploaded_file.name}): {e} ---\n"

    return f"\n--- ИСТОЧНИК ФАЙЛ: {uploaded_file.name} ---\n{content[:25000]}\n"


# --- Сборка PowerPoint ---
def build_pptx(data: PresentationData, template_file=None) -> io.BytesIO:
    prs = Presentation(template_file) if template_file else Presentation()

    # Титульный слайд (используем стандартный макет 0)
    title_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_layout)
    if slide.shapes.title:
        slide.shapes.title.text = data.presentation_title
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = data.subtitle

    # Контентные слайды (макет 1: заголовок + список)
    content_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]
    for s in data.slides:
        slide = prs.slides.add_slide(content_layout)
        if slide.shapes.title:
            slide.shapes.title.text = s.title

        # Заполнение буллетов
        if len(slide.placeholders) > 1:
            tf = slide.placeholders[1].text_frame
            tf.clear()
            for idx, bullet in enumerate(s.bullets):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.text = bullet
                p.font.size = Pt(18)
                p.space_after = Pt(10)
        else:
            # Если в кастомном шаблоне нет плейсхолдера под текст
            txBox = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(8.4), Inches(4.5))
            tf = txBox.text_frame
            tf.word_wrap = True
            for idx, bullet in enumerate(s.bullets):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.text = f"• {bullet}"
                p.font.size = Pt(18)

        # Заметки докладчика
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = s.speaker_notes

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


# --- Интерфейс Streamlit ---
st.set_page_config(page_title="AI Deck Generator (RAG → PPTX)", layout="wide")
st.title("AI-генератор презентаций из ваших данных (RAG → PPTX)")
st.caption("Загрузите ссылки, отчёты, таблицы или старые презентации — получите готовый .pptx и FinOps-телеметрию генерации.")

with st.sidebar:
    st.header("Настройки ИИ")
    api_key = st.text_input(
        "Gemini API Key",
        type="password",
        placeholder="AIzaSy...",
        help="Бесплатный ключ можно получить в Google AI Studio (aistudio.google.com)",
    )
    model_name = st.selectbox(
        "Модель",
        ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-2.5-pro"],
        index=0,
    )
    num_slides = st.slider("Количество контентных слайдов", min_value=3, max_value=15, value=6)
    st.divider()
    template_file = st.file_uploader(
        "Свой шаблон дизайна (.pptx, опционально)",
        type=["pptx"],
        help="Если загрузить ваш шаблон, скрипт зальёт текст прямо в его оформление",
    )

col1, col2 = st.columns(2)
with col1:
    urls_input = st.text_area(
        "Ссылки на статьи / сайты (по одной на строку)",
        placeholder="https://example.com/article1\nhttps://example.com/article2",
        height=130,
    )
with col2:
    uploaded_files = st.file_uploader(
        "Файлы (PPTX, PDF, CSV, XLSX, TXT, MD)",
        type=["pptx", "pdf", "csv", "xlsx", "xls", "txt", "md"],
        accept_multiple_files=True,
    )

topic = st.text_input(
    "Тема и задача презентации",
    placeholder="Например: Стратегия запуска B2B AI-агента для контакт-центра с оценкой юнит-экономики",
)

if st.button("Сгенерировать презентацию", type="primary", use_container_width=True):
    if not api_key:
        st.error("Введите Gemini API Key в боковой панели слева.")
        st.stop()
    if not topic.strip():
        st.error("Укажите тему презентации.")
        st.stop()

    with st.spinner("1/3. Парсим источники..."):
        corpus_parts = []
        if urls_input.strip():
            for line in urls_input.splitlines():
                if line.strip().startswith("http"):
                    corpus_parts.append(parse_url(line.strip()))
        if uploaded_files:
            for f in uploaded_files:
                corpus_parts.append(parse_file(f))

        full_corpus = "\n".join(corpus_parts)
        if not full_corpus.strip():
            st.warning("Источники не добавлены — презентация будет сгенерирована на основе общих знаний модели.")

    with st.spinner("2/3. Генерируем структуру слайдов через Gemini..."):
        start_time = time.time()
        try:
            client = genai.Client(api_key=api_key)
            prompt = f"""
Ты — опытный B2B Product Manager и бизнес-аналитик.
Составь структуру презентации на тему: "{topic}".
Количество контентных слайдов (не считая титульного): ровно {num_slides}.
Опирайся строго на предоставленные ниже материалы (если они есть), сохраняй факты и цифры.
Пиши четко, в бизнес-стиле, без воды.

МАТЕРИАЛЫ:
{full_corpus[:100000]}
"""
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=PresentationData,
                    temperature=0.3,
                ),
            )
            elapsed = time.time() - start_time
            data = PresentationData.model_validate_json(response.text)

            # Извлечение FinOps-метрик
            usage = response.usage_metadata
            in_tokens = usage.prompt_token_count if usage else 0
            out_tokens = usage.candidates_token_count if usage else 0

        except Exception as e:
            st.error(f"Ошибка при обращении к Gemini API: {e}")
            st.stop()

    with st.spinner("3/3. Собираем файл PowerPoint..."):
        pptx_bytes = build_pptx(data, template_file=template_file)

    st.success("Презентация готова!")

    # Продуктовая и FinOps телеметрия
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Обработано символов", f"{len(full_corpus):,}".replace(",", " "))
    m2.metric("Токены (вход / выход)", f"{in_tokens} / {out_tokens}")
    m3.metric("Время генерации (Latency)", f"{elapsed:.2f} сек")
    m4.metric("Стоимость (Free Tier)", "$0.00")

    st.download_button(
        label="Скачать презентацию (.pptx)",
        data=pptx_bytes,
        file_name="ai_generated_deck.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        type="primary",
        use_container_width=True,
    )

    with st.expander("Предпросмотр структуры слайдов"):
        st.subheader(data.presentation_title)
        st.caption(data.subtitle)
        for i, s in enumerate(data.slides, 1):
            st.markdown(f"**Слайд {i}: {s.title}**")
            for b in s.bullets:
                st.markdown(f"- {b}")
            st.caption(f"Заметки: {s.speaker_notes}")
            st.divider()
