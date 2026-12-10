import streamlit as st
import ollama
import pandas as pd
import docx
import os
import io
import json
import re
import fitz  # PyMuPDF
from docx.shared import Pt
from striprtf.striprtf import rtf_to_text
from fpdf import FPDF
import datetime
import time
from PIL import Image
import pytesseract

# Библиотеки для PowerPoint и OpenDocument
from pptx import Presentation
from odf.opendocument import load
from odf import text as odf_text, teletype

# --- ИМПОРТЫ ДЛЯ ВЕКТОРНОЙ БАЗЫ ---
import chromadb
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_huggingface import HuggingFaceEmbeddings

# --- НАСТРОЙКА СТРАНИЦЫ ---
st.set_page_config(
    page_title="Помощник ЧГАФКиС", 
    page_icon="🐾", 
    layout="wide", 
    initial_sidebar_state="expanded"
)

# --- НАСТРОЙКА OCR ---
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# --- БЛОКИРОВКА АВТОПЕРЕВОДА БРАУЗЕРА ---
st.markdown("""
<meta name="google" content="notranslate">
<meta http-equiv="Content-Language" content="ru">
<script>
    document.documentElement.lang = 'ru';
    document.documentElement.setAttribute('translate', 'no');
</script>
""", unsafe_allow_html=True)

# --- СОВРЕМЕННЫЙ СПОРТИВНЫЙ CSS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;600;800&display=swap');
    html, body, [class*="css"] { font-family: 'Montserrat', sans-serif; }
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    [data-testid="stHeader"] {display: none !important;}

    .stApp { 
        background: linear-gradient(135deg, #f8fafc 0%, #eef2f6 100%) !important; 
        background-size: 200% 200% !important;
        animation: gradientBG 15s ease infinite !important;
    }
    @keyframes gradientBG {
        0% { background-position: 0% 50%; }
        50% { background-position: 100% 50%; }
        100% { background-position: 0% 50%; }
    }
    
    [data-testid="stAppViewContainer"] { background: transparent !important; }
    [data-testid="stBottom"], [data-testid="stBottom"] > div, .stChatInput { background-color: transparent !important; }
    
    h1, h2, h3 { color: #003366 !important; font-weight: 800; letter-spacing: -0.5px; }
    
    .stTabs [data-baseweb="tab"] {
        background-color: #ffffff; border: 2px solid #e2e8f0; border-radius: 12px;
        padding: 10px 20px; color: #64748b; font-weight: 600; transition: all 0.3s ease;
    }
    .stTabs [data-baseweb="tab"]:hover { border-color: #4da6ff; color: #003366; }
    .stTabs [aria-selected="true"] {
        background-color: #003366 !important; color: white !important;
        border-color: #003366 !important; box-shadow: 0 4px 12px rgba(0, 51, 102, 0.2);
    }

    div.stButton > button {
        background-color: #003366; color: #ffffff; border: none; border-radius: 12px; 
        padding: 10px 24px; font-weight: 700; transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: 0 4px 6px rgba(0, 51, 102, 0.2);
    }
    div.stButton > button:hover { 
        background-color: #4da6ff; color: #ffffff; transform: translateY(-3px) scale(1.02); 
        box-shadow: 0 8px 15px rgba(77, 166, 255, 0.4);
    }

    .stChatMessage {
        background: rgba(255, 255, 255, 0.7);
        backdrop-filter: blur(10px);
        border-radius: 20px; padding: 20px; margin-bottom: 15px;
        border: 1px solid rgba(255, 255, 255, 0.3);
        box-shadow: 0 8px 32px rgba(0, 0, 0, 0.05);
    }
    .stChatMessage:nth-child(even) { border-left: 6px solid #003366; }
    .stChatMessage:nth-child(odd) { border-left: 6px solid #4da6ff; }
    
    .stChatInput textarea {
        background-color: #ffffff !important; color: #003366 !important;
        border-radius: 15px !important; border: 2px solid #cbd5e1 !important; padding: 12px 20px !important;
        box-shadow: 0 2px 10px rgba(0,0,0,0.05) !important;
    }
    .stChatInput textarea:focus { border-color: #4da6ff !important; box-shadow: 0 0 0 3px rgba(77, 166, 255, 0.2) !important; }

    [data-testid="stSidebar"] {
        background-color: #e6f2fc !important;
        background-image: url("data:image/svg+xml,%3Csvg width='60' height='60' viewBox='0 0 60 60' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='none' stroke='%23b3d4f0' stroke-width='1.5'%3E%3Cpath d='M10 0v20l20 20v20M50 0v20L30 40v20M0 10h20l20 20h20M0 50h20l20-20h20'/%3E%3C/g%3E%3C/svg%3E");
        background-size: 60px 60px; border-right: 2px solid #b3d4f0;
    }
    [data-testid="stSidebar"] .stTextInput, [data-testid="stSidebar"] .stFileUploader {
        background-color: rgba(255, 255, 255, 0.85); padding: 10px; border-radius: 10px;
    }

    ::-webkit-scrollbar { width: 8px; }
    ::-webkit-scrollbar-track { background: #f1f1f1; }
    ::-webkit-scrollbar-thumb { background: #003366; border-radius: 10px; }
    ::-webkit-scrollbar-thumb:hover { background: #4da6ff; }

    .header-card {
        background: linear-gradient(135deg, #ffffff 0%, #f0f7ff 100%);
        border-radius: 20px; padding: 20px 30px;
        box-shadow: 0 10px 30px rgba(0, 51, 102, 0.1);
        border-left: 8px solid #003366;
        transition: transform 0.3s ease;
    }
    .header-card:hover { transform: translateY(-2px); }
</style>
""", unsafe_allow_html=True)

# --- ФУНКЦИИ ---
def clean_markdown(text):
    text = re.sub(r'\*\*(.*?)\*\*', r'\1', text)
    text = re.sub(r'\*(.*?)\*', r'\1', text)
    text = re.sub(r'#+\s*', '', text)
    return text.strip()

def extract_text_with_ocr(file):
    text = ""
    try:
        if file.name.endswith(".pdf"):
            pdf_bytes = file.read()
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            for page in doc:
                page_text = page.get_text()
                if page_text.strip():
                    text += page_text + "\n"
                else:
                    pix = page.get_pixmap()
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    text += pytesseract.image_to_string(img, lang='rus+eng') + "\n"
            doc.close()
        elif file.name.endswith(".docx"):
            doc = docx.Document(file)
            for para in doc.paragraphs:
                text += para.text + "\n"
        elif file.name.endswith(".pptx"):
            prs = Presentation(file)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
        elif file.name.endswith(".odt") or file.name.endswith(".odp"):
            doc = load(file)
            all_text = doc.getElementsByType(odf_text.P)
            text = "\n".join([teletype.extractText(p) for p in all_text])
        elif file.name.endswith(".rtf"):
            content = file.read().decode("utf-8", errors="ignore")
            text = rtf_to_text(content)
        elif file.name.endswith(".txt"):
            text = file.read().decode("utf-8")
            
        if text:
            text = text.replace("related", "").replace("Related", "")
            text = re.sub(r'\s+', ' ', text)
    except Exception as e:
        st.error(f"Ошибка чтения файла {file.name}: {e}")
    return text

def generate_word_file(text):
    clean_text = clean_markdown(text)
    doc = docx.Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)
    doc.add_heading('Ответ ИИ-Помощника ЧГАФКиС', 0)
    for line in clean_text.split('\n'):
        if line.strip():
            doc.add_paragraph(line)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generate_pdf_report(question, answer, sources):
    pdf = FPDF()
    font_path = r"C:\Windows\Fonts\arial.ttf"
    pdf.add_font("Arial", "", font_path)
    pdf.add_font("Arial", "B", font_path) 
    pdf.add_font("Arial", "I", font_path) 
    
    pdf.add_page()
    pdf.set_font("Arial", size=12)
    
    pdf.set_font("Arial", "B", 16)
    pdf.cell(0, 10, "СПРАВКА-ОТЧЕТ", ln=True, align="C")
    pdf.set_font("Arial", size=12)
    pdf.cell(0, 10, "О работе ИИ-Помощника ЧГАФКиС", ln=True, align="C")
    pdf.ln(10)
    
    pdf.set_font("Arial", "I", 10)
    current_date = datetime.datetime.now().strftime("%d.%m.%Y %H:%M")
    pdf.cell(0, 10, f"Дата формирования: {current_date}", ln=True)
    pdf.ln(5)
    
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 10, "Вопрос:", ln=True)
    pdf.set_font("Arial", size=11)
    pdf.multi_cell(0, 8, clean_markdown(question)) 
    pdf.ln(5)
    
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 10, "Ответ ИИ:", ln=True)
    pdf.set_font("Arial", size=11)
    pdf.multi_cell(0, 8, clean_markdown(answer))
    pdf.ln(5)
    
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 10, "Использованные документы (цитаты):", ln=True)
    pdf.set_font("Arial", size=11)
    if sources:
        for i, src in enumerate(set(sources), 1):
            pdf.cell(0, 8, f"[{i}] {src}", ln=True)
    else:
        pdf.cell(0, 8, "Ответ дан на основе общих знаний модели (без контекста).", ln=True)
        
    pdf.ln(15)
    
    pdf.set_font("Arial", "I", 9)
    pdf.cell(0, 10, "Сгенерировано локальной нейросетью. Данные не передавались в интернет.", ln=True)
    
    return bytes(pdf.output())

# --- РАБОТА С ИСТОРИЕЙ ---
HISTORY_FILE = "chat_history.json"

def load_history():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_history(history_data):
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(history_data, f, ensure_ascii=False, indent=2)

# --- ВЕКТОРНАЯ БАЗА ---
@st.cache_resource
def get_vector_db():
    client = chromadb.PersistentClient(path="./chroma_db_common")
    embeddings = HuggingFaceEmbeddings(model_name="sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2")
    collection = client.get_or_create_collection(name="common_docs")
    return client, embeddings, collection

client, embeddings, collection = get_vector_db()

# --- ЗАГРУЗКА ИСТОРИИ ПРИ СТАРТЕ ---
if "history_loaded" not in st.session_state:
    saved_history = load_history()
    st.session_state.history_loaded = True
    for key, val in saved_history.items():
        if key not in st.session_state:
            st.session_state[key] = val

# --- ШАПКА ---
col_logo, col_title = st.columns([1, 8], gap="small")
with col_logo:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=100) 
    else:
        st.info("Нет логотипа")
with col_title:
    st.markdown("""
    <div translate="no" class="header-card">
        <h2 translate="no" style="margin: 0; color: #003366; font-size: 28px; font-weight: 800;">Помощник ЧГАФКиС</h2>
        <p translate="no" style="margin: 0; font-size: 14px; color: #64748b; font-weight: 600;">Чайковская государственная академия физической культуры и спорта</p>
    </div>
    """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# --- БОКОВАЯ ПАНЕЛЬ ---
with st.sidebar:
    st.markdown("### ⚙️ Настройки")
    ollama_host = st.text_input("Адрес сервера ИИ:", value="http://localhost:11434")
    st.divider()
    st.markdown("### 📚 Общая база знаний")
    st.caption("Загружайте сюда документы (поддерживается OCR для сканов).")
    
    uploaded_files = st.file_uploader("Выберите файлы", type=["pdf", "docx", "pptx", "odt", "odp", "rtf", "txt"], accept_multiple_files=True, label_visibility="collapsed")
    
    if uploaded_files:
        if st.button("💾 Сохранить в базу знаний"):
            progress_bar = st.progress(0)
            status_text = st.empty()
            for idx, uploaded_file in enumerate(uploaded_files):
                status_text.text(f"Обработка: {uploaded_file.name} ({idx+1}/{len(uploaded_files)})")
                existing = collection.get(where={"source": uploaded_file.name})
                if existing['ids']: continue
                text = extract_text_with_ocr(uploaded_file)
                if not text.strip(): continue
                chunks = RecursiveCharacterTextSplitter(chunk_size=800, chunk_overlap=300).split_text(text)
                ids = [f"{uploaded_file.name}_{i}" for i in range(len(chunks))]
                metadatas = [{"source": uploaded_file.name} for _ in chunks]
                vectors = embeddings.embed_documents(chunks)
                collection.add(documents=chunks, embeddings=vectors, metadatas=metadatas, ids=ids)
                progress_bar.progress((idx + 1) / len(uploaded_files))
            status_text.text("Готово!")
            st.success("Обработка завершена!")
            st.rerun()

    st.divider()
    try: st.info(f"📊 Всего кусков текста в базе: {collection.count()}")
    except: pass
    if st.button("🗑️ Очистить базу", use_container_width=True):
        client.delete_collection("common_docs")
        st.success("База знаний очищена!")
        st.rerun()
        
    st.divider()
    st.markdown("### 💬 Управление диалогами")
    if st.button("🧹 Очистить историю чатов", use_container_width=True):
        if os.path.exists(HISTORY_FILE):
            os.remove(HISTORY_FILE)
        st.session_state.clear()
        st.success("История удалена! Перезагрузка...")
        time.sleep(1)
        st.rerun()
        
    st.divider()
    st.caption("© ЧГАФКиС, 2026")

# --- ОСНОВНАЯ ЧАСТЬ ---
tab_sport, tab_excel, tab_unique, tab_docs, tab_buh, tab_law, tab_hr = st.tabs([
    "🏃 Спорт и учеба", "📊 Excel и таблицы", "🔍 Антиплагиат", 
    "📄 Документы", "🧾 Бухгалтерия", "⚖️ Юристы", "👥 Отдел кадров"
])

def render_department(dept_key, dept_title, system_role):
    if f"messages_{dept_key}" not in st.session_state:
        st.session_state[f"messages_{dept_key}"] = []
    if f"chat_title_{dept_key}" not in st.session_state:
        st.session_state[f"chat_title_{dept_key}"] = "Новый диалог"

    st.markdown(f"### 💬 {st.session_state[f'chat_title_{dept_key}']}")

    for i, msg in enumerate(st.session_state[f"messages_{dept_key}"]):
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])
            if msg["role"] == "assistant":
                col1, col2 = st.columns([1, 1])
                with col1:
                    st.download_button("📥 Скачать в Word", data=generate_word_file(msg["content"]), file_name=f"Ответ_{dept_key}_{i}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", key=f"download_word_{dept_key}_{i}")
                with col2:
                    question = st.session_state[f"messages_{dept_key}"][i-1]["content"] if i > 0 else ""
                    sources = msg.get("sources", [])
                    pdf_data = generate_pdf_report(question, msg["content"], sources)
                    st.download_button("📄 Скачать отчет в PDF", data=pdf_data, file_name=f"Отчет_{dept_key}_{i}.pdf", mime="application/pdf", key=f"download_pdf_{dept_key}_{i}")

    prompt = st.chat_input("Спросите что-нибудь...", key=f"input_{dept_key}")
    if prompt:
        context = ""
        sources_list = []
        
        # --- ОБЫЧНЫЙ ПОИСК (БЕЗ HYDE, чтобы не вешать программу) ---
        try:
            if collection.count() > 0:
                results = collection.query(query_embeddings=[embeddings.embed_query(prompt)], n_results=5)
                if results['documents'] and len(results['documents'][0]) > 0:
                    context = "\n\n---\n\n".join([f"[{idx+1}] Источник: {meta.get('source', 'Документ')}\n{doc}" for idx, (doc, meta) in enumerate(zip(results['documents'][0], results['metadatas'][0]))])
                    sources_list = [meta.get('source', 'Неизвестный документ') for meta in results['metadatas'][0]]
        except: pass
        
        st.session_state[f"messages_{dept_key}"].append({"role": "user", "content": prompt})
        
        if len(st.session_state[f"messages_{dept_key}"]) == 1:
            try:
                title_res = ollama.Client(host=ollama_host).chat(model="rusmind", messages=[{"role": "user", "content": f"Придумай короткое название (2-4 слова) для диалога на тему: {prompt}. Напиши только название, без кавычек."}])
                st.session_state[f"chat_title_{dept_key}"] = title_res['message']['content'].strip()
            except: st.session_state[f"chat_title_{dept_key}"] = "Диалог"

        with st.chat_message("user"):
            st.markdown(prompt)

        with st.chat_message("assistant"):
            response_placeholder = st.empty()
            progress_bar = st.progress(0)
            status_text = st.empty()
            full_response = ""
            
            system_prompt = f"""Ты — строгий ИИ-помощник в академии (отдел: {dept_title}). 
            Твоя задача — отвечать на вопросы, ИСПОЛЬЗУЯ ТОЛЬКО предоставленный контекст из документов.
            
            Профессиональная роль: {system_role}
            
            ВАЖНО:
            1. Если в контексте есть ответ, дай развернутый ответ, опираясь на текст.
            2. ОБЯЗАТЕЛЬНО указывай источники в квадратных скобках, например: [1], [2], где цифра — это номер источника из контекста.
            3. Если в контексте НЕТ ответа, ты ОБЯЗАН ответить: "В загруженных документах нет информации для ответа на этот вопрос".
            4. Категорически запрещено выдумывать факты, если их нет в тексте."""
            
            if context:
                final_prompt = f"Контекст из документов:\n---\n{context}\n---\n\nВопрос пользователя: {prompt}"
            else:
                final_prompt = f"Вопрос: {prompt}\n\n(Внимание: контекст из документов не найден. Если не знаешь точного ответа, скажи об этом)."
                
            messages_for_ollama = [{"role": "system", "content": system_prompt}] + st.session_state[f"messages_{dept_key}"][:-1]
            messages_for_ollama.append({"role": "user", "content": final_prompt})
            
            try:
                # Простой и надежный прогресс-бар
                for percent_complete in range(0, 90, 10):
                    time.sleep(0.1)
                    progress_bar.progress(percent_complete)
                    status_text.text(f"ИИ анализирует документы и думает... {percent_complete}%")
                    
                progress_bar.empty()
                status_text.empty()
                
                stream = ollama.Client(host=ollama_host).chat(
                    model="rusmind", 
                    messages=messages_for_ollama, 
                    stream=True,
                    options={"num_predict": 2048, "temperature": 0.5}
                )
                for chunk in stream:
                    token = chunk["message"]["content"]
                    full_response += token
                    response_placeholder.markdown(full_response + "▌")
                
                if not full_response.strip():
                    response_placeholder.error("ИИ вернул пустой ответ.")
                else:
                    response_placeholder.markdown(full_response)
                    st.session_state[f"messages_{dept_key}"].append({
                        "role": "assistant", 
                        "content": full_response,
                        "sources": sources_list
                    })
                    
                    saved_data = load_history()
                    saved_data[f"messages_{dept_key}"] = st.session_state[f"messages_{dept_key}"]
                    saved_data[f"chat_title_{dept_key}"] = st.session_state[f"chat_title_{dept_key}"]
                    save_history(saved_data)
                    
                    st.rerun() 
            except Exception as e:
                progress_bar.empty()
                status_text.empty()
                st.error(f"Ошибка: {e}.")

with tab_sport:
    render_department("sport", "Спорт и учеба", "Ты помогаешь студентам и преподавателям. Отлично знаешь учебные планы, нормативы ГТО, методики тренировок и правила соревнований.")
with tab_buh:
    render_department("buh", "Бухгалтерия", "Ты специалист по бухгалтерскому учету и налогам.")
with tab_law:
    render_department("law", "Юридический отдел", "Ты юрист. Опирайся на Трудовой кодекс и 152-ФЗ.")
with tab_hr:
    render_department("hr", "Отдел кадров", "Ты специалист по кадровому делопроизводству. Отлично знаешь Трудовой кодекс, правила приема и увольнения.")

# --- ВКЛАДКА СЛИЯНИЯ EXCEL ---
with tab_excel:
    st.markdown("### 📊 Умное слияние таблиц Excel")
    col1, col2 = st.columns(2)
    with col1: file1 = st.file_uploader("Файл 1 (Источник)", type=["xlsx", "csv"], key="excel_1")
    with col2: file2 = st.file_uploader("Файл 2 (Шаблон)", type=["xlsx", "csv"], key="excel_2")
    if file1 and file2:
        if st.button("🤖 Объединить"):
            with st.spinner("Читаем..."):
                try:
                    df1 = pd.read_excel(file1) if file1.name.endswith("xlsx") else pd.read_csv(file1)
                    df2 = pd.read_excel(file2) if file2.name.endswith("xlsx") else pd.read_csv(file2)
                except: st.stop()
                df1, df2 = df1.loc[:, ~df1.columns.duplicated()], df2.loc[:, ~df2.columns.duplicated()]
                prompt_map = f"Сопоставь столбцы. 1: {list(df1.columns)}. 2: {list(df2.columns)}. Выведи JSON: {{\"из_2\": \"из_1\"}}"
                try:
                    res = ollama.Client(host=ollama_host).chat(model="rusmind", messages=[{"role": "user", "content": prompt_map}])
                    match = re.search(r'\{.*\}', res['message']['content'], re.DOTALL)
                    if match:
                        mapping = json.loads(match.group())
                        final_df = df2.copy()
                        for tgt, src in mapping.items():
                            if src in df1.columns and tgt in df2.columns:
                                merged = pd.merge(df2[[df2.columns[0]]], df1[[df1.columns[0], src]], left_on=df2.columns[0], right_on=df1.columns[0], how="left")
                                final_df[tgt] = merged[src]
                        st.dataframe(final_df)
                        buffer = io.BytesIO()
                        with pd.ExcelWriter(buffer, engine='openpyxl') as writer: final_df.to_excel(writer, index=False)
                        st.download_button("📥 Скачать Excel", data=buffer.getvalue(), file_name="Объединенный.xlsx")
                except: pass

# --- ВКЛАДКА АНТИПЛАГИАТ ---
with tab_unique:
    st.markdown("### 🔍 Антиплагиат (Рерайт)")
    text_to_rewrite = st.text_area("Текст для перефразирования:", height=250)
    if st.button("✨ Повысить уникальность"):
        if text_to_rewrite.strip():
            with st.spinner("Обработка..."):
                res = ollama.Client(host=ollama_host).chat(model="rusmind", messages=[{"role": "user", "content": f"Перефразируй текст:\n\n{text_to_rewrite}"}])
                st.text_area("Результат:", res['message']['content'], height=250)

# --- ВКЛАДКА ДОКУМЕНТЫ ---
with tab_docs:
    st.markdown("### 📄 Заполнение документов")
    col1, col2 = st.columns(2)
    with col1: doc_t = st.file_uploader("Шаблон (Word)", type=["docx"], key="doc_t")
    with col2: excel_d = st.file_uploader("Данные (Excel)", type=["xlsx", "csv"], key="doc_e")
    if doc_t and excel_d:
        if st.button("📝 Сгенерировать"):
            df = pd.read_excel(excel_d) if excel_d.name.endswith("xlsx") else pd.read_csv(excel_d)
            doc = docx.Document(doc_t)
            for para in doc.paragraphs:
                for k, v in df.iloc[0].to_dict().items():
                    para.text = para.text.replace(f"[{k}]", str(v))
            buf = io.BytesIO(); doc.save(buf); buf.seek(0)
            st.download_button("📥 Скачать Word", data=buf.getvalue(), file_name="Документ.docx")

# --- СКРИПТ ПЕРЕВОДА ---
st.markdown("""
<script>
    const observer = new MutationObserver(function(mutations) {
        mutations.forEach(function(mutation) {
            mutation.addedNodes.forEach(function(node) {
                if (node.nodeType === 1 && node.innerText && node.innerText.includes('Upload')) {
                    node.innerText = node.innerText.replace('Upload', 'Загрузить');
                }
            });
        });
    });
    observer.observe(document.body, { childList: true, subtree: true });
</script>
""", unsafe_allow_html=True)