import streamlit as st
from openai import OpenAI
import os
from datetime import datetime
from docx import Document
from docx.shared import Inches
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import re

# ---------------- CONFIG ----------------
LOGO_PATH = "logo.png"
MODEL_NAME = "ft:gpt-3.5-turbo-0125:personal::CHzEafC0"  # ⚠️ sustituir por tu modelo

client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"))

PROMPT_MAESTRO = """
Eres **SmartDocs GPT**, un generador y validador documental especializado en protocolos, pliegos técnicos y procedimientos hospitalarios del SAS.
Genera documentos extensos, normativos y con tablas y checklists en formato Markdown.
"""

# ---------------- FUNCIONES AUXILIARES ----------------
def limpiar_linea(linea: str) -> str:
    linea = re.sub(r"[*#`>-]+", "", linea)
    return linea.strip()

def generar_pdf(texto, filename="protocolo_smartdocs.pdf"):
    doc = SimpleDocTemplate(filename, pagesize=A4,
                            rightMargin=40, leftMargin=40,
                            topMargin=60, bottomMargin=40)
    story = []

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="Titulo", fontSize=16, alignment=TA_CENTER,
                              textColor=colors.HexColor("#0b5394"), spaceAfter=12))
    styles.add(ParagraphStyle(name="Subtitulo", fontSize=12, alignment=TA_LEFT,
                              textColor=colors.HexColor("#134f5c"), spaceAfter=6, spaceBefore=10))
    styles.add(ParagraphStyle(name="TextoNormal", fontSize=10, leading=14, alignment=TA_LEFT))

    # Logo
    if os.path.exists(LOGO_PATH):
        story.append(Image(LOGO_PATH, width=80, height=80))
        story.append(Spacer(1, 12))

    story.append(Paragraph("Servicio Andaluz de Salud - SmartDocs GPT", styles["Titulo"]))
    story.append(Paragraph("Un generador y validador documental", styles["TextoNormal"]))
    story.append(Paragraph(f"Generado: {datetime.now().strftime('%d/%m/%Y')}", styles["TextoNormal"]))
    story.append(Paragraph("Formación IAedulab – Juan Antonio Ramírez Ruiz", styles["TextoNormal"]))
    story.append(Spacer(1, 12))

    for line in texto.split("\n"):
        if line.strip().startswith("# "):
            story.append(Paragraph(limpiar_linea(line), styles["Titulo"]))
        elif line.strip().startswith("## "):
            story.append(Paragraph(limpiar_linea(line), styles["Subtitulo"]))
        elif line.strip().startswith("|") and "|" in line:
            rows = [[limpiar_linea(cell) for cell in r.strip().split("|")[1:-1]]
                    for r in line.split("\n") if "|" in r]
            if rows and len(rows) > 1:
                table = Table(rows, colWidths=[doc.width/len(rows[0])] * len(rows[0]))
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#0b5394")),
                    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                    ("ALIGN", (0,0), (-1,-1), "CENTER"),
                    ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
                    ("GRID", (0,0), (-1,-1), 0.5, colors.black),
                    ("BACKGROUND", (0,1), (-1,-1), colors.whitesmoke),
                ]))
                story.append(table)
                story.append(Spacer(1, 12))
        else:
            linea_limpia = limpiar_linea(line)
            if linea_limpia:
                story.append(Paragraph(linea_limpia, styles["TextoNormal"]))

    doc.build(story)
    return filename

def generar_word(texto, filename="protocolo_smartdocs.docx"):
    docx = Document()
    if os.path.exists(LOGO_PATH):
        docx.add_picture(LOGO_PATH, width=Inches(1.0))

    docx.add_heading("Servicio Andaluz de Salud - SmartDocs GPT", level=1)
    docx.add_paragraph("Un generador y validador documental")
    docx.add_paragraph("Formación IAedulab – Juan Antonio Ramírez Ruiz")
    docx.add_paragraph(f"Generado: {datetime.now().strftime('%d/%m/%Y')}")

    for line in texto.split("\n"):
        linea_limpia = limpiar_linea(line)
        if line.strip().startswith("## "):
            docx.add_heading(linea_limpia, level=2)
        elif line.strip().startswith("# "):
            docx.add_heading(linea_limpia, level=1)
        elif line.strip().startswith("|") and "|" in line:
            rows = [[limpiar_linea(cell) for cell in r.strip().split("|")[1:-1]]
                    for r in line.split("\n") if "|" in r]
            if rows and len(rows) > 1:
                t = docx.add_table(rows=len(rows), cols=len(rows[0]))
                for i, row in enumerate(rows):
                    for j, cell in enumerate(row):
                        t.cell(i, j).text = cell.strip()
        else:
            if linea_limpia:
                docx.add_paragraph(linea_limpia)

    docx.save(filename)
    return filename

def extraer_titulo(texto: str) -> str:
    for line in texto.split("\n"):
        if line.strip().startswith("# "):
            return limpiar_linea(line)
    return "Documento sin título"

# ---------------- CONFIG STREAMLIT ----------------
st.set_page_config(page_title="SmartDocs GPT", page_icon="🧾", layout="wide")

if "chats" not in st.session_state:
    st.session_state.chats = {}
if "current_chat" not in st.session_state:
    st.session_state.current_chat = None

# ---------------- SIDEBAR ----------------
st.sidebar.image(LOGO_PATH, width=100)
st.sidebar.title("Historial de Chats")

busqueda = st.sidebar.text_input("🔍 Buscar chats")
if st.sidebar.button("🆕 Nuevo Chat"):
    chat_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    st.session_state.chats[chat_id] = {"title": f"Chat {chat_id}", "messages": []}
    st.session_state.current_chat = chat_id
    st.rerun()

for chat_id, chat in sorted(st.session_state.chats.items(), reverse=True):
    if busqueda.lower() in chat["title"].lower():
        cols = st.sidebar.columns([4,1,1])
        if cols[0].button(chat["title"], key=f"sel_{chat_id}"):
            st.session_state.current_chat = chat_id
            st.rerun()
        if cols[1].button("❌", key=f"close_{chat_id}"):
            if st.session_state.current_chat == chat_id:
                st.session_state.current_chat = None
            st.rerun()
        if cols[2].button("🗑️", key=f"del_{chat_id}"):
            del st.session_state.chats[chat_id]
            if st.session_state.current_chat == chat_id:
                st.session_state.current_chat = None
            st.rerun()

# ---------------- MAIN APP ----------------
st.image(LOGO_PATH, width=80)
st.title("SmartDocs GPT: Un generador y validador documental")
st.markdown("""
### ℹ️ Instrucciones de uso
1. Escribe en el chat qué protocolo, pliego o procedimiento quieres generar.  
2. SmartDocs GPT lo generará siguiendo normativa SAS, BOE y UE.  
3. Podrás descargarlo en **PDF** y **Word**.  

👨‍🏫 **Formación IAedulab – Juan Antonio Ramírez Ruiz**
""")

if st.session_state.current_chat:
    chat = st.session_state.chats[st.session_state.current_chat]
    st.subheader(chat["title"])

    for msg in chat["messages"]:
        if msg["role"] == "user":
            with st.chat_message("user"):
                st.markdown(msg["content"])
        else:
            with st.chat_message("assistant"):
                st.markdown(msg["content"])

    if prompt := st.chat_input("Escribe tu consulta..."):
        chat["messages"].append({"role": "user", "content": prompt})

        with st.chat_message("user"):
            st.markdown(prompt)

        response = client.chat.completions.create(
            model=MODEL_NAME,
            messages=[{"role": "system", "content": PROMPT_MAESTRO}] + chat["messages"]
        )
        output = response.choices[0].message.content

        chat["messages"].append({"role": "assistant", "content": output})

        with st.chat_message("assistant"):
            st.markdown(output)

        chat["title"] = extraer_titulo(output)
        st.rerun()

    if chat["messages"]:
        last_output = chat["messages"][-1]["content"]
        pdf_file = generar_pdf(last_output)
        word_file = generar_word(last_output)

        st.download_button("⬇️ Descargar PDF", data=open(pdf_file, "rb"), file_name=pdf_file, mime="application/pdf")
        st.download_button("⬇️ Descargar Word", data=open(word_file, "rb"), file_name=word_file, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
else:
    st.info("👈 Selecciona un chat existente o crea uno nuevo con el botón en la barra lateral.")
