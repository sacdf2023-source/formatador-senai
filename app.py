import streamlit as st
import json
import os
import io
import copy
import tempfile
import sys
from groq import Groq
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_BREAK
from pypdf import PdfReader

# Detecta se está no Windows (Local) ou Linux (Nuvem)
IS_WINDOWS = sys.platform.startswith('win')
if IS_WINDOWS:
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        IS_WINDOWS = False

# ---------------------------------------------------------
# 🔑 CHAVE DA API GROQ (COLE SUA CHAVE AQUI)
# ---------------------------------------------------------
CHAVE_LOCAL = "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"

try:
    GROQ_API_KEY = st.secrets["GROQ_API_KEY"]
except Exception:
    GROQ_API_KEY = CHAVE_LOCAL

NOME_TEMPLATE = "template_senai.docx"

# ---------------------------------------------------------
# 1. CONFIGURAÇÃO DA PÁGINA E ESTILOS
# ---------------------------------------------------------
st.set_page_config(
    page_title="Formatador Inteligente SENAI",
    page_icon="📚",
    layout="centered"
)

st.markdown("""
<style>
    div.stButton > button:first-child {
        background-color: #D9531E !important;
        color: white !important;
        font-weight: bold !important;
        font-size: 16px !important;
        border-radius: 8px !important;
        padding: 12px 24px !important;
        border: none !important;
    }
    div.stDownloadButton > button {
        background-color: #0D9488 !important;
        color: white !important;
        font-weight: bold !important;
        font-size: 16px !important;
        border-radius: 8px !important;
        padding: 14px 28px !important;
        border: none !important;
        width: 100% !important;
    }
    [data-testid="stMetric"] {
        background-color: #1E222A !important;
        border: 1px solid #2D3748 !important;
        border-radius: 10px !important;
        padding: 15px !important;
        text-align: center !important;
    }
    [data-testid="stMetricValue"] {
        color: #D9531E !important;
        font-size: 32px !important;
        font-weight: bold !important;
    }
    .sidebar-card {
        background-color: #1A202C;
        border-left: 4px solid #D9531E;
        padding: 12px 16px;
        border-radius: 6px;
        margin-bottom: 20px;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 2. BARRA LATERAL (SIDEBAR)
# ---------------------------------------------------------
with st.sidebar:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=180)
    else:
        st.image("https://upload.wikimedia.org/wikipedia/commons/8/8c/SENAI_Logo.png", width=180)
        
    st.markdown("## Formatador SENAI")
    st.markdown("""
    <div class="sidebar-card">
        <span style="font-size: 12px; color: #A0AEC0; text-transform: uppercase; font-weight: bold;">Desenvolvido por</span><br/>
        <strong style="font-size: 16px; color: #FFFFFF;">Santiago Campos</strong><br/>
        <span style="font-size: 13px; color: #D9531E; font-weight: bold;">Versão 1.2 - Pronto</span>
    </div>
    """, unsafe_allow_html=True)
    st.divider()
    st.subheader("📌 Descrição do App")
    st.markdown("Crie apostilas formatadas no padrão do SENAI automaticamente a partir de texto ou arquivo.")

# ---------------------------------------------------------
# 3. INTERFACE PRINCIPAL
# ---------------------------------------------------------
st.title("📚 Formatador Inteligente de Apostilas")
st.write("Insira o rascunho por texto ou arquivo para gerar a apostila formatada.")

if not os.path.exists(NOME_TEMPLATE):
    st.warning(f"⚠️ Atenção: O arquivo '{NOME_TEMPLATE}' não foi encontrado na pasta do projeto.")

aba_texto, aba_upload = st.tabs(["📝 Digitar / Colar Texto", "📁 Enviar Arquivo (PDF, Word, TXT)"])
texto_rascunho = ""

with aba_texto:
    texto_digitado = st.text_area("📝 Cole o seu rascunho aqui:", height=200)
    if texto_digitado:
        texto_rascunho = texto_digitado

with aba_upload:
    arquivo_enviado = st.file_uploader("Arraste seu arquivo aqui:", type=["pdf", "docx", "txt"])
    if arquivo_enviado is not None:
        try:
            extensao = arquivo_enviado.name.split(".")[-1].lower()
            if extensao == "txt":
                texto_rascunho = arquivo_enviado.read().decode("utf-8")
            elif extensao == "docx":
                doc_temp = Document(arquivo_enviado)
                texto_rascunho = "\n".join([p.text for p in doc_temp.paragraphs if p.text.strip()])
            elif extensao == "pdf":
                reader = PdfReader(arquivo_enviado)
                texto_rascunho = "\n".join([p.extract_text() for p in reader.pages if p.extract_text()])
            st.success(f"✅ Arquivo '{arquivo_enviado.name}' lido com sucesso!")
        except Exception as e:
            st.error(f"Erro ao ler o arquivo: {e}")

st.divider()
formato_saida = st.radio(
    "🎯 Escolha o formato para download do documento final:",
    ["Word (.docx)", "PDF (.pdf)"],
    horizontal=True
)

# ---------------------------------------------------------
# 4. LÓGICA DE MONTAGEM DO DOCUMENTO
# ---------------------------------------------------------
def clonar_box_interno(doc, p_ponto_insercao, palavra_chave_box, texto_conteudo):
    elemento_modelo = None
    for p in doc.paragraphs:
        txt = p.text.upper()
        if palavra_chave_box.upper() in txt and ("LOREM" in txt or "ETIAM" in txt or "LUCTUS" in txt):
            elemento_modelo = p._element
            break
    if not elemento_modelo:
        for tbl in doc.tables:
            txt = tbl.text.upper()
            if palavra_chave_box.upper() in txt and ("LOREM" in txt or "ETIAM" in txt or "LUCTUS" in txt):
                elemento_modelo = tbl._element
                break

    if elemento_modelo:
        novo_elem = copy.deepcopy(elemento_modelo)
        for node in novo_elem.xpath('.//w:t'):
            txt_no = node.text if node.text else ""
            if any(lorem in txt_no.lower() for lorem in ["lorem", "etiam", "luctus", "dignissim", "adipiscing", "convallis"]):
                node.text = texto_conteudo
            elif len(txt_no) > 25 and not (palavra_chave_box.upper() in txt_no.upper()):
                node.text = texto_conteudo
        p_ponto_insercao._element.addprevious(novo_elem)
        p_ponto_insercao.insert_paragraph_before()
    else:
        p = p_ponto_insercao.insert_paragraph_before()
        p.add_run(f"📌 [{palavra_chave_box.upper()}]: ").bold = True
        p.add_run(texto_conteudo)

if st.button("✨ Formatar Documento Agora", type="primary", use_container_width=True):
    if not texto_rascunho.strip():
        st.error("Por favor, cole um texto ou envie um arquivo antes de continuar!")
    elif GROQ_API_KEY == "COLE_SUA_CHAVE_GROQ_AQUI" or not GROQ_API_KEY:
        st.error("⚠️ Insira sua chave da Groq na linha 23 do arquivo app.py!")
    else:
        with st.spinner("🤖 A IA está organizando a apostila..."):
            try:
                client = Groq(api_key=GROQ_API_KEY)
                
                prompt = f"""
                Você é o motor do Formatador Inteligente de Documentos do SENAI.
                Analise o texto e classifique cada trecho utilizando APENAS as categorias:
                - Titulo_Capitulo
                - Titulo_Subcapitulo
                - Titulo_Topico
                - Corpo_Texto
                - Box_Atencao
                - Box_Curiosidade
                - Box_Dica
                - Box_Exemplo
                - Box_SaibaMais
                - Box_VoceSabia
                - Box_Cases
                - Box_Citacao
                - Recapitulando

                Retorne APENAS um JSON no formato:
                {{"elementos": [{{"categoria": "...", "texto": "..."}}]}}

                Texto:
                {texto_rascunho}
                """

                response = client.chat.completions.create(
                    messages=[{"role": "user", "content": prompt}],
                    model="llama-3.3-70b-versatile",
                    response_format={"type": "json_object"}
                )

                dados = json.loads(response.choices[0].message.content)
                elementos = dados.get("elementos", [])

                num_cap = sum(1 for x in elementos if x['categoria'] == 'Titulo_Capitulo')
                num_sub = sum(1 for x in elementos if x['categoria'] == 'Titulo_Subcapitulo')
                num_boxes = sum(1 for x in elementos if x['categoria'].startswith('Box_'))
                num_rec = sum(1 for x in elementos if x['categoria'] == 'Recapitulando')

                doc = Document(NOME_TEMPLATE) if os.path.exists(NOME_TEMPLATE) else Document()
                p_contracapa = doc.paragraphs[-1] if len(doc.paragraphs) > 0 else None
                p_ponto_insercao = p_contracapa.insert_paragraph_before() if p_contracapa else doc.add_paragraph()

                def inserir_elemento(texto="", estilo=None):
                    p = p_ponto_insercao.insert_paragraph_before(texto)
                    if estilo:
                        try:
                            p.style = estilo
                        except Exception:
                            pass
                    return p

                MAPA_BOXES = {
                    "Box_Atencao": "ATENÇÃO!", "Box_Curiosidade": "CURIOSIDADE", "Box_Dica": "DICA",
                    "Box_Exemplo": "EXEMPLO", "Box_SaibaMais": "SAIBA MAIS", "Box_VoceSabia": "VOCÊ SABIA?",
                    "Box_Cases": "CASES", "Box_Citacao": "CITAÇÃO"
                }

                for item in elementos:
                    cat, txt = item['categoria'], item['texto']
                    if cat == "Titulo_Capitulo":
                        inserir_elemento(txt, estilo='Heading 1')
                    elif cat == "Titulo_Subcapitulo":
                        inserir_elemento(txt, estilo='Heading 2')
                    elif cat == "Titulo_Topico":
                        inserir_elemento(txt, estilo='Heading 3')
                    elif cat in MAPA_BOXES:
                        clonar_box_interno(doc, p_ponto_insercao, MAPA_BOXES[cat], txt)
                    elif cat == "Recapitulando":
                        p = inserir_elemento()
                        p.add_run(f"🔄 RECAPITULANDO: {txt}").bold = True
                    else:
                        inserir_elemento(txt)

                # Limpeza de placeholders
                for p in list(doc.paragraphs):
                    if any(lorem in p.text.lower() for lorem in ["lorem ipsum", "etiam luctus", "dignissim massa"]):
                        p._element.getparent().remove(p._element)

                for tbl in list(doc.tables):
                    if any(lorem in tbl.text.lower() for lorem in ["lorem ipsum", "etiam luctus", "dignissim massa"]):
                        tbl._element.getparent().remove(tbl._element)

                p_ponto_insercao.add_run().add_break(WD_BREAK.PAGE)

                # Exportação
                if formato_saida == "Word (.docx)" or not IS_WINDOWS:
                    buffer = io.BytesIO()
                    doc.save(buffer)
                    bytes_download = buffer.getvalue()
                    nome_arquivo = "Apostila_Formatada_SENAI.docx"
                    mime_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    if formato_saida == "PDF (.pdf)" and not IS_WINDOWS:
                        st.info("💡 Na nuvem, o documento é baixado em Word (.docx). Para PDF, abra o arquivo e clique em 'Salvar como PDF'.")
                else:
                    pythoncom.CoInitialize()
                    word_app = None
                    try:
                        with tempfile.TemporaryDirectory() as temp_dir:
                            p_docx = os.path.abspath(os.path.join(temp_dir, "temp.docx"))
                            p_pdf = os.path.abspath(os.path.join(temp_dir, "temp.pdf"))
                            doc.save(p_docx)
                            word_app = win32com.client.DispatchEx("Word.Application")
                            word_app.Visible = False
                            word_app.DisplayAlerts = 0
                            doc_w = word_app.Documents.Open(p_docx)
                            doc_w.SaveAs2(p_pdf, FileFormat=17)
                            doc_w.Close()
                            word_app.Quit()
                            word_app = None
                            with open(p_pdf, "rb") as f:
                                bytes_download = f.read()
                    finally:
                        if word_app:
                            try:
                                word_app.Quit()
                            except:
                                pass
                        pythoncom.CoUninitialize()
                    nome_arquivo = "Apostila_Formatada_SENAI.pdf"
                    mime_type = "application/pdf"

                st.session_state['doc_pronto'] = {
                    'bytes': bytes_download,
                    'nome': nome_arquivo,
                    'mime': mime_type,
                    'metricas': (num_cap, num_sub, num_boxes, num_rec)
                }

            except Exception as e:
                st.error(f"Erro ao processar: {e}")

# ---------------------------------------------------------
# 5. BOTÃO DE DOWNLOAD
# ---------------------------------------------------------
if 'doc_pronto' in st.session_state:
    d = st.session_state['doc_pronto']
    st.markdown("### 📊 Estrutura Identificada")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Capítulos", d['metricas'][0])
    col2.metric("Subcapítulos", d['metricas'][1])
    col3.metric("Boxes", d['metricas'][2])
    col4.metric("Resumos", d['metricas'][3])
    st.divider()
    st.success("🎉 Apostila gerada com sucesso!")
    st.download_button(
        label=f"📥 Baixar {d['nome']}",
        data=d['bytes'],
        file_name=d['nome'],
        mime=d['mime'],
        use_container_width=True
    )
