# dashboard.py
# Dashboard do Sistema de Controle de Condicionantes
# Versao 4.0 - Com banco de dados Supabase (COMPLETO)

import os
import re
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, timedelta
from PyPDF2 import PdfReader
from docx import Document
import streamlit as st
import plotly.graph_objects as go
import pandas as pd
from supabase import create_client, Client


# ============================================
# CONFIGURACAO DO SUPABASE
# ============================================
@st.cache_resource
def get_supabase_client():
    url = st.secrets["supabase"]["url"]
    key = st.secrets["supabase"]["key"]
    return create_client(url, key)


def get_supabase():
    return get_supabase_client()


# ============================================
# ESTILOS CSS PERSONALIZADOS
# ============================================
def aplicar_estilos():
    st.markdown("""
    <style>
    /* ========== RESET GERAL ========== */
    .stApp {
        background-color: #f5f7fa;
    }
    
    /* ========== TEXTOS GERAIS - ESCUROS ========== */
    .stApp p, 
    .stApp span, 
    .stApp label,
    .stApp li,
    .stMarkdown,
    .stMarkdown p,
    .stMarkdown span {
        color: #333333 !important;
    }
    
    /* ========== TITULOS ========== */
    h1, h2, h3, h4, h5, h6,
    .stApp h1, .stApp h2, .stApp h3 {
        color: #1f4e79 !important;
    }
    
    /* ========== BOTOES - FUNDO ESCURO, TEXTO BRANCO ========== */
    .stButton > button {
        background-color: #1f4e79 !important;
        color: white !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: bold !important;
        padding: 8px 16px !important;
    }
    
    .stButton > button:hover {
        background-color: #2e75b6 !important;
        color: white !important;
    }
    
    .stButton > button p,
    .stButton > button span {
        color: white !important;
    }
    
    /* Botao primario */
    .stButton > button[kind="primary"],
    .stButton > button[data-testid="baseButton-primary"] {
        background-color: #28a745 !important;
        color: white !important;
    }
    
    .stButton > button[kind="primary"]:hover,
    .stButton > button[data-testid="baseButton-primary"]:hover {
        background-color: #218838 !important;
        color: white !important;
    }
    
    /* Botao secundario */
    .stButton > button[kind="secondary"],
    .stButton > button[data-testid="baseButton-secondary"] {
        background-color: #dc3545 !important;
        color: white !important;
    }
    
    .stButton > button[kind="secondary"]:hover,
    .stButton > button[data-testid="baseButton-secondary"]:hover {
        background-color: #c82333 !important;
        color: white !important;
    }
    
    /* ========== SIDEBAR - FUNDO ESCURO, TEXTO BRANCO ========== */
    section[data-testid="stSidebar"] {
        background-color: #1f4e79 !important;
    }
    
    section[data-testid="stSidebar"] * {
        color: white !important;
    }
    
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: white !important;
    }
    
    section[data-testid="stSidebar"] .stRadio > div > label {
        color: white !important;
        background-color: rgba(255,255,255,0.1) !important;
        padding: 10px 15px !important;
        border-radius: 8px !important;
        margin: 5px 0 !important;
    }
    
    section[data-testid="stSidebar"] .stRadio > div > label:hover {
        background-color: rgba(255,255,255,0.25) !important;
    }
    
    /* ========== INPUTS - FUNDO BRANCO, TEXTO PRETO ========== */
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea {
        color: #333333 !important;
        background-color: white !important;
        border: 1px solid #cccccc !important;
    }
    
    .stTextInput > label,
    .stTextArea > label {
        color: #333333 !important;
    }
    
    /* ========== SELECTBOX - FUNDO BRANCO, TEXTO PRETO ========== */
    .stSelectbox > div > div,
    .stSelectbox > div > div > div {
        color: #333333 !important;
        background-color: white !important;
    }
    
    .stSelectbox > label {
        color: #333333 !important;
    }
    
    .stSelectbox [data-baseweb="select"] {
        background-color: white !important;
    }
    
    .stSelectbox [data-baseweb="select"] * {
        color: #333333 !important;
    }
    
    /* ========== DATE INPUT ========== */
    .stDateInput > label {
        color: #333333 !important;
    }
    
    .stDateInput > div > div > input {
        color: #333333 !important;
        background-color: white !important;
    }
    
    /* ========== NUMBER INPUT ========== */
    .stNumberInput > label {
        color: #333333 !important;
    }
    
    .stNumberInput > div > div > input {
        color: #333333 !important;
        background-color: white !important;
    }
    
    /* ========== CHECKBOX - TEXTO PRETO ========== */
    .stCheckbox > label {
        color: #333333 !important;
    }
    
    .stCheckbox > label > span {
        color: #333333 !important;
    }
    
    /* ========== FILE UPLOADER ========== */
    .stFileUploader > label {
        color: #333333 !important;
    }
    
    .stFileUploader > div {
        color: #333333 !important;
    }
    
    /* ========== EXPANDER - FUNDO CLARO, TEXTO ESCURO ========== */
    .streamlit-expanderHeader {
        background-color: #e8f4f8 !important;
        border-radius: 8px !important;
    }
    
    .streamlit-expanderHeader p,
    .streamlit-expanderHeader span,
    .streamlit-expanderHeader svg {
        color: #1a1a2e !important;
    }
    
    .streamlit-expanderContent {
        background-color: #ffffff !important;
        border: 1px solid #e0e0e0 !important;
    }
    
    .streamlit-expanderContent p,
    .streamlit-expanderContent span,
    .streamlit-expanderContent label {
        color: #333333 !important;
    }
    
    /* ========== TABS ========== */
    .stTabs [data-baseweb="tab-list"] {
        background-color: #f0f2f6 !important;
    }
    
    .stTabs [data-baseweb="tab"] {
        color: #333333 !important;
        background-color: #e0e0e0 !important;
    }
    
    .stTabs [aria-selected="true"] {
        color: white !important;
        background-color: #1f4e79 !important;
    }
    
    /* ========== METRICAS ========== */
    div[data-testid="metric-container"] {
        background-color: white !important;
        border: 1px solid #e0e0e0 !important;
        padding: 15px !important;
        border-radius: 10px !important;
    }
    
    div[data-testid="metric-container"] label,
    div[data-testid="metric-container"] div[data-testid="stMetricValue"],
    div[data-testid="metric-container"] div[data-testid="stMetricDelta"] {
        color: #333333 !important;
    }
    
    /* ========== DATAFRAME ========== */
    .stDataFrame {
        border-radius: 10px !important;
    }
    
    .stDataFrame * {
        color: #333333 !important;
    }
    
    /* ========== ALERTAS STREAMLIT ========== */
    .stAlert {
        color: #333333 !important;
    }
    
    .stAlert > div {
        color: #333333 !important;
    }
    
    .stAlert p {
        color: #333333 !important;
    }
    
    div[data-testid="stNotificationContentInfo"] p,
    div[data-testid="stNotificationContentSuccess"] p,
    div[data-testid="stNotificationContentWarning"] p,
    div[data-testid="stNotificationContentError"] p {
        color: #333333 !important;
    }
    
    /* ========== SPINNER ========== */
    .stSpinner > div {
        color: #333333 !important;
    }
    
    /* ========== NOTIFICACOES CUSTOMIZADAS ========== */
    .notificacao-urgente {
        background-color: #dc3545 !important;
        padding: 15px !important;
        border-radius: 10px !important;
        margin: 10px 0 !important;
    }
    
    .notificacao-urgente,
    .notificacao-urgente p,
    .notificacao-urgente span,
    .notificacao-urgente strong,
    .notificacao-urgente small {
        color: white !important;
    }
    
    .notificacao-alerta {
        background-color: #fd7e14 !important;
        padding: 15px !important;
        border-radius: 10px !important;
        margin: 10px 0 !important;
    }
    
    .notificacao-alerta,
    .notificacao-alerta p,
    .notificacao-alerta span,
    .notificacao-alerta strong,
    .notificacao-alerta small {
        color: white !important;
    }
    
    .notificacao-aviso {
        background-color: #ffc107 !important;
        padding: 15px !important;
        border-radius: 10px !important;
        margin: 10px 0 !important;
    }
    
    .notificacao-aviso,
    .notificacao-aviso p,
    .notificacao-aviso span,
    .notificacao-aviso strong,
    .notificacao-aviso small {
        color: #333333 !important;
    }
    
    .notificacao-info {
        background-color: #17a2b8 !important;
        padding: 15px !important;
        border-radius: 10px !important;
        margin: 10px 0 !important;
    }
    
    .notificacao-info,
    .notificacao-info p,
    .notificacao-info span,
    .notificacao-info strong,
    .notificacao-info small {
        color: white !important;
    }
    
    </style>
    """, unsafe_allow_html=True)


# ============================================
# FUNCOES DE LEITURA (ETAPA 1)
# ============================================
def ler_pdf(caminho_arquivo):
    try:
        reader = PdfReader(caminho_arquivo)
        texto_completo = ""
        for pagina in reader.pages:
            texto = pagina.extract_text()
            if texto:
                texto_completo += texto + "\n"
        return texto_completo.strip()
    except Exception as e:
        return f"Erro ao ler PDF: {str(e)}"


def ler_docx(caminho_arquivo):
    try:
        doc = Document(caminho_arquivo)
        texto_completo = ""
        for paragrafo in doc.paragraphs:
            if paragrafo.text.strip():
                texto_completo += paragrafo.text + "\n"
        for tabela in doc.tables:
            for linha in tabela.rows:
                for celula in linha.cells:
                    if celula.text.strip():
                        texto_completo += celula.text + " "
                texto_completo += "\n"
        return texto_completo.strip()
    except Exception as e:
        return f"Erro ao ler DOCX: {str(e)}"


def ler_arquivo_upload(arquivo_upload):
    try:
        nome = arquivo_upload.name
        extensao = os.path.splitext(nome)[1].lower()
        temp_path = f"temp_{nome}"
        with open(temp_path, "wb") as f:
            f.write(arquivo_upload.getbuffer())
        
        if extensao == ".pdf":
            conteudo = ler_pdf(temp_path)
        elif extensao in [".docx", ".doc"]:
            conteudo = ler_docx(temp_path)
        else:
            conteudo = None
        
        if os.path.exists(temp_path):
            os.remove(temp_path)
        
        return {
            "nome_arquivo": nome,
            "tipo": extensao.upper().replace(".", ""),
            "conteudo": conteudo,
            "sucesso": conteudo is not None and not str(conteudo).startswith("Erro")
        }
    except Exception as e:
        return {
            "nome_arquivo": arquivo_upload.name,
            "tipo": None,
            "conteudo": None,
            "sucesso": False,
            "erro": str(e)
        }


# ============================================
# FUNCOES DE EXTRACAO (ETAPA 2)
# ============================================
def extrair_empreendimento(texto):
    padroes = [
        r'[Ee]mpreendimento\s*:\s*([^\n]+)',
        r'[Rr]az[aã]o\s+[Ss]ocial\s*:\s*([^\n]+)',
        r'[Ee]mpreendedor\s*:\s*([^\n]+)',
        r'[Nn]ome\s+do\s+[Ee]mpreendimento\s*:\s*([^\n]+)',
        r'[Ii]nteressado\s*:\s*([^\n]+)',
        r'[Rr]equerente\s*:\s*([^\n]+)',
        r'[Ee]mpresa\s*:\s*([^\n]+)',
        r'[Dd]enomina[cç][aã]o\s*:\s*([^\n]+)',
    ]
    
    for padrao in padroes:
        match = re.search(padrao, texto)
        if match:
            nome = match.group(1).strip()
            nome = re.sub(r'[;\.,\s]+$', '', nome)
            if len(nome) > 3:
                return nome
    return None


def extrair_condicionantes(texto):
    padrao_numerico = r'(\d+)\s*\.\s*[-–]?\s*([^\n]+(?:\n(?!\d+\s*\.)(?![A-Z]{2,})[^\n]+)*)'
    padrao_romano = r'([IVXLC]+)\s*\.\s*[-–]?\s*([^\n]+(?:\n(?![IVXLC]+\s*\.)[^\n]+)*)'
    padrao_condicionante = r'[Cc]ondicionante\s*(\d+|[IVXLC]+)\s*[:\-–]\s*([^\n]+(?:\n(?![Cc]ondicionante)[^\n]+)*)'
    
    matches_encontrados = []
    
    for match in re.finditer(padrao_condicionante, texto):
        numero = match.group(1).strip()
        descricao = match.group(2).strip()
        descricao = re.sub(r'\s+', ' ', descricao)
        if len(descricao) > 10:
            matches_encontrados.append({"numero": numero, "descricao": descricao[:500], "tipo": "condicionante"})
    
    if not matches_encontrados:
        for match in re.finditer(padrao_numerico, texto):
            numero = match.group(1).strip()
            descricao = match.group(2).strip()
            descricao = re.sub(r'\s+', ' ', descricao)
            try:
                if len(descricao) > 10 and int(numero) <= 100:
                    matches_encontrados.append({"numero": numero, "descricao": descricao[:500], "tipo": "numerico"})
            except:
                pass
    
    if not matches_encontrados:
        for match in re.finditer(padrao_romano, texto):
            numero = match.group(1).strip()
            descricao = match.group(2).strip()
            descricao = re.sub(r'\s+', ' ', descricao)
            if len(descricao) > 10:
                matches_encontrados.append({"numero": numero, "descricao": descricao[:500], "tipo": "romano"})
    
    return matches_encontrados


def processar_documento_upload(arquivo_upload):
    resultado_leitura = ler_arquivo_upload(arquivo_upload)
    
    if not resultado_leitura["sucesso"]:
        return {"arquivo": resultado_leitura, "empreendimento": None, "condicionantes": [], "sucesso": False}
    
    texto = resultado_leitura["conteudo"]
    empreendimento = extrair_empreendimento(texto)
    condicionantes = extrair_condicionantes(texto)
    
    return {
        "arquivo": resultado_leitura,
        "empreendimento": empreendimento,
        "condicionantes": condicionantes,
        "total_condicionantes": len(condicionantes),
        "sucesso": True
    }


# ============================================
# FUNCOES DE BANCO DE DADOS - SUPABASE
# ============================================
def gerar_id():
    return datetime.now().strftime("%Y%m%d%H%M%S%f")


def carregar_empreendimentos():
    """Carrega todos os empreendimentos do banco."""
    try:
        supabase = get_supabase()
        response = supabase.table("empreendimentos").select("*").execute()
        return response.data if response.data else []
    except Exception as e:
        st.error(f"Erro ao carregar empreendimentos: {e}")
        return []


def carregar_condicionantes(empreendimento_id=None):
    """Carrega condicionantes, opcionalmente filtradas por empreendimento."""
    try:
        supabase = get_supabase()
        if empreendimento_id:
            response = supabase.table("condicionantes").select("*").eq("empreendimento_id", empreendimento_id).execute()
        else:
            response = supabase.table("condicionantes").select("*").execute()
        return response.data if response.data else []
    except Exception as e:
        st.error(f"Erro ao carregar condicionantes: {e}")
        return []


def adicionar_empreendimento(nome, arquivo_origem):
    """Adiciona um novo empreendimento."""
    try:
        supabase = get_supabase()
        emp_id = gerar_id()
        data = {
            "id": emp_id,
            "nome": nome,
            "arquivo_origem": arquivo_origem,
            "data_cadastro": datetime.now().strftime("%d/%m/%Y %H:%M")
        }
        supabase.table("empreendimentos").insert(data).execute()
        return emp_id
    except Exception as e:
        st.error(f"Erro ao adicionar empreendimento: {e}")
        return None


def atualizar_empreendimento(emp_id, dados):
    """Atualiza um empreendimento existente."""
    try:
        supabase = get_supabase()
        supabase.table("empreendimentos").update(dados).eq("id", emp_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao atualizar empreendimento: {e}")
        return False


def deletar_empreendimento(emp_id):
    """Deleta um empreendimento e suas condicionantes."""
    try:
        supabase = get_supabase()
        # Primeiro deleta as condicionantes
        supabase.table("condicionantes").delete().eq("empreendimento_id", emp_id).execute()
        # Depois deleta o empreendimento
        supabase.table("empreendimentos").delete().eq("id", emp_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao deletar empreendimento: {e}")
        return False


def adicionar_condicionante(empreendimento_id, numero, descricao, data_vencimento=None):
    """Adiciona uma nova condicionante."""
    try:
        supabase = get_supabase()
        cond_id = gerar_id()
        data = {
            "id": cond_id,
            "empreendimento_id": empreendimento_id,
            "numero": numero,
            "descricao": descricao,
            "data_vencimento": data_vencimento,
            "status": "pendente",
            "data_cadastro": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "data_conclusao": None
        }
        supabase.table("condicionantes").insert(data).execute()
        return cond_id
    except Exception as e:
        st.error(f"Erro ao adicionar condicionante: {e}")
        return None


def atualizar_condicionante(cond_id, dados):
    """Atualiza uma condicionante existente."""
    try:
        supabase = get_supabase()
        supabase.table("condicionantes").update(dados).eq("id", cond_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao atualizar condicionante: {e}")
        return False


def deletar_condicionante(cond_id):
    """Deleta uma condicionante."""
    try:
        supabase = get_supabase()
        supabase.table("condicionantes").delete().eq("id", cond_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao deletar condicionante: {e}")
        return False


def marcar_condicionante_completa(cond_id):
    """Marca uma condicionante como completada."""
    try:
        supabase = get_supabase()
        supabase.table("condicionantes").update({
            "status": "completada",
            "data_conclusao": datetime.now().strftime("%d/%m/%Y %H:%M")
        }).eq("id", cond_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao marcar condicionante: {e}")
        return False


def desmarcar_condicionante_completa(cond_id):
    """Desmarca uma condicionante como completada."""
    try:
        supabase = get_supabase()
        supabase.table("condicionantes").update({
            "status": "pendente",
            "data_conclusao": None
        }).eq("id", cond_id).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao desmarcar condicionante: {e}")
        return False


def obter_todas_condicionantes():
    """Retorna todas as condicionantes com informacoes do empreendimento."""
    empreendimentos = carregar_empreendimentos()
    condicionantes = carregar_condicionantes()
    hoje = datetime.now()
    
    # Criar dicionario de empreendimentos
    emp_dict = {e["id"]: e["nome"] for e in empreendimentos}
    
    todas_condicionantes = []
    
    for cond in condicionantes:
        dias_restantes = None
        if cond.get("data_vencimento"):
            try:
                data_venc = datetime.strptime(cond["data_vencimento"], "%d/%m/%Y")
                dias_restantes = (data_venc - hoje).days
            except:
                pass
        
        todas_condicionantes.append({
            "empreendimento": emp_dict.get(cond["empreendimento_id"], "Desconhecido"),
            "emp_id": cond["empreendimento_id"],
            "cond_id": cond["id"],
            "numero": cond["numero"],
            "descricao": cond["descricao"],
            "data_vencimento": cond.get("data_vencimento", ""),
            "dias_restantes": dias_restantes,
            "status": cond.get("status", "pendente"),
            "data_conclusao": cond.get("data_conclusao", None),
            "data_cadastro": cond.get("data_cadastro", "")
        })
    
    return todas_condicionantes


def obter_condicionantes_completadas_recentes(dias=3):
    """Retorna condicionantes completadas nos ultimos X dias."""
    condicionantes = obter_todas_condicionantes()
    completadas_recentes = []
    
    data_limite = datetime.now() - timedelta(days=dias)
    
    for cond in condicionantes:
        if cond["status"] == "completada" and cond["data_conclusao"]:
            try:
                data_conclusao = datetime.strptime(cond["data_conclusao"], "%d/%m/%Y %H:%M")
                if data_conclusao >= data_limite:
                    completadas_recentes.append(cond)
            except:
                pass
    
    completadas_recentes.sort(key=lambda x: datetime.strptime(x["data_conclusao"], "%d/%m/%Y %H:%M"), reverse=True)
    
    return completadas_recentes


def obter_estatisticas():
    """Calcula estatisticas das condicionantes."""
    condicionantes = obter_todas_condicionantes()
    
    total = len(condicionantes)
    completadas = sum(1 for c in condicionantes if c["status"] == "completada")
    pendentes = total - completadas
    
    vencidas = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and c["dias_restantes"] < 0)
    proximas_7 = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 0 <= c["dias_restantes"] <= 7)
    proximas_15 = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 8 <= c["dias_restantes"] <= 15)
    proximas_30 = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 16 <= c["dias_restantes"] <= 30)
    
    return {
        "total": total,
        "completadas": completadas,
        "pendentes": pendentes,
        "vencidas": vencidas,
        "proximas_7": proximas_7,
        "proximas_15": proximas_15,
        "proximas_30": proximas_30
    }


# ============================================
# FUNCOES DE CONFIGURACAO - SUPABASE
# ============================================
def carregar_config():
    """Carrega configuracoes do banco."""
    try:
        supabase = get_supabase()
        response = supabase.table("configuracoes").select("*").eq("id", 1).execute()
        if response.data:
            return response.data[0]
    except:
        pass
    
    # Retorna config padrao se nao encontrar
    return {
        "id": 1,
        "email_ativo": False,
        "envio_automatico": True,
        "intervalo_dias": 3,
        "email_remetente": "",
        "email_senha": "",
        "email_destinatario": "",
        "smtp_servidor": "smtp.gmail.com",
        "smtp_porta": 587,
        "alerta_vencidas": True,
        "alerta_dias_1": True,
        "alerta_dias_7": True,
        "alerta_dias_15": True,
        "alerta_dias_30": True,
        "ultimo_envio": None,
        "ultimo_envio_automatico": None
    }


def salvar_config(config_update):
    """Salva configuracoes no banco."""
    try:
        supabase = get_supabase()
        supabase.table("configuracoes").update(config_update).eq("id", 1).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao salvar config: {e}")
        return False


def adicionar_historico_notificacao(total_notificacoes, completadas_recentes, tipo, status):
    """Adiciona registro ao historico de notificacoes."""
    try:
        supabase = get_supabase()
        data = {
            "data": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "total_notificacoes": total_notificacoes,
            "completadas_recentes": completadas_recentes,
            "tipo": tipo,
            "status": status
        }
        supabase.table("historico_notificacoes").insert(data).execute()
        return True
    except Exception as e:
        st.error(f"Erro ao adicionar historico: {e}")
        return False


def carregar_historico_notificacoes(limite=10):
    """Carrega historico de notificacoes."""
    try:
        supabase = get_supabase()
        response = supabase.table("historico_notificacoes").select("*").order("id", desc=True).limit(limite).execute()
        return response.data if response.data else []
    except:
        return []


# ============================================
# FUNCOES DE NOTIFICACAO (ETAPA 7)
# ============================================
def obter_condicionantes_para_notificar():
    config = carregar_config()
    condicionantes = obter_todas_condicionantes()
    
    notificacoes = {
        "vencidas": [],
        "dias_1": [],
        "dias_7": [],
        "dias_15": [],
        "dias_30": []
    }
    
    for cond in condicionantes:
        if cond["status"] == "completada":
            continue
            
        dias = cond["dias_restantes"]
        if dias is None:
            continue
        
        if dias < 0 and config.get("alerta_vencidas", True):
            notificacoes["vencidas"].append(cond)
        elif dias == 0 or dias == 1:
            if config.get("alerta_dias_1", True):
                notificacoes["dias_1"].append(cond)
        elif 2 <= dias <= 7:
            if config.get("alerta_dias_7", True):
                notificacoes["dias_7"].append(cond)
        elif 8 <= dias <= 15:
            if config.get("alerta_dias_15", True):
                notificacoes["dias_15"].append(cond)
        elif 16 <= dias <= 30:
            if config.get("alerta_dias_30", True):
                notificacoes["dias_30"].append(cond)
    
    for key in notificacoes:
        notificacoes[key].sort(key=lambda x: x["dias_restantes"])
    
    return notificacoes


def criar_corpo_email_completo(notificacoes, completadas_recentes, intervalo_dias):
    """Cria o corpo do email com relatorio completo."""
    
    data_atual = datetime.now().strftime("%d/%m/%Y as %H:%M")
    stats = obter_estatisticas()
    
    corpo = f"""
    <html>
    <head>
        <style>
            body {{ font-family: Arial, sans-serif; color: #333333; background-color: #f5f5f5; }}
            .container {{ max-width: 800px; margin: 0 auto; background-color: white; }}
            .header {{ background: linear-gradient(135deg, #1f4e79 0%, #2e75b6 100%); color: white; padding: 30px; text-align: center; }}
            .header h1 {{ margin: 0; color: white; }}
            .header p {{ margin: 10px 0 0 0; color: rgba(255,255,255,0.9); }}
            .resumo {{ background-color: #f8f9fa; padding: 20px; display: flex; justify-content: space-around; flex-wrap: wrap; }}
            .resumo-item {{ text-align: center; padding: 10px 20px; }}
            .resumo-numero {{ font-size: 32px; font-weight: bold; color: #1f4e79; }}
            .resumo-label {{ font-size: 12px; color: #666666; }}
            .section {{ margin: 20px; padding: 20px; border-radius: 10px; }}
            .section-title {{ font-size: 18px; font-weight: bold; margin-bottom: 15px; padding-bottom: 10px; border-bottom: 2px solid; }}
            .prioridade-critica {{ background-color: #fff5f5; border-left: 5px solid #dc3545; }}
            .prioridade-critica .section-title {{ color: #dc3545; border-color: #dc3545; }}
            .prioridade-alta {{ background-color: #fff8f0; border-left: 5px solid #fd7e14; }}
            .prioridade-alta .section-title {{ color: #fd7e14; border-color: #fd7e14; }}
            .prioridade-media {{ background-color: #fffef0; border-left: 5px solid #ffc107; }}
            .prioridade-media .section-title {{ color: #856404; border-color: #ffc107; }}
            .prioridade-baixa {{ background-color: #f0f9ff; border-left: 5px solid #17a2b8; }}
            .prioridade-baixa .section-title {{ color: #0c5460; border-color: #17a2b8; }}
            .completadas {{ background-color: #f0fff4; border-left: 5px solid #28a745; }}
            .completadas .section-title {{ color: #28a745; border-color: #28a745; }}
            .item {{ background-color: white; padding: 12px; margin: 8px 0; border-radius: 5px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }}
            .item-header {{ display: flex; justify-content: space-between; align-items: center; }}
            .item-title {{ font-weight: bold; color: #333333; }}
            .item-badge {{ padding: 4px 10px; border-radius: 15px; font-size: 11px; font-weight: bold; }}
            .badge-vencida {{ background-color: #dc3545; color: white; }}
            .badge-urgente {{ background-color: #fd7e14; color: white; }}
            .badge-atencao {{ background-color: #ffc107; color: #333; }}
            .badge-ok {{ background-color: #17a2b8; color: white; }}
            .badge-completa {{ background-color: #28a745; color: white; }}
            .item-desc {{ font-size: 13px; color: #666666; margin-top: 8px; }}
            .item-meta {{ font-size: 11px; color: #999999; margin-top: 5px; }}
            .footer {{ background-color: #1f4e79; color: white; padding: 20px; text-align: center; font-size: 12px; }}
            .footer p {{ color: rgba(255,255,255,0.8); margin: 5px 0; }}
            .no-items {{ color: #999999; font-style: italic; text-align: center; padding: 20px; }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Relatorio de Condicionantes</h1>
                <p>Relatorio gerado em {data_atual}</p>
            </div>
            
            <div class="resumo">
                <div class="resumo-item">
                    <div class="resumo-numero">{stats['total']}</div>
                    <div class="resumo-label">TOTAL</div>
                </div>
                <div class="resumo-item">
                    <div class="resumo-numero" style="color: #28a745;">{stats['completadas']}</div>
                    <div class="resumo-label">COMPLETADAS</div>
                </div>
                <div class="resumo-item">
                    <div class="resumo-numero" style="color: #dc3545;">{stats['vencidas']}</div>
                    <div class="resumo-label">VENCIDAS</div>
                </div>
                <div class="resumo-item">
                    <div class="resumo-numero" style="color: #fd7e14;">{stats['proximas_7']}</div>
                    <div class="resumo-label">PROXIMOS 7D</div>
                </div>
                <div class="resumo-item">
                    <div class="resumo-numero" style="color: #6c757d;">{stats['pendentes']}</div>
                    <div class="resumo-label">PENDENTES</div>
                </div>
            </div>
    """
    
    if notificacoes["vencidas"]:
        corpo += """
            <div class="section prioridade-critica">
                <div class="section-title">🚨 PRIORIDADE CRITICA - VENCIDAS</div>
        """
        for cond in notificacoes["vencidas"]:
            dias_atraso = abs(cond["dias_restantes"])
            corpo += f"""
                <div class="item">
                    <div class="item-header">
                        <span class="item-title">{cond['empreendimento']} - Cond. {cond['numero']}</span>
                        <span class="item-badge badge-vencida">VENCIDA HA {dias_atraso} DIAS</span>
                    </div>
                    <div class="item-desc">{cond['descricao'][:150]}...</div>
                    <div class="item-meta">Vencimento: {cond['data_vencimento']}</div>
                </div>
            """
        corpo += "</div>"
    
    urgentes = notificacoes["dias_1"] + notificacoes["dias_7"]
    if urgentes:
        corpo += """
            <div class="section prioridade-alta">
                <div class="section-title">⚡ PRIORIDADE ALTA - PROXIMOS 7 DIAS</div>
        """
        for cond in urgentes:
            corpo += f"""
                <div class="item">
                    <div class="item-header">
                        <span class="item-title">{cond['empreendimento']} - Cond. {cond['numero']}</span>
                        <span class="item-badge badge-urgente">{cond['dias_restantes']} DIAS</span>
                    </div>
                    <div class="item-desc">{cond['descricao'][:150]}...</div>
                    <div class="item-meta">Vencimento: {cond['data_vencimento']}</div>
                </div>
            """
        corpo += "</div>"
    
    if notificacoes["dias_15"]:
        corpo += """
            <div class="section prioridade-media">
                <div class="section-title">⏰ PRIORIDADE MEDIA - PROXIMOS 15 DIAS</div>
        """
        for cond in notificacoes["dias_15"]:
            corpo += f"""
                <div class="item">
                    <div class="item-header">
                        <span class="item-title">{cond['empreendimento']} - Cond. {cond['numero']}</span>
                        <span class="item-badge badge-atencao">{cond['dias_restantes']} DIAS</span>
                    </div>
                    <div class="item-desc">{cond['descricao'][:150]}...</div>
                    <div class="item-meta">Vencimento: {cond['data_vencimento']}</div>
                </div>
            """
        corpo += "</div>"
    
    if notificacoes["dias_30"]:
        corpo += """
            <div class="section prioridade-baixa">
                <div class="section-title">📅 PRIORIDADE NORMAL - PROXIMOS 30 DIAS</div>
        """
        for cond in notificacoes["dias_30"]:
            corpo += f"""
                <div class="item">
                    <div class="item-header">
                        <span class="item-title">{cond['empreendimento']} - Cond. {cond['numero']}</span>
                        <span class="item-badge badge-ok">{cond['dias_restantes']} DIAS</span>
                    </div>
                    <div class="item-desc">{cond['descricao'][:150]}...</div>
                    <div class="item-meta">Vencimento: {cond['data_vencimento']}</div>
                </div>
            """
        corpo += "</div>"
    
    if completadas_recentes:
        corpo += f"""
            <div class="section completadas">
                <div class="section-title">✅ COMPLETADAS NOS ULTIMOS {intervalo_dias} DIAS</div>
        """
        for cond in completadas_recentes:
            corpo += f"""
                <div class="item">
                    <div class="item-header">
                        <span class="item-title">{cond['empreendimento']} - Cond. {cond['numero']}</span>
                        <span class="item-badge badge-completa">COMPLETA</span>
                    </div>
                    <div class="item-desc">{cond['descricao'][:150]}...</div>
                    <div class="item-meta">Completada em: {cond['data_conclusao']}</div>
                </div>
            """
        corpo += "</div>"
    else:
        corpo += f"""
            <div class="section completadas">
                <div class="section-title">✅ COMPLETADAS NOS ULTIMOS {intervalo_dias} DIAS</div>
                <p class="no-items">Nenhuma condicionante foi completada neste periodo.</p>
            </div>
        """
    
    total_notificacoes = sum(len(v) for v in notificacoes.values())
    if total_notificacoes == 0 and not completadas_recentes:
        corpo += """
            <div class="section" style="background-color: #f0fff4; border-left: 5px solid #28a745;">
                <div class="section-title" style="color: #28a745;">🎉 TUDO EM DIA!</div>
                <p style="text-align: center; padding: 20px;">
                    Parabens! Nao ha condicionantes pendentes nos proximos 30 dias e nenhuma vencida.
                </p>
            </div>
        """
    
    corpo += f"""
            <div class="footer">
                <p><strong>Sistema de Controle de Condicionantes Ambientais</strong></p>
                <p>Para alterar as configuracoes, acesse o sistema.</p>
            </div>
        </div>
    </body>
    </html>
    """
    
    return corpo


def enviar_email_relatorio(config, tipo_envio="manual"):
    """
    Envia email com relatorio completo.
    tipo_envio: "manual", "teste" ou "automatico"
    """
    try:
        intervalo = config.get("intervalo_dias", 3)
        notificacoes = obter_condicionantes_para_notificar()
        completadas = obter_condicionantes_completadas_recentes(intervalo)
        
        total_notificacoes = sum(len(v) for v in notificacoes.values())
        
        msg = MIMEMultipart('alternative')
        
        if tipo_envio == "teste":
            assunto = f"[TESTE] Relatorio de Condicionantes - {datetime.now().strftime('%d/%m/%Y')}"
        elif tipo_envio == "automatico":
            assunto = f"[AUTOMATICO] Relatorio de Condicionantes - {datetime.now().strftime('%d/%m/%Y')}"
        else:
            assunto = f"[CONDICIONANTES] Relatorio - {datetime.now().strftime('%d/%m/%Y')}"
        
        msg['Subject'] = assunto
        msg['From'] = config['email_remetente']
        msg['To'] = config['email_destinatario']
        
        corpo_html = criar_corpo_email_completo(notificacoes, completadas, intervalo)
        msg.attach(MIMEText(corpo_html, 'html'))
        
        with smtplib.SMTP(config['smtp_servidor'], config['smtp_porta']) as server:
            server.starttls()
            server.login(config['email_remetente'], config['email_senha'])
            server.send_message(msg)
        
        # Atualiza configuracao
        update_data = {"ultimo_envio": datetime.now().strftime("%d/%m/%Y %H:%M")}
        
        if tipo_envio == "automatico":
            update_data["ultimo_envio_automatico"] = datetime.now().strftime("%d/%m/%Y %H:%M")
        
        salvar_config(update_data)
        
        # Adiciona ao historico
        adicionar_historico_notificacao(total_notificacoes, len(completadas), tipo_envio, "sucesso")
        
        return True, f"Email enviado com sucesso! {total_notificacoes} pendentes, {len(completadas)} completadas."
    
    except smtplib.SMTPAuthenticationError:
        return False, "Erro de autenticacao. Verifique email e senha."
    except Exception as e:
        return False, f"Erro: {str(e)}"


def verificar_envio_automatico():
    """Verifica se deve enviar email automatico e envia se necessario."""
    config = carregar_config()
    
    if not config.get("email_ativo", False):
        return False, "Email desativado"
    
    if not config.get("envio_automatico", True):
        return False, "Envio automatico desativado"
    
    if not config.get("email_remetente") or not config.get("email_senha") or not config.get("email_destinatario"):
        return False, "Configuracoes de email incompletas"
    
    intervalo = config.get("intervalo_dias", 3)
    ultimo_envio = config.get("ultimo_envio_automatico")
    
    if ultimo_envio:
        try:
            data_ultimo = datetime.strptime(ultimo_envio, "%d/%m/%Y %H:%M")
            proxima_data = data_ultimo + timedelta(days=intervalo)
            
            if datetime.now() < proxima_data:
                dias_restantes = (proxima_data - datetime.now()).days
                horas_restantes = int((proxima_data - datetime.now()).seconds / 3600)
                return False, f"Proximo envio em {dias_restantes}d {horas_restantes}h"
        except:
            pass
    
    return enviar_email_relatorio(config, tipo_envio="automatico")


def mostrar_notificacoes_pagina():
    notificacoes = obter_condicionantes_para_notificar()
    total = sum(len(v) for v in notificacoes.values())
    
    if total == 0:
        return
    
    st.markdown("### Central de Notificacoes")
    
    if notificacoes["vencidas"]:
        for cond in notificacoes["vencidas"]:
            st.markdown(f"""
            <div class="notificacao-urgente">
                <strong>VENCIDA!</strong> {cond['empreendimento']} - Condicionante {cond['numero']}<br>
                <small>Vencida ha {abs(cond['dias_restantes'])} dia(s) - {cond['data_vencimento']}</small>
            </div>
            """, unsafe_allow_html=True)
    
    if notificacoes["dias_1"]:
        for cond in notificacoes["dias_1"]:
            st.markdown(f"""
            <div class="notificacao-urgente">
                <strong>URGENTE!</strong> {cond['empreendimento']} - Condicionante {cond['numero']}<br>
                <small>Vence em {cond['dias_restantes']} dia(s) - {cond['data_vencimento']}</small>
            </div>
            """, unsafe_allow_html=True)
    
    if notificacoes["dias_7"]:
        for cond in notificacoes["dias_7"]:
            st.markdown(f"""
            <div class="notificacao-alerta">
                <strong>ALERTA!</strong> {cond['empreendimento']} - Condicionante {cond['numero']}<br>
                <small>Vence em {cond['dias_restantes']} dia(s) - {cond['data_vencimento']}</small>
            </div>
            """, unsafe_allow_html=True)
    
    if notificacoes["dias_15"]:
        for cond in notificacoes["dias_15"][:3]:
            st.markdown(f"""
            <div class="notificacao-aviso">
                <strong>ATENCAO!</strong> {cond['empreendimento']} - Condicionante {cond['numero']}<br>
                <small>Vence em {cond['dias_restantes']} dia(s) - {cond['data_vencimento']}</small>
            </div>
            """, unsafe_allow_html=True)
        if len(notificacoes["dias_15"]) > 3:
            st.info(f"+ {len(notificacoes['dias_15']) - 3} outras condicionantes vencem em 15 dias")
    
    if notificacoes["dias_30"]:
        st.markdown(f"""
        <div class="notificacao-info">
            <strong>INFORMATIVO:</strong> {len(notificacoes['dias_30'])} condicionante(s) vence(m) nos proximos 30 dias
        </div>
        """, unsafe_allow_html=True)
    
    st.markdown("---")


# ============================================
# COMPONENTES VISUAIS
# ============================================
def criar_card_kpi(titulo, valor, cor, icone):
    st.markdown(f"""
    <div style="
        background: linear-gradient(135deg, {cor} 0%, {cor}dd 100%);
        padding: 20px;
        border-radius: 15px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.2);
        text-align: center;
        margin-bottom: 10px;
    ">
        <div style="font-size: 40px; margin-bottom: 5px;">{icone}</div>
        <div style="font-size: 36px; font-weight: bold; color: white;">{valor}</div>
        <div style="font-size: 14px; color: rgba(255,255,255,0.9);">{titulo}</div>
    </div>
    """, unsafe_allow_html=True)


def criar_grafico_pizza_status(condicionantes):
    if not condicionantes:
        return None
    
    completadas = sum(1 for c in condicionantes if c["status"] == "completada")
    vencidas = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and c["dias_restantes"] < 0)
    urgentes = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 0 <= c["dias_restantes"] <= 7)
    atencao = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 8 <= c["dias_restantes"] <= 15)
    proximas = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and 16 <= c["dias_restantes"] <= 30)
    ok = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None and c["dias_restantes"] > 30)
    sem_data = sum(1 for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is None)
    
    status_count = {
        "Completadas": completadas,
        "Vencidas": vencidas,
        "Urgente (7d)": urgentes,
        "Atencao (15d)": atencao,
        "Proximo (30d)": proximas,
        "OK": ok,
        "Sem data": sem_data
    }
    
    status_count = {k: v for k, v in status_count.items() if v > 0}
    
    if not status_count:
        return None
    
    cores = {
        "Completadas": "#28a745",
        "Vencidas": "#dc3545",
        "Urgente (7d)": "#fd7e14",
        "Atencao (15d)": "#ffc107",
        "Proximo (30d)": "#17a2b8",
        "OK": "#20c997",
        "Sem data": "#6c757d"
    }
    
    fig = go.Figure(data=[go.Pie(
        labels=list(status_count.keys()),
        values=list(status_count.values()),
        hole=0.4,
        marker_colors=[cores.get(k, "#999") for k in status_count.keys()],
        textinfo='label+percent',
        textposition='outside',
        textfont=dict(color='#333333', size=12)
    )])
    
    fig.update_layout(
        title=dict(text="Status das Condicionantes", font=dict(color='#333333', size=16)),
        showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=-0.2, font=dict(color='#333333')),
        height=400,
        margin=dict(t=60, b=60, l=20, r=20),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)'
    )
    
    return fig


def criar_grafico_barras_empreendimentos():
    empreendimentos = carregar_empreendimentos()
    
    if not empreendimentos:
        return None
    
    emp_data = []
    for emp in empreendimentos:
        conds = carregar_condicionantes(emp["id"])
        total = len(conds)
        completadas = sum(1 for c in conds if c.get("status") == "completada")
        pendentes = total - completadas
        emp_data.append({
            "Empreendimento": emp["nome"][:20] + "..." if len(emp["nome"]) > 20 else emp["nome"],
            "Completadas": completadas,
            "Pendentes": pendentes
        })
    
    df = pd.DataFrame(emp_data)
    
    fig = go.Figure()
    fig.add_trace(go.Bar(name='Completadas', x=df['Empreendimento'], y=df['Completadas'], marker_color='#28a745'))
    fig.add_trace(go.Bar(name='Pendentes', x=df['Empreendimento'], y=df['Pendentes'], marker_color='#dc3545'))
    
    fig.update_layout(
        title=dict(text="Condicionantes por Empreendimento", font=dict(color='#333333', size=16)),
        barmode='stack',
        xaxis_tickangle=-45,
        height=400,
        margin=dict(t=60, b=100, l=40, r=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color='#333333')),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        xaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333'))),
        yaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333')))
    )
    
    return fig


def criar_grafico_timeline(condicionantes):
    cond_com_data = [c for c in condicionantes if c["dias_restantes"] is not None and c["status"] != "completada"]
    
    if not cond_com_data:
        return None
    
    cond_com_data.sort(key=lambda x: x["dias_restantes"])
    cond_com_data = cond_com_data[:15]
    
    dados_grafico = []
    for c in cond_com_data:
        cor = "#dc3545" if c["dias_restantes"] < 0 else "#fd7e14" if c["dias_restantes"] <= 7 else "#ffc107" if c["dias_restantes"] <= 15 else "#17a2b8" if c["dias_restantes"] <= 30 else "#28a745"
        dados_grafico.append({
            "Condicionante": f"{c['empreendimento'][:15]} - {c['numero']}",
            "Dias": c["dias_restantes"],
            "Cor": cor
        })
    
    df = pd.DataFrame(dados_grafico)
    
    fig = go.Figure(go.Bar(
        x=df['Dias'],
        y=df['Condicionante'],
        orientation='h',
        marker_color=df['Cor'],
        text=df['Dias'].apply(lambda x: f"{x} dias"),
        textposition='outside',
        textfont=dict(color='#333333')
    ))
    
    fig.update_layout(
        title=dict(text="Timeline de Vencimentos (Pendentes)", font=dict(color='#333333', size=16)),
        xaxis_title="Dias para Vencimento",
        height=500,
        margin=dict(t=60, b=40, l=150, r=40),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        xaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333'))),
        yaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333')))
    )
    
    fig.add_vline(x=0, line_dash="dash", line_color="red", annotation_text="HOJE", annotation_font_color="#333333")
    
    return fig


def criar_grafico_vencimentos_mes(condicionantes):
    cond_pendentes = [c for c in condicionantes if c["status"] != "completada" and c.get("data_vencimento")]
    
    if not cond_pendentes:
        return None
    
    meses = {}
    for c in cond_pendentes:
        try:
            data = datetime.strptime(c["data_vencimento"], "%d/%m/%Y")
            mes_ano = data.strftime("%m/%Y")
            if mes_ano not in meses:
                meses[mes_ano] = 0
            meses[mes_ano] += 1
        except:
            pass
    
    if not meses:
        return None
    
    meses_ordenados = dict(sorted(meses.items(), key=lambda x: datetime.strptime(x[0], "%m/%Y")))
    
    fig = go.Figure(go.Bar(
        x=list(meses_ordenados.keys()),
        y=list(meses_ordenados.values()),
        marker_color='#1f4e79',
        text=list(meses_ordenados.values()),
        textposition='outside',
        textfont=dict(color='#333333')
    ))
    
    fig.update_layout(
        title=dict(text="Vencimentos Pendentes por Mes", font=dict(color='#333333', size=16)),
        xaxis_title="Mes/Ano",
        yaxis_title="Quantidade",
        height=350,
        margin=dict(t=60, b=40, l=40, r=20),
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        xaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333'))),
        yaxis=dict(tickfont=dict(color='#333333'), title=dict(font=dict(color='#333333')))
    )
    
    return fig


# ============================================
# PAGINAS DO DASHBOARD
# ============================================
def pagina_inicio():
    st.title("Dashboard de Controle de Condicionantes")
    
    mostrar_notificacoes_pagina()
    
    empreendimentos = carregar_empreendimentos()
    condicionantes = obter_todas_condicionantes()
    stats = obter_estatisticas()
    
    st.markdown("### Resumo Geral")
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    
    with col1:
        criar_card_kpi("Empreendimentos", len(empreendimentos), "#1f4e79", "🏢")
    with col2:
        criar_card_kpi("Total", stats["total"], "#2e75b6", "📋")
    with col3:
        criar_card_kpi("Completadas", stats["completadas"], "#28a745", "✅")
    with col4:
        criar_card_kpi("Pendentes", stats["pendentes"], "#6c757d", "⏳")
    with col5:
        criar_card_kpi("Vencidas", stats["vencidas"], "#dc3545", "🚨")
    with col6:
        criar_card_kpi("Proximas 7d", stats["proximas_7"], "#fd7e14", "⚡")
    
    st.markdown("---")
    
    st.markdown("### Analise Visual")
    col_graf1, col_graf2 = st.columns(2)
    
    with col_graf1:
        fig_pizza = criar_grafico_pizza_status(condicionantes)
        if fig_pizza:
            st.plotly_chart(fig_pizza, use_container_width=True)
        else:
            st.info("Nenhuma condicionante cadastrada.")
    
    with col_graf2:
        fig_barras = criar_grafico_barras_empreendimentos()
        if fig_barras:
            st.plotly_chart(fig_barras, use_container_width=True)
        else:
            st.info("Nenhum empreendimento cadastrado.")
    
    st.markdown("### Timeline de Vencimentos")
    fig_timeline = criar_grafico_timeline(condicionantes)
    if fig_timeline:
        st.plotly_chart(fig_timeline, use_container_width=True)
    else:
        st.info("Nenhuma condicionante pendente com data.")
    
    col_mes1, col_mes2 = st.columns([2, 1])
    
    with col_mes1:
        fig_meses = criar_grafico_vencimentos_mes(condicionantes)
        if fig_meses:
            st.plotly_chart(fig_meses, use_container_width=True)
    
    with col_mes2:
        st.markdown("### Proximos Vencimentos")
        cond_pendentes = [c for c in condicionantes if c["status"] != "completada" and c["dias_restantes"] is not None]
        cond_pendentes.sort(key=lambda x: x["dias_restantes"])
        
        if cond_pendentes:
            for cond in cond_pendentes[:5]:
                dias = cond["dias_restantes"]
                if dias < 0:
                    cor = "#dc3545"
                    texto = "VENCIDA"
                elif dias <= 7:
                    cor = "#fd7e14"
                    texto = f"{dias}d"
                elif dias <= 15:
                    cor = "#ffc107"
                    texto = f"{dias}d"
                else:
                    cor = "#17a2b8"
                    texto = f"{dias}d"
                
                st.markdown(f"""
                <div style="background-color: white; padding: 8px 12px; margin: 5px 0; border-radius: 5px; border-left: 4px solid {cor};">
                    <span style="color: {cor}; font-weight: bold;">{texto}</span>
                    <span style="color: #333333;"> | {cond['empreendimento'][:20]} - {cond['numero']}</span>
                </div>
                """, unsafe_allow_html=True)
        else:
            st.success("Nenhuma condicionante pendente!")
    
    st.markdown("---")
    
    st.markdown("### Gerenciar Condicionantes")
    
    cond_pendentes_todas = [c for c in condicionantes if c["status"] != "completada"]
    cond_completadas = [c for c in condicionantes if c["status"] == "completada"]
    
    tab1, tab2 = st.tabs([f"Pendentes ({len(cond_pendentes_todas)})", f"Completadas ({len(cond_completadas)})"])
    
    with tab1:
        if cond_pendentes_todas:
            for cond in cond_pendentes_todas:
                dias = cond["dias_restantes"]
                
                if dias is not None and dias < 0:
                    cor_borda = "#dc3545"
                    status_texto = f"VENCIDA ha {abs(dias)} dias"
                elif dias is not None and dias <= 7:
                    cor_borda = "#fd7e14"
                    status_texto = f"Vence em {dias} dias"
                elif dias is not None and dias <= 15:
                    cor_borda = "#ffc107"
                    status_texto = f"Vence em {dias} dias"
                elif dias is not None and dias <= 30:
                    cor_borda = "#17a2b8"
                    status_texto = f"Vence em {dias} dias"
                elif dias is not None:
                    cor_borda = "#28a745"
                    status_texto = f"Vence em {dias} dias"
                else:
                    cor_borda = "#6c757d"
                    status_texto = "Sem data definida"
                
                st.markdown(f"""
                <div style="
                    background-color: white;
                    border-left: 5px solid {cor_borda};
                    border-radius: 8px;
                    padding: 15px;
                    margin: 10px 0;
                    box-shadow: 2px 2px 8px rgba(0,0,0,0.1);
                ">
                    <p style="color: #333333; margin: 0; font-weight: bold;">{cond['empreendimento']} - Condicionante {cond['numero']}</p>
                    <p style="color: #666666; margin: 5px 0; font-size: 14px;">{cond['descricao'][:100]}...</p>
                    <p style="color: {cor_borda}; margin: 0; font-size: 12px; font-weight: bold;">{status_texto} | Vencimento: {cond['data_vencimento'] or 'N/A'}</p>
                </div>
                """, unsafe_allow_html=True)
                
                if st.button(f"✅ Marcar como Completa", key=f"complete_{cond['cond_id']}"):
                    if marcar_condicionante_completa(cond['cond_id']):
                        st.success("Condicionante marcada como completa!")
                        st.rerun()
                
                st.markdown("")
        else:
            st.success("Todas as condicionantes foram completadas!")
    
    with tab2:
        if cond_completadas:
            for cond in cond_completadas:
                st.markdown(f"""
                <div style="
                    background-color: #d4edda;
                    border-left: 5px solid #28a745;
                    border-radius: 8px;
                    padding: 15px;
                    margin: 10px 0;
                    box-shadow: 2px 2px 8px rgba(0,0,0,0.1);
                ">
                    <p style="color: #333333; margin: 0; font-weight: bold;">{cond['empreendimento']} - Condicionante {cond['numero']}</p>
                    <p style="color: #666666; margin: 5px 0; font-size: 14px;">{cond['descricao'][:100]}...</p>
                    <p style="color: #28a745; margin: 0; font-size: 12px; font-weight: bold;">Completada em: {cond['data_conclusao']}</p>
                </div>
                """, unsafe_allow_html=True)
                
                if st.button(f"↩️ Desfazer", key=f"uncomplete_{cond['cond_id']}"):
                    if desmarcar_condicionante_completa(cond['cond_id']):
                        st.warning("Condicionante voltou para pendentes.")
                        st.rerun()
                
                st.markdown("")
        else:
            st.info("Nenhuma condicionante completada ainda.")


def pagina_novo_cadastro():
    st.title("Novo Cadastro de Empreendimento")
    st.markdown("---")
    
    st.markdown("### 1. Upload do Arquivo")
    
    arquivo = st.file_uploader("Selecione um arquivo PDF ou DOCX", type=["pdf", "docx", "doc"])
    
    if arquivo:
        st.success(f"Arquivo carregado: {arquivo.name}")
        
        with st.spinner("Processando documento..."):
            resultado = processar_documento_upload(arquivo)
        
        if resultado["sucesso"]:
            st.success("Documento processado com sucesso!")
            
            st.markdown("---")
            st.markdown("### 2. Dados do Empreendimento")
            
            nome_sugerido = resultado.get("empreendimento", "") or ""
            nome_empreendimento = st.text_input("Nome do Empreendimento", value=nome_sugerido)
            
            st.markdown("---")
            st.markdown("### 3. Condicionantes Encontradas")
            
            # Inicializa session state para condicionantes
            if "condicionantes_temp" not in st.session_state:
                st.session_state.condicionantes_temp = resultado.get("condicionantes", [])
            
            condicionantes = st.session_state.condicionantes_temp
            
            if condicionantes:
                st.info(f"{len(condicionantes)} condicionante(s) encontrada(s)")
                
                for i, cond in enumerate(condicionantes):
                    with st.expander(f"Condicionante {cond['numero']}", expanded=(i < 3)):
                        st.write(f"**Descricao:** {cond['descricao'][:300]}...")
                        data = st.date_input(f"Data de vencimento", value=None, key=f"data_{i}")
                        cond["data_vencimento"] = data.strftime("%d/%m/%Y") if data else None
            else:
                st.warning("Nenhuma condicionante detectada automaticamente.")
            
            st.markdown("---")
            st.markdown("### 4. Adicionar Condicionante Manual")
            
            col1, col2 = st.columns(2)
            with col1:
                numero_manual = st.text_input("Numero da condicionante", key="num_manual")
            with col2:
                data_manual = st.date_input("Data de vencimento", value=None, key="data_manual")
            
            descricao_manual = st.text_area("Descricao", key="desc_manual")
            
            if st.button("Adicionar Condicionante"):
                if numero_manual and descricao_manual:
                    st.session_state.condicionantes_temp.append({
                        "numero": numero_manual,
                        "descricao": descricao_manual,
                        "data_vencimento": data_manual.strftime("%d/%m/%Y") if data_manual else None,
                        "tipo": "manual"
                    })
                    st.success(f"Condicionante {numero_manual} adicionada!")
                    st.rerun()
                else:
                    st.error("Preencha o numero e a descricao.")
            
            st.markdown("---")
            
            if st.button("SALVAR EMPREENDIMENTO", type="primary"):
                if nome_empreendimento:
                    # Adiciona empreendimento
                    emp_id = adicionar_empreendimento(nome_empreendimento, arquivo.name)
                    
                    if emp_id:
                        # Adiciona cada condicionante
                        for cond in condicionantes:
                            adicionar_condicionante(
                                emp_id,
                                cond["numero"],
                                cond["descricao"],
                                cond.get("data_vencimento")
                            )
                        
                        # Limpa session state
                        if "condicionantes_temp" in st.session_state:
                            del st.session_state.condicionantes_temp
                        
                        st.success(f"Empreendimento '{nome_empreendimento}' salvo com sucesso!")
                        st.balloons()
                    else:
                        st.error("Erro ao salvar empreendimento.")
                else:
                    st.error("Informe o nome do empreendimento.")
        else:
            st.error("Erro ao processar o documento.")


def pagina_empreendimentos():
    st.title("Gerenciar Empreendimentos")
    st.markdown("---")
    
    empreendimentos = carregar_empreendimentos()
    
    if not empreendimentos:
        st.info("Nenhum empreendimento cadastrado ainda.")
        return
    
    for emp in empreendimentos:
        conds = carregar_condicionantes(emp["id"])
        total_cond = len(conds)
        completadas = sum(1 for c in conds if c.get('status') == 'completada')
        
        with st.expander(f"🏢 {emp['nome']} ({completadas}/{total_cond} completas)", expanded=False):
            
            st.markdown(f"""
            <div style="background-color: #f8f9fa; padding: 15px; border-radius: 8px; margin-bottom: 15px;">
                <p style="color: #333333; margin: 5px 0;"><strong>Arquivo:</strong> {emp['arquivo_origem']}</p>
                <p style="color: #333333; margin: 5px 0;"><strong>Cadastro:</strong> {emp['data_cadastro']}</p>
                <p style="color: #333333; margin: 5px 0;"><strong>Total:</strong> {total_cond} | <strong>Completadas:</strong> {completadas} | <strong>Pendentes:</strong> {total_cond - completadas}</p>
            </div>
            """, unsafe_allow_html=True)
            
            col_edit, col_del = st.columns(2)
            
            with col_edit:
                if st.button("✏️ Editar Nome", key=f"edit_emp_{emp['id']}"):
                    st.session_state[f"editing_emp_{emp['id']}"] = True
                    st.rerun()
            
            with col_del:
                if st.button("🗑️ Excluir Empreendimento", key=f"del_emp_{emp['id']}"):
                    if deletar_empreendimento(emp['id']):
                        st.success("Empreendimento excluido!")
                        st.rerun()
            
            # Formulario de edicao do empreendimento
            if st.session_state.get(f"editing_emp_{emp['id']}", False):
                novo_nome = st.text_input("Novo nome", value=emp['nome'], key=f"novo_nome_{emp['id']}")
                col_save, col_cancel = st.columns(2)
                with col_save:
                    if st.button("💾 Salvar", key=f"save_emp_{emp['id']}", type="primary"):
                        if atualizar_empreendimento(emp['id'], {"nome": novo_nome}):
                            st.success("Nome atualizado!")
                            st.session_state[f"editing_emp_{emp['id']}"] = False
                            st.rerun()
                with col_cancel:
                    if st.button("❌ Cancelar", key=f"cancel_emp_{emp['id']}"):
                        st.session_state[f"editing_emp_{emp['id']}"] = False
                        st.rerun()
            
            st.markdown("---")
            st.markdown("**Condicionantes:**")
            
            for cond in conds:
                status = cond.get("status", "pendente")
                is_completada = status == "completada"
                
                if is_completada:
                    st.markdown(f"""
                    <div style="background-color: #d4edda; padding: 12px; border-radius: 5px; margin: 8px 0; border-left: 4px solid #28a745;">
                        <p style="color: #333333; margin: 0;"><strong>✅ {cond['numero']}</strong>: {cond['descricao'][:80]}...</p>
                        <p style="color: #28a745; margin: 5px 0 0 0; font-size: 12px;">Completada em: {cond.get('data_conclusao', 'N/A')}</p>
                    </div>
                    """, unsafe_allow_html=True)
                else:
                    data_venc = cond.get("data_vencimento", "Nao definida")
                    st.markdown(f"""
                    <div style="background-color: #fff3cd; padding: 12px; border-radius: 5px; margin: 8px 0; border-left: 4px solid #ffc107;">
                        <p style="color: #333333; margin: 0;"><strong>⏳ {cond['numero']}</strong>: {cond['descricao'][:80]}...</p>
                        <p style="color: #856404; margin: 5px 0 0 0; font-size: 12px;">Vencimento: {data_venc}</p>
                    </div>
                    """, unsafe_allow_html=True)
                
                col1, col2, col3, col4 = st.columns([1, 1, 1, 2])
                
                with col1:
                    if is_completada:
                        if st.button("↩️ Desfazer", key=f"undo_{cond['id']}"):
                            if desmarcar_condicionante_completa(cond['id']):
                                st.rerun()
                    else:
                        if st.button("✅ Completar", key=f"done_{cond['id']}"):
                            if marcar_condicionante_completa(cond['id']):
                                st.rerun()
                
                with col2:
                    if st.button("✏️ Editar", key=f"edit_{cond['id']}"):
                        st.session_state[f"editing_{cond['id']}"] = True
                        st.rerun()
                
                with col3:
                    if st.button("🗑️ Excluir", key=f"del_{cond['id']}"):
                        if deletar_condicionante(cond['id']):
                            st.success("Condicionante excluida!")
                            st.rerun()
                
                # Formulario de edicao da condicionante
                if st.session_state.get(f"editing_{cond['id']}", False):
                    st.markdown("---")
                    st.markdown("**Editar Condicionante:**")
                    
                    novo_numero = st.text_input("Numero", value=cond['numero'], key=f"num_{cond['id']}")
                    nova_descricao = st.text_area("Descricao", value=cond['descricao'], key=f"desc_{cond['id']}")
                    
                    data_atual = None
                    if cond.get('data_vencimento'):
                        try:
                            data_atual = datetime.strptime(cond['data_vencimento'], "%d/%m/%Y")
                        except:
                            pass
                    
                    nova_data = st.date_input("Data de Vencimento", value=data_atual, key=f"data_edit_{cond['id']}")
                    
                    col_save, col_cancel = st.columns(2)
                    
                    with col_save:
                        if st.button("💾 Salvar Alteracoes", key=f"save_{cond['id']}", type="primary"):
                            dados_atualizados = {
                                "numero": novo_numero,
                                "descricao": nova_descricao,
                                "data_vencimento": nova_data.strftime("%d/%m/%Y") if nova_data else None
                            }
                            
                            if atualizar_condicionante(cond['id'], dados_atualizados):
                                st.success("Condicionante atualizada!")
                                st.session_state[f"editing_{cond['id']}"] = False
                                st.rerun()
                    
                    with col_cancel:
                        if st.button("❌ Cancelar", key=f"cancel_{cond['id']}"):
                            st.session_state[f"editing_{cond['id']}"] = False
                            st.rerun()
                    
                    st.markdown("---")
                
                st.markdown("")


def pagina_vencimentos():
    st.title("Controle de Vencimentos")
    st.markdown("---")
    
    condicionantes = obter_todas_condicionantes()
    cond_pendentes = [c for c in condicionantes if c["status"] != "completada"]
    cond_com_data = [c for c in cond_pendentes if c["dias_restantes"] is not None]
    cond_com_data.sort(key=lambda x: x["dias_restantes"])
    
    if not cond_com_data:
        st.info("Nenhuma condicionante pendente com data de vencimento.")
        return
    
    st.markdown("### Filtros")
    col1, col2, col3 = st.columns(3)
    
    with col1:
        filtro_status = st.selectbox(
            "Status",
            ["Todos", "Vencidas", "Proximos 7 dias", "Proximos 15 dias", "Proximos 30 dias", "OK (mais de 30 dias)"]
        )
    
    with col2:
        empreendimentos = carregar_empreendimentos()
        emp_nomes = ["Todos"] + [e["nome"] for e in empreendimentos]
        filtro_emp = st.selectbox("Empreendimento", emp_nomes)
    
    with col3:
        ordenacao = st.selectbox("Ordenar por", ["Dias restantes", "Empreendimento", "Numero"])
    
    cond_filtradas = cond_com_data.copy()
    
    if filtro_status == "Vencidas":
        cond_filtradas = [c for c in cond_filtradas if c["dias_restantes"] < 0]
    elif filtro_status == "Proximos 7 dias":
        cond_filtradas = [c for c in cond_filtradas if 0 <= c["dias_restantes"] <= 7]
    elif filtro_status == "Proximos 15 dias":
        cond_filtradas = [c for c in cond_filtradas if 0 <= c["dias_restantes"] <= 15]
    elif filtro_status == "Proximos 30 dias":
        cond_filtradas = [c for c in cond_filtradas if 0 <= c["dias_restantes"] <= 30]
    elif filtro_status == "OK (mais de 30 dias)":
        cond_filtradas = [c for c in cond_filtradas if c["dias_restantes"] > 30]
    
    if filtro_emp != "Todos":
        cond_filtradas = [c for c in cond_filtradas if c["empreendimento"] == filtro_emp]
    
    if ordenacao == "Empreendimento":
        cond_filtradas.sort(key=lambda x: x["empreendimento"])
    elif ordenacao == "Numero":
        cond_filtradas.sort(key=lambda x: x["numero"])
    
    st.markdown("---")
    st.markdown(f"### Resultados ({len(cond_filtradas)} condicionantes)")
    
    if cond_filtradas:
        for cond in cond_filtradas:
            dias = cond["dias_restantes"]
            
            if dias < 0:
                cor = "#dc3545"
                status_texto = f"VENCIDA ha {abs(dias)} dias"
            elif dias <= 7:
                cor = "#fd7e14"
                status_texto = f"{dias} dias restantes - URGENTE"
            elif dias <= 15:
                cor = "#ffc107"
                status_texto = f"{dias} dias restantes"
            elif dias <= 30:
                cor = "#17a2b8"
                status_texto = f"{dias} dias restantes"
            else:
                cor = "#28a745"
                status_texto = f"{dias} dias restantes"
            
            st.markdown(f"""
            <div style="
                background-color: white;
                border-left: 5px solid {cor};
                border-radius: 8px;
                padding: 15px;
                margin: 10px 0;
                box-shadow: 2px 2px 8px rgba(0,0,0,0.1);
            ">
                <p style="color: #333333; margin: 0; font-weight: bold;">{cond['empreendimento']} - Condicionante {cond['numero']}</p>
                <p style="color: #666666; margin: 5px 0; font-size: 14px;">{cond['descricao'][:100]}...</p>
                <p style="color: {cor}; margin: 0; font-size: 12px; font-weight: bold;">{status_texto} | Vencimento: {cond['data_vencimento']}</p>
            </div>
            """, unsafe_allow_html=True)
            
            col1, col2 = st.columns([1, 3])
            
            with col1:
                if st.button("✅ Completar", key=f"complete_venc_{cond['cond_id']}"):
                    if marcar_condicionante_completa(cond['cond_id']):
                        st.success("Condicionante completada!")
                        st.rerun()
            
            with col2:
                if st.button("✏️ Editar", key=f"edit_venc_{cond['cond_id']}"):
                    st.session_state[f"editing_venc_{cond['cond_id']}"] = True
                    st.rerun()
            
            # Formulario de edicao
            if st.session_state.get(f"editing_venc_{cond['cond_id']}", False):
                st.markdown("---")
                st.markdown("**Editar Condicionante:**")
                
                novo_numero = st.text_input("Numero", value=cond['numero'], key=f"num_venc_{cond['cond_id']}")
                nova_descricao = st.text_area("Descricao", value=cond['descricao'], key=f"desc_venc_{cond['cond_id']}")
                
                data_atual = None
                if cond.get('data_vencimento'):
                    try:
                        data_atual = datetime.strptime(cond['data_vencimento'], "%d/%m/%Y")
                    except:
                        pass
                
                nova_data = st.date_input("Data de Vencimento", value=data_atual, key=f"data_venc_{cond['cond_id']}")
                
                col_save, col_cancel = st.columns(2)
                
                with col_save:
                    if st.button("💾 Salvar", key=f"save_venc_{cond['cond_id']}", type="primary"):
                        dados_atualizados = {
                            "numero": novo_numero,
                            "descricao": nova_descricao,
                            "data_vencimento": nova_data.strftime("%d/%m/%Y") if nova_data else None
                        }
                        
                        if atualizar_condicionante(cond['cond_id'], dados_atualizados):
                            st.success("Condicionante atualizada!")
                            st.session_state[f"editing_venc_{cond['cond_id']}"] = False
                            st.rerun()
                
                with col_cancel:
                    if st.button("❌ Cancelar", key=f"cancel_venc_{cond['cond_id']}"):
                        st.session_state[f"editing_venc_{cond['cond_id']}"] = False
                        st.rerun()
                
                st.markdown("---")
            
            st.markdown("")


def pagina_notificacoes():
    st.title("Configuracoes de Notificacoes")
    st.markdown("---")
    
    config = carregar_config()
    
    # ============================================
    # SECAO 1: CONFIGURAR ALERTAS
    # ============================================
    st.markdown("### 1. Configurar Alertas")
    
    col1, col2 = st.columns(2)
    
    with col1:
        alerta_vencidas = st.checkbox("Condicionantes vencidas", value=config.get("alerta_vencidas", True), key="chk_vencidas")
        alerta_1d = st.checkbox("Vencimento em 1 dia", value=config.get("alerta_dias_1", True), key="chk_1d")
        alerta_7d = st.checkbox("Vencimento em 7 dias", value=config.get("alerta_dias_7", True), key="chk_7d")
    
    with col2:
        alerta_15d = st.checkbox("Vencimento em 15 dias", value=config.get("alerta_dias_15", True), key="chk_15d")
        alerta_30d = st.checkbox("Vencimento em 30 dias", value=config.get("alerta_dias_30", True), key="chk_30d")
    
    if st.button("Salvar Configuracoes de Alertas", key="btn_salvar_alertas"):
        salvar_config({
            "alerta_vencidas": alerta_vencidas,
            "alerta_dias_1": alerta_1d,
            "alerta_dias_7": alerta_7d,
            "alerta_dias_15": alerta_15d,
            "alerta_dias_30": alerta_30d
        })
        st.success("Configuracoes de alertas salvas!")
        st.rerun()
    
    st.markdown("---")
    
    # ============================================
    # SECAO 2: CONFIGURAR EMAIL
    # ============================================
    st.markdown("### 2. Configurar Email")
    
    st.warning("Para Gmail: Use uma 'Senha de App' (16 caracteres) ao inves da senha normal.")
    
    email_ativo = st.checkbox("Ativar notificacoes por email", value=config.get("email_ativo", False), key="chk_email_ativo")
    
    col1, col2 = st.columns(2)
    
    with col1:
        email_remetente = st.text_input("Email remetente (Gmail)", value=config.get("email_remetente", ""), key="txt_email_rem")
        smtp_servidor = st.text_input("Servidor SMTP", value=config.get("smtp_servidor", "smtp.gmail.com"), key="txt_smtp_serv")
    
    with col2:
        email_senha = st.text_input("Senha do Email (Senha de App)", type="password", value=config.get("email_senha", ""), key="txt_email_senha")
        smtp_porta = st.number_input("Porta SMTP", value=config.get("smtp_porta", 587), key="num_smtp_porta")
    
    email_destinatario = st.text_input("Email destinatario", value=config.get("email_destinatario", ""), key="txt_email_dest")
    
    if st.button("Salvar Configuracoes de Email", key="btn_salvar_email"):
        salvar_config({
            "email_ativo": email_ativo,
            "email_remetente": email_remetente,
            "email_senha": email_senha,
            "email_destinatario": email_destinatario,
            "smtp_servidor": smtp_servidor,
            "smtp_porta": int(smtp_porta)
        })
        st.success("Configuracoes de email salvas!")
        st.rerun()
    
    st.markdown("---")
    
    # ============================================
    # SECAO 3: CONFIGURAR ENVIO AUTOMATICO
    # ============================================
    st.markdown("### 3. Configurar Envio Automatico")
    
    envio_automatico = st.checkbox("Ativar envio automatico de email", value=config.get("envio_automatico", True), key="chk_envio_auto")
    intervalo_dias = st.slider("Intervalo entre envios (dias)", min_value=1, max_value=30, value=config.get("intervalo_dias", 3), key="slider_intervalo")
    
    st.info(f"O sistema enviara um relatorio completo por email a cada **{intervalo_dias} dia(s)** quando voce acessar o dashboard.")
    
    if st.button("Salvar Configuracoes de Envio Automatico", key="btn_salvar_auto"):
        salvar_config({
            "envio_automatico": envio_automatico,
            "intervalo_dias": intervalo_dias
        })
        st.success("Configuracoes de envio automatico salvas!")
        st.rerun()
    
    # Status do envio automatico
    st.markdown("#### Status do Envio Automatico")
    
    config = carregar_config()
    
    if config.get("email_ativo") and config.get("envio_automatico"):
        ultimo_envio = config.get("ultimo_envio_automatico")
        intervalo = config.get("intervalo_dias", 3)
        
        if ultimo_envio:
            try:
                data_ultimo = datetime.strptime(ultimo_envio, "%d/%m/%Y %H:%M")
                proxima_data = data_ultimo + timedelta(days=intervalo)
                
                if datetime.now() >= proxima_data:
                    st.markdown(f"""
                    <div style="background-color: #fff3cd; padding: 15px; border-radius: 8px; border-left: 4px solid #ffc107;">
                        <p style="color: #856404; margin: 0;"><strong>⏰ Envio pendente!</strong></p>
                        <p style="color: #856404; margin: 5px 0 0 0;">O proximo email sera enviado automaticamente ao carregar o dashboard.</p>
                    </div>
                    """, unsafe_allow_html=True)
                else:
                    dias_restantes = (proxima_data - datetime.now()).days
                    horas_restantes = int((proxima_data - datetime.now()).seconds / 3600)
                    st.markdown(f"""
                    <div style="background-color: #d4edda; padding: 15px; border-radius: 8px; border-left: 4px solid #28a745;">
                        <p style="color: #155724; margin: 0;"><strong>✅ Envio automatico ativo</strong></p>
                        <p style="color: #155724; margin: 5px 0 0 0;">Ultimo envio: {ultimo_envio}</p>
                        <p style="color: #155724; margin: 5px 0 0 0;">Proximo envio em: {dias_restantes} dia(s) e {horas_restantes} hora(s)</p>
                    </div>
                    """, unsafe_allow_html=True)
            except:
                st.info("Configurado para envio automatico. Aguardando primeiro envio.")
        else:
            st.info("Envio automatico ativo. Aguardando primeiro envio ao acessar o dashboard.")
    elif not config.get("email_ativo"):
        st.warning("⚠️ Ative as notificacoes por email na secao 2 acima.")
    elif not config.get("envio_automatico"):
        st.warning("⚠️ Ative o envio automatico acima para receber relatorios periodicos.")
    
    st.markdown("---")
    
    # ============================================
    # SECAO 4: ENVIO MANUAL E TESTE
    # ============================================
    st.markdown("### 4. Envio Manual e Teste")
    
    notificacoes = obter_condicionantes_para_notificar()
    completadas = obter_condicionantes_completadas_recentes(config.get("intervalo_dias", 3))
    total_notificacoes = sum(len(v) for v in notificacoes.values())
    
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    
    with col1:
        st.metric("Vencidas", len(notificacoes["vencidas"]))
    with col2:
        st.metric("1 dia", len(notificacoes["dias_1"]))
    with col3:
        st.metric("7 dias", len(notificacoes["dias_7"]))
    with col4:
        st.metric("15 dias", len(notificacoes["dias_15"]))
    with col5:
        st.metric("30 dias", len(notificacoes["dias_30"]))
    with col6:
        st.metric("Completadas", len(completadas))
    
    col_teste, col_manual = st.columns(2)
    
    with col_teste:
        if st.button("🧪 Testar Envio de Email", key="btn_testar"):
            config = carregar_config()
            
            if not config.get("email_remetente") or not config.get("email_senha") or not config.get("email_destinatario"):
                st.error("Preencha e salve todas as configuracoes de email primeiro.")
            else:
                with st.spinner("Enviando email de teste..."):
                    sucesso, mensagem = enviar_email_relatorio(config, tipo_envio="teste")
                
                if sucesso:
                    st.success(mensagem)
                else:
                    st.error(mensagem)
    
    with col_manual:
        if st.button("📧 Enviar Relatorio Agora", type="primary", key="btn_enviar_manual"):
            config = carregar_config()
            
            if not config.get("email_ativo", False):
                st.warning("Ative as notificacoes por email na secao 2 e salve as configuracoes.")
            elif not config.get("email_remetente") or not config.get("email_senha") or not config.get("email_destinatario"):
                st.error("Preencha e salve todas as configuracoes de email primeiro.")
            else:
                with st.spinner("Enviando email..."):
                    sucesso, mensagem = enviar_email_relatorio(config, tipo_envio="manual")
                
                if sucesso:
                    st.success(mensagem)
                else:
                    st.error(mensagem)
    
    st.markdown("---")
    
    # ============================================
    # SECAO 5: HISTORICO DE ENVIOS
    # ============================================
    st.markdown("### 5. Historico de Envios")
    
    config = carregar_config()
    
    if config.get("ultimo_envio"):
        st.write(f"**Ultimo envio:** {config['ultimo_envio']}")
    
    if config.get("ultimo_envio_automatico"):
        st.write(f"**Ultimo envio automatico:** {config['ultimo_envio_automatico']}")
    
    historico = carregar_historico_notificacoes()
    
    if historico:
        dados_historico = []
        for h in historico:
            tipo = h.get("tipo", "manual")
            tipo_formatado = {
                "automatico": "🤖 AUTOMATICO",
                "manual": "📧 MANUAL",
                "teste": "🧪 TESTE"
            }.get(tipo, tipo.upper())
            
            dados_historico.append({
                "Data": h.get("data", ""),
                "Tipo": tipo_formatado,
                "Pendentes": h.get("total_notificacoes", 0),
                "Completadas": h.get("completadas_recentes", 0),
                "Status": "✅" if h.get("status") == "sucesso" else "❌"
            })
        
        df_historico = pd.DataFrame(dados_historico)
        st.dataframe(df_historico, hide_index=True)
    else:
        st.info("Nenhum historico de envio.")


# ============================================
# FUNCAO PRINCIPAL
# ============================================
def main():
    st.set_page_config(
        page_title="Controle de Condicionantes",
        page_icon="📋",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    aplicar_estilos()
    
    # Verifica envio automatico ao carregar
    if "envio_verificado" not in st.session_state:
        st.session_state.envio_verificado = True
        sucesso, mensagem = verificar_envio_automatico()
        if sucesso:
            st.toast(f"📧 Email automatico enviado!", icon="✅")
    
    st.sidebar.markdown("""
    <div style="text-align: center; padding: 20px 10px;">
        <h2 style="color: white; margin: 0;">Menu</h2>
    </div>
    """, unsafe_allow_html=True)
    
    opcao = st.sidebar.radio(
        "Navegacao",
        ["Dashboard", "Novo Cadastro", "Empreendimentos", "Vencimentos", "Notificacoes"],
        label_visibility="collapsed"
    )
    
    st.sidebar.markdown("---")
    
    stats = obter_estatisticas()
    notificacoes = obter_condicionantes_para_notificar()
    total_alertas = sum(len(v) for v in notificacoes.values())
    
    st.sidebar.markdown(f"""
    <div style="background-color: rgba(255,255,255,0.15); padding: 15px; border-radius: 10px; margin: 10px 0;">
        <p style="color: white; margin: 0 0 10px 0; font-weight: bold;">Resumo</p>
        <p style="color: white; margin: 5px 0;">Total: {stats['total']}</p>
        <p style="color: #90EE90; margin: 5px 0;">Completadas: {stats['completadas']}</p>
        <p style="color: #FFB6C1; margin: 5px 0;">Pendentes: {stats['pendentes']}</p>
        <p style="color: #FF6B6B; margin: 5px 0;">Alertas: {total_alertas}</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Status do envio automatico na sidebar
    config = carregar_config()
    if config.get("email_ativo") and config.get("envio_automatico"):
        ultimo = config.get("ultimo_envio_automatico", "Nunca")
        st.sidebar.markdown(f"""
        <div style="background-color: rgba(40,167,69,0.3); padding: 10px; border-radius: 8px; margin: 10px 0;">
            <p style="color: #90EE90; margin: 0; font-size: 12px;">📧 Email automatico ativo</p>
            <p style="color: white; margin: 2px 0 0 0; font-size: 11px;">Ultimo: {ultimo}</p>
        </div>
        """, unsafe_allow_html=True)
    
    st.sidebar.markdown("---")
    st.sidebar.markdown("""
    <div style="text-align: center; padding: 10px;">
        <p style="color: rgba(255,255,255,0.8); font-size: 12px; margin: 0;">
            Sistema de Controle de<br>Condicionantes Ambientais<br><strong>v4.0</strong>
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    if opcao == "Dashboard":
        pagina_inicio()
    elif opcao == "Novo Cadastro":
        pagina_novo_cadastro()
    elif opcao == "Empreendimentos":
        pagina_empreendimentos()
    elif opcao == "Vencimentos":
        pagina_vencimentos()
    elif opcao == "Notificacoes":
        pagina_notificacoes()


if __name__ == "__main__":
    main()
