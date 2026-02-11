#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CRUZAMENTO FINANCEIRO - VERSÃO SaaS
AR Transportes - Produto Comercial

Sistema web profissional para venda como serviço
Com autenticação, histórico, e múltiplos clientes
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
import io
import hashlib
import json
import pdfplumber
import re
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# ==================== CONFIGURAÇÃO ====================

# Configuração da página
st.set_page_config(
    page_title="Cruzamento Financeiro Pro",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Diretórios
DATA_DIR = "data"
USERS_DIR = os.path.join(DATA_DIR, "users")
HISTORICO_DIR = os.path.join(DATA_DIR, "historico")

# Criar diretórios
os.makedirs(USERS_DIR, exist_ok=True)
os.makedirs(HISTORICO_DIR, exist_ok=True)

# CSS Profissional
st.markdown("""
<style>
    /* Header personalizado */
    .main-header {
        font-size: 2.5rem;
        color: #1F4E78;
        font-weight: bold;
        text-align: center;
        margin-bottom: 0;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        text-align: center;
        margin-top: 0;
        margin-bottom: 2rem;
    }
    
    /* Boxes coloridos */
    .success-box {
        padding: 1.5rem;
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        border-left: 5px solid #28a745;
        border-radius: 10px;
        margin: 1rem 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .error-box {
        padding: 1.5rem;
        background: linear-gradient(135deg, #f8d7da 0%, #f5c6cb 100%);
        border-left: 5px solid #dc3545;
        border-radius: 10px;
        margin: 1rem 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .info-box {
        padding: 1.5rem;
        background: linear-gradient(135deg, #d1ecf1 0%, #bee5eb 100%);
        border-left: 5px solid #17a2b8;
        border-radius: 10px;
        margin: 1rem 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .premium-box {
        padding: 1.5rem;
        background: linear-gradient(135deg, #fff3cd 0%, #ffeaa7 100%);
        border-left: 5px solid #ffc107;
        border-radius: 10px;
        margin: 1rem 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    
    /* Cards de métricas */
    .metric-card {
        background: white;
        padding: 1rem;
        border-radius: 10px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        text-align: center;
    }
    
    /* Login box */
    .login-box {
        max-width: 400px;
        margin: 2rem auto;
        padding: 2rem;
        background: white;
        border-radius: 10px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }
    
    /* Esconder elementos do Streamlit */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    
    /* Botões personalizados */
    .stButton>button {
        border-radius: 5px;
        font-weight: bold;
    }
</style>
""", unsafe_allow_html=True)

# ==================== FUNÇÕES DE AUTENTICAÇÃO ====================

def hash_password(password):
    """Hash seguro de senha"""
    return hashlib.sha256(password.encode()).hexdigest()

def get_user_file(username):
    """Retorna caminho do arquivo do usuário"""
    return os.path.join(USERS_DIR, f"{username}.json")

def criar_usuario(username, password, empresa, email, plano="gratuito"):
    """Cria novo usuário"""
    user_file = get_user_file(username)
    
    if os.path.exists(user_file):
        return False, "Usuário já existe"
    
    user_data = {
        "username": username,
        "password": hash_password(password),
        "empresa": empresa,
        "email": email,
        "plano": plano,
        "data_criacao": datetime.now().isoformat(),
        "ultimo_acesso": datetime.now().isoformat(),
        "processamentos_realizados": 0,
        "processamentos_mes": 0,
        "limite_mensal": 5 if plano == "gratuito" else 999,
        "data_ultimo_reset": datetime.now().isoformat()
    }
    
    with open(user_file, 'w', encoding='utf-8') as f:
        json.dump(user_data, f, indent=2, ensure_ascii=False)
    
    return True, "Usuário criado com sucesso"

def autenticar_usuario(username, password):
    """Autentica usuário"""
    user_file = get_user_file(username)
    
    if not os.path.exists(user_file):
        return False, None
    
    with open(user_file, 'r', encoding='utf-8') as f:
        user_data = json.load(f)
    
    if user_data["password"] == hash_password(password):
        # Atualizar último acesso
        user_data["ultimo_acesso"] = datetime.now().isoformat()
        
        # Resetar contador mensal se necessário
        ultimo_reset = datetime.fromisoformat(user_data["data_ultimo_reset"])
        if datetime.now().month != ultimo_reset.month:
            user_data["processamentos_mes"] = 0
            user_data["data_ultimo_reset"] = datetime.now().isoformat()
        
        with open(user_file, 'w', encoding='utf-8') as f:
            json.dump(user_data, f, indent=2, ensure_ascii=False)
        
        return True, user_data
    
    return False, None

def atualizar_usuario(username, updates):
    """Atualiza dados do usuário"""
    user_file = get_user_file(username)
    
    with open(user_file, 'r', encoding='utf-8') as f:
        user_data = json.load(f)
    
    user_data.update(updates)
    
    with open(user_file, 'w', encoding='utf-8') as f:
        json.dump(user_data, f, indent=2, ensure_ascii=False)

def incrementar_processamento(username):
    """Incrementa contador de processamentos"""
    user_file = get_user_file(username)
    
    with open(user_file, 'r', encoding='utf-8') as f:
        user_data = json.load(f)
    
    user_data["processamentos_realizados"] += 1
    user_data["processamentos_mes"] += 1
    
    with open(user_file, 'w', encoding='utf-8') as f:
        json.dump(user_data, f, indent=2, ensure_ascii=False)

def verificar_limite(user_data):
    """Verifica se usuário atingiu limite mensal"""
    if user_data["plano"] == "premium":
        return True, user_data["limite_mensal"]
    
    return user_data["processamentos_mes"] < user_data["limite_mensal"], user_data["limite_mensal"]

# ==================== FUNÇÕES DE PROCESSAMENTO ====================

def extrair_recebimentos_pdf(arquivo_pdf):
    """Extrai recebimentos do PDF"""
    recebimentos = []
    
    try:
        with pdfplumber.open(arquivo_pdf) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                linhas = text.split('\n')
                
                for linha in linhas:
                    if 'PIX RECEBIDO' in linha.upper():
                        match_data = re.search(r'(\d{2}/\d{2}/\d{4})', linha)
                        match_cnpj = re.search(r'(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})', linha)
                        match_valor = re.search(r'([\d\.]+,\d{2})(?:\s|$)', linha)
                        
                        if match_data and match_cnpj and match_valor:
                            data = match_data.group(1)
                            cnpj = match_cnpj.group(1)
                            valor = float(match_valor.group(1).replace('.', '').replace(',', '.'))
                            
                            descricao = ''
                            try:
                                inicio = linha.find('PIX RECEBIDO')
                                fim = linha.find(cnpj)
                                if inicio != -1 and fim != -1:
                                    descricao = linha[inicio:fim].strip()
                            except:
                                descricao = 'PIX RECEBIDO'
                            
                            recebimentos.append({
                                'Data': data,
                                'Descricao': descricao,
                                'CNPJ': cnpj,
                                'Valor': valor
                            })
        
        if recebimentos:
            df = pd.DataFrame(recebimentos)
            df['Data'] = pd.to_datetime(df['Data'], format='%d/%m/%Y')
            return df
        else:
            return pd.DataFrame()
            
    except Exception as e:
        st.error(f"Erro ao extrair PDF: {str(e)}")
        return pd.DataFrame()

def processar_titulos_xls(arquivo_xls):
    """Processa arquivo XLS de títulos"""
    try:
        df = pd.read_excel(arquivo_xls, engine='xlrd')
        
        if 'DATA QUITAÇÃO' in df.columns:
            df['DATA QUITAÇÃO LIMPA'] = df['DATA QUITAÇÃO'].str.replace('20266', '2026', regex=False)
            df['DATA_QUIT'] = pd.to_datetime(df['DATA QUITAÇÃO LIMPA'], format='%d/%m/%Y', errors='coerce')
        
        if 'DATA PROGRAMADA' in df.columns:
            df['DATA PROGRAMADA LIMPA'] = df['DATA PROGRAMADA'].str.replace('20266', '2026', regex=False)
            df['DATA_PROG'] = pd.to_datetime(df['DATA PROGRAMADA LIMPA'], format='%d/%m/%Y', errors='coerce')
        
        df_sem_dup = df.drop_duplicates(
            subset=['NRO. DOCUMENTO', 'DATA MOVIMENTO', 'VALOR TOTAL', 'DATA_QUIT'],
            keep='first'
        )
        
        duplicatas = len(df) - len(df_sem_dup)
        
        return df_sem_dup, duplicatas
        
    except Exception as e:
        st.error(f"Erro ao processar XLS: {str(e)}")
        return pd.DataFrame(), 0

def fazer_cruzamento(df_titulos, df_recebimentos):
    """Faz o cruzamento entre títulos e recebimentos"""
    try:
        titulos_quitados = df_titulos[df_titulos['ABERTO FECHADO'] == 'QUITADO'].copy()
        
        titulos_por_data = titulos_quitados.groupby(titulos_quitados['DATA_QUIT'].dt.date).agg({
            'VALOR QUITATO': 'sum',
            'FORNC RAZAO SOCIAL': 'count'
        }).reset_index()
        titulos_por_data.columns = ['Data', 'Valor_Titulo', 'Qtd_Titulos']
        
        receb_por_data = df_recebimentos.groupby(df_recebimentos['Data'].dt.date).agg({
            'Valor': 'sum',
            'CNPJ': 'count'
        }).reset_index()
        receb_por_data.columns = ['Data', 'Valor_Extrato', 'Qtd_Recebimentos']
        
        cruzamento = pd.merge(titulos_por_data, receb_por_data, on='Data', how='outer')
        cruzamento = cruzamento.fillna(0)
        cruzamento['Diferenca'] = cruzamento['Valor_Extrato'] - cruzamento['Valor_Titulo']
        cruzamento['Status'] = cruzamento['Diferenca'].apply(
            lambda x: '✓ OK' if abs(x) < 0.01 else '⚠️ DIVERGENTE'
        )
        
        cruzamento = cruzamento.sort_values('Data')
        
        return cruzamento
        
    except Exception as e:
        st.error(f"Erro no cruzamento: {str(e)}")
        return pd.DataFrame()

def gerar_excel_relatorio(df_titulos, df_recebimentos, df_cruzamento):
    """Gera relatório Excel em memória"""
    output = io.BytesIO()
    
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Resumo
        resumo_data = {
            'Descrição': [
                'Títulos Quitados',
                'Recebimentos Bancários',
                'Diferença',
                '',
                'Títulos em Aberto',
                '',
                'Total de Títulos'
            ],
            'Valor': [
                df_titulos[df_titulos['ABERTO FECHADO'] == 'QUITADO']['VALOR QUITATO'].sum(),
                df_recebimentos['Valor'].sum(),
                df_cruzamento['Diferenca'].sum(),
                np.nan,
                df_titulos[df_titulos['ABERTO FECHADO'] == 'ABERTO']['VALOR SALDO'].sum(),
                np.nan,
                df_titulos['VALOR TOTAL'].sum()
            ]
        }
        pd.DataFrame(resumo_data).to_excel(writer, sheet_name='Resumo', index=False)
        
        # Cruzamento
        df_cruz = df_cruzamento.copy()
        df_cruz['Data'] = pd.to_datetime(df_cruz['Data']).dt.strftime('%d/%m/%Y')
        df_cruz.to_excel(writer, sheet_name='Cruzamento', index=False)
        
        # Títulos Quitados
        titulos_quit = df_titulos[df_titulos['ABERTO FECHADO'] == 'QUITADO'][
            ['LOJA CNPJ', 'NRO. DOCUMENTO', 'DATA MOVIMENTO', 'DATA_QUIT', 
             'DESC ESPECIE', 'VALOR TOTAL', 'VALOR QUITATO']
        ].copy()
        titulos_quit['DATA MOVIMENTO'] = pd.to_datetime(titulos_quit['DATA MOVIMENTO']).dt.strftime('%d/%m/%Y')
        titulos_quit['DATA_QUIT'] = pd.to_datetime(titulos_quit['DATA_QUIT']).dt.strftime('%d/%m/%Y')
        titulos_quit.to_excel(writer, sheet_name='Títulos Quitados', index=False)
        
        # Títulos em Aberto
        titulos_aberto = df_titulos[df_titulos['ABERTO FECHADO'] == 'ABERTO'][
            ['LOJA CNPJ', 'NRO. DOCUMENTO', 'DATA MOVIMENTO', 'DATA_PROG',
             'DESC ESPECIE', 'VALOR TOTAL', 'VALOR SALDO']
        ].copy()
        if len(titulos_aberto) > 0:
            titulos_aberto['DATA MOVIMENTO'] = pd.to_datetime(titulos_aberto['DATA MOVIMENTO']).dt.strftime('%d/%m/%Y')
            titulos_aberto['DATA_PROG'] = pd.to_datetime(titulos_aberto['DATA_PROG']).dt.strftime('%d/%m/%Y')
            titulos_aberto.to_excel(writer, sheet_name='Títulos em Aberto', index=False)
    
    output.seek(0)
    return output

def salvar_historico(username, resultado):
    """Salva processamento no histórico do usuário"""
    hist_file = os.path.join(HISTORICO_DIR, f"{username}_historico.json")
    
    historico = []
    if os.path.exists(hist_file):
        with open(hist_file, 'r', encoding='utf-8') as f:
            historico = json.load(f)
    
    historico.append(resultado)
    
    with open(hist_file, 'w', encoding='utf-8') as f:
        json.dump(historico, f, indent=2, ensure_ascii=False)

def carregar_historico(username):
    """Carrega histórico do usuário"""
    hist_file = os.path.join(HISTORICO_DIR, f"{username}_historico.json")
    
    if os.path.exists(hist_file):
        with open(hist_file, 'r', encoding='utf-8') as f:
            return json.load(f)
    
    return []

# ==================== PÁGINAS ====================

def pagina_login():
    """Página de login/registro"""
    st.markdown('<p class="main-header">💰 Cruzamento Financeiro Pro</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Sistema Profissional de Reconciliação de Títulos</p>', unsafe_allow_html=True)
    
    tab1, tab2 = st.tabs(["🔐 Login", "📝 Criar Conta"])
    
    with tab1:
        st.markdown("### Acesse sua conta")
        
        username = st.text_input("Usuário", key="login_user")
        password = st.text_input("Senha", type="password", key="login_pass")
        
        col1, col2 = st.columns([1, 2])
        with col1:
            if st.button("Entrar", type="primary", use_container_width=True):
                if username and password:
                    sucesso, user_data = autenticar_usuario(username, password)
                    if sucesso:
                        st.session_state.logged_in = True
                        st.session_state.user_data = user_data
                        st.success("Login realizado com sucesso!")
                        st.rerun()
                    else:
                        st.error("Usuário ou senha inválidos")
                else:
                    st.warning("Preencha todos os campos")
    
    with tab2:
        st.markdown("### Criar nova conta")
        
        new_username = st.text_input("Usuário desejado", key="reg_user")
        new_password = st.text_input("Senha", type="password", key="reg_pass")
        new_password2 = st.text_input("Confirmar senha", type="password", key="reg_pass2")
        new_empresa = st.text_input("Nome da empresa", key="reg_empresa")
        new_email = st.text_input("Email", key="reg_email")
        
        st.markdown("---")
        st.markdown("**Plano:**")
        plano = st.radio(
            "Escolha seu plano:",
            ["gratuito", "premium"],
            format_func=lambda x: "🆓 Gratuito (5 processamentos/mês)" if x == "gratuito" else "⭐ Premium (Ilimitado - R$ 97/mês)"
        )
        
        if st.button("Criar Conta", type="primary", use_container_width=True):
            if not all([new_username, new_password, new_password2, new_empresa, new_email]):
                st.warning("Preencha todos os campos")
            elif new_password != new_password2:
                st.error("As senhas não coincidem")
            elif len(new_password) < 6:
                st.error("A senha deve ter pelo menos 6 caracteres")
            else:
                sucesso, mensagem = criar_usuario(new_username, new_password, new_empresa, new_email, plano)
                if sucesso:
                    st.success("Conta criada com sucesso! Faça login.")
                else:
                    st.error(mensagem)

def pagina_principal():
    """Página principal do sistema"""
    user_data = st.session_state.user_data
    
    # Sidebar
    with st.sidebar:
        st.markdown(f"### 👤 {user_data['empresa']}")
        st.markdown(f"**Usuário:** {user_data['username']}")
        st.markdown(f"**Plano:** {'⭐ Premium' if user_data['plano'] == 'premium' else '🆓 Gratuito'}")
        
        st.markdown("---")
        
        # Contador de processamentos
        st.markdown("### 📊 Uso Mensal")
        pode_processar, limite = verificar_limite(user_data)
        
        if user_data['plano'] == 'premium':
            st.success(f"✅ Ilimitado")
        else:
            usado = user_data['processamentos_mes']
            st.progress(usado / limite)
            st.markdown(f"**{usado}/{limite}** processamentos")
            
            if usado >= limite:
                st.error("⚠️ Limite atingido!")
                st.info("Atualize para Premium")
        
        st.markdown("---")
        
        menu = st.radio(
            "Menu",
            ["🏠 Processar", "📜 Histórico", "👤 Minha Conta", "🚪 Sair"]
        )
        
        if menu == "🚪 Sair":
            st.session_state.logged_in = False
            st.session_state.user_data = None
            st.rerun()
        
        st.markdown("---")
        st.markdown("### 💡 Dica")
        st.info("Arraste seus arquivos PDF e XLS para fazer o cruzamento automaticamente!")
    
    # Conteúdo principal
    if menu == "🏠 Processar":
        pagina_processar()
    elif menu == "📜 Histórico":
        pagina_historico()
    elif menu == "👤 Minha Conta":
        pagina_conta()

def pagina_processar():
    """Página de processamento"""
    user_data = st.session_state.user_data
    
    st.markdown('<p class="main-header">💰 Cruzamento Financeiro</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Faça upload dos seus arquivos</p>', unsafe_allow_html=True)
    
    # Verificar limite
    pode_processar, limite = verificar_limite(user_data)
    
    if not pode_processar:
        st.markdown("""
        <div class="error-box">
            <h3>⚠️ Limite Mensal Atingido</h3>
            <p>Você atingiu o limite de <strong>{}</strong> processamentos mensais do plano Gratuito.</p>
            <p>Atualize para o plano Premium para processamentos ilimitados!</p>
        </div>
        """.format(limite), unsafe_allow_html=True)
        
        if st.button("⭐ Atualizar para Premium - R$ 97/mês", type="primary"):
            st.info("Entre em contato: contato@cruzamentofinanceiro.com.br")
        
        return
    
    # Upload de arquivos
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("### 📄 1. Extrato Bancário (PDF)")
        arquivo_pdf = st.file_uploader(
            "Faça upload do extrato em PDF",
            type=['pdf'],
            help="Extrato do banco com os recebimentos"
        )
        
        if arquivo_pdf:
            st.success(f"✓ {arquivo_pdf.name}")
    
    with col2:
        st.markdown("### 📊 2. Títulos (XLS/XLSX)")
        arquivo_xls = st.file_uploader(
            "Faça upload do arquivo de títulos",
            type=['xls', 'xlsx'],
            help="Arquivo exportado do sistema"
        )
        
        if arquivo_xls:
            st.success(f"✓ {arquivo_xls.name}")
    
    st.markdown("---")
    
    # Botão de processar
    if st.button("🚀 Processar Cruzamento", type="primary", use_container_width=True):
        if not arquivo_pdf or not arquivo_xls:
            st.error("⚠️ Faça upload dos dois arquivos")
            return
        
        # Progress
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        # 1. Extrair PDF
        status_text.text("📄 Extraindo recebimentos do PDF...")
        progress_bar.progress(20)
        
        df_recebimentos = extrair_recebimentos_pdf(arquivo_pdf)
        
        if df_recebimentos.empty:
            st.error("❌ Não foi possível extrair recebimentos do PDF")
            return
        
        # 2. Processar XLS
        status_text.text("📊 Processando títulos...")
        progress_bar.progress(40)
        
        df_titulos, duplicatas = processar_titulos_xls(arquivo_xls)
        
        if df_titulos.empty:
            st.error("❌ Não foi possível processar arquivo de títulos")
            return
        
        # 3. Cruzamento
        status_text.text("🔄 Fazendo cruzamento...")
        progress_bar.progress(60)
        
        df_cruzamento = fazer_cruzamento(df_titulos, df_recebimentos)
        
        if df_cruzamento.empty:
            st.error("❌ Erro ao realizar cruzamento")
            return
        
        # 4. Gerar relatório
        status_text.text("📑 Gerando relatório...")
        progress_bar.progress(80)
        
        excel_file = gerar_excel_relatorio(df_titulos, df_recebimentos, df_cruzamento)
        
        progress_bar.progress(100)
        status_text.text("✅ Concluído!")
        
        # Incrementar contador
        incrementar_processamento(user_data['username'])
        
        # Salvar no histórico
        qtd_ok = len(df_cruzamento[df_cruzamento['Status'] == '✓ OK'])
        qtd_total = len(df_cruzamento)
        
        resultado = {
            "data": datetime.now().isoformat(),
            "arquivo_pdf": arquivo_pdf.name,
            "arquivo_xls": arquivo_xls.name,
            "total_recebimentos": len(df_recebimentos),
            "valor_recebimentos": float(df_recebimentos['Valor'].sum()),
            "total_titulos": len(df_titulos),
            "duplicatas_removidas": duplicatas,
            "datas_analisadas": qtd_total,
            "datas_ok": qtd_ok,
            "status": "100% OK" if qtd_ok == qtd_total else "Com Divergências"
        }
        
        salvar_historico(user_data['username'], resultado)
        
        # Mostrar resultados
        st.markdown("---")
        st.header("📊 Resultados")
        
        # Métricas
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Datas Analisadas", qtd_total)
        
        with col2:
            st.metric("Datas OK", qtd_ok, delta=f"{qtd_ok/qtd_total*100:.0f}%")
        
        with col3:
            valor_total = df_recebimentos['Valor'].sum()
            st.metric("Total Recebido", f"R$ {valor_total:,.2f}")
        
        with col4:
            diferenca_total = df_cruzamento['Diferenca'].sum()
            st.metric("Diferença", f"R$ {diferenca_total:,.2f}")
        
        # Status
        if qtd_ok == qtd_total and abs(diferenca_total) < 0.01:
            st.markdown("""
            <div class="success-box">
                <h3>✅ Cruzamento 100% Conferido!</h3>
                <p>Todos os valores estão corretos.</p>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.markdown("""
            <div class="error-box">
                <h3>⚠️ Divergências Encontradas</h3>
                <p>Verifique o relatório detalhado.</p>
            </div>
            """, unsafe_allow_html=True)
        
        # Tabela
        st.markdown("### 🔍 Cruzamento Detalhado")
        
        df_display = df_cruzamento.copy()
        df_display['Data'] = pd.to_datetime(df_display['Data']).dt.strftime('%d/%m/%Y')
        df_display['Valor_Titulo'] = df_display['Valor_Titulo'].apply(lambda x: f"R$ {x:,.2f}")
        df_display['Valor_Extrato'] = df_display['Valor_Extrato'].apply(lambda x: f"R$ {x:,.2f}")
        df_display['Diferenca'] = df_display['Diferenca'].apply(lambda x: f"R$ {x:,.2f}")
        
        st.dataframe(df_display, use_container_width=True, hide_index=True)
        
        # Download
        st.markdown("### 💾 Download")
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_arquivo = f"Cruzamento_{timestamp}.xlsx"
        
        st.download_button(
            label="📥 Baixar Relatório Excel",
            data=excel_file,
            file_name=nome_arquivo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )

def pagina_historico():
    """Página de histórico"""
    user_data = st.session_state.user_data
    
    st.markdown('<p class="main-header">📜 Histórico de Processamentos</p>', unsafe_allow_html=True)
    
    historico = carregar_historico(user_data['username'])
    
    if not historico:
        st.info("Nenhum processamento realizado ainda.")
        return
    
    st.markdown(f"**Total de processamentos:** {len(historico)}")
    st.markdown("---")
    
    # Mostrar histórico em ordem reversa
    for i, proc in enumerate(reversed(historico), 1):
        data_proc = datetime.fromisoformat(proc['data'])
        
        with st.expander(f"#{len(historico)-i+1} - {data_proc.strftime('%d/%m/%Y %H:%M')} - {proc['status']}"):
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**Arquivos:**")
                st.write(f"📄 PDF: {proc['arquivo_pdf']}")
                st.write(f"📊 XLS: {proc['arquivo_xls']}")
                
                st.markdown("**Recebimentos:**")
                st.write(f"Quantidade: {proc['total_recebimentos']}")
                st.write(f"Valor: R$ {proc['valor_recebimentos']:,.2f}")
            
            with col2:
                st.markdown("**Títulos:**")
                st.write(f"Quantidade: {proc['total_titulos']}")
                st.write(f"Duplicatas removidas: {proc['duplicatas_removidas']}")
                
                st.markdown("**Cruzamento:**")
                st.write(f"Datas analisadas: {proc['datas_analisadas']}")
                st.write(f"Datas OK: {proc['datas_ok']}")

def pagina_conta():
    """Página de conta do usuário"""
    user_data = st.session_state.user_data
    
    st.markdown('<p class="main-header">👤 Minha Conta</p>', unsafe_allow_html=True)
    
    # Informações da conta
    st.markdown("### 📋 Informações da Conta")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**Empresa:**")
        st.write(user_data['empresa'])
        
        st.markdown("**Usuário:**")
        st.write(user_data['username'])
        
        st.markdown("**Email:**")
        st.write(user_data['email'])
    
    with col2:
        st.markdown("**Plano:**")
        st.write('⭐ Premium' if user_data['plano'] == 'premium' else '🆓 Gratuito')
        
        st.markdown("**Conta criada em:**")
        data_criacao = datetime.fromisoformat(user_data['data_criacao'])
        st.write(data_criacao.strftime('%d/%m/%Y'))
        
        st.markdown("**Total de processamentos:**")
        st.write(user_data['processamentos_realizados'])
    
    st.markdown("---")
    
    # Plano atual
    st.markdown("### 💎 Seu Plano")
    
    if user_data['plano'] == 'gratuito':
        st.markdown("""
        <div class="info-box">
            <h4>🆓 Plano Gratuito</h4>
            <p>✓ 5 processamentos por mês</p>
            <p>✓ Todos os recursos básicos</p>
            <p>✓ Histórico de processamentos</p>
        </div>
        """, unsafe_allow_html=True)
        
        st.markdown("""
        <div class="premium-box">
            <h4>⭐ Atualize para Premium</h4>
            <p>✓ Processamentos ilimitados</p>
            <p>✓ Suporte prioritário</p>
            <p>✓ Histórico completo</p>
            <p>✓ API de integração</p>
            <p><strong>Apenas R$ 97/mês</strong></p>
        </div>
        """, unsafe_allow_html=True)
        
        if st.button("⭐ Assinar Premium", type="primary"):
            st.info("Entre em contato: contato@cruzamentofinanceiro.com.br")
    
    else:
        st.markdown("""
        <div class="premium-box">
            <h4>⭐ Plano Premium Ativo</h4>
            <p>✓ Processamentos ilimitados</p>
            <p>✓ Suporte prioritário</p>
            <p>✓ Histórico completo</p>
            <p>✓ API de integração</p>
        </div>
        """, unsafe_allow_html=True)

# ==================== MAIN ====================

def main():
    """Função principal"""
    
    # Inicializar session state
    if 'logged_in' not in st.session_state:
        st.session_state.logged_in = False
    if 'user_data' not in st.session_state:
        st.session_state.user_data = None
    
    # Roteamento
    if not st.session_state.logged_in:
        pagina_login()
    else:
        pagina_principal()

if __name__ == "__main__":
    main()
