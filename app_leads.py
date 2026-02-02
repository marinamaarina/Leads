"""
🏭 Extrator de Leads - Industrial & Agronegócio
Aplicação Streamlit para extração semanal de leads

Execute com: streamlit run app_leads.py
"""
import streamlit as st
import requests
import time
import random
import json
import re
import os
from datetime import datetime, timedelta
from pathlib import Path
from collections import Counter
from io import BytesIO

# Verificar/instalar openpyxl
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    st.error("Instalando openpyxl... Recarregue a página após a instalação.")
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    st.rerun()

# ============================================================
# CONFIGURAÇÃO DA PÁGINA
# ============================================================
st.set_page_config(
    page_title="Extrator de Leads",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS customizado
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1F4E79;
        margin-bottom: 0;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #666;
        margin-top: 0;
    }
    .metric-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 20px;
        border-radius: 10px;
        color: white;
        text-align: center;
    }
    .success-box {
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 8px;
        padding: 15px;
        margin: 10px 0;
    }
    .info-box {
        background-color: #e7f3ff;
        border: 1px solid #b8daff;
        border-radius: 8px;
        padding: 15px;
        margin: 10px 0;
    }
    .stProgress > div > div > div > div {
        background-color: #1F4E79;
    }
</style>
""", unsafe_allow_html=True)

# ============================================================
# CONSTANTES E CONFIGURAÇÕES
# ============================================================

DIVISOES_AGRO = {"01", "02", "03"}
DIVISOES_INDUSTRIAL = {str(i).zfill(2) for i in range(10, 34)}

CNAES_AGRO = [
    "0111801", "0111802", "0115600", "0113000", "0151201", "0151202",
    "0155501", "0155502", "0161001", "1011201", "1012101", "1041400",
    "1061901", "1071600", "1033301", "2013400", "2833000",
]

CNAES_INDUSTRIAL = [
    "2910701", "2920401", "2421100", "2424501", "2451200", "2710401",
    "2621300", "2751100", "2211100", "2320600", "1710900", "2021500",
    "2063100", "2941700", "1099699", "2812700", "1113502",
]

# ============================================================
# FUNÇÕES UTILITÁRIAS
# ============================================================

def classificar_setor(cnae_codigo):
    """Retorna 'Agronegócio', 'Industrial' ou None"""
    if not cnae_codigo:
        return None
    codigo = re.sub(r'\D', '', str(cnae_codigo))
    if len(codigo) < 2:
        return None
    divisao = codigo[:2]
    if divisao in DIVISOES_AGRO:
        return "Agronegócio"
    if divisao in DIVISOES_INDUSTRIAL:
        return "Industrial"
    return None


def cnae_eh_alvo(cnae_codigo, incluir_agro=True, incluir_ind=True):
    setor = classificar_setor(cnae_codigo)
    if setor == "Agronegócio" and incluir_agro:
        return True
    if setor == "Industrial" and incluir_ind:
        return True
    return False


def formatar_cnpj(cnpj):
    c = re.sub(r'\D', '', str(cnpj))
    if len(c) == 14:
        return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:14]}"
    return cnpj


def formatar_telefone(ddd, numero):
    if not ddd or not numero:
        return ""
    d, n = str(ddd).strip(), str(numero).strip()
    if len(n) == 9:
        return f"({d}) {n[:5]}-{n[5:]}"
    elif len(n) == 8:
        return f"({d}) {n[:4]}-{n[4:]}"
    return f"({d}) {n}"


# ============================================================
# FUNÇÕES DE API
# ============================================================

def pesquisar_cnpjws(cnae, uf):
    """Pesquisa empresas por CNAE e UF no CNPJ.ws"""
    try:
        r = requests.get(
            "https://publica.cnpj.ws/cnpj",
            params={"cnaes": cnae, "uf": uf, "situacao_cadastral": "ATIVA", "pagina": 1},
            timeout=15,
            headers={"Accept": "application/json"}
        )
        if r.status_code == 200:
            data = r.json()
            return data if isinstance(data, list) else data.get("estabelecimentos", data.get("cnpjs", []))
        elif r.status_code == 429:
            time.sleep(25)
    except:
        pass
    return []


def consultar_brasilapi(cnpj):
    """Consulta detalhes via BrasilAPI"""
    c = re.sub(r'\D', '', str(cnpj))
    try:
        r = requests.get(f"https://brasilapi.com.br/api/cnpj/v1/{c}", timeout=12)
        if r.status_code == 200:
            d = r.json()
            tel_raw = str(d.get("ddd_telefone_1", "")).strip()
            telefone = ""
            if tel_raw and len(tel_raw) >= 10:
                telefone = formatar_telefone(tel_raw[:2], tel_raw[2:])
            
            return {
                "cnpj": d.get("cnpj", c),
                "razao_social": d.get("razao_social", ""),
                "nome_fantasia": d.get("nome_fantasia", "") or "",
                "cnae": str(d.get("cnae_fiscal", "")),
                "desc_cnae": d.get("cnae_fiscal_descricao", ""),
                "uf": d.get("uf", ""),
                "municipio": d.get("municipio", ""),
                "telefone": telefone,
                "situacao": d.get("descricao_situacao_cadastral", ""),
                "fonte": "BrasilAPI",
            }
    except:
        pass
    return None


def consultar_opencnpj(cnpj):
    """Consulta detalhes via OpenCNPJ"""
    c = re.sub(r'\D', '', str(cnpj))
    try:
        r = requests.get(f"https://api.opencnpj.org/{c}", timeout=12)
        if r.status_code == 200:
            d = r.json()
            telefones = d.get("telefones", [])
            tel = ""
            if telefones:
                t = telefones[0]
                tel = formatar_telefone(t.get("ddd", ""), t.get("numero", ""))
            
            return {
                "cnpj": d.get("cnpj", c),
                "razao_social": d.get("razao_social", ""),
                "nome_fantasia": d.get("nome_fantasia", "") or "",
                "cnae": str(d.get("cnae_principal", "")),
                "desc_cnae": "",
                "uf": d.get("uf", ""),
                "municipio": d.get("municipio", ""),
                "telefone": tel,
                "situacao": d.get("situacao_cadastral", ""),
                "fonte": "OpenCNPJ",
            }
    except:
        pass
    return None


def consultar_cnpja(cnpj):
    """Consulta detalhes via CNPJá Open"""
    c = re.sub(r'\D', '', str(cnpj))
    try:
        r = requests.get(f"https://open.cnpja.com/office/{c}", timeout=12)
        if r.status_code == 200:
            d = r.json()
            company = d.get("company", {})
            activity = d.get("mainActivity", {})
            address = d.get("address", {})
            phones = d.get("phones", [])
            status = d.get("status", {})
            
            tel = ""
            if phones:
                p = phones[0]
                tel = formatar_telefone(p.get("area", ""), p.get("number", ""))
            
            return {
                "cnpj": str(d.get("taxId", c)),
                "razao_social": company.get("name", ""),
                "nome_fantasia": d.get("alias", "") or "",
                "cnae": str(activity.get("id", "")),
                "desc_cnae": activity.get("text", ""),
                "uf": address.get("state", ""),
                "municipio": address.get("city", ""),
                "telefone": tel,
                "situacao": status.get("text", ""),
                "fonte": "CNPJá",
            }
    except:
        pass
    return None


def consultar_com_fallback(cnpj):
    """Tenta múltiplas APIs com fallback"""
    apis = [
        ("BrasilAPI", consultar_brasilapi),
        ("OpenCNPJ", consultar_opencnpj),
        ("CNPJá", consultar_cnpja),
    ]
    random.shuffle(apis)
    
    for nome, func in apis:
        resultado = func(cnpj)
        if resultado and resultado.get("razao_social"):
            return resultado
        time.sleep(0.3)
    
    return None


# ============================================================
# GERAÇÃO DO EXCEL
# ============================================================

def gerar_excel_em_memoria(leads):
    """Gera planilha Excel e retorna como bytes"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Leads"
    
    # Estilos
    h_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    h_fill = PatternFill("solid", fgColor="1F4E79")
    h_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    d_font = Font(name="Arial", size=10)
    c_align = Alignment(horizontal="center", vertical="center")
    d_align = Alignment(vertical="center")
    agro_fill = PatternFill("solid", fgColor="E2EFDA")
    ind_fill = PatternFill("solid", fgColor="D6E4F0")
    borda = Border(
        left=Side(style="thin", color="B0B0B0"),
        right=Side(style="thin", color="B0B0B0"),
        top=Side(style="thin", color="B0B0B0"),
        bottom=Side(style="thin", color="B0B0B0"),
    )
    
    # Título
    ws.merge_cells("A1:J1")
    t = ws["A1"]
    t.value = "LEADS — Setor Industrial & Agronegócio | SP, MG, PR"
    t.font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 38
    
    # Subtítulo
    ws.merge_cells("A2:J2")
    s = ws["A2"]
    data_str = datetime.now().strftime('%d/%m/%Y %H:%M')
    s.value = f"Total: {len(leads)} leads  |  Gerado: {data_str}  |  Fonte: Dados públicos CNPJ"
    s.font = Font(name="Arial", size=10, italic=True, color="666666")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 8
    
    # Cabeçalhos
    headers = ["#", "CNPJ", "Razão Social", "Nome Fantasia", "Setor",
               "CNAE", "Atividade", "UF", "Município", "Telefone"]
    ws.row_dimensions[4].height = 32
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = h_font
        cell.fill = h_fill
        cell.alignment = h_align
        cell.border = borda
    
    # Dados
    for idx, lead in enumerate(leads):
        row = idx + 5
        setor = lead.get("setor", "")
        
        dados = [
            idx + 1,
            formatar_cnpj(lead.get("cnpj", "")),
            lead.get("razao_social", ""),
            lead.get("nome_fantasia", ""),
            setor or "",
            lead.get("cnae", ""),
            lead.get("desc_cnae", ""),
            lead.get("uf", ""),
            lead.get("municipio", ""),
            lead.get("telefone", ""),
        ]
        
        fill = agro_fill if setor == "Agronegócio" else ind_fill
        
        for col, valor in enumerate(dados, 1):
            cell = ws.cell(row=row, column=col, value=valor)
            cell.font = d_font
            cell.border = borda
            cell.fill = fill
            cell.alignment = c_align if col in (1, 5, 6, 8) else d_align
        
        ws.row_dimensions[row].height = 22
    
    # Largura das colunas
    widths = [5, 22, 48, 32, 14, 10, 40, 5, 28, 18]
    for i, w in enumerate(widths):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:J{4 + len(leads)}"
    
    # ---- ABA RESUMO ----
    ws2 = wb.create_sheet("Resumo")
    ws2.merge_cells("A1:D1")
    ws2["A1"].value = "RESUMO DOS LEADS"
    ws2["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    ws2.row_dimensions[1].height = 35
    
    stats = Counter((l.get("uf", "?"), l.get("setor", "?")) for l in leads)
    
    for col, h in enumerate(["Estado", "Setor", "Qtd", "% Total"], 1):
        cell = ws2.cell(row=3, column=col, value=h)
        cell.font = h_font
        cell.fill = h_fill
        cell.alignment = h_align
        cell.border = borda
    
    row = 4
    total = len(leads)
    for (uf, setor) in sorted(stats.keys()):
        count = stats[(uf, setor)]
        fill = agro_fill if setor == "Agronegócio" else ind_fill
        for col, val in enumerate([uf, setor, count, count/total if total else 0], 1):
            cell = ws2.cell(row=row, column=col, value=val)
            cell.border = borda
            cell.fill = fill
            cell.font = d_font
            cell.alignment = c_align
            if col == 4:
                cell.number_format = "0.0%"
        row += 1
    
    ws2.cell(row=row, column=1, value="TOTAL").font = Font(bold=True)
    ws2.cell(row=row, column=3, value=total).font = Font(bold=True)
    for c in range(1, 5):
        ws2.cell(row=row, column=c).border = borda
    
    for col, w in zip("ABCD", [12, 16, 10, 12]):
        ws2.column_dimensions[col].width = w
    
    # Salvar em memória
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ============================================================
# HISTÓRICO (Session State)
# ============================================================

def carregar_historico():
    if "historico_cnpjs" not in st.session_state:
        st.session_state.historico_cnpjs = set()
    return st.session_state.historico_cnpjs


def salvar_no_historico(cnpjs):
    if "historico_cnpjs" not in st.session_state:
        st.session_state.historico_cnpjs = set()
    for cnpj in cnpjs:
        st.session_state.historico_cnpjs.add(re.sub(r'\D', '', str(cnpj)))


def limpar_historico():
    st.session_state.historico_cnpjs = set()


# ============================================================
# MOTOR DE BUSCA PRINCIPAL
# ============================================================

def buscar_leads(meta, estados, incluir_agro, incluir_ind, delay, progress_bar, status_text):
    """Busca leads com atualização de progresso visual"""
    leads = []
    cnpjs_sessao = set()
    historico = carregar_historico()
    
    # Preparar CNAEs
    todos_cnaes = []
    if incluir_agro:
        todos_cnaes.extend(CNAES_AGRO)
    if incluir_ind:
        todos_cnaes.extend(CNAES_INDUSTRIAL)
    
    random.shuffle(todos_cnaes)
    
    total_combinacoes = len(todos_cnaes) * len(estados)
    combinacao_atual = 0
    
    for cnae in todos_cnaes:
        if len(leads) >= meta:
            break
        
        for uf in estados:
            if len(leads) >= meta:
                break
            
            combinacao_atual += 1
            progress_bar.progress(min(len(leads) / meta, 0.99))
            status_text.text(f"🔎 Buscando CNAE {cnae} em {uf}... ({len(leads)}/{meta} leads)")
            
            # Buscar lista de CNPJs
            resultados = pesquisar_cnpjws(cnae, uf)
            
            if not resultados:
                time.sleep(delay)
                continue
            
            for item in resultados[:10]:
                if len(leads) >= meta:
                    break
                
                # Extrair CNPJ
                cnpj = None
                if isinstance(item, dict):
                    cnpj = item.get("cnpj", item.get("estabelecimento", {}).get("cnpj", ""))
                elif isinstance(item, str):
                    cnpj = item
                
                if not cnpj:
                    continue
                
                cnpj_limpo = re.sub(r'\D', '', str(cnpj))
                
                # Verificar duplicatas
                if cnpj_limpo in cnpjs_sessao or cnpj_limpo in historico:
                    continue
                
                # Consultar detalhes
                detalhes = consultar_com_fallback(cnpj_limpo)
                if not detalhes:
                    continue
                
                # Validar filtros
                if detalhes.get("uf", "") not in estados:
                    continue
                if not cnae_eh_alvo(detalhes.get("cnae", ""), incluir_agro, incluir_ind):
                    continue
                situacao = str(detalhes.get("situacao", "")).upper()
                if "ATIVA" not in situacao and situacao != "":
                    continue
                
                # Adicionar setor
                detalhes["setor"] = classificar_setor(detalhes.get("cnae", ""))
                
                leads.append(detalhes)
                cnpjs_sessao.add(cnpj_limpo)
                
                # Atualizar progresso
                progress_bar.progress(min(len(leads) / meta, 0.99))
                status_text.text(f"✅ {detalhes['setor']} | {detalhes['razao_social'][:40]} ({len(leads)}/{meta})")
                
                time.sleep(delay)
            
            time.sleep(delay * 2)
    
    # Salvar no histórico
    salvar_no_historico([l.get("cnpj") for l in leads])
    
    progress_bar.progress(1.0)
    return leads


# ============================================================
# INTERFACE STREAMLIT
# ============================================================

def main():
    # Header
    st.markdown('<p class="main-header">🏭 Extrator de Leads</p>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Industrial & Agronegócio | SP, MG, PR</p>', unsafe_allow_html=True)
    st.markdown("---")
    
    # Sidebar - Configurações
    with st.sidebar:
        st.header("⚙️ Configurações")
        
        meta_leads = st.number_input(
            "Quantidade de leads",
            min_value=10,
            max_value=500,
            value=200,
            step=10,
            help="Quantos leads você deseja extrair"
        )
        
        st.subheader("📍 Estados")
        col1, col2, col3 = st.columns(3)
        with col1:
            inc_sp = st.checkbox("SP", value=True)
        with col2:
            inc_mg = st.checkbox("MG", value=True)
        with col3:
            inc_pr = st.checkbox("PR", value=True)
        
        estados_selecionados = []
        if inc_sp: estados_selecionados.append("SP")
        if inc_mg: estados_selecionados.append("MG")
        if inc_pr: estados_selecionados.append("PR")
        
        st.subheader("🏢 Setores")
        incluir_agro = st.checkbox("Agronegócio", value=True, help="Divisões CNAE 01-03")
        incluir_industrial = st.checkbox("Industrial", value=True, help="Divisões CNAE 10-33")
        
        st.subheader("⏱️ Velocidade")
        delay = st.slider(
            "Delay entre requisições (s)",
            min_value=0.5,
            max_value=3.0,
            value=1.2,
            step=0.1,
            help="Menor = mais rápido, mas pode ser bloqueado"
        )
        
        st.markdown("---")
        
        # Histórico
        historico = carregar_historico()
        st.caption(f"📋 Histórico: {len(historico)} CNPJs")
        if st.button("🗑️ Limpar histórico", use_container_width=True):
            limpar_historico()
            st.success("Histórico limpo!")
            st.rerun()
        
        st.markdown("---")
        st.caption("Desenvolvido com ❤️")
        st.caption("Dados: Receita Federal (públicos)")
    
    # Área principal
    col_main, col_info = st.columns([2, 1])
    
    with col_main:
        # Validação
        if not estados_selecionados:
            st.warning("⚠️ Selecione pelo menos um estado!")
            return
        if not incluir_agro and not incluir_industrial:
            st.warning("⚠️ Selecione pelo menos um setor!")
            return
        
        # Resumo da configuração
        st.markdown(f"""
        <div class="info-box">
            <b>📋 Configuração atual:</b><br>
            • Meta: <b>{meta_leads}</b> leads<br>
            • Estados: <b>{', '.join(estados_selecionados)}</b><br>
            • Setores: <b>{'Agronegócio' if incluir_agro else ''}{' e ' if incluir_agro and incluir_industrial else ''}{'Industrial' if incluir_industrial else ''}</b>
        </div>
        """, unsafe_allow_html=True)
        
        # Botão de execução
        if st.button("🚀 EXTRAIR LEADS", type="primary", use_container_width=True):
            st.markdown("---")
            
            # Containers de progresso
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            with st.spinner("Iniciando extração..."):
                inicio = datetime.now()
                
                leads = buscar_leads(
                    meta=meta_leads,
                    estados=estados_selecionados,
                    incluir_agro=incluir_agro,
                    incluir_ind=incluir_industrial,
                    delay=delay,
                    progress_bar=progress_bar,
                    status_text=status_text
                )
                
                duracao = datetime.now() - inicio
            
            status_text.empty()
            
            if leads:
                # Salvar na session state para exibição
                st.session_state.leads_resultado = leads
                st.session_state.duracao = duracao
                
                st.success(f"✅ **{len(leads)} leads** extraídos em {duracao}")
                
                # Gerar Excel
                excel_data = gerar_excel_em_memoria(leads)
                nome_arquivo = f"leads_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
                
                st.download_button(
                    label="📥 BAIXAR PLANILHA EXCEL",
                    data=excel_data,
                    file_name=nome_arquivo,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )
            else:
                st.error("❌ Nenhum lead encontrado. Tente aumentar o delay ou verificar sua conexão.")
    
    with col_info:
        st.subheader("📊 Estatísticas")
        
        if "leads_resultado" in st.session_state and st.session_state.leads_resultado:
            leads = st.session_state.leads_resultado
            
            # Métricas
            stats_uf = Counter(l.get("uf") for l in leads)
            stats_setor = Counter(l.get("setor") for l in leads)
            
            st.metric("Total de Leads", len(leads))
            
            st.markdown("**Por Estado:**")
            for uf in sorted(stats_uf.keys()):
                st.write(f"• {uf}: **{stats_uf[uf]}**")
            
            st.markdown("**Por Setor:**")
            for setor in sorted(stats_setor.keys()):
                cor = "🟢" if setor == "Agronegócio" else "🔵"
                st.write(f"{cor} {setor}: **{stats_setor[setor]}**")
            
            if "duracao" in st.session_state:
                st.caption(f"⏱️ Duração: {st.session_state.duracao}")
        else:
            st.info("Execute uma extração para ver as estatísticas")
    
    # Tabela de resultados
    if "leads_resultado" in st.session_state and st.session_state.leads_resultado:
        st.markdown("---")
        st.subheader("📋 Leads Extraídos")
        
        leads = st.session_state.leads_resultado
        
        # Preparar dados para exibição
        dados_tabela = []
        for i, lead in enumerate(leads, 1):
            dados_tabela.append({
                "#": i,
                "CNPJ": formatar_cnpj(lead.get("cnpj", "")),
                "Razão Social": lead.get("razao_social", "")[:50],
                "Setor": lead.get("setor", ""),
                "UF": lead.get("uf", ""),
                "Município": lead.get("municipio", ""),
                "Telefone": lead.get("telefone", ""),
            })
        
        # Filtros
        col_f1, col_f2 = st.columns(2)
        with col_f1:
            filtro_setor = st.multiselect(
                "Filtrar por setor",
                options=list(set(l.get("setor") for l in leads)),
                default=list(set(l.get("setor") for l in leads))
            )
        with col_f2:
            filtro_uf = st.multiselect(
                "Filtrar por estado",
                options=list(set(l.get("uf") for l in leads)),
                default=list(set(l.get("uf") for l in leads))
            )
        
        # Aplicar filtros
        dados_filtrados = [
            d for d in dados_tabela
            if d["Setor"] in filtro_setor and d["UF"] in filtro_uf
        ]
        
        st.dataframe(
            dados_filtrados,
            use_container_width=True,
            hide_index=True,
            height=400
        )
        
        st.caption(f"Exibindo {len(dados_filtrados)} de {len(leads)} leads")


# ============================================================
# EXECUÇÃO
# ============================================================

if __name__ == "__main__":
    main()
