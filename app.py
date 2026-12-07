import streamlit as st
import streamlit.components.v1 as components
import gspread
import pandas as pd
import json
import re
import os
import io
import unicodedata
import random
from datetime import datetime, timezone, timedelta
from docxtpl import DocxTemplate

st.set_page_config(
    page_title="Sistema de Matrícula — E.E. Raimundo Ribeiro da Costa",
    page_icon="icone_matriculas.png",
    layout="wide"
)

# ==========================================
# ESTILO VISUAL
# ==========================================
st.markdown("""
<style>
    div[data-testid="stWidgetLabel"] p {
        font-weight: 700 !important;
        font-size: 0.92rem !important;
        letter-spacing: 0.02em;
        margin-bottom: 4px !important;
    }
    div[data-baseweb="input"]:not(:has(input:disabled)) > div,
    div[data-baseweb="select"]:not(:has(input:disabled)) > div {
        border: 2px solid #2563eb !important;
        background-color: rgba(37, 99, 235, 0.06) !important;
        border-radius: 8px !important;
        transition: all 0.2s ease;
    }
    div[data-baseweb="input"]:not(:has(input:disabled)) > div:focus-within,
    div[data-baseweb="select"]:not(:has(input:disabled)) > div:focus-within {
        border-color: #1d4ed8 !important;
        background-color: rgba(37, 99, 235, 0.12) !important;
        box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.22) !important;
    }
    div[data-baseweb="input"]:has(input:disabled) > div {
        border: 1.5px solid #475569 !important;
        background-color: #1e293b !important;
        border-radius: 8px !important;
    }
    input:disabled {
        color: #f8fafc !important;
        -webkit-text-fill-color: #f8fafc !important;
        opacity: 1 !important;
        font-weight: 600 !important;
    }
    div[data-testid="stMetric"] {
        background-color: rgba(37, 99, 235, 0.06);
        border: 1px solid rgba(37, 99, 235, 0.25);
        border-left: 5px solid #2563eb;
        padding: 14px 18px;
        border-radius: 10px;
    }
    div[data-testid="stAlert"] {
        border-radius: 8px !important;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# TELA DE LOGIN / PROTEÇÃO DE ACESSO
# ==========================================
if "autenticado" not in st.session_state:
    st.session_state["autenticado"] = False

if not st.session_state["autenticado"]:
    st.title("🔐 Acesso Restrito — Secretaria Escolar")
    st.info("Digite a senha da secretaria para acessar o Sistema de Matrículas.")
    with st.form("form_login"):
        senha_digitada = st.text_input("Senha de Acesso:", type="password")
        if st.form_submit_button("Entrar", type="primary"):
            senha_correta = st.secrets.get("senha_acesso", "admin123")
            if senha_digitada == senha_correta:
                st.session_state["autenticado"] = True
                st.rerun()
            else:
                st.error("❌ Senha incorreta. Tente novamente.")
    st.stop()

# ==========================================
# CONEXÃO E COLUNAS DA PLANILHA (A até DH = 112 colunas)
# ==========================================
@st.cache_resource
def conectar_planilha():
    creds_dict = json.loads(st.secrets["gcp_json"])
    client = gspread.service_account_from_dict(creds_dict)
    return client.open("base_matriculas_ficha_completa")

COLUNAS_BASE = [
    "ID EDUCACENSO", "TURMA", "TURNO", "NOME DO ALUNO", "CPF",
    "DATA NASCIMENTO", "IDADE", "NOME DA MÃE", "SITUAÇÃO",
    "Data da Confirmação", "TURNO Q VAI ESTURDAR",
    "Protocolo de Atendimento", "NO SIGEP"
]

COLUNAS_FICHA = [
    "NIS_ALUNO", "EH_GEMEO", "SEXO", "GENERO", "USA_PRE_NOME_SOCIAL", "PRE_NOME_SOCIAL",
    "RACA_COR", "ETNIA_POVO", "NOME_RESPONSAVEL", "EMAIL_RESPONSAVEL", "PARENTESCO_RESPONSAVEL",
    "CPF_MAE", "PROFISSAO_MAE", "NOME_PAI", "CPF_PAI", "PROFISSAO_PAI",
    "NACIONALIDADE", "PAIS_ORIGEM", "CIDADE_NASCIMENTO", "ESTADO_NASCIMENTO",
    "COMUNIDADE_QUILOMBOLA", "COMUNIDADE_RIBEIRINHA", "COMUNIDADE_INDIGENA",
    "POSSUI_IDENTIDADE", "NUMERO_IDENTIDADE", "COMPLEMENTO_IDENTIDADE", "ORGAO_EMISSOR_RG",
    "UF_RG", "DATA_EXPEDICAO_RG", "TIPO_CERTIDAO", "NUMERO_CERTIDAO", "LIVRO_CERTIDAO",
    "FOLHA_CERTIDAO", "DATA_EMISSAO_CERTIDAO", "MATRICULA_REGISTRO_CIVIL", "NOME_CARTORIO",
    "MUNICIPIO_CARTORIO", "UF_CARTORIO", "LOCALIZACAO_ZONA", "ENDERECO", "NUMERO_RESIDENCIA",
    "COMPLEMENTO_ENDERECO", "CEP", "BAIRRO", "MUNICIPIO_ENDERECO", "UNIDADE_CONSUMIDORA",
    "CONTATO_1", "CONTATO_2", "MAO_ESCRITA", "NECESSITA_AEE", "APOIO_PEDAGOGICO_TIPO",
    "POSSUI_DEFICIENCIA", "TIPO_DEFICIENCIA", "TRANSTORNO_GLOBAL_DESENV", "ALTAS_HABILIDADES",
    "TRANSTORNO_APRENDIZAGEM", "POSSUI_LAUDO_MEDICO", "TIPO_SANGUINEO", "POSSUI_ALERGIA",
    "QUAL_ALERGIA", "POSSUI_RESTRICAO_ALIMENTAR", "QUAL_RESTRICAO_ALIMENTAR",
    "INTOLERANCIA_LACTOSE", "QUAL_LACTOSE", "INTOLERANCIA_GLUTEN", "QUAL_GLUTEN",
    "HIPERTENSAO_ARTERIAL", "QUAL_HIPERTENSAO", "APRESENTA_OBESIDADE", "QUAL_OBESIDADE",
    "EH_DIABETICO", "QUAL_DIABETES", "FAZ_USO_INSULINA", "EH_ASMATICO",
    "USA_MEDICAMENTO_CONTROLADO", "QUAL_MEDICAMENTO_CONTROLADO", "ATENDIDO_BPC",
    "ATENDIDO_PBF", "PARTICIPA_SABERES_EJA", "ATENDIDO_PETI", "ALUNO_PPL",
    "REEDUCACAO_PSICOMOTORA", "PROGRAMA_JOVEM_APRENDIZ", "PARTICIPA_POLO_ESPORTIVO",
    "CUMPRE_MSE", "TIPO_MSE", "MUNICIPIO_OFERECE_TRANSPORTE", "PODER_PUBLICO_TRANSPORTE",
    "UTILIZA_TRANSPORTE_ESCOLAR", "PERCURSO_TRANSPORTE", "TIPO_VEICULO_TRANSPORTE",
    "PROCEDENCIA_OUTRA_REDE", "NOME_ESCOLA_ANTERIOR", "NIVEL_ENSINO", "SERIE_ETAPA_SEMESTRE",
    "ANO_ATUAL", "SERIE_ATUAL", "CURSO_ATUAL", "TURMA_ATUAL", "PROCEDENCIA_ATUAL",
    "SITUACAO_MATRICULA_FICHA"
]

TODAS_COLUNAS = COLUNAS_BASE + COLUNAS_FICHA
TOTAL_COLS = len(TODAS_COLUNAS)

@st.cache_data(ttl=60, show_spinner="Carregando dados da secretaria...")
def carregar_dados_planilha():
    spreadsheet = conectar_planilha()
    sheet = spreadsheet.sheet1
    valores_brutos = sheet.get_all_values()
    if len(valores_brutos) > 1:
        linhas_padronizadas = []
        for idx, linha in enumerate(valores_brutos[1:], start=2):
            linha_ajustada = (linha + [""] * TOTAL_COLS)[:TOTAL_COLS]
            linha_ajustada.append(idx)
            linhas_padronizadas.append(linha_ajustada)
        return pd.DataFrame(linhas_padronizadas, columns=TODAS_COLUNAS + ["_LINHA_SHEET"])
    return pd.DataFrame(columns=TODAS_COLUNAS + ["_LINHA_SHEET"])

@st.cache_data(ttl=60)
def carregar_vagas_turnos():
    spreadsheet = conectar_planilha()
    vagas_padrao = {"MANHÃ": 0, "TARDE": 0, "NOITE": 0}
    try:
        aba_vagas = spreadsheet.worksheet("config_vagas")
        registros = aba_vagas.get_all_values()
        for linha in registros[1:]:
            if len(linha) >= 2:
                turno_nome = str(linha[0]).strip().upper()
                if turno_nome in vagas_padrao:
                    try:
                        vagas_padrao[turno_nome] = int(linha[1])
                    except ValueError:
                        vagas_padrao[turno_nome] = 0
    except gspread.WorksheetNotFound:
        aba_vagas = spreadsheet.add_worksheet(title="config_vagas", rows="10", cols="2")
        aba_vagas.append_row(["TURNO", "TOTAL_VAGAS"])
        aba_vagas.append_rows([["MANHÃ", 0], ["TARDE", 0], ["NOITE", 0]])
    except Exception:
        pass
    return vagas_padrao

def salvar_vagas_turnos(spreadsheet, v_manha, v_tarde, v_noite):
    try:
        aba_vagas = spreadsheet.worksheet("config_vagas")
    except gspread.WorksheetNotFound:
        aba_vagas = spreadsheet.add_worksheet(title="config_vagas", rows="10", cols="2")
    aba_vagas.clear()
    aba_vagas.append_row(["TURNO", "TOTAL_VAGAS"])
    aba_vagas.append_rows([
        ["MANHÃ", int(v_manha)],
        ["TARDE", int(v_tarde)],
        ["NOITE", int(v_noite)]
    ])

# ==========================================
# FUNÇÕES UTILITÁRIAS, VALIDAÇÕES E WORD (.DOCX)
# ==========================================
def remover_acentos(texto):
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(texto))
    return "".join([c for c in nfkd if not unicodedata.combining(c)]).upper().strip()

def limpar_digitos(valor):
    return re.sub(r"\D", "", str(valor))

def formatar_cpf(valor):
    digitos = limpar_digitos(valor)
    if not digitos:
        return ""
    digitos = digitos.zfill(11)[:11]
    return f"{digitos[:3]}.{digitos[3:6]}.{digitos[6:9]}-{digitos[9:]}"

def validar_cpf(cpf_str):
    digitos = limpar_digitos(cpf_str)
    if not digitos:
        return True
    if len(digitos) != 11 or digitos == digitos[0] * 11:
        return False
    soma1 = sum(int(digitos[i]) * (10 - i) for i in range(9))
    d1 = (soma1 * 10 % 11) % 10
    soma2 = sum(int(digitos[i]) * (11 - i) for i in range(10))
    d2 = (soma2 * 10 % 11) % 10
    return digitos[-2:] == f"{d1}{d2}"

def formatar_data_br(valor):
    digitos = limpar_digitos(valor)
    if len(digitos) == 8:
        return f"{digitos[:2]}/{digitos[2:4]}/{digitos[4:]}"
    return str(valor).strip()

def calcular_idade(data_nasc_str, data_ref):
    data_fmt = formatar_data_br(data_nasc_str)
    try:
        nasc = datetime.strptime(data_fmt, "%d/%m/%Y")
        idade = data_ref.year - nasc.year - ((data_ref.month, data_ref.day) < (nasc.month, nasc.day))
        return str(idade) if 0 <= idade <= 120 else ""
    except ValueError:
        return ""

def gerar_protocolo_unico(agora_br):
    sufixo = random.randint(10, 99)
    return f"{agora_br.strftime('%d%m%Y%H%M%S')}166{sufixo}"

def _chk(condicao):
    return "(X)" if condicao else "( )"

def gerar_docx_ficha(dados_dict):
    if not os.path.exists("modelo_ficha.docx"):
        return None
    doc = DocxTemplate("modelo_ficha.docx")
    g = lambda k: str(dados_dict.get(k, "")).strip()
    gu = lambda k: g(k).upper()

    contexto = {
        "id_educacenso": g("ID EDUCACENSO"),
        "nis_aluno": g("NIS_ALUNO"),
        "nome_aluno": gu("NOME DO ALUNO"),

def gerar_texto_comprovante(nome, cpf, turma, turno, situacao, data_conf, protocolo, sigep):
    return (
        "====================================================\n"
        "       COMPROVANTE DE CONFIRMAÇÃO DE MATRÍCULA      \n"
        "====================================================\n"
        f"PROTOCOLO: {protocolo}\n"
        f"DATA DA CONFIRMAÇÃO: {data_conf}\n"
        f"SITUAÇÃO: {situacao}\n"
        "----------------------------------------------------\n"
        f"ALUNO(A): {nome}\n"
        f"CPF: {cpf or 'NÃO INFORMADO'}\n"
        f"TURMA ANTERIOR: {turma}\n"
        f"TURNO QUE VAI ESTUDAR: {turno}\n"
        f"STATUS NO SIGEP: {sigep}\n"
        "====================================================\n"
        "Guarde este número de protocolo para acompanhamento.\n"
    )

def exibir_comprovante_e_ficha(dados_dict, chave_unica="comp"):
    nome = dados_dict.get("NOME DO ALUNO", "")
    cpf = dados_dict.get("CPF", "")
    turma = dados_dict.get("TURMA", "")
    turno = dados_dict.get("TURNO Q VAI ESTURDAR", "") or dados_dict.get("TURNO", "")
    situacao = dados_dict.get("SITUAÇÃO", "")
    data_conf = dados_dict.get("Data da Confirmação", "")
    protocolo = dados_dict.get("Protocolo de Atendimento", "")
    sigep = dados_dict.get("NO SIGEP", "")

    texto_comp = gerar_texto_comprovante(nome, cpf, turma, turno, situacao, data_conf, protocolo, sigep)
    html_recibo = f"""
    <div style="font-family: 'Courier New', monospace; border: 2px dashed #334155; padding: 18px; border-radius: 8px; background: #ffffff; color: #0f172a; max-width: 540px;">
        <h3 style="text-align: center; margin: 0 0 10px 0; border-bottom: 1px solid #94a3b8; padding-bottom: 8px;">
            COMPROVANTE DE CONFIRMAÇÃO DE MATRÍCULA
        </h3>
        <p style="margin: 4px 0;"><strong>PROTOCOLO:</strong> {protocolo}</p>
        <p style="margin: 4px 0;"><strong>DATA:</strong> {data_conf} | <strong>SITUAÇÃO:</strong> {situacao}</p>
        <hr style="border: 0; border-top: 1px dashed #cbd5e1; margin: 10px 0;">
        <p style="margin: 4px 0;"><strong>ALUNO(A):</strong> {nome}</p>
        <p style="margin: 4px 0;"><strong>CPF:</strong> {cpf or 'NÃO INFORMADO'}</p>
        <p style="margin: 4px 0;"><strong>TURMA ANTERIOR:</strong> {turma}</p>
        <p style="margin: 4px 0;"><strong>TURNO QUE VAI ESTUDAR:</strong> {turno}</p>
        <p style="margin: 4px 0;"><strong>STATUS SIGEP:</strong> {sigep}</p>
        <hr style="border: 0; border-top: 1px dashed #cbd5e1; margin: 10px 0;">
        <p style="font-size: 12px; text-align: center; margin: 0;">Guarde este comprovante para acompanhamento na secretaria.</p>
        <div style="text-align: center; margin-top: 12px;">
            <button onclick="window.print()" style="background:#2563eb; color:white; border:none; padding:8px 18px; border-radius:6px; cursor:pointer; font-weight:bold;">
                🖨️ Imprimir Comprovante
            </button>
        </div>
    </div>
    """
    components.html(html_recibo, height=340)

    b1, b2 = st.columns(2)
    b1.download_button(
        "⬇️ Baixar Comprovante (.txt)",
        data=texto_comp,
        file_name=f"comprovante_{protocolo}.txt",
        mime="text/plain",
        key=f"dl_txt_{chave_unica}_{protocolo}",
        use_container_width=True
    )

    docx_bytes = gerar_docx_ficha(dados_dict)
    if docx_bytes:
        nome_arq = remover_acentos(nome).replace(" ", "_") or protocolo
        b2.download_button(
            "📄 Baixar Ficha de Matrícula (.docx)",
            data=docx_bytes,
            file_name=f"FICHA_MATRICULA_{nome_arq}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_docx_{chave_unica}_{protocolo}",
            type="primary",
            use_container_width=True
        )
    else:
        b2.warning("⚠️ Suba o arquivo `modelo_ficha.docx` no GitHub para habilitar o download em Word.")

def salvar_comprovante_planilha(spreadsheet, protocolo, data_hora, nome, cpf, turma, turno, situacao, sigep, texto_comp):
    try:
        try:
            aba_comp = spreadsheet.worksheet("comprovantes")
        except gspread.WorksheetNotFound:
            aba_comp = spreadsheet.add_worksheet(title="comprovantes", rows="1000", cols="9")
            aba_comp.append_row([
                "PROTOCOLO", "DATA_HORA_REGISTRO", "NOME_ALUNO", "CPF",
                "TURMA", "TURNO_ESTUDAR", "SITUACAO", "NO_SIGEP", "COMPROVANTE_TEXTO"
            ])
        aba_comp.append_row([protocolo, data_hora, nome, cpf, turma, turno, situacao, sigep, texto_comp])
    except Exception:
        pass

def renderizar_formulario_ficha(dados_iniciais, agora_br, hoje_br, is_novo=False, turmas_existentes=None):
    g = lambda k, padrao="": str(dados_iniciais.get(k, "")).strip() or padrao
    def idx_opt(lista, val, padrao=0):
        v = str(val).strip()
        for i, item in enumerate(lista):
            if item.upper() == v.upper():
                return i
        return padrao

    f_tab1, f_tab2, f_tab3, f_tab4, f_tab5, f_tab6 = st.tabs([
        "1️⃣ Confirmação & Escolaridade",
        "2️⃣ Identificação & Filiação",
        "3️⃣ Origem & Documentos",
        "4️⃣ Endereço & Contatos",
        "5️⃣ Educação Especial & Saúde",
        "6️⃣ Programas & Transporte"
    ])

    # --- ABA 1: CONFIRMAÇÃO E ESCOLARIDADE ---
    with f_tab1:
        st.subheader("Confirmação de Matrícula")
        c1, c2, c3 = st.columns(3)
        op_sit = ["CONFIRMADA", "PENDENTE"]
        situacao = c1.selectbox("SITUAÇÃO *", op_sit, index=idx_opt(op_sit, g("SITUAÇÃO", "CONFIRMADA")))

        sit_ant = g("SITUAÇÃO").upper()
        data_conf_ant = g("Data da Confirmação")
        if situacao == "CONFIRMADA" and sit_ant != "CONFIRMADA":
            data_conf_prev = hoje_br
        else:
            data_conf_prev = data_conf_ant if data_conf_ant else hoje_br
        c2.text_input("Data da Confirmação (Automática)", value=data_conf_prev, disabled=True)

        op_turno = ["MANHÃ", "TARDE", "NOITE"]
        turno_sug = g("TURNO Q VAI ESTURDAR") or g("TURNO")
        turno_estudar = c3.selectbox("TURNO QUE VAI ESTUDAR *", op_turno, index=idx_opt(op_turno, turno_sug))

        c4, c5, c6 = st.columns(3)
        prot_atual = g("Protocolo de Atendimento")
        protocolo_final = prot_atual if prot_atual else gerar_protocolo_unico(agora_br)
        c4.text_input("Protocolo de Atendimento", value=protocolo_final, disabled=True)

        op_sigep = ["PENDENTE", "OK"]
        no_sigep = c5.selectbox("NO SIGEP", op_sigep, index=idx_opt(op_sigep, g("NO SIGEP", "PENDENTE")))
        id_educacenso = c6.text_input("Código INEP / ID EDUCACENSO", value=g("ID EDUCACENSO"))

        st.divider()
        st.subheader("Procedência e Dados Escolares")
        e1, e2, e3 = st.columns(3)
        if is_novo:
            op_turmas = ["NÃO PACTUADO"] + (turmas_existentes or [])
            turma_ant = e1.selectbox("Turma (Ano Anterior)", op_turmas)
        else:
            turma_ant = e1.text_input("Turma (Ano Anterior)", value=g("TURMA"))
        turno_ant = e2.selectbox("Turno (Ano Anterior)", ["MANHÃ", "TARDE", "NOITE", ""], index=idx_opt(["MANHÃ", "TARDE", "NOITE", ""], g("TURNO")))
        proc_outra = e3.selectbox("Procedência de outra rede?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PROCEDENCIA_OUTRA_REDE", "Não")))

        e4, e5, e6 = st.columns(3)
        escola_ant = e4.text_input("Nome da Escola Anterior", value=g("NOME_ESCOLA_ANTERIOR"))
        nivel_ensino = e5.selectbox("Nível de Ensino", ["Ensino Fundamental", "Ensino Médio", "EJA Fundamental", "EJA Médio", ""], index=idx_opt(["Ensino Fundamental", "Ensino Médio", "EJA Fundamental", "EJA Médio", ""], g("NIVEL_ENSINO")))
        serie_etapa = e6.text_input("Série / Etapa / Semestre", value=g("SERIE_ETAPA_SEMESTRE"))

        st.markdown("**Quadro da Turma Atual**")
        t1, t2, t3, t4, t5, t6, t7 = st.columns(7)
        ano_atual = t1.text_input("Ano", value=g("ANO_ATUAL", str(agora_br.year)))
        serie_atual = t2.text_input("Série", value=g("SERIE_ATUAL"))
        curso_atual = t3.text_input("Curso", value=g("CURSO_ATUAL"))
        turno_atual = t4.text_input("Turno", value=g("TURNO_ATUAL"))
        turma_atual = t5.text_input("Turma", value=g("TURMA_ATUAL"))
        proc_atual = t6.text_input("Procedência", value=g("PROCEDENCIA_ATUAL"))
        sit_ficha = t7.text_input("Situação", value=g("SITUACAO_MATRICULA_FICHA"))

    # --- ABA 2: IDENTIFICAÇÃO E FILIAÇÃO ---
    with f_tab2:
        st.subheader("Identificação do Aluno")
        i1, i2, i3 = st.columns([2, 1, 1])
        nome_aluno = i1.text_input("Nome Completo do Aluno *", value=g("NOME DO ALUNO"))
        nis_aluno = i2.text_input("NIS do Aluno", value=g("NIS_ALUNO"))
        eh_gemeo = i3.selectbox("É gêmeo?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("EH_GEMEO", "Não")))

        i4, i5, i6, i7 = st.columns(4)
        data_nasc = i4.text_input("Data Nascimento (DD/MM/AAAA)", value=g("DATA NASCIMENTO"))
        idade_calc = calcular_idade(data_nasc, agora_br) or g("IDADE")
        i5.text_input("Idade (Automática)", value=idade_calc, disabled=True)
        sexo = i6.selectbox("Sexo", ["Masculino", "Feminino"], index=idx_opt(["Masculino", "Feminino"], g("SEXO", "Masculino")))
        genero = i7.text_input("Gênero", value=g("GENERO"))

        i8, i9, i10, i11 = st.columns(4)
        usa_social = i8.selectbox("Utiliza pré-nome social?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("USA_PRE_NOME_SOCIAL", "Não")))
        pre_nome = i9.text_input("Pré-Nome Social", value=g("PRE_NOME_SOCIAL"))
        op_raca = ["Parda", "Branca", "Preta", "Amarela", "Indígena", "Não Declarado"]
        raca_cor = i10.selectbox("Raça / Cor", op_raca, index=idx_opt(op_raca, g("RACA_COR", "Parda")))
        etnia_povo = i11.text_input("Etnia / Povo (se indígena)", value=g("ETNIA_POVO"))

        st.divider()

# ==========================================
# INICIALIZAÇÃO
# ==========================================
try:
    spreadsheet = conectar_planilha()
    sheet = spreadsheet.sheet1
    df = carregar_dados_planilha()
    vagas_turnos = carregar_vagas_turnos()
except Exception as e:
    st.error(f"❌ Erro ao conectar com a planilha: {e}")
    st.stop()

fuso_br = timezone(timedelta(hours=-3))
agora_br = datetime.now(fuso_br)
hoje_br = agora_br.strftime("%d/%m/%Y")
data_hora_br = agora_br.strftime("%d/%m/%Y %H:%M:%S")

st.title("🎓 Sistema de Matrícula Escolar — E.E. Raimundo Ribeiro da Costa")

# ==========================================
# PAINEL DE INDICADORES E CONTADOR DE VAGAS
# ==========================================
total_geral = len(df)
sit_norm = df["SITUAÇÃO"].astype(str).str.strip().str.upper()
mask_conf = sit_norm == "CONFIRMADA"

total_confirmados = int(mask_conf.sum())
total_pendentes = total_geral - total_confirmados

turno_novo = df["TURNO Q VAI ESTURDAR"].astype(str).str.strip().str.upper()
turno_ant = df["TURNO"].astype(str).str.strip().str.upper()
turno_efetivo = turno_novo.where(turno_novo != "", turno_ant)

total_vagas_ofertadas = sum(vagas_turnos.values())
total_vagas_restantes = total_vagas_ofertadas - total_confirmados

m1, m2, m3, m4 = st.columns(4)
m1.metric("👥 Total Geral de Alunos", total_geral)
m2.metric("✅ Total Confirmados", total_confirmados)
m3.metric("⏳ Total Pendentes", total_pendentes)
m4.metric(
    "🪑 Vagas Restantes (Geral)",
    total_vagas_restantes if total_vagas_ofertadas > 0 else "Não definidas",
    delta=f"De {total_vagas_ofertadas} vagas ofertadas" if total_vagas_ofertadas > 0 else "Configure abaixo",
    delta_color="off" if total_vagas_ofertadas == 0 else ("normal" if total_vagas_restantes > 0 else "inverse")
)

t1, t2, t3 = st.columns(3)
for col, nome_turno, icone in [(t1, "MANHÃ", "🌅"), (t2, "TARDE", "☀️"), (t3, "NOITE", "🌙")]:
    mask_t = turno_efetivo == nome_turno
    conf_t = int((mask_t & mask_conf).sum())
    pend_t = int((mask_t & ~mask_conf).sum())
    vagas_tot_t = vagas_turnos.get(nome_turno, 0)
    vagas_rest_t = vagas_tot_t - conf_t

    if vagas_tot_t > 0:
        texto_vagas = f"\n\n🪑 Vagas: **{vagas_tot_t}** | Restantes: **{vagas_rest_t}**"
        if vagas_rest_t <= 0:
            col.error(f"{icone} **{nome_turno}** — Confirmados: **{conf_t}** | Pendentes: **{pend_t}**{texto_vagas} ⚠️ (ESGOTADAS)")
        else:
            col.info(f"{icone} **{nome_turno}** — Confirmados: **{conf_t}** | Pendentes: **{pend_t}**{texto_vagas}")
    else:
        col.info(f"{icone} **{nome_turno}** — Confirmados: **{conf_t}** | Pendentes: **{pend_t}**\n\n🪑 Vagas: *Não configuradas*")

with st.expander("⚙️ Definir / Alterar Quantidade de Vagas por Turno", expanded=(total_vagas_ofertadas == 0)):
    with st.form("form_config_vagas"):
        cv1, cv2, cv3, cv4 = st.columns([2, 2, 2, 1.5])
        inp_manha = cv1.number_input("🌅 Total de Vagas — MANHÃ", min_value=0, step=1, value=int(vagas_turnos.get("MANHÃ", 0)))
        inp_tarde = cv2.number_input("☀️ Total de Vagas — TARDE", min_value=0, step=1, value=int(vagas_turnos.get("TARDE", 0)))
        inp_noite = cv3.number_input("🌙 Total de Vagas — NOITE", min_value=0, step=1, value=int(vagas_turnos.get("NOITE", 0)))
        cv4.write("")
        cv4.write("")
        if cv4.form_submit_button("💾 Salvar Vagas", type="primary", use_container_width=True):
            salvar_vagas_turnos(spreadsheet, inp_manha, inp_tarde, inp_noite)
            st.cache_data.clear()
            st.rerun()

st.divider()

# ==========================================
# ABAS PRINCIPAIS DO SISTEMA
# ==========================================
aba_atendimento, aba_comprovantes, aba_relatorios = st.tabs([
    "🔍 Atendimento e Ficha de Matrícula",
    "🧾 Reimprimir Comprovante / Ficha (.docx)",
    "📊 Relatórios e Pendentes por Turma"
])

with aba_atendimento:
    if "campo_busca" not in st.session_state:
        st.session_state["campo_busca"] = ""

    if st.session_state.get("limpar_busca"):
        st.session_state["campo_busca"] = ""
        st.session_state["limpar_busca"] = False

    if st.session_state.get("msg_sucesso"):
        st.success(st.session_state["msg_sucesso"])
        st.session_state["msg_sucesso"] = ""

    if st.session_state.get("dados_ultimo_comp"):
        d_comp = st.session_state["dados_ultimo_comp"]
        with st.expander("🧾 Comprovante e Ficha do Último Atendimento (Pronto para Imprimir/Baixar)", expanded=True):
            exibir_comprovante_e_ficha(d_comp, chave_unica="ultimo")

    busca = st.text_input("🔍 Pesquisar aluno por Nome (com ou sem acento) ou CPF:", key="campo_busca").strip()

    if busca:
        busca_sem_acento = remover_acentos(busca)
        busca_digitos = limpar_digitos(busca)

        nomes_norm = df["NOME DO ALUNO"].apply(remover_acentos)
        mask_nome = nomes_norm.str.contains(re.escape(busca_sem_acento), na=False)

        cpf_planilha_digitos = df["CPF"].apply(limpar_digitos)
        if busca_digitos:
            mask_cpf = cpf_planilha_digitos.str.contains(busca_digitos, na=False)
        else:
            mask_cpf = pd.Series(False, index=df.index)

        resultados = df[mask_nome | mask_cpf]

        # ==========================================
        # CENÁRIO A: ALUNO ENCONTRADO
        # ==========================================
        if not resultados.empty:
            st.success(f"{len(resultados)} aluno(s) encontrado(s).")
            opcoes = resultados.index.tolist()
            indice_escolhido = st.selectbox(
                "Selecione o aluno:",
                opcoes,
                format_func=lambda idx: f"{df.loc[idx, 'NOME DO ALUNO']} - CPF: {formatar_cpf(df.loc[idx, 'CPF']) or 'Sem CPF'} (Turma: {df.loc[idx, 'TURMA']})"
            )
            aluno_dict = df.loc[indice_escolhido].to_dict()

            with st.form("form_atualizar_ficha"):
                dados_form = renderizar_formulario_ficha(aluno_dict, agora_br, hoje_br, is_novo=False)
                st.divider()
                if st.form_submit_button("💾 Salvar Ficha Completa e Gerar Word", type="primary", use_container_width=True):
                    if not dados_form["NOME DO ALUNO"]:
                        st.error("❌ O campo Nome Completo do Aluno é obrigatório.")
                    elif dados_form["CPF"] and not validar_cpf(dados_form["CPF"]):
                        st.error("❌ O CPF do aluno informado é inválido.")
                    elif dados_form["CPF_MAE"] and not validar_cpf(dados_form["CPF_MAE"]):
                        st.error("❌ O CPF da mãe informado é inválido.")
                    elif dados_form["CPF_PAI"] and not validar_cpf(dados_form["CPF_PAI"]):
                        st.error("❌ O CPF do pai informado é inválido.")
                    else:
                        linha_planilha = int(aluno_dict["_LINHA_SHEET"])
                        sit_ant = str(aluno_dict.get("SITUAÇÃO", "")).strip().upper()
                        if dados_form["SITUAÇÃO"] == "CONFIRMADA" and sit_ant != "CONFIRMADA":
                            dados_form["Data da Confirmação"] = hoje_br

                        linha_valores = [[dados_form.get(col, "") for col in TODAS_COLUNAS]]
                        sheet.update(f"A{linha_planilha}:DH{linha_planilha}", linha_valores)

                        texto_comp = gerar_texto_comprovante(
                            dados_form["NOME DO ALUNO"], dados_form["CPF"], dados_form["TURMA"],
                            dados_form["TURNO Q VAI ESTURDAR"], dados_form["SITUAÇÃO"],
                            dados_form["Data da Confirmação"], dados_form["Protocolo de Atendimento"],
                            dados_form["NO SIGEP"]
                        )
                        salvar_comprovante_planilha(
                            spreadsheet, dados_form["Protocolo de Atendimento"], data_hora_br,
                            dados_form["NOME DO ALUNO"], dados_form["CPF"], dados_form["TURMA"],
                            dados_form["TURNO Q VAI ESTURDAR"], dados_form["SITUAÇÃO"],
                            dados_form["NO SIGEP"], texto_comp
                        )

                        st.cache_data.clear()
                        st.session_state["dados_ultimo_comp"] = dados_form
                        st.session_state["msg_sucesso"] = f"✅ Ficha de {dados_form['NOME DO ALUNO']} salva! Protocolo: {dados_form['Protocolo de Atendimento']}"
                        st.session_state["limpar_busca"] = True
                        st.rerun()

        # ==========================================
        # CENÁRIO B: ALUNO NÃO ENCONTRADO (NOVO CADASTRO)
        # ==========================================
        else:
            st.warning("⚠️ Aluno não encontrado no banco de dados. Preencha a Ficha de Matrícula abaixo:")
            turmas_existentes = sorted([
                t for t in df["TURMA"].unique().tolist()
                if str(t).strip() != "" and str(t).strip().upper() != "NÃO PACTUADO"
            ])
            dados_iniciais_novo = {
                "NOME DO ALUNO": "" if busca_digitos else busca.upper(),
                "CPF": formatar_cpf(busca) if busca_digitos else "",
                "SITUAÇÃO": "CONFIRMADA",
                "NO SIGEP": "PENDENTE"
            }

            with st.form("form_novo_aluno_ficha"):
                dados_form = renderizar_formulario_ficha(
                    dados_iniciais_novo, agora_br, hoje_br,
                    is_novo=True, turmas_existentes=turmas_existentes
                )
                st.divider()
                if st.form_submit_button("💾 Cadastrar Aluno e Gerar Ficha Word", type="primary", use_container_width=True):
                    if not dados_form["NOME DO ALUNO"]:
                        st.error("❌ O campo Nome Completo do Aluno é obrigatório.")
                    elif dados_form["CPF"] and not validar_cpf(dados_form["CPF"]):
