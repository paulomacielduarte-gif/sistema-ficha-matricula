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
# CONEXÃO E COLUNAS DA PLANILHA (112 colunas)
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
# FUNÇÕES UTILITÁRIAS E VALIDAÇÕES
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
        "gemeo_sim": _chk(gu("EH_GEMEO") == "SIM"),
        "gemeo_nao": _chk(gu("EH_GEMEO") == "NÃO"),
        "data_nascimento": g("DATA NASCIMENTO"),
        "idade": g("IDADE"),
        "sexo_m": _chk(gu("SEXO") == "MASCULINO"),
        "sexo_f": _chk(gu("SEXO") == "FEMININO"),
        "genero": g("GENERO"),
        "social_sim": _chk(gu("USA_PRE_NOME_SOCIAL") == "SIM"),
        "social_nao": _chk(gu("USA_PRE_NOME_SOCIAL") == "NÃO"),
        "pre_nome_social": gu("PRE_NOME_SOCIAL"),
        "raca_branca": _chk(gu("RACA_COR") == "BRANCA"),
        "raca_preta": _chk(gu("RACA_COR") == "PRETA"),
        "raca_parda": _chk(gu("RACA_COR") == "PARDA"),
        "raca_amarela": _chk(gu("RACA_COR") == "AMARELA"),
        "raca_indigena": _chk(gu("RACA_COR") == "INDÍGENA"),
        "raca_nd": _chk(gu("RACA_COR") == "NÃO DECLARADO"),
        "etnia_povo": gu("ETNIA_POVO"),
        "nome_responsavel": gu("NOME_RESPONSAVEL"),
        "email_responsavel": g("EMAIL_RESPONSAVEL").lower(),
        "parentesco_responsavel": gu("PARENTESCO_RESPONSAVEL"),
        "nome_mae": gu("NOME DA MÃE"),
        "cpf_mae": g("CPF_MAE"),
        "profissao_mae": gu("PROFISSAO_MAE"),
        "nome_pai": gu("NOME_PAI"),
        "cpf_pai": g("CPF_PAI"),
        "profissao_pai": gu("PROFISSAO_PAI"),
        "nac_brasileira": _chk(gu("NACIONALIDADE") == "BRASILEIRA"),
        "nac_naturalizado": _chk(gu("NACIONALIDADE") == "BRASILEIRA (NATURALIZADO)"),
        "nac_estrangeira": _chk(gu("NACIONALIDADE") == "ESTRANGEIRA"),
        "pais_origem": gu("PAIS_ORIGEM"),
        "cidade_nascimento": gu("CIDADE_NASCIMENTO"),
        "estado_nascimento": gu("ESTADO_NASCIMENTO"),
        "quilombola_sim": _chk(gu("COMUNIDADE_QUILOMBOLA") == "SIM"),
        "quilombola_nao": _chk(gu("COMUNIDADE_QUILOMBOLA") == "NÃO"),
        "ribeirinha_sim": _chk(gu("COMUNIDADE_RIBEIRINHA") == "SIM"),
        "ribeirinha_nao": _chk(gu("COMUNIDADE_RIBEIRINHA") == "NÃO"),
        "indigena_sim": _chk(gu("COMUNIDADE_INDIGENA") == "SIM"),
        "indigena_nao": _chk(gu("COMUNIDADE_INDIGENA") == "NÃO"),
        "rg_sim": _chk(gu("POSSUI_IDENTIDADE") == "SIM"),
        "rg_nao": _chk(gu("POSSUI_IDENTIDADE") == "NÃO"),
        "numero_identidade": g("NUMERO_IDENTIDADE"),
        "complemento_identidade": g("COMPLEMENTO_IDENTIDADE"),
        "orgao_emissor_rg": gu("ORGAO_EMISSOR_RG"),
        "uf_rg": gu("UF_RG"),
        "data_expedicao_rg": g("DATA_EXPEDICAO_RG"),
        "cpf_aluno": g("CPF"),
        "cert_nasc": _chk(gu("TIPO_CERTIDAO") == "NASCIMENTO"),
        "cert_cas": _chk(gu("TIPO_CERTIDAO") == "CASAMENTO"),
        "numero_certidao": g("NUMERO_CERTIDAO"),
        "livro_certidao": g("LIVRO_CERTIDAO"),
        "folha_certidao": g("FOLHA_CERTIDAO"),
        "data_emissao_certidao": g("DATA_EMISSAO_CERTIDAO"),
        "matricula_registro_civil": g("MATRICULA_REGISTRO_CIVIL"),
        "nome_cartorio": gu("NOME_CARTORIO"),
        "municipio_cartorio": gu("MUNICIPIO_CARTORIO"),
        "uf_cartorio": gu("UF_CARTORIO"),
        "zona_urbana": _chk(gu("LOCALIZACAO_ZONA") == "URBANA"),
        "zona_rural": _chk(gu("LOCALIZACAO_ZONA") == "RURAL"),
        "endereco": gu("ENDERECO"),
        "numero_residencia": g("NUMERO_RESIDENCIA"),
        "complemento_endereco": gu("COMPLEMENTO_ENDERECO"),
        "cep": g("CEP"),
        "bairro": gu("BAIRRO"),
        "municipio_endereco": gu("MUNICIPIO_ENDERECO"),
        "unidade_consumidora": g("UNIDADE_CONSUMIDORA"),
        "contato_1": g("CONTATO_1"),
        "contato_2": g("CONTATO_2"),
        "mao_destro": _chk(gu("MAO_ESCRITA") == "DESTRO"),
        "mao_canhoto": _chk(gu("MAO_ESCRITA") == "CANHOTO"),
        "mao_ambidestro": _chk(gu("MAO_ESCRITA") == "AMBIDESTRO"),
        "aee_sim": _chk(gu("NECESSITA_AEE") == "SIM"),
        "aee_nao": _chk(gu("NECESSITA_AEE") == "NÃO"),
        "apoio_pedagogico_tipo": g("APOIO_PEDAGOGICO_TIPO"),
        "def_sim": _chk(gu("POSSUI_DEFICIENCIA") == "SIM"),
        "def_nao": _chk(gu("POSSUI_DEFICIENCIA") == "NÃO"),
        "tipo_deficiencia": g("TIPO_DEFICIENCIA"),
        "transtorno_global_desenv": g("TRANSTORNO_GLOBAL_DESENV"),
        "altas_habilidades": g("ALTAS_HABILIDADES"),
        "transtorno_aprendizagem": g("TRANSTORNO_APRENDIZAGEM"),
        "laudo_sim": _chk(gu("POSSUI_LAUDO_MEDICO") == "SIM"),
        "laudo_nao": _chk(gu("POSSUI_LAUDO_MEDICO") == "NÃO"),
        "tipo_sanguineo": gu("TIPO_SANGUINEO"),
        "alergia_sim": _chk(gu("POSSUI_ALERGIA") == "SIM"),
        "alergia_nao": _chk(gu("POSSUI_ALERGIA") == "NÃO"),
        "qual_alergia": g("QUAL_ALERGIA"),
        "rest_sim": _chk(gu("POSSUI_RESTRICAO_ALIMENTAR") == "SIM"),
        "rest_nao": _chk(gu("POSSUI_RESTRICAO_ALIMENTAR") == "NÃO"),
        "qual_restricao_alimentar": g("QUAL_RESTRICAO_ALIMENTAR"),
        "lac_sim": _chk(gu("INTOLERANCIA_LACTOSE") == "SIM"),
        "lac_nao": _chk(gu("INTOLERANCIA_LACTOSE") == "NÃO"),
        "qual_lactose": g("QUAL_LACTOSE"),
        "glu_sim": _chk(gu("INTOLERANCIA_GLUTEN") == "SIM"),
        "glu_nao": _chk(gu("INTOLERANCIA_GLUTEN") == "NÃO"),
        "qual_gluten": g("QUAL_GLUTEN"),
        "hip_sim": _chk(gu("HIPERTENSAO_ARTERIAL") == "SIM"),
        "hip_nao": _chk(gu("HIPERTENSAO_ARTERIAL") == "NÃO"),
        "qual_hipertensao": g("QUAL_HIPERTENSAO"),
        "obe_sim": _chk(gu("APRESENTA_OBESIDADE") == "SIM"),
        "obe_nao": _chk(gu("APRESENTA_OBESIDADE") == "NÃO"),
        "qual_obesidade": g("QUAL_OBESIDADE"),
        "diab_sim": _chk(gu("EH_DIABETICO") == "SIM"),
        "diab_nao": _chk(gu("EH_DIABETICO") == "NÃO"),
        "qual_diabetes": g("QUAL_DIABETES"),
        "ins_sim": _chk(gu("FAZ_USO_INSULINA") == "SIM"),
        "ins_nao": _chk(gu("FAZ_USO_INSULINA") == "NÃO"),
        "asm_sim": _chk(gu("EH_ASMATICO") == "SIM"),
        "asm_nao": _chk(gu("EH_ASMATICO") == "NÃO"),
        "med_sim": _chk(gu("USA_MEDICAMENTO_CONTROLADO") == "SIM"),
        "med_nao": _chk(gu("USA_MEDICAMENTO_CONTROLADO") == "NÃO"),
        "qual_medicamento_controlado": g("QUAL_MEDICAMENTO_CONTROLADO"),
        "bpc_sim": _chk(gu("ATENDIDO_BPC") == "SIM"),
        "bpc_nao": _chk(gu("ATENDIDO_BPC") == "NÃO"),
        "pbf_sim": _chk(gu("ATENDIDO_PBF") == "SIM"),
        "pbf_nao": _chk(gu("ATENDIDO_PBF") == "NÃO"),
        "eja_sim": _chk(gu("PARTICIPA_SABERES_EJA") == "SIM"),
        "eja_nao": _chk(gu("PARTICIPA_SABERES_EJA") == "NÃO"),
        "peti_sim": _chk(gu("ATENDIDO_PETI") == "SIM"),
        "peti_nao": _chk(gu("ATENDIDO_PETI") == "NÃO"),
        "ppl_sim": _chk(gu("ALUNO_PPL") == "SIM"),
        "ppl_nao": _chk(gu("ALUNO_PPL") == "NÃO"),
        "psi_sim": _chk(gu("REEDUCACAO_PSICOMOTORA") == "SIM"),
        "psi_nao": _chk(gu("REEDUCACAO_PSICOMOTORA") == "NÃO"),
        "ja_sim": _chk(gu("PROGRAMA_JOVEM_APRENDIZ") == "SIM"),
        "ja_nao": _chk(gu("PROGRAMA_JOVEM_APRENDIZ") == "NÃO"),
        "polo_sim": _chk(gu("PARTICIPA_POLO_ESPORTIVO") == "SIM"),
        "polo_nao": _chk(gu("PARTICIPA_POLO_ESPORTIVO") == "NÃO"),
        "mse_sim": _chk(gu("CUMPRE_MSE") == "SIM"),
        "mse_nao": _chk(gu("CUMPRE_MSE") == "NÃO"),
        "tipo_mse": g("TIPO_MSE"),
        "mtrans_sim": _chk(gu("MUNICIPIO_OFERECE_TRANSPORTE") == "SIM"),
        "mtrans_nao": _chk(gu("MUNICIPIO_OFERECE_TRANSPORTE") == "NÃO"),
        "poder_publico_transporte": g("PODER_PUBLICO_TRANSPORTE"),
        "utrans_sim": _chk(gu("UTILIZA_TRANSPORTE_ESCOLAR") == "SIM"),
        "utrans_nao": _chk(gu("UTILIZA_TRANSPORTE_ESCOLAR") == "NÃO"),
        "percurso_transporte": g("PERCURSO_TRANSPORTE"),
        "tipo_veiculo_transporte": g("TIPO_VEICULO_TRANSPORTE"),
        "proc_sim": _chk(gu("PROCEDENCIA_OUTRA_REDE") == "SIM"),
        "proc_nao": _chk(gu("PROCEDENCIA_OUTRA_REDE") == "NÃO"),
        "nome_escola_anterior": gu("NOME_ESCOLA_ANTERIOR"),
        "nivel_ensino": g("NIVEL_ENSINO"),
        "serie_etapa_semestre": g("SERIE_ETAPA_SEMESTRE"),
        "turno_estudar": gu("TURNO Q VAI ESTURDAR"),
        "ano_atual": g("ANO_ATUAL"),
        "serie_atual": g("SERIE_ATUAL"),
        "curso_atual": g("CURSO_ATUAL"),
        "turno_atual": gu("TURNO_ATUAL"),
        "turma_atual": gu("TURMA_ATUAL"),
        "procedencia_atual": g("PROCEDENCIA_ATUAL"),
        "situacao_matricula_ficha": g("SITUACAO_MATRICULA_FICHA"),
        "data_confirmacao": g("Data da Confirmação"),
        "protocolo": g("Protocolo de Atendimento"),
    }
    doc.render(contexto)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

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
        st.subheader("Responsável e Filiação")
        r1, r2, r3 = st.columns([2, 2, 1])
        nome_resp = r1.text_input("Nome do Responsável", value=g("NOME_RESPONSAVEL"))
        email_resp = r2.text_input("E-mail do Responsável", value=g("EMAIL_RESPONSAVEL"))
        parentesco = r3.text_input("Parentesco", value=g("PARENTESCO_RESPONSAVEL"))

        m1, m2, m3 = st.columns([2, 1, 1.5])
        nome_mae = m1.text_input("Filiação 1 (Nome da Mãe)", value=g("NOME DA MÃE"))
        cpf_mae = m2.text_input("CPF da Mãe", value=g("CPF_MAE"))
        prof_mae = m3.text_input("Profissão da Mãe", value=g("PROFISSAO_MAE"))

        p1, p2, p3 = st.columns([2, 1, 1.5])
        nome_pai = p1.text_input("Filiação 2 (Nome do Pai)", value=g("NOME_PAI"))
        cpf_pai = p2.text_input("CPF do Pai", value=g("CPF_PAI"))
        prof_pai = p3.text_input("Profissão do Pai", value=g("PROFISSAO_PAI"))

    with f_tab3:
        st.subheader("Origem e Comunidades Tradicionais")
        o1, o2, o3, o4 = st.columns(4)
        op_nac = ["Brasileira", "Brasileira (Naturalizado)", "Estrangeira"]
        nacionalidade = o1.selectbox("Nacionalidade", op_nac, index=idx_opt(op_nac, g("NACIONALIDADE", "Brasileira")))
        pais_origem = o2.text_input("País de Origem", value=g("PAIS_ORIGEM", "BRASIL"))
        cidade_nasc = o3.text_input("Cidade de Nascimento", value=g("CIDADE_NASCIMENTO"))
        estado_nasc = o4.text_input("Estado (UF)", value=g("ESTADO_NASCIMENTO", "PA"))

        cm1, cm2, cm3 = st.columns(3)
        com_quil = cm1.selectbox("Comunidade Quilombola?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_QUILOMBOLA", "Não")))
        com_rib = cm2.selectbox("Comunidade Ribeirinha?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_RIBEIRINHA", "Não")))
        com_ind = cm3.selectbox("Comunidade Indígena?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_INDIGENA", "Não")))

        st.divider()
        st.subheader("Documentos Civis do Aluno")
        d1, d2, d3, d4 = st.columns(4)
        possui_rg = d1.selectbox("Possui Identidade (RG)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_IDENTIDADE", "Não")))
        num_rg = d2.text_input("Nº da Identidade", value=g("NUMERO_IDENTIDADE"))
        comp_rg = d3.text_input("Complemento RG", value=g("COMPLEMENTO_IDENTIDADE"))
        cpf_aluno = d4.text_input("CPF do Aluno", value=formatar_cpf(g("CPF")))

        d5, d6, d7 = st.columns(3)
        orgao_rg = d5.text_input("Órgão Emissor", value=g("ORGAO_EMISSOR_RG"))
        uf_rg = d6.text_input("UF do RG", value=g("UF_RG"))
        data_exp_rg = d7.text_input("Data Expedição RG", value=g("DATA_EXPEDICAO_RG"))

        ct1, ct2, ct3, ct4, ct5 = st.columns(5)
        tipo_cert = ct1.selectbox("Tipo de Certidão", ["Nascimento", "Casamento"], index=idx_opt(["Nascimento", "Casamento"], g("TIPO_CERTIDAO", "Nascimento")))
        num_cert = ct2.text_input("Nº da Certidão", value=g("NUMERO_CERTIDAO"))
        livro_cert = ct3.text_input("Livro", value=g("LIVRO_CERTIDAO"))
        folha_cert = ct4.text_input("Folha", value=g("FOLHA_CERTIDAO"))
        data_cert = ct5.text_input("Data Emissão Certidão", value=g("DATA_EMISSAO_CERTIDAO"))

        ct6, ct7, ct8, ct9 = st.columns([2, 2, 1.5, 0.8])
        mat_civil = ct6.text_input("Matrícula do Registro Civil (32 dígitos)", value=g("MATRICULA_REGISTRO_CIVIL"))
        nome_cart = ct7.text_input("Nome do Cartório", value=g("NOME_CARTORIO"))
        mun_cart = ct8.text_input("Município do Cartório", value=g("MUNICIPIO_CARTORIO"))
        uf_cart = ct9.text_input("UF", value=g("UF_CARTORIO", "PA"))


    with f_tab4:
        st.subheader("Endereço Residencial e Contatos")
        en1, en2, en3, en4 = st.columns([1.2, 2.5, 0.8, 1.5])
        zona = en1.selectbox("Localização", ["Urbana", "Rural"], index=idx_opt(["Urbana", "Rural"], g("LOCALIZACAO_ZONA", "Urbana")))
        endereco = en2.text_input("Endereço (Rua / Av. / Ramal)", value=g("ENDERECO"))
        num_res = en3.text_input("Número", value=g("NUMERO_RESIDENCIA"))
        comp_end = en4.text_input("Complemento", value=g("COMPLEMENTO_ENDERECO"))

        en5, en6, en7, en8 = st.columns(4)
        cep = en5.text_input("CEP", value=g("CEP"))
        bairro = en6.text_input("Bairro / Comunidade", value=g("BAIRRO"))
        mun_end = en7.text_input("Município", value=g("MUNICIPIO_ENDERECO", "OEIRAS DO PARÁ"))
        uc_energia = en8.text_input("Unidade Consumidora (Energia)", value=g("UNIDADE_CONSUMIDORA"))

        ct_1, ct_2 = st.columns(2)
        contato_1 = ct_1.text_input("Contato 1 (Telefone / WhatsApp)", value=g("CONTATO_1"))
        contato_2 = ct_2.text_input("Contato 2 (Recado)", value=g("CONTATO_2"))

    with f_tab5:
        st.subheader("Educação Especial / Inclusão")
        ee1, ee2, ee3 = st.columns(3)
        mao = ee1.selectbox("Mão utilizada para escrita", ["Destro", "Canhoto", "Ambidestro"], index=idx_opt(["Destro", "Canhoto", "Ambidestro"], g("MAO_ESCRITA", "Destro")))
        nec_aee = ee2.selectbox("Necessita atendimento especializado?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("NECESSITA_AEE", "Não")))
        apoio_tipo = ee3.text_input("Apoio Pedagógico (Tipo)", value=g("APOIO_PEDAGOGICO_TIPO"))

        ee4, ee5, ee6 = st.columns(3)
        possui_def = ee4.selectbox("Deficiência, TGD ou Altas Habilidades?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_DEFICIENCIA", "Não")))
        tipo_def = ee5.text_input("Tipo de Deficiência", value=g("TIPO_DEFICIENCIA"))
        tgd = ee6.text_input("Transtorno Global do Desenvolvimento", value=g("TRANSTORNO_GLOBAL_DESENV"))

        ee7, ee8, ee9 = st.columns(3)
        altas_hab = ee7.text_input("Altas Habilidades / Superdotação", value=g("ALTAS_HABILIDADES"))
        transt_apr = ee8.text_input("Transtorno de Aprendizagem", value=g("TRANSTORNO_APRENDIZAGEM"))
        laudo_med = ee9.selectbox("Possui Laudo Médico?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_LAUDO_MEDICO", "Não")))

        st.divider()
        st.subheader("Saúde e Restrições Nutricionais")
        s1, s2, s3 = st.columns(3)
        op_sangue = ["Não informado", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]
        tipo_sangue = s1.selectbox("Tipo Sanguíneo", op_sangue, index=idx_opt(op_sangue, g("TIPO_SANGUINEO", "Não informado")))
        asmatico = s2.selectbox("É asmático?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("EH_ASMATICO", "Não")))
        usa_insulina = s3.selectbox("Faz uso de insulina?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("FAZ_USO_INSULINA", "Não")))

        def campo_sim_qual(col_a, col_b, label_s, key_s, key_q):
            v_s = col_a.selectbox(label_s, ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g(key_s, "Não")))
            v_q = col_b.text_input(f"Qual? ({label_s})", value=g(key_q))
            return v_s, v_q

        sa1, sa2, sa3, sa4 = st.columns([1, 1.5, 1, 1.5])
        p_alergia, q_alergia = campo_sim_qual(sa1, sa2, "Possui alergia?", "POSSUI_ALERGIA", "QUAL_ALERGIA")
        p_rest, q_rest = campo_sim_qual(sa3, sa4, "Restrição alimentar?", "POSSUI_RESTRICAO_ALIMENTAR", "QUAL_RESTRICAO_ALIMENTAR")

        sa5, sa6, sa7, sa8 = st.columns([1, 1.5, 1, 1.5])
        p_lac, q_lac = campo_sim_qual(sa5, sa6, "Intolerância à lactose?", "INTOLERANCIA_LACTOSE", "QUAL_LACTOSE")
        p_glu, q_glu = campo_sim_qual(sa7, sa8, "Intolerância ao glúten?", "INTOLERANCIA_GLUTEN", "QUAL_GLUTEN")

        sa9, sa10, sa11, sa12 = st.columns([1, 1.5, 1, 1.5])
        p_hip, q_hip = campo_sim_qual(sa9, sa10, "Hipertensão arterial?", "HIPERTENSAO_ARTERIAL", "QUAL_HIPERTENSAO")
        p_obe, q_obe = campo_sim_qual(sa11, sa12, "Apresenta obesidade?", "APRESENTA_OBESIDADE", "QUAL_OBESIDADE")

        sa13, sa14, sa15, sa16 = st.columns([1, 1.5, 1, 1.5])
        p_diab, q_diab = campo_sim_qual(sa13, sa14, "É diabético?", "EH_DIABETICO", "QUAL_DIABETES")
        p_med, q_med = campo_sim_qual(sa15, sa16, "Medicamento controlado?", "USA_MEDICAMENTO_CONTROLADO", "QUAL_MEDICAMENTO_CONTROLADO")

    with f_tab6:
        st.subheader("Programas Sociais e Socioeducativos")
        ps1, ps2, ps3, ps4 = st.columns(4)
        bpc = ps1.selectbox("Atendido pelo BPC?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_BPC", "Não")))
        pbf = ps2.selectbox("Bolsa Família (PBF)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_PBF", "Não")))
        saberes_eja = ps3.selectbox("Saberes da Terra / EJA?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PARTICIPA_SABERES_EJA", "Não")))
        peti = ps4.selectbox("Atendido pelo PETI?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_PETI", "Não")))

        ps5, ps6, ps7, ps8 = st.columns(4)
        ppl = ps5.selectbox("Aluno PPL?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ALUNO_PPL", "Não")))
        psico = ps6.selectbox("Reeducação Psicomotora?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("REEDUCACAO_PSICOMOTORA", "Não")))
        jovem_apr = ps7.selectbox("Jovem Aprendiz?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PROGRAMA_JOVEM_APRENDIZ", "Não")))
        polo_esp = ps8.selectbox("Polo Esportivo?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PARTICIPA_POLO_ESPORTIVO", "Não")))

        ps9, ps10 = st.columns([1, 2])
        cumpre_mse = ps9.selectbox("Cumpre Medida Socioeducativa (MSE)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("CUMPRE_MSE", "Não")))
        tipo_mse = ps10.text_input("Tipo de MSE", value=g("TIPO_MSE"))

        st.divider()
        st.subheader("Transporte Escolar")
        tr1, tr2, tr3 = st.columns(3)
        mun_trans = tr1.selectbox("Município oferece transporte?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("MUNICIPIO_OFERECE_TRANSPORTE", "Não")))
        poder_pub = tr2.selectbox("Poder Público Responsável", ["", "Municipal", "Estadual"], index=idx_opt(["", "Municipal", "Estadual"], g("PODER_PUBLICO_TRANSPORTE")))
        util_trans = tr3.selectbox("Utiliza Transporte Escolar?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("UTILIZA_TRANSPORTE_ESCOLAR", "Não")))

        tr4, tr5 = st.columns(2)
        percurso = tr4.text_input("Percurso / Rota", value=g("PERCURSO_TRANSPORTE"))
        op_veic = [
            "", "Rodoviário - Van / Kombi", "Rodoviário - Micro-ônibus", "Rodoviário - Ônibus",
            "Rodoviário - Bicicleta", "Rodoviário - Tração Animal", "Rodoviário - Outro",
            "Aquaviário - Até 5 alunos", "Aquaviário - 5 a 15 alunos",
            "Aquaviário - 15 a 35 alunos", "Aquaviário - Acima de 35 alunos"
        ]
        tipo_veic = tr5.selectbox("Tipo de Veículo", op_veic, index=idx_opt(op_veic, g("TIPO_VEICULO_TRANSPORTE")))
    cpf_aluno = locals().get("cpf_aluno", formatar_cpf(g("CPF")))
    return {
        "ID EDUCACENSO": id_educacenso.strip(),
        "TURMA": str(turma_ant).strip().upper(),
        "TURNO": str(turno_ant).strip().upper(),
        "NOME DO ALUNO": nome_aluno.strip().upper(),
        "CPF": formatar_cpf(cpf_aluno),
        "DATA NASCIMENTO": formatar_data_br(data_nasc),
        "IDADE": idade_calc,
        "NOME DA MÃE": nome_mae.strip().upper(),
        "SITUAÇÃO": situacao,
        "Data da Confirmação": data_conf_prev,
        "TURNO Q VAI ESTURDAR": turno_estudar,
        "Protocolo de Atendimento": protocolo_final,
        "NO SIGEP": no_sigep,
        "NIS_ALUNO": nis_aluno.strip(),
        "EH_GEMEO": eh_gemeo,
        "SEXO": sexo,
        "GENERO": genero.strip(),
        "USA_PRE_NOME_SOCIAL": usa_social,
        "PRE_NOME_SOCIAL": pre_nome.strip().upper(),
        "RACA_COR": raca_cor,
        "ETNIA_POVO": etnia_povo.strip().upper(),
        "NOME_RESPONSAVEL": nome_resp.strip().upper(),
        "EMAIL_RESPONSAVEL": email_resp.strip().lower(),
        "PARENTESCO_RESPONSAVEL": parentesco.strip().upper(),
        "CPF_MAE": formatar_cpf(cpf_mae),
        "PROFISSAO_MAE": prof_mae.strip().upper(),
        "NOME_PAI": nome_pai.strip().upper(),
        "CPF_PAI": formatar_cpf(cpf_pai),
        "PROFISSAO_PAI": prof_pai.strip().upper(),
        "NACIONALIDADE": nacionalidade,
        "PAIS_ORIGEM": pais_origem.strip().upper(),
        "CIDADE_NASCIMENTO": cidade_nasc.strip().upper(),
        "ESTADO_NASCIMENTO": estado_nasc.strip().upper(),
        "COMUNIDADE_QUILOMBOLA": com_quil,
        "COMUNIDADE_RIBEIRINHA": com_rib,
        "COMUNIDADE_INDIGENA": com_ind,
        "POSSUI_IDENTIDADE": possui_rg,
        "NUMERO_IDENTIDADE": num_rg.strip(),
        "COMPLEMENTO_IDENTIDADE": comp_rg.strip(),
        "ORGAO_EMISSOR_RG": orgao_rg.strip().upper(),
        "UF_RG": uf_rg.strip().upper(),
        "DATA_EXPEDICAO_RG": formatar_data_br(data_exp_rg),
        "TIPO_CERTIDAO": tipo_cert,
        "NUMERO_CERTIDAO": num_cert.strip(),
        "LIVRO_CERTIDAO": livro_cert.strip(),
        "FOLHA_CERTIDAO": folha_cert.strip(),
        "DATA_EMISSAO_CERTIDAO": formatar_data_br(data_cert),
        "MATRICULA_REGISTRO_CIVIL": mat_civil.strip(),
        "NOME_CARTORIO": nome_cart.strip().upper(),
        "MUNICIPIO_CARTORIO": mun_cart.strip().upper(),
        "UF_CARTORIO": uf_cart.strip().upper(),
        "LOCALIZACAO_ZONA": zona,
        "ENDERECO": endereco.strip().upper(),
        "NUMERO_RESIDENCIA": num_res.strip(),
        "COMPLEMENTO_ENDERECO": comp_end.strip().upper(),
        "CEP": cep.strip(),
        "BAIRRO": bairro.strip().upper(),
        "MUNICIPIO_ENDERECO": mun_end.strip().upper(),
        "UNIDADE_CONSUMIDORA": uc_energia.strip(),
        "CONTATO_1": contato_1.strip(),
        "CONTATO_2": contato_2.strip(),
        "MAO_ESCRITA": mao,
        "NECESSITA_AEE": nec_aee,
        "APOIO_PEDAGOGICO_TIPO": apoio_tipo.strip(),
        "POSSUI_DEFICIENCIA": possui_def,
        "TIPO_DEFICIENCIA": tipo_def.strip(),
        "TRANSTORNO_GLOBAL_DESENV": tgd.strip(),
        "ALTAS_HABILIDADES": altas_hab.strip(),
        "TRANSTORNO_APRENDIZAGEM": transt_apr.strip(),
        "POSSUI_LAUDO_MEDICO": laudo_med,
        "TIPO_SANGUINEO": tipo_sangue,
        "POSSUI_ALERGIA": p_alergia,
        "QUAL_ALERGIA": q_alergia.strip(),
        "POSSUI_RESTRICAO_ALIMENTAR": p_rest,
        "QUAL_RESTRICAO_ALIMENTAR": q_rest.strip(),
        "INTOLERANCIA_LACTOSE": p_lac,
        "QUAL_LACTOSE": q_lac.strip(),
        "INTOLERANCIA_GLUTEN": p_glu,
        "QUAL_GLUTEN": q_glu.strip(),
        "HIPERTENSAO_ARTERIAL": p_hip,
        "QUAL_HIPERTENSAO": q_hip.strip(),
        "APRESENTA_OBESIDADE": p_obe,
        "QUAL_OBESIDADE": q_obe.strip(),
        "EH_DIABETICO": p_diab,
        "QUAL_DIABETES": q_diab.strip(),
        "FAZ_USO_INSULINA": usa_insulina,
        "EH_ASMATICO": asmatico,
        "USA_MEDICAMENTO_CONTROLADO": p_med,
        "QUAL_MEDICAMENTO_CONTROLADO": q_med.strip(),
        "ATENDIDO_BPC": bpc,
        "ATENDIDO_PBF": pbf,
        "PARTICIPA_SABERES_EJA": saberes_eja,
        "ATENDIDO_PETI": peti,
        "ALUNO_PPL": ppl,
        "REEDUCACAO_PSICOMOTORA": psico,
        "PROGRAMA_JOVEM_APRENDIZ": jovem_apr,
        "PARTICIPA_POLO_ESPORTIVO": polo_esp,
        "CUMPRE_MSE": cumpre_mse,
        "TIPO_MSE": tipo_mse.strip(),
        "MUNICIPIO_OFERECE_TRANSPORTE": mun_trans,
        "PODER_PUBLICO_TRANSPORTE": poder_pub,
        "UTILIZA_TRANSPORTE_ESCOLAR": util_trans,
        "PERCURSO_TRANSPORTE": percurso.strip(),
        "TIPO_VEICULO_TRANSPORTE": tipo_veic,
        "PROCEDENCIA_OUTRA_REDE": proc_outra,
        "NOME_ESCOLA_ANTERIOR": escola_ant.strip().upper(),
        "NIVEL_ENSINO": nivel_ensino,
        "SERIE_ETAPA_SEMESTRE": serie_etapa.strip(),
        "ANO_ATUAL": ano_atual.strip(),
        "SERIE_ATUAL": serie_atual.strip(),
        "CURSO_ATUAL": curso_atual.strip(),
        "TURNO_ATUAL": turno_atual.strip().upper(),
        "TURMA_ATUAL": turma_atual.strip().upper(),
        "PROCEDENCIA_ATUAL": proc_atual.strip().upper(),
        "SITUACAO_MATRICULA_FICHA": sit_ficha.strip().upper()
    }
# ==========================================
# INICIALIZAÇÃO E PAINEL DE VAGAS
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
        mask_cpf = cpf_planilha_digitos.str.contains(busca_digitos, na=False) if busca_digitos else pd.Series(False, index=df.index)
        resultados = df[mask_nome | mask_cpf]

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
                        from gspread.utils import rowcol_to_a1

                        linha_planilha = int(aluno_dict["_LINHA_SHEET"])
                        sit_ant = str(aluno_dict.get("SITUAÇÃO", "")).strip().upper()
                        if dados_form["SITUAÇÃO"] == "CONFIRMADA" and sit_ant != "CONFIRMADA":
                            dados_form["Data da Confirmação"] = hoje_br

                        valores_limpos = [
                            "" if pd.isna(dados_form.get(col, "")) or dados_form.get(col) is None else str(dados_form.get(col, ""))
                            for col in TODAS_COLUNAS
                        ]
                        ultima_celula = rowcol_to_a1(linha_planilha, len(valores_limpos))
                        sheet.update(
                            range_name=f"A{linha_planilha}:{ultima_celula}",
                            values=[valores_limpos],
                            value_input_option="USER_ENTERED"
                        )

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
                        st.error("❌ O CPF do aluno informado é inválido.")
                    elif dados_form["CPF_MAE"] and not validar_cpf(dados_form["CPF_MAE"]):
                        st.error("❌ O CPF da mãe informado é inválido.")
                    elif dados_form["CPF_PAI"] and not validar_cpf(dados_form["CPF_PAI"]):
                        st.error("❌ O CPF do pai informado é inválido.")
                    else:
                        nova_linha = [dados_form.get(col, "") for col in TODAS_COLUNAS]
                        sheet.append_row(nova_linha)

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
                        st.session_state["msg_sucesso"] = f"✅ Novo aluno {dados_form['NOME DO ALUNO']} cadastrado! Protocolo: {dados_form['Protocolo de Atendimento']}"
                        st.session_state["limpar_busca"] = True
                        st.rerun()

with aba_comprovantes:
    st.subheader("🧾 Buscar e Reimprimir Comprovante ou Ficha de Matrícula")
    busca_comp = st.text_input("Pesquisar por Nome do Aluno, CPF ou Número do Protocolo:").strip()

    if busca_comp:
        busca_comp_norm = remover_acentos(busca_comp)
        busca_comp_dig = limpar_digitos(busca_comp)
        df_comp_base = df[df["Protocolo de Atendimento"].astype(str).str.strip() != ""].copy()

        m_nome = df_comp_base["NOME DO ALUNO"].apply(remover_acentos).str.contains(re.escape(busca_comp_norm), na=False)
        m_prot = df_comp_base["Protocolo de Atendimento"].astype(str).str.contains(re.escape(busca_comp), case=False, na=False)
        cpf_dig_comp = df_comp_base["CPF"].apply(limpar_digitos)
        m_cpf = cpf_dig_comp.str.contains(busca_comp_dig, na=False) if busca_comp_dig else pd.Series(False, index=df_comp_base.index)
        res_comp = df_comp_base[m_nome | m_prot | m_cpf]

        if not res_comp.empty:
            idx_comp = st.selectbox(
                "Selecione o atendimento para reimprimir:",
                res_comp.index.tolist(),
                format_func=lambda i: f"Protocolo {df.loc[i, 'Protocolo de Atendimento']} — {df.loc[i, 'NOME DO ALUNO']} ({df.loc[i, 'Data da Confirmação']})"
            )
            reg_dict = df.loc[idx_comp].to_dict()
            exibir_comprovante_e_ficha(reg_dict, chave_unica="reimp")
        else:
            st.info("Nenhum atendimento encontrado com esse filtro.")

with aba_relatorios:
    st.subheader("📊 Consulta e Exportação de Listas")
    df_rel = df.copy()
    df_rel["SITUAÇÃO_NORM"] = df_rel["SITUAÇÃO"].astype(str).str.strip().str.upper().replace("", "PENDENTE")
    df_rel["TURNO_EFETIVO"] = turno_efetivo
    df_rel["CPF"] = df_rel["CPF"].apply(formatar_cpf)

    r1, r2, r3, r4 = st.columns(4)
    filtro_sit = r1.selectbox("Situação:", ["TODOS", "PENDENTE", "CONFIRMADA"])
    filtro_turno = r2.selectbox("Turno:", ["TODOS", "MANHÃ", "TARDE", "NOITE"])
    turmas_disponiveis = ["TODAS"] + sorted([t for t in df_rel["TURMA"].unique().tolist() if str(t).strip() != ""])
    filtro_turma = r3.selectbox("Turma:", turmas_disponiveis)
    filtro_sigep = r4.selectbox("Status SIGEP:", ["TODOS", "PENDENTE", "OK"])

    if filtro_sit != "TODOS":
        df_rel = df_rel[df_rel["SITUAÇÃO_NORM"] == filtro_sit]
    if filtro_turno != "TODOS":
        df_rel = df_rel[df_rel["TURNO_EFETIVO"] == filtro_turno]
    if filtro_turma != "TODAS":
        df_rel = df_rel[df_rel["TURMA"] == filtro_turma]
    if filtro_sigep != "TODOS":
        df_rel = df_rel[df_rel["NO SIGEP"].astype(str).str.strip().str.upper() == filtro_sigep]

    colunas_exibir = [
        "TURMA", "TURNO_EFETIVO", "NOME DO ALUNO", "CPF",
        "NOME DA MÃE", "SITUAÇÃO_NORM", "Data da Confirmação",
        "Protocolo de Atendimento", "NO SIGEP"
    ]
    df_exibir = df_rel[colunas_exibir].rename(columns={
        "TURNO_EFETIVO": "TURNO",
        "SITUAÇÃO_NORM": "SITUAÇÃO"
    })

    st.write(f"**Total filtrado:** {len(df_exibir)} aluno(s)")
    st.dataframe(df_exibir, use_container_width=True, hide_index=True)

    csv_dados = df_exibir.to_csv(index=False, sep=";").encode("utf-8-sig")
    st.download_button(
        "📥 Baixar Lista Filtrada (Excel / CSV)",
        data=csv_dados,
        file_name=f"lista_matriculas_{filtro_sit.lower()}_{filtro_turma}.csv",
        mime="text/csv",
        type="primary"
    )


