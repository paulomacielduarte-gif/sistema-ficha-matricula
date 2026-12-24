import streamlit as st

from streamlit.delta_generator import DeltaGenerator

_orig_dg_selectbox = DeltaGenerator.selectbox
def _dg_selectbox_pt(self, *args, **kwargs):
    kwargs.setdefault("placeholder", "Selecione...")
    return _orig_dg_selectbox(self, *args, **kwargs)
DeltaGenerator.selectbox = _dg_selectbox_pt

import streamlit.components.v1 as components
import gspread
from gspread.utils import rowcol_to_a1
import pandas as pd
import json
import re
import os
import io
import unicodedata
from datetime import datetime, timezone, timedelta
from docxtpl import DocxTemplate

st.set_page_config(
    page_title="Sistema de Matrícula — E.E. Raimundo Ribeiro da Costa",
    page_icon="icone_matriculas.png",
    layout="wide"
)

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
       /* Botão Etapa Anterior (mesmo vermelho do Próxima Etapa) */
    div[class*="btn_ant"] button {
        border: 1px solid #FF4B4B !important;
        background-color: #FF4B4B !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
    }
    div[class*="btn_ant"] button:hover {
        border-color: #FF3333 !important;
        background-color: #FF3333 !important;
        color: #FFFFFF !important;
    }
    div[class*="btn_ant"] button:disabled {
        border: 1px solid #94A3B8 !important;
        background-color: #CBD5E1 !important;
        color: #475569 !important;
        opacity: 0.75 !important;
    }

    /* Botão Salvar Rascunho Parcial (azul-marinho com borda azul) */
    div[class*="btn_rascunho"] button {
        border: 2px solid #3B82F6 !important;
        background-color: #1E293B !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 8px !important;
    }
    div[class*="btn_rascunho"] button:hover {
        border-color: #60A5FA !important;
        background-color: #0F172A !important;
        color: #FFFFFF !important;
    }


    /* Caixa Etapa X/6 • Avance até 6/6 para finalizar (legível nos dois temas) */
    div[data-testid="stAlert"] > div {
        background-color: #1E3A8A !important;
        border: 2px solid #3B82F6 !important;
        border-radius: 8px !important;
    }
    div[data-testid="stAlert"] p {
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
</style>
""", unsafe_allow_html=True)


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
    "ANO_ATUAL", "SERIE_ATUAL", "CURSO_ATUAL", "TURNO_ATUAL", "TURMA_ATUAL", "PROCEDENCIA_ATUAL",
    "SITUACAO_MATRICULA_FICHA"
]

TODAS_COLUNAS = COLUNAS_BASE + COLUNAS_FICHA
TOTAL_COLS = len(TODAS_COLUNAS)

BAIRROS_OEIRAS = [
    "CENTRO", "CIDADE NOVA", "ESTRADA", "LIBERDADE",
    "MARAPIRA", "MARITUBA", "NOVA OEIRAS", "SANTA MARIA"
]

@st.cache_data(ttl=60, show_spinner="Carregando dados da secretaria...")
def carregar_dados_planilha():
    spreadsheet = conectar_planilha()
    sheet = spreadsheet.sheet1
    valores_brutos = sheet.get_all_values()
    if valores_brutos:
        cabecalho_atual = valores_brutos[0]
        if len(cabecalho_atual) < TOTAL_COLS or any(str(c).strip() == "" for c in cabecalho_atual[:TOTAL_COLS]):
            ultima_col_a1 = rowcol_to_a1(1, TOTAL_COLS)
            sheet.update(range_name=f"A1:{ultima_col_a1}", values=[TODAS_COLUNAS])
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
    if 8 <= len(digitos) < 11:
        digitos = digitos.zfill(11)
    if len(digitos) <= 3:
        return digitos
    if len(digitos) <= 6:
        return f"{digitos[:3]}.{digitos[3:]}"
    if len(digitos) <= 9:
        return f"{digitos[:3]}.{digitos[3:6]}.{digitos[6:]}"
    digitos = digitos[:11]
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
    digitos = limpar_digitos(valor)[:8]
    if not digitos:
        return ""
    if len(digitos) <= 2:
        return digitos
    if len(digitos) <= 4:
        return f"{digitos[:2]}/{digitos[2:]}"
    return f"{digitos[:2]}/{digitos[2:4]}/{digitos[4:]}"

def formatar_cep(valor):
    digitos = limpar_digitos(valor)[:8]
    if not digitos:
        return ""
    if len(digitos) <= 5:
        return digitos
    return f"{digitos[:5]}-{digitos[5:]}"

def formatar_telefone(valor):
    digitos = limpar_digitos(valor)[:11]
    if not digitos:
        return ""
    if len(digitos) <= 2:
        return f"({digitos}"
    if len(digitos) <= 6:
        return f"({digitos[:2]}) {digitos[2:]}"
    if len(digitos) <= 10:
        return f"({digitos[:2]}) {digitos[2:6]}-{digitos[6:]}"
    return f"({digitos[:2]}) {digitos[2:7]}-{digitos[7:]}"

def formatar_matricula_civil(valor):
    digitos = limpar_digitos(valor)[:32]
    if not digitos:
        return ""
    blocos = [
        digitos[0:6], digitos[6:8], digitos[8:10], digitos[10:14],
        digitos[14:15], digitos[15:20], digitos[20:23], digitos[23:30], digitos[30:32]
    ]
    return " ".join([b for b in blocos if b])

def aplicar_mascara_key(widget_key, fn_format):
    val_atual = st.session_state.get(widget_key, "")
    val_fmt = fn_format(val_atual)
    st.session_state[widget_key] = val_fmt
    for k_ss in list(st.session_state.keys()):
        if k_ss.endswith("_persist") and widget_key.startswith(k_ss[:-8]):
            st.session_state[k_ss][widget_key] = val_fmt


def calcular_idade(data_nasc_str, data_ref):
    data_fmt = formatar_data_br(data_nasc_str)
    try:
        nasc = datetime.strptime(data_fmt, "%d/%m/%Y")
        idade = data_ref.year - nasc.year - ((data_ref.month, data_ref.day) < (nasc.month, nasc.day))
        return str(idade) if 0 <= idade <= 120 else ""
    except ValueError:
        return ""

def gerar_protocolo_unico(agora_br):
    return f"{agora_br.strftime('%d%m%Y%H%M')}166"

def _chk(condicao):
    return "(X)" if condicao else "( )"

def gerar_texto_comprovante(nome, cpf, turma, turno, situacao, data_conf, protocolo, sigep):
    return (
        "====================================================\n"
        "  E.E. RAIMUNDO RIBEIRO DA COSTA — OEIRAS DO PARÁ\n"
        "       COMPROVANTE DE CONFIRMAÇÃO DE MATRÍCULA\n"
        "====================================================\n"
        f"PROTOCOLO: {protocolo}\n"
        f"DATA:      {data_conf} | SITUAÇÃO: {situacao}\n"
        "----------------------------------------------------\n"
        f"ALUNO(A):  {nome}\n"
        f"CPF:       {cpf or 'NÃO INFORMADO'}\n"
        f"TURMA:     {turma}\n"
        f"TURNO:     {turno}\n"
        f"SIGEP:     {sigep}\n"
        "====================================================\n"
    )

def gerar_docx_ficha(dados_dict):
    if not os.path.exists("modelo_ficha.docx"):
        return None
    doc = DocxTemplate("modelo_ficha.docx")
    g = lambda k: str(dados_dict.get(k, "")).strip()
    gu = lambda k: g(k).upper()

    sexo = gu("SEXO")
    raca = remover_acentos(g("RACA_COR"))
    nac = remover_acentos(g("NACIONALIDADE"))
    cert = remover_acentos(g("TIPO_CERTIDAO"))
    zona = gu("LOCALIZACAO_ZONA")
    mao = gu("MAO_ESCRITA")
    proc_val = gu("PROCEDENCIA_OUTRA_REDE")
    proc_sim = proc_val not in ("", "NÃO", "NAO")

    contexto = {
        "id_educacenso": g("ID EDUCACENSO"),
        "nis_aluno": g("NIS_ALUNO"),
        "nome_aluno": g("NOME DO ALUNO"),
        "gemeo_sim": _chk(gu("EH_GEMEO") == "SIM"),
        "gemeo_nao": _chk(gu("EH_GEMEO") != "SIM"),
        "data_nascimento": g("DATA NASCIMENTO"),
        "idade": g("IDADE"),
        "sexo_m": _chk(sexo == "MASCULINO"),
        "sexo_f": _chk(sexo == "FEMININO"),
        "genero": g("GENERO"),
        "social_sim": _chk(gu("USA_PRE_NOME_SOCIAL") == "SIM"),
        "social_nao": _chk(gu("USA_PRE_NOME_SOCIAL") != "SIM"),
        "pre_nome_social": g("PRE_NOME_SOCIAL"),
        "raca_branca": _chk(raca == "BRANCA"),
        "raca_preta": _chk(raca == "PRETA"),
        "raca_parda": _chk(raca == "PARDA"),
        "raca_amarela": _chk(raca == "AMARELA"),
        "raca_indigena": _chk(raca == "INDIGENA"),
        "raca_nd": _chk(raca == "NAO DECLARADO"),
        "etnia_povo": g("ETNIA_POVO"),
        "nome_responsavel": g("NOME_RESPONSAVEL"),
        "email_responsavel": g("EMAIL_RESPONSAVEL"),
        "parentesco_responsavel": g("PARENTESCO_RESPONSAVEL"),
        "nome_mae": g("NOME DA MÃE"),
        "cpf_mae": g("CPF_MAE"),
        "profissao_mae": g("PROFISSAO_MAE"),
        "nome_pai": g("NOME_PAI"),
        "cpf_pai": g("CPF_PAI"),
        "profissao_pai": g("PROFISSAO_PAI"),
        "nac_brasileira": _chk(nac == "BRASILEIRA"),
        "nac_naturalizado": _chk("NATURALIZADO" in nac),
        "nac_estrangeira": _chk(nac == "ESTRANGEIRA"),
        "pais_origem": g("PAIS_ORIGEM"),
        "cidade_nascimento": g("CIDADE_NASCIMENTO"),
        "estado_nascimento": g("ESTADO_NASCIMENTO"),
        "quilombola_sim": _chk(gu("COMUNIDADE_QUILOMBOLA") == "SIM"),
        "quilombola_nao": _chk(gu("COMUNIDADE_QUILOMBOLA") != "SIM"),
        "ribeirinha_sim": _chk(gu("COMUNIDADE_RIBEIRINHA") == "SIM"),
        "ribeirinha_nao": _chk(gu("COMUNIDADE_RIBEIRINHA") != "SIM"),
        "indigena_sim": _chk(gu("COMUNIDADE_INDIGENA") == "SIM"),
        "indigena_nao": _chk(gu("COMUNIDADE_INDIGENA") != "SIM"),
        "rg_sim": _chk(gu("POSSUI_IDENTIDADE") == "SIM"),
        "rg_nao": _chk(gu("POSSUI_IDENTIDADE") != "SIM"),
        "numero_identidade": g("NUMERO_IDENTIDADE"),
        "complemento_identidade": g("COMPLEMENTO_IDENTIDADE"),
        "orgao_emissor_rg": g("ORGAO_EMISSOR_RG"),
        "uf_rg": g("UF_RG"),
        "data_expedicao_rg": g("DATA_EXPEDICAO_RG"),
        "cpf_aluno": g("CPF"),
        "cert_nasc": _chk(cert == "NASCIMENTO"),
        "cert_cas": _chk(cert == "CASAMENTO"),
        "numero_certidao": g("NUMERO_CERTIDAO"),
        "livro_certidao": g("LIVRO_CERTIDAO"),
        "folha_certidao": g("FOLHA_CERTIDAO"),
        "data_emissao_certidao": g("DATA_EMISSAO_CERTIDAO"),
        "matricula_registro_civil": g("MATRICULA_REGISTRO_CIVIL"),
        "nome_cartorio": g("NOME_CARTORIO"),
        "municipio_cartorio": g("MUNICIPIO_CARTORIO"),
        "uf_cartorio": g("UF_CARTORIO"),
        "zona_urbana": _chk(zona == "URBANA"),
        "zona_rural": _chk(zona == "RURAL"),
        "endereco": g("ENDERECO"),
        "numero_residencia": g("NUMERO_RESIDENCIA"),
        "complemento_endereco": g("COMPLEMENTO_ENDERECO"),
        "cep": g("CEP"),
        "bairro": g("BAIRRO"),
        "municipio_endereco": g("MUNICIPIO_ENDERECO"),
        "unidade_consumidora": g("UNIDADE_CONSUMIDORA"),
        "contato_1": g("CONTATO_1"),
        "contato_2": g("CONTATO_2"),
        "mao_destro": _chk(mao == "DESTRO"),
        "mao_canhoto": _chk(mao == "CANHOTO"),
        "mao_ambidestro": _chk(mao == "AMBIDESTRO"),
        "aee_sim": _chk(gu("NECESSITA_AEE") == "SIM"),
        "aee_nao": _chk(gu("NECESSITA_AEE") != "SIM"),
        "apoio_pedagogico_tipo": g("APOIO_PEDAGOGICO_TIPO"),
        "def_sim": _chk(gu("POSSUI_DEFICIENCIA") == "SIM"),
        "def_nao": _chk(gu("POSSUI_DEFICIENCIA") != "SIM"),
        "tipo_deficiencia": g("TIPO_DEFICIENCIA"),
        "transtorno_global_desenv": g("TRANSTORNO_GLOBAL_DESENV"),
        "altas_habilidades": g("ALTAS_HABILIDADES"),
        "transtorno_aprendizagem": g("TRANSTORNO_APRENDIZAGEM"),
        "laudo_sim": _chk(gu("POSSUI_LAUDO_MEDICO") == "SIM"),
        "laudo_nao": _chk(gu("POSSUI_LAUDO_MEDICO") != "SIM"),
        "tipo_sanguineo": g("TIPO_SANGUINEO"),
        "alergia_sim": _chk(gu("POSSUI_ALERGIA") == "SIM"),
        "alergia_nao": _chk(gu("POSSUI_ALERGIA") != "SIM"),
        "qual_alergia": g("QUAL_ALERGIA"),
        "rest_sim": _chk(gu("POSSUI_RESTRICAO_ALIMENTAR") == "SIM"),
        "rest_nao": _chk(gu("POSSUI_RESTRICAO_ALIMENTAR") != "SIM"),
        "qual_restricao_alimentar": g("QUAL_RESTRICAO_ALIMENTAR"),
        "lac_sim": _chk(gu("INTOLERANCIA_LACTOSE") == "SIM"),
        "lac_nao": _chk(gu("INTOLERANCIA_LACTOSE") != "SIM"),
        "qual_lactose": g("QUAL_LACTOSE"),
        "glu_sim": _chk(gu("INTOLERANCIA_GLUTEN") == "SIM"),
        "glu_nao": _chk(gu("INTOLERANCIA_GLUTEN") != "SIM"),
        "qual_gluten": g("QUAL_GLUTEN"),
        "hip_sim": _chk(gu("HIPERTENSAO_ARTERIAL") == "SIM"),
        "hip_nao": _chk(gu("HIPERTENSAO_ARTERIAL") != "SIM"),
        "qual_hipertensao": g("QUAL_HIPERTENSAO"),
        "obe_sim": _chk(gu("APRESENTA_OBESIDADE") == "SIM"),
        "obe_nao": _chk(gu("APRESENTA_OBESIDADE") != "SIM"),
        "qual_obesidade": g("QUAL_OBESIDADE"),
        "diab_sim": _chk(gu("EH_DIABETICO") == "SIM"),
        "diab_nao": _chk(gu("EH_DIABETICO") != "SIM"),
        "qual_diabetes": g("QUAL_DIABETES"),
        "ins_sim": _chk(gu("FAZ_USO_INSULINA") == "SIM"),
        "ins_nao": _chk(gu("FAZ_USO_INSULINA") != "SIM"),
        "asm_sim": _chk(gu("EH_ASMATICO") == "SIM"),
        "asm_nao": _chk(gu("EH_ASMATICO") != "SIM"),
        "med_sim": _chk(gu("USA_MEDICAMENTO_CONTROLADO") == "SIM"),
        "med_nao": _chk(gu("USA_MEDICAMENTO_CONTROLADO") != "SIM"),
        "qual_medicamento_controlado": g("QUAL_MEDICAMENTO_CONTROLADO"),
        "bpc_sim": _chk(gu("ATENDIDO_BPC") == "SIM"),
        "bpc_nao": _chk(gu("ATENDIDO_BPC") != "SIM"),
        "pbf_sim": _chk(gu("ATENDIDO_PBF") == "SIM"),
        "pbf_nao": _chk(gu("ATENDIDO_PBF") != "SIM"),
        "eja_sim": _chk(gu("PARTICIPA_SABERES_EJA") == "SIM"),
        "eja_nao": _chk(gu("PARTICIPA_SABERES_EJA") != "SIM"),
        "peti_sim": _chk(gu("ATENDIDO_PETI") == "SIM"),
        "peti_nao": _chk(gu("ATENDIDO_PETI") != "SIM"),
        "ppl_sim": _chk(gu("ALUNO_PPL") == "SIM"),
        "ppl_nao": _chk(gu("ALUNO_PPL") != "SIM"),
        "psi_sim": _chk(gu("REEDUCACAO_PSICOMOTORA") == "SIM"),
        "psi_nao": _chk(gu("REEDUCACAO_PSICOMOTORA") != "SIM"),
        "ja_sim": _chk(gu("PROGRAMA_JOVEM_APRENDIZ") == "SIM"),
        "ja_nao": _chk(gu("PROGRAMA_JOVEM_APRENDIZ") != "SIM"),
        "polo_sim": _chk(gu("PARTICIPA_POLO_ESPORTIVO") == "SIM"),
        "polo_nao": _chk(gu("PARTICIPA_POLO_ESPORTIVO") != "SIM"),
        "mse_sim": _chk(gu("CUMPRE_MSE") == "SIM"),
        "mse_nao": _chk(gu("CUMPRE_MSE") != "SIM"),
        "tipo_mse": g("TIPO_MSE"),
        "mtrans_sim": _chk(gu("MUNICIPIO_OFERECE_TRANSPORTE") == "SIM"),
        "mtrans_nao": _chk(gu("MUNICIPIO_OFERECE_TRANSPORTE") != "SIM"),
        "poder_publico_transporte": g("PODER_PUBLICO_TRANSPORTE"),
        "utrans_sim": _chk(gu("UTILIZA_TRANSPORTE_ESCOLAR") == "SIM"),
        "utrans_nao": _chk(gu("UTILIZA_TRANSPORTE_ESCOLAR") != "SIM"),
        "percurso_transporte": g("PERCURSO_TRANSPORTE"),
        "tipo_veiculo_transporte": g("TIPO_VEICULO_TRANSPORTE"),
        "procedente_outra_rede": g("PROCEDENCIA_OUTRA_REDE"),
        "nome_escola_anterior": g("NOME_ESCOLA_ANTERIOR"),
        "nivel_ensino": g("NIVEL_ENSINO"),
        "serie_etapa_semestre": g("SERIE_ETAPA_SEMESTRE"),
        "ano_atual": g("ANO_ATUAL"),
        "serie_atual": g("SERIE_ATUAL"),
        "curso_atual": g("CURSO_ATUAL"),
        "turno_atual": g("TURNO_ATUAL"),
        "turma_atual": g("TURMA_ATUAL"),
        "procedencia_atual": g("PROCEDENCIA_ATUAL"),
        "situacao_matricula_ficha": g("SITUACAO_MATRICULA_FICHA"),
        "data_confirmacao": g("Data da Confirmação"),
        "protocolo": g("Protocolo de Atendimento")
    }
    doc.render(contexto)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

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

def verificar_duplicidade_tempo_real(sheet, dados_form, linha_atual=None):
    registros = sheet.get_all_values()
    if len(registros) <= 1:
        return None
    cpf_novo = limpar_digitos(dados_form.get("CPF", ""))
    id_novo = str(dados_form.get("ID EDUCACENSO", "")).strip()
    nome_novo = remover_acentos(dados_form.get("NOME DO ALUNO", ""))
    nasc_novo = formatar_data_br(dados_form.get("DATA NASCIMENTO", ""))

    for idx_linha, row in enumerate(registros[1:], start=2):
        if linha_atual and idx_linha == int(linha_atual):
            continue
        row_pad = (row + [""] * 13)[:13]
        id_reg = str(row_pad[0]).strip()
        turma_reg = str(row_pad[1]).strip()
        nome_reg = remover_acentos(row_pad[3])
        cpf_reg = limpar_digitos(row_pad[4])
        nasc_reg = formatar_data_br(row_pad[5])

        if cpf_novo and cpf_reg and cpf_novo == cpf_reg:
            return f"CPF {formatar_cpf(cpf_novo)} já cadastrado na linha {idx_linha} ({row_pad[3]} - Turma: {turma_reg})."
        if id_novo and id_reg and id_novo == id_reg:
            return f"ID EDUCACENSO {id_novo} já cadastrado na linha {idx_linha} ({row_pad[3]} - Turma: {turma_reg})."
        if nome_novo and nasc_novo and nome_novo == nome_reg and nasc_novo == nasc_reg:
            return f"Aluno(a) {row_pad[3]} (Nasc.: {nasc_reg}) já cadastrado na linha {idx_linha} (Turma: {turma_reg})."
    return None

def renderizar_formulario_ficha(dados_iniciais, agora_br, hoje_br, df_ref, is_novo=False, turmas_existentes=None, texto_botao="💾 Salvar Ficha Completa e Gerar Word", form_uid="edit"):
    g = lambda k, padrao="": str(dados_iniciais.get(k, "")).strip() or padrao
        
    nis_aluno = g("NIS_ALUNO")
    eh_gemeo = g("EH_GEMEO", "Não")
    sexo = g("SEXO", "Masculino")
    genero = g("GENERO")
    usa_social = g("USA_PRE_NOME_SOCIAL", "Não")
    pre_nome = g("PRE_NOME_SOCIAL")
    raca_cor = g("RACA_COR", "Parda")
    etnia_povo = g("ETNIA_POVO")
    nome_resp = g("NOME_RESPONSAVEL")
    email_resp = g("EMAIL_RESPONSAVEL")
    parentesco = g("PARENTESCO_RESPONSAVEL")
    cpf_mae = g("CPF_MAE")
    prof_mae = g("PROFISSAO_MAE")
    nome_pai = g("NOME_PAI")
    cpf_pai = g("CPF_PAI")
    prof_pai = g("PROFISSAO_PAI")
    nacionalidade = g("NACIONALIDADE", "Brasileira")
    pais_origem = g("PAIS_ORIGEM", "BRASIL")
    cidade_nasc = g("CIDADE_NASCIMENTO")
    estado_nasc = g("ESTADO_NASCIMENTO", "PA")
    com_quil = g("COMUNIDADE_QUILOMBOLA", "Não")
    com_rib = g("COMUNIDADE_RIBEIRINHA", "Não")
    com_ind = g("COMUNIDADE_INDIGENA", "Não")
    possui_rg = g("POSSUI_IDENTIDADE", "Não")
    num_rg = g("NUMERO_IDENTIDADE")
    comp_rg = g("COMPLEMENTO_IDENTIDADE")
    orgao_rg = g("ORGAO_EMISSOR_RG")
    uf_rg = g("UF_RG")
    data_exp_rg = g("DATA_EXPEDICAO_RG")
    tipo_cert = g("TIPO_CERTIDAO", "Nascimento")
    num_cert = g("NUMERO_CERTIDAO")
    livro_cert = g("LIVRO_CERTIDAO")
    folha_cert = g("FOLHA_CERTIDAO")
    data_cert = g("DATA_EMISSAO_CERTIDAO")
    mat_civil = g("MATRICULA_REGISTRO_CIVIL")
    nome_cart = g("NOME_CARTORIO")
    mun_cart = g("MUNICIPIO_CARTORIO")
    uf_cart = g("UF_CARTORIO", "PA")
    zona = g("LOCALIZACAO_ZONA", "Urbana")
    endereco = g("ENDERECO")
    num_res = g("NUMERO_RESIDENCIA")
    comp_end = g("COMPLEMENTO_ENDERECO")
    cep = g("CEP")
    bairro = g("BAIRRO")
    mun_end = g("MUNICIPIO_ENDERECO", "OEIRAS DO PARÁ")
    uc_energia = g("UNIDADE_CONSUMIDORA")
    contato_1 = g("CONTATO_1")
    contato_2 = g("CONTATO_2")
    mao = g("MAO_ESCRITA", "Destro")
    nec_aee = g("NECESSITA_AEE", "Não")
    apoio_tipo = g("APOIO_PEDAGOGICO_TIPO")
    possui_def = g("POSSUI_DEFICIENCIA", "Não")
    tipo_def = g("TIPO_DEFICIENCIA")
    tgd = g("TRANSTORNO_GLOBAL_DESENV")
    altas_hab = g("ALTAS_HABILIDADES")
    transt_apr = g("TRANSTORNO_APRENDIZAGEM")
    laudo_med = g("POSSUI_LAUDO_MEDICO", "Não")
    tipo_sangue = g("TIPO_SANGUINEO", "Não informado")
    p_alergia = g("POSSUI_ALERGIA", "Não")
    q_alergia = g("QUAL_ALERGIA")
    p_rest = g("POSSUI_RESTRICAO_ALIMENTAR", "Não")
    q_rest = g("QUAL_RESTRICAO_ALIMENTAR")
    p_lac = g("INTOLERANCIA_LACTOSE", "Não")
    q_lac = g("QUAL_LACTOSE")
    p_glu = g("INTOLERANCIA_GLUTEN", "Não")
    q_glu = g("QUAL_GLUTEN")
    p_hip = g("HIPERTENSAO_ARTERIAL", "Não")
    q_hip = g("QUAL_HIPERTENSAO")
    p_obe = g("APRESENTA_OBESIDADE", "Não")
    q_obe = g("QUAL_OBESIDADE")
    p_diab = g("EH_DIABETICO", "Não")
    q_diab = g("QUAL_DIABETES")
    usa_insulina = g("FAZ_USO_INSULINA", "Não")
    asmatico = g("EH_ASMATICO", "Não")
    p_med = g("USA_MEDICAMENTO_CONTROLADO", "Não")
    q_med = g("QUAL_MEDICAMENTO_CONTROLADO")
    bpc = g("ATENDIDO_BPC", "Não")
    pbf = g("ATENDIDO_PBF", "Não")
    saberes_eja = g("PARTICIPA_SABERES_EJA", "Não")
    peti = g("ATENDIDO_PETI", "Não")
    ppl = g("ALUNO_PPL", "Não")
    psico = g("REEDUCACAO_PSICOMOTORA", "Não")
    jovem_apr = g("PROGRAMA_JOVEM_APRENDIZ", "Não")
    polo_esp = g("PARTICIPA_POLO_ESPORTIVO", "Não")
    cumpre_mse = g("CUMPRE_MSE", "Não")
    tipo_mse = g("TIPO_MSE")
    mun_trans = g("MUNICIPIO_OFERECE_TRANSPORTE", "Não")
    poder_pub = g("PODER_PUBLICO_TRANSPORTE")
    util_trans = g("UTILIZA_TRANSPORTE_ESCOLAR", "Não")
    percurso = g("PERCURSO_TRANSPORTE")
    tipo_veic = g("TIPO_VEICULO_TRANSPORTE")
    confirmou_revisao = False

    def opcoes_com_valor(lista_base, val_atual):
        v = str(val_atual).strip()
        lista = list(lista_base)
        if v and all(item.upper() != v.upper() for item in lista):
            lista.append(v)
        return lista

    def idx_opt(lista, val, padrao=0):
        v = str(val).strip()
        if v == "" and "" in lista:
            return None
        for i, item in enumerate(lista):
            if item.upper() == v.upper():
                return i
        return None if "" in lista else padrao


    def multiselect_com_outro(col_obj, label, opcoes_base, valor_salvo_str, key_prefix):
        itens_salvos = [x.strip() for x in str(valor_salvo_str).split(",") if x.strip()]
        opcoes_completas = list(opcoes_base) + ["Outro (Digitar)"]
        selecionados_padrao = []
        extras_salvos = []
        for it in itens_salvos:
            match = next((op for op in opcoes_base if op.upper() == it.upper()), None)
            if match:
                selecionados_padrao.append(match)
            else:
                extras_salvos.append(it)
        if extras_salvos and "Outro (Digitar)" not in selecionados_padrao:
            selecionados_padrao.append("Outro (Digitar)")

        escolhidos = col_obj.multiselect(
            label,
            opcoes_completas,
            default=selecionados_padrao,
            placeholder="Selecione...",
            key=f"{form_uid}_{key_prefix}_ms"
        )

        resultado = [x for x in escolhidos if x != "Outro (Digitar)"]
        if "Outro (Digitar)" in escolhidos:
            txt_outro = col_obj.text_input(
                f"Especifique ({label})",
                value=", ".join(extras_salvos),
                key=f"{form_uid}_{key_prefix}_outro"
            ).strip()
            if txt_outro:
                resultado.append(txt_outro)
        return ", ".join(resultado)

    persist_key = f"{form_uid}_persist"
    if persist_key not in st.session_state:
        st.session_state[persist_key] = {}

    # 1. Antes de tudo, salva no persist qualquer valor que já esteja no session_state
    chaves_ignorar = (
        persist_key, f"{form_uid}_etapa_atual", f"{form_uid}_nav_radio",
        f"{form_uid}_btn_ant", f"{form_uid}_btn_prox", f"{form_uid}_btn_rascunho",
        f"{form_uid}_btn_salvar", f"{form_uid}_scroll_top", f"{form_uid}_idade_disp"
    )
    for k_ss, v_ss in list(st.session_state.items()):
        if k_ss.startswith(f"{form_uid}_") and k_ss not in chaves_ignorar:
            if str(v_ss).strip() != "" or k_ss not in st.session_state[persist_key]:
                st.session_state[persist_key][k_ss] = v_ss

    # 2. Inicializa os campos com máscara usando o persist (se já digitado) ou o valor da planilha
    campos_mascara = {
        "data_nasc": formatar_data_br(g("DATA NASCIMENTO")),
        "cpf_aluno": formatar_cpf(g("CPF")),
        "cpf_mae": formatar_cpf(g("CPF_MAE")),
        "cpf_pai": formatar_cpf(g("CPF_PAI")),
        "data_exp_rg": formatar_data_br(g("DATA_EXPEDICAO_RG")),
        "data_cert": formatar_data_br(g("DATA_EMISSAO_CERTIDAO")),
        "mat_civil": formatar_matricula_civil(g("MATRICULA_REGISTRO_CIVIL")),
        "cep": formatar_cep(g("CEP")),
        "contato_1": formatar_telefone(g("CONTATO_1")),
        "contato_2": formatar_telefone(g("CONTATO_2")),
    }
    for ck, cval in campos_mascara.items():
        full_k = f"{form_uid}_{ck}"
        val_salvo = st.session_state[persist_key].get(full_k, "")
        val_final = val_salvo if str(val_salvo).strip() != "" else cval
        st.session_state[full_k] = val_final
        st.session_state[persist_key][full_k] = val_final

    def get_persist(suffix, padrao=""):
        full_k = f"{form_uid}_{suffix}"
        v_ss = st.session_state.get(full_k, "")
        if str(v_ss).strip() != "":
            return v_ss
        v_per = st.session_state[persist_key].get(full_k, "")
        if str(v_per).strip() != "":
            return v_per
        return padrao

    etapa_key = f"{form_uid}_etapa_atual"
    if etapa_key not in st.session_state:
        st.session_state[etapa_key] = 1

    if st.session_state.pop(f"{form_uid}_scroll_top", False):
        import streamlit.components.v1 as components
        components.html(
            "<script>window.parent.document.querySelector('section.main').scrollTo({top: 0, behavior: 'smooth'});</script>",
            height=0
        )

    nomes_etapas = [
        "1️⃣ Confirmação & Escolaridade",
        "2️⃣ Identificação & Filiação",
        "3️⃣ Origem & Documentos",
        "4️⃣ Endereço & Contatos",
        "5️⃣ Educação Especial & Saúde",
        "6️⃣ Programas & Transporte"
    ]

    etapa_atual = st.session_state[etapa_key]
    st.progress(etapa_atual / 6.0, text=f"**Progresso do Preenchimento: Etapa {etapa_atual}/6 — {nomes_etapas[etapa_atual - 1]}**")

    def mudar_etapa(nova_etapa, atualizar_radio=True):
        for k_ss, v_ss in list(st.session_state.items()):
            if k_ss.startswith(f"{form_uid}_") and k_ss not in chaves_ignorar:
                st.session_state[persist_key][k_ss] = v_ss
        st.session_state[etapa_key] = nova_etapa
        if atualizar_radio:
            st.session_state[f"{form_uid}_nav_radio"] = nova_etapa
        st.session_state[f"{form_uid}_scroll_top"] = True

    if st.session_state.get(f"{form_uid}_nav_radio") != etapa_atual:
        st.session_state[f"{form_uid}_nav_radio"] = etapa_atual

    escolha_etapa = st.radio(
        "Navegação Rápida entre Abas:",
        options=[1, 2, 3, 4, 5, 6],
        index=etapa_atual - 1,
        format_func=lambda n: f"{n}/6 • {nomes_etapas[n - 1]}",
        horizontal=True,
        key=f"{form_uid}_nav_radio"
    )

    if escolha_etapa != etapa_atual:
        mudar_etapa(escolha_etapa, atualizar_radio=False)
        st.rerun()

    if is_novo and df_ref is not None and not df_ref.empty:
        cpf_dig_check = limpar_digitos(st.session_state.get(f"{form_uid}_cpf_aluno", ""))
        if len(cpf_dig_check) == 11:
            dup_df = df_ref[df_ref["CPF"].apply(limpar_digitos) == cpf_dig_check]
            if not dup_df.empty:
                r_dup = dup_df.iloc[0]
                st.warning(f"⚠️ **Atenção (Prevenção de Duplicidade):** O CPF **{formatar_cpf(cpf_dig_check)}** já pertence a **{r_dup['NOME DO ALUNO']}** (Turma: {r_dup['TURMA']}).")

    st.divider()

    op_turno = ["MANHÃ", "TARDE", "NOITE"]
    turno_sug = g("TURNO Q VAI ESTURDAR") or g("TURNO")
    op_sit = ["CONFIRMADA", "PENDENTE"]
    sit_ant = g("SITUAÇÃO").upper()
    data_conf_ant = g("Data da Confirmação")
    prot_atual = g("Protocolo de Atendimento")
    protocolo_final = prot_atual if prot_atual else gerar_protocolo_unico(agora_br)
    op_sigep = ["PENDENTE", "OK"]
    op_proc = [
        "Não",
        "RECEBIDO NA 2ª AVALIAÇÃO",
        "RECEBIDO NA 3ª AVALIAÇÃO",
        "RECEBIDO NA 4ª AVALIAÇÃO"
    ]
    val_proc = g("PROCEDENCIA_OUTRA_REDE", "Não")
    if val_proc.upper() == "SIM":
        val_proc = "RECEBIDO NA 2ª AVALIAÇÃO"
    op_nivel = ["", "Ensino Médio", "EJA Médio"]
    op_serie_etapa = ["", "1ª SÉRIE", "2ª SÉRIE", "3ª SÉRIE", "1ª ETAPA", "2ª ETAPA"]
    op_curso = [
        "",
        "ENS. MED REGULAR - NEM",
        "ENS. MED. EJA - ETAPA UNICA",
        "ENS. MED. EJA - NEM - 1 E 2 CICLO"
    ]
    op_turno_atual = ["", "MANHÃ", "TARDE", "NOITE"]

    if etapa_atual == 1:
        st.subheader("1/6 — Confirmação de Matrícula")
        c1, c2, c3 = st.columns(3)
        id_educacenso = c1.text_input("1. Código INEP / ID EDUCACENSO", value=g("ID EDUCACENSO"), key=f"{form_uid}_id_inep")
        turno_estudar = c2.selectbox("2. Turno que vai estudar *", op_turno, index=idx_opt(op_turno, turno_sug), key=f"{form_uid}_turno_estudar")
        situacao = c3.selectbox("3. Situação *", op_sit, index=idx_opt(op_sit, g("SITUAÇÃO", "CONFIRMADA")), key=f"{form_uid}_situacao")

        c4, c5, c6 = st.columns(3)
        if situacao == "CONFIRMADA" and sit_ant != "CONFIRMADA":
            data_conf_prev = hoje_br
        else:
            data_conf_prev = data_conf_ant if data_conf_ant else hoje_br
        c4.text_input("4. Data de Confirmação (Automática)", value=data_conf_prev, disabled=True, key=f"{form_uid}_data_conf")
        c5.text_input("5. Protocolo de Atendimento", value=protocolo_final, disabled=True, key=f"{form_uid}_protocolo")
        no_sigep = c6.selectbox("6. No Sigep", op_sigep, index=idx_opt(op_sigep, g("NO SIGEP", "PENDENTE")), key=f"{form_uid}_sigep")

        st.divider()
        st.subheader("Procedência e Dados Escolares")
        e1, e2, e3 = st.columns(3)
        if is_novo:
            op_turmas = ["NÃO PACTUADO"] + (turmas_existentes or [])
            turma_ant = e1.selectbox("Turma (Ano Anterior)", op_turmas, key=f"{form_uid}_turma_ant")
        else:
            turma_ant = e1.text_input("Turma (Ano Anterior)", value=g("TURMA"), key=f"{form_uid}_turma_ant")
        turno_ant = e2.selectbox("Turno (Ano Anterior)", ["MANHÃ", "TARDE", "NOITE", ""], index=idx_opt(["MANHÃ", "TARDE", "NOITE", ""], g("TURNO")), key=f"{form_uid}_turno_ant")
        escola_ant = e3.text_input("Nome da Escola Anterior", value=g("NOME_ESCOLA_ANTERIOR"), key=f"{form_uid}_escola_ant")

        proc_outra = st.selectbox(
            "É aluno(a) Procedente de outra rede de Ensino, após a 1ª avaliação, com parâmetros diferenciados da SEDUC-PA?",
            op_proc,
            index=idx_opt(op_proc, val_proc),
            key=f"{form_uid}_proc_outra"
        )

        e4, e5 = st.columns(2)
        nivel_ensino = e4.selectbox("Nível de Ensino", op_nivel, index=idx_opt(op_nivel, g("NIVEL_ENSINO")), key=f"{form_uid}_nivel")
        serie_etapa = e5.selectbox("Série / Etapa / Semestre", op_serie_etapa, index=idx_opt(op_serie_etapa, g("SERIE_ETAPA_SEMESTRE")), key=f"{form_uid}_serie_etapa")

        st.markdown("**Quadro da Turma Atual**")
        t1, t2, t3, t4 = st.columns(4)
        ano_atual = t1.text_input("Ano", value=g("ANO_ATUAL", str(agora_br.year)), key=f"{form_uid}_ano_atual")
        serie_atual = t2.selectbox("Série", op_serie_etapa, index=idx_opt(op_serie_etapa, g("SERIE_ATUAL")), key=f"{form_uid}_serie_atual")
        curso_atual = t3.selectbox("Curso", op_curso, index=idx_opt(op_curso, g("CURSO_ATUAL")), key=f"{form_uid}_curso_atual")
        turno_atual = t4.selectbox("Turno", op_turno_atual, index=idx_opt(op_turno_atual, g("TURNO_ATUAL")), key=f"{form_uid}_turno_atual")

        t5, t6, t7 = st.columns(3)
        turma_atual = t5.text_input("Turma", value=g("TURMA_ATUAL"), key=f"{form_uid}_turma_atual")
        proc_atual = t6.text_input("Procedência", value=g("PROCEDENCIA_ATUAL"), key=f"{form_uid}_proc_atual")
        sit_ficha = t7.text_input("Situação (Quadro Atual)", value=g("SITUACAO_MATRICULA_FICHA"), key=f"{form_uid}_sit_ficha")
    else:
        id_educacenso = st.session_state.get(f"{form_uid}_id_inep", g("ID EDUCACENSO"))
        turno_estudar = st.session_state.get(f"{form_uid}_turno_estudar", turno_sug or "MANHÃ")
        situacao = st.session_state.get(f"{form_uid}_situacao", g("SITUAÇÃO", "CONFIRMADA"))
        if situacao == "CONFIRMADA" and sit_ant != "CONFIRMADA":
            data_conf_prev = hoje_br
        else:
            data_conf_prev = data_conf_ant if data_conf_ant else hoje_br
        no_sigep = st.session_state.get(f"{form_uid}_sigep", g("NO SIGEP", "PENDENTE"))
        turma_ant = st.session_state.get(f"{form_uid}_turma_ant", "NÃO PACTUADO" if is_novo else g("TURMA"))
        turno_ant = st.session_state.get(f"{form_uid}_turno_ant", g("TURNO"))
        escola_ant = st.session_state.get(f"{form_uid}_escola_ant", g("NOME_ESCOLA_ANTERIOR"))
        proc_outra = st.session_state.get(f"{form_uid}_proc_outra", val_proc)
        nivel_ensino = st.session_state.get(f"{form_uid}_nivel", g("NIVEL_ENSINO"))
        serie_etapa = st.session_state.get(f"{form_uid}_serie_etapa", g("SERIE_ETAPA_SEMESTRE"))
        ano_atual = st.session_state.get(f"{form_uid}_ano_atual", g("ANO_ATUAL", str(agora_br.year)))
        serie_atual = st.session_state.get(f"{form_uid}_serie_atual", g("SERIE_ATUAL"))
        curso_atual = st.session_state.get(f"{form_uid}_curso_atual", g("CURSO_ATUAL"))
        turno_atual = st.session_state.get(f"{form_uid}_turno_atual", g("TURNO_ATUAL"))
        turma_atual = st.session_state.get(f"{form_uid}_turma_atual", g("TURMA_ATUAL"))
        proc_atual = st.session_state.get(f"{form_uid}_proc_atual", g("PROCEDENCIA_ATUAL"))
        sit_ficha = st.session_state.get(f"{form_uid}_sit_ficha", g("SITUACAO_MATRICULA_FICHA"))


    # ==========================================
    # ABA 2 (2/6): IDENTIFICAÇÃO & FILIAÇÃO
    # ==========================================
    if etapa_atual == 2:
        st.subheader("2/6 — Identificação do Aluno")
        i1, i2, i3 = st.columns([2, 1, 1])
        nome_aluno = i1.text_input("Nome Completo do Aluno *", value=get_persist("nome_aluno", g("NOME DO ALUNO")), key=f"{form_uid}_nome_aluno")
        nis_aluno = i2.text_input("NIS do Aluno", value=get_persist("nis", g("NIS_ALUNO")), key=f"{form_uid}_nis")
        eh_gemeo = i3.selectbox("É gêmeo?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], get_persist("gemeo", g("EH_GEMEO", "Não"))), key=f"{form_uid}_gemeo")

        i4, i5, i6, i7 = st.columns(4)
        data_nasc = i4.text_input(
            "Data Nascimento (DD/MM/AAAA)",
            key=f"{form_uid}_data_nasc",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_data_nasc", formatar_data_br)
        )
        from datetime import datetime
        idade_calc = ""
        dn_limpa = str(data_nasc or g("DATA NASCIMENTO")).strip().split(" ")[0]
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                dt_n = datetime.strptime(dn_limpa, fmt).date()
                hoje_dt = agora_br.date()
                anos = hoje_dt.year - dt_n.year - ((hoje_dt.month, hoje_dt.day) < (dt_n.month, dt_n.day))
                if 0 <= anos <= 120:
                    idade_calc = str(anos)
                break
            except ValueError:
                continue
        if not idade_calc:
           from datetime import datetime
        idade_calc = ""
        dn_limpa = str(data_nasc or g("DATA NASCIMENTO")).strip().split(" ")[0]
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                dt_n = datetime.strptime(dn_limpa, fmt).date()
                hoje_dt = agora_br.date()
                anos = hoje_dt.year - dt_n.year - ((hoje_dt.month, hoje_dt.day) < (dt_n.month, dt_n.day))
                if 0 <= anos <= 120:
                    idade_calc = f"{anos} anos"
                break
            except ValueError:
                continue
        if not idade_calc:
            idade_calc = calcular_idade(data_nasc, agora_br) or g("IDADE")


        st.session_state[f"{form_uid}_idade_disp"] = idade_calc
        i5.text_input("Idade (Automática)", disabled=True, key=f"{form_uid}_idade_disp")

        sexo = i6.selectbox("Sexo", ["Masculino", "Feminino"], index=idx_opt(["Masculino", "Feminino"], get_persist("sexo", g("SEXO", "Masculino"))), key=f"{form_uid}_sexo")

        op_genero = opcoes_com_valor(["", "Não se aplica","Trans. Masculino", "Trans. Feminino", "Outros"], get_persist("genero", g("GENERO")))
        genero = i7.selectbox("Gênero", op_genero, index=idx_opt(op_genero, get_persist("genero", g("GENERO"))), placeholder="Selecione...", key=f"{form_uid}_genero")

        i8, i9, i10, i11 = st.columns(4)
        usa_social = i8.selectbox("Utiliza pré-nome social?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], get_persist("usa_social", g("USA_PRE_NOME_SOCIAL", "Não"))), key=f"{form_uid}_usa_social")
        pre_nome = i9.text_input("Pré-Nome Social", value=get_persist("pre_nome", g("PRE_NOME_SOCIAL")), disabled=(usa_social != "Sim"), key=f"{form_uid}_pre_nome")
        op_raca = ["Parda", "Branca", "Preta", "Amarela", "Indígena", "Não Declarado"]
        raca_cor = i10.selectbox("Raça / Cor", op_raca, index=idx_opt(op_raca, get_persist("raca", g("RACA_COR", "Parda"))), key=f"{form_uid}_raca")
        etnia_povo = i11.text_input("Etnia / Povo (se indígena)", value=get_persist("etnia", g("ETNIA_POVO")), disabled=(raca_cor != "Indígena"), key=f"{form_uid}_etnia")

        st.divider()
        st.subheader("Responsável e Filiação")
        r1, r2, r3 = st.columns([2, 2, 1.2])
        nome_resp = r1.text_input("Nome do Responsável pela Matrícula", value=get_persist("nome_resp", g("NOME_RESPONSAVEL")), key=f"{form_uid}_nome_resp")
        email_resp = r2.text_input("E-mail do Responsável pela Matrícula", value=get_persist("email_resp", g("EMAIL_RESPONSAVEL")), key=f"{form_uid}_email_resp")
        op_parentesco = opcoes_com_valor([
            "", "Mãe", "Pai", "O(A) Próprio(a)", "Avô", "Avó", "Irmão", "Irmã",
            "Padrasto", "Madrasta", "Cunhado", "Cunhada", "Padrinho", "Madrinha",
            "Tutor", "Tutora", "Outros"
        ], get_persist("parentesco", g("PARENTESCO_RESPONSAVEL")))
        parentesco = r3.selectbox("Parentesco do Responsável", op_parentesco, index=idx_opt(op_parentesco, get_persist("parentesco", g("PARENTESCO_RESPONSAVEL"))), placeholder="Selecione...", key=f"{form_uid}_parentesco")

        m1, m2, m3 = st.columns([2, 1, 1.5])
        nome_mae = m1.text_input("Filiação 1 (Nome da Mãe)", value=get_persist("nome_mae", g("NOME DA MÃE")), key=f"{form_uid}_nome_mae")
        cpf_mae = m2.text_input(
            "CPF da Mãe",
            key=f"{form_uid}_cpf_mae",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_mae", formatar_cpf)
        )
        prof_mae = m3.text_input("Profissão da Mãe", value=get_persist("prof_mae", g("PROFISSAO_MAE")), key=f"{form_uid}_prof_mae")

        p1, p2, p3 = st.columns([2, 1, 1.5])
        nome_pai = p1.text_input("Filiação 2 (Nome do Pai)", value=get_persist("nome_pai", g("NOME_PAI")), key=f"{form_uid}_nome_pai")
        cpf_pai = p2.text_input(
            "CPF do Pai",
            key=f"{form_uid}_cpf_pai",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_pai", formatar_cpf)
        )
        prof_pai = p3.text_input("Profissão do Pai", value=get_persist("prof_pai", g("PROFISSAO_PAI")), key=f"{form_uid}_prof_pai")
    else:
        nome_aluno = get_persist("nome_aluno", g("NOME DO ALUNO"))
        nis_aluno = get_persist("nis", g("NIS_ALUNO"))
        eh_gemeo = get_persist("gemeo", g("EH_GEMEO", "Não"))
        data_nasc = get_persist("data_nasc", g("DATA NASCIMENTO"))
        idade_calc = calcular_idade(data_nasc, agora_br) or g("IDADE")
        sexo = get_persist("sexo", g("SEXO", "Masculino"))
        genero = get_persist("genero", g("GENERO"))
        usa_social = get_persist("usa_social", g("USA_PRE_NOME_SOCIAL", "Não"))
        pre_nome = get_persist("pre_nome", g("PRE_NOME_SOCIAL"))
        raca_cor = get_persist("raca", g("RACA_COR", "Parda"))
        etnia_povo = get_persist("etnia", g("ETNIA_POVO"))
        nome_resp = get_persist("nome_resp", g("NOME_RESPONSAVEL"))
        email_resp = get_persist("email_resp", g("EMAIL_RESPONSAVEL"))
        parentesco = get_persist("parentesco", g("PARENTESCO_RESPONSAVEL"))
        nome_mae = get_persist("nome_mae", g("NOME DA MÃE"))
        cpf_mae = get_persist("cpf_mae", g("CPF_MAE"))
        prof_mae = get_persist("prof_mae", g("PROFISSAO_MAE"))
        nome_pai = get_persist("nome_pai", g("NOME_PAI"))
        cpf_pai = get_persist("cpf_pai", g("CPF_PAI"))
        prof_pai = get_persist("prof_pai", g("PROFISSAO_PAI"))

    # ==========================================
    # ABA 3 (3/6): ORIGEM & DOCUMENTOS
    # ==========================================
    if etapa_atual == 3:
        st.subheader("3/6 — Origem e Comunidades Tradicionais")
        o1, o2, o3, o4 = st.columns(4)
        op_nac = ["Brasileira", "Brasileira (Naturalizado)", "Estrangeira"]
        nacionalidade = o1.selectbox("Nacionalidade", op_nac, index=idx_opt(op_nac, get_persist("nac", g("NACIONALIDADE", "Brasileira"))), key=f"{form_uid}_nac")
        pais_origem = o2.text_input("País de Origem", value=get_persist("pais", g("PAIS_ORIGEM", "BRASIL")), key=f"{form_uid}_pais")
        cidade_nasc = o3.text_input("Cidade de Nascimento", value=get_persist("cid_nasc", g("CIDADE_NASCIMENTO")), key=f"{form_uid}_cid_nasc")
        estado_nasc = o4.text_input("Estado (UF)", value=get_persist("uf_nasc", g("ESTADO_NASCIMENTO", "PA")), key=f"{form_uid}_uf_nasc")

        cm1, cm2, cm3 = st.columns(3)
        com_quil = cm1.selectbox("Comunidade Quilombola?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], get_persist("quil", g("COMUNIDADE_QUILOMBOLA", "Não"))), key=f"{form_uid}_quil")
        com_rib = cm2.selectbox("Comunidade Ribeirinha?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], get_persist("rib", g("COMUNIDADE_RIBEIRINHA", "Não"))), key=f"{form_uid}_rib")
        com_ind = cm3.selectbox("Comunidade Indígena?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], get_persist("ind", g("COMUNIDADE_INDIGENA", "Não"))), key=f"{form_uid}_ind")

        st.divider()

        st.subheader("Documentos Civis do Aluno")
        c_cpf, c_possui = st.columns([1.2, 1])
        cpf_aluno = c_cpf.text_input(
            "CPF do Aluno",
            key=f"{form_uid}_cpf_aluno",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_aluno", formatar_cpf)
        )
        rg_existente = get_persist("num_rg", g("NUMERO_IDENTIDADE"))
        padrao_possui_rg = "Sim" if str(rg_existente).strip() else g("POSSUI_IDENTIDADE", "Não")
        possui_rg = c_possui.selectbox(
            "Possui Identidade (RG)?",
            ["Não", "Sim"],
            index=idx_opt(["Não", "Sim"], get_persist("possui_rg", padrao_possui_rg)),
            placeholder="Selecione...",
            key=f"{form_uid}_possui_rg"
        )

        st.markdown("**Dados do RG**")
        d1, d2, d3 = st.columns([1.5, 1.5, 1])
        num_rg = d1.text_input("Nº da Identidade", value=get_persist("num_rg", g("NUMERO_IDENTIDADE")), key=f"{form_uid}_num_rg")
        comp_rg = d2.text_input("Complemento RG", value=get_persist("comp_rg", g("COMPLEMENTO_IDENTIDADE")), key=f"{form_uid}_comp_rg")
        orgao_rg = d3.text_input("Órgão Emissor", value=get_persist("orgao_rg", g("ORGAO_EMISSOR_RG")), key=f"{form_uid}_orgao_rg")

        d4, d5 = st.columns([1, 1.5])
        uf_rg = d4.text_input("UF do RG", value=get_persist("uf_rg", g("UF_RG")), key=f"{form_uid}_uf_rg")
        data_exp_rg = d5.text_input(
            "Data Expedição RG",
            key=f"{form_uid}_data_exp_rg",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_data_exp_rg", formatar_data_br)
        )
        if str(num_rg).strip() and possui_rg != "Sim":
            possui_rg = "Sim"


        st.markdown("**Certidão Civil**")
        modelo_padrao_idx = 1 if (not get_persist("mat_civil", g("MATRICULA_REGISTRO_CIVIL")) and (get_persist("num_cert", g("NUMERO_CERTIDAO")) or get_persist("livro_cert", g("LIVRO_CERTIDAO")))) else 0
        c_mod1, c_mod2 = st.columns([1.2, 2.5])
        tipo_cert = c_mod1.selectbox("Tipo de Certidão", ["Nascimento", "Casamento"], index=idx_opt(["Nascimento", "Casamento"], get_persist("tipo_cert", g("TIPO_CERTIDAO", "Nascimento"))), key=f"{form_uid}_tipo_cert")
        modelo_certidao = c_mod2.radio(
            "Modelo da Certidão:",
            ["Modelo Novo (Matrícula 32 dígitos)", "Modelo Antigo (Livro / Folha / Termo)"],
            index=modelo_padrao_idx,
            horizontal=True,
            key=f"{form_uid}_modelo_cert"
        )

        if modelo_certidao.startswith("Modelo Novo"):
            mat_civil = st.text_input(
                "Matrícula do Registro Civil (32 dígitos)",
                key=f"{form_uid}_mat_civil",
                on_change=aplicar_mascara_key,
                args=(f"{form_uid}_mat_civil", formatar_matricula_civil)
            )
            qtd_dig_mat = len(limpar_digitos(mat_civil))
            if 0 < qtd_dig_mat < 32:
                st.caption(f"⚠️ Dígitos informados: {qtd_dig_mat}/32.")
            num_cert = ""
            livro_cert = ""
            folha_cert = ""
        else:
            ca1, ca2, ca3 = st.columns(3)
            num_cert = ca1.text_input("Nº da Certidão", value=get_persist("num_cert", g("NUMERO_CERTIDAO")), key=f"{form_uid}_num_cert")
            livro_cert = ca2.text_input("Livro", value=get_persist("livro_cert", g("LIVRO_CERTIDAO")), key=f"{form_uid}_livro_cert")
            folha_cert = ca3.text_input("Folha", value=get_persist("folha_cert", g("FOLHA_CERTIDAO")), key=f"{form_uid}_folha_cert")
            mat_civil = ""
            
        ct1, ct2, ct3, ct4 = st.columns([2, 1.5, 0.7, 1.2])
        nome_cart = ct1.text_input("Nome do Cartório de Registro", value=get_persist("nome_cart", g("NOME_CARTORIO")), key=f"{form_uid}_nome_cart")
        mun_cart = ct2.text_input("Município do Cartório", value=get_persist("mun_cart", g("MUNICIPIO_CARTORIO")), key=f"{form_uid}_mun_cart")
        uf_cart = ct3.text_input("UF do Cartório", value=get_persist("uf_cart", g("UF_CARTORIO", "PA")), key=f"{form_uid}_uf_cart")
        data_cert = ct4.text_input(
            "Data da Emissão da Certidão",
            key=f"{form_uid}_data_cert",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_data_cert", formatar_data_br)
        )
    else:
        nacionalidade = get_persist("nac", g("NACIONALIDADE", "Brasileira"))
        pais_origem = get_persist("pais", g("PAIS_ORIGEM", "BRASIL"))
        cidade_nasc = get_persist("cid_nasc", g("CIDADE_NASCIMENTO"))
        estado_nasc = get_persist("uf_nasc", g("ESTADO_NASCIMENTO", "PA"))
        com_quil = get_persist("quil", g("COMUNIDADE_QUILOMBOLA", "Não"))
        com_rib = get_persist("rib", g("COMUNIDADE_RIBEIRINHA", "Não"))
        com_ind = get_persist("ind", g("COMUNIDADE_INDIGENA", "Não"))
        cpf_aluno = get_persist("cpf_aluno", g("CPF"))
        possui_rg = "Sim" if str(num_rg).strip() else get_persist("possui_rg", g("POSSUI_IDENTIDADE", "Não"))
        num_rg = get_persist("num_rg", g("NUMERO_IDENTIDADE"))
        comp_rg = get_persist("comp_rg", g("COMPLEMENTO_IDENTIDADE"))
        orgao_rg = get_persist("orgao_rg", g("ORGAO_EMISSOR_RG"))
        uf_rg = get_persist("uf_rg", g("UF_RG"))
        data_exp_rg = get_persist("data_exp_rg", g("DATA_EXPEDICAO_RG"))
        tipo_cert = get_persist("tipo_cert", g("TIPO_CERTIDAO", "Nascimento"))
        mat_civil = get_persist("mat_civil", g("MATRICULA_REGISTRO_CIVIL"))
        num_cert = get_persist("num_cert", g("NUMERO_CERTIDAO"))
        livro_cert = get_persist("livro_cert", g("LIVRO_CERTIDAO"))
        folha_cert = get_persist("folha_cert", g("FOLHA_CERTIDAO"))
        nome_cart = get_persist("nome_cart", g("NOME_CARTORIO"))
        mun_cart = get_persist("mun_cart", g("MUNICIPIO_CARTORIO"))
        uf_cart = get_persist("uf_cart", g("UF_CARTORIO", "PA"))
        data_cert = get_persist("data_cert", g("DATA_EMISSAO_CERTIDAO"))
            

    # ==========================================
    # ABA 4 (4/6): ENDEREÇO & CONTATOS
    # ==========================================
    if etapa_atual == 4:
        st.subheader("4/6 — Endereço Residencial e Contatos")
        en1, en2, en3, en4 = st.columns([1.2, 2.5, 0.8, 1.5])
        zona = en1.selectbox("Localização", ["Urbana", "Rural"], index=idx_opt(["Urbana", "Rural"], get_persist("zona", g("LOCALIZACAO_ZONA", "Urbana"))), key=f"{form_uid}_zona")
        endereco = en2.text_input("Endereço (Rua / Av. / Ramal)", value=get_persist("endereco", g("ENDERECO")), key=f"{form_uid}_endereco")
        num_res = en3.text_input("Número", value=get_persist("num_res", g("NUMERO_RESIDENCIA")), key=f"{form_uid}_num_res")
        comp_end = en4.text_input("Complemento", value=get_persist("comp_end", g("COMPLEMENTO_ENDERECO")), key=f"{form_uid}_comp_end")

        en5, en6, en7, en8 = st.columns(4)
        cep = en5.text_input(
            "CEP",
            key=f"{form_uid}_cep",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cep", formatar_cep)
        )

        bairro_salvo = get_persist("bairro_rural", g("BAIRRO")) if zona != "Urbana" else get_persist("bairro_sel", g("BAIRRO"))
        if zona == "Urbana":
            op_bairros = [""] + BAIRROS_OEIRAS + ["Outro (Digitar)"]
            if bairro_salvo and all(b.upper() != bairro_salvo.upper() for b in BAIRROS_OEIRAS):
                idx_b = len(op_bairros) - 1
            else:
                idx_b = idx_opt(op_bairros, bairro_salvo)
            bairro_sel = en6.selectbox("Bairro (Zona Urbana)", op_bairros, index=idx_b, key=f"{form_uid}_bairro_sel")
            if bairro_sel == "Outro (Digitar)":
                val_outro_b = get_persist("bairro_outro", bairro_salvo if all(b.upper() != bairro_salvo.upper() for b in BAIRROS_OEIRAS) else "")
                bairro = en6.text_input("Digite o Nome do Bairro", value=val_outro_b, key=f"{form_uid}_bairro_outro")
            else:
                bairro = bairro_sel
        else:
            bairro = en6.text_input("Comunidade / Localidade (Zona Rural)", value=bairro_salvo, key=f"{form_uid}_bairro_rural")

        mun_end = en7.text_input("Município", value=get_persist("mun_end", g("MUNICIPIO_ENDERECO", "OEIRAS DO PARÁ")), key=f"{form_uid}_mun_end")
        uc_energia = en8.text_input("Unidade Consumidora (Energia)", value=get_persist("uc", g("UNIDADE_CONSUMIDORA")), key=f"{form_uid}_uc")

        ct_1, ct_2 = st.columns(2)
        contato_1 = ct_1.text_input(
            "Contato 1 (Telefone / WhatsApp)",
            key=f"{form_uid}_contato_1",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_contato_1", formatar_telefone)
        )
        contato_2 = ct_2.text_input(
            "Contato 2 (Recado)",
            key=f"{form_uid}_contato_2",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_contato_2", formatar_telefone)
        )
    else:
        zona = get_persist("zona", g("LOCALIZACAO_ZONA", "Urbana"))
        endereco = get_persist("endereco", g("ENDERECO"))
        num_res = get_persist("num_res", g("NUMERO_RESIDENCIA"))
        comp_end = get_persist("comp_end", g("COMPLEMENTO_ENDERECO"))
        cep = get_persist("cep", g("CEP"))
        if zona == "Urbana":
            bs = get_persist("bairro_sel", g("BAIRRO"))
            bairro = get_persist("bairro_outro", g("BAIRRO")) if bs == "Outro (Digitar)" else bs
        else:
            bairro = get_persist("bairro_rural", g("BAIRRO"))
        mun_end = get_persist("mun_end", g("MUNICIPIO_ENDERECO", "OEIRAS DO PARÁ"))
        uc_energia = get_persist("uc", g("UNIDADE_CONSUMIDORA"))
        contato_1 = get_persist("contato_1", g("CONTATO_1"))
        contato_2 = get_persist("contato_2", g("CONTATO_2"))

    # ==========================================
    # ABA 5 (5/6): EDUCAÇÃO ESPECIAL & SAÚDE
    # ==========================================
    if etapa_atual == 5:
        st.subheader("5/6 — Educação Especial / Inclusão")
        ee1, ee2, ee3 = st.columns(3)
        mao = ee1.selectbox("Mão utilizada para escrita", ["Destro", "Canhoto", "Ambidestro"], index=idx_opt(["Destro", "Canhoto", "Ambidestro"], g("MAO_ESCRITA", "Destro")), key=f"{form_uid}_mao")
        nec_aee = ee2.selectbox("Necessita atendimento especializado(Apoio Pedagógico)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("NECESSITA_AEE", "Não")), key=f"{form_uid}_nec_aee")

        if nec_aee == "Sim":
            op_apoio = opcoes_com_valor(["", "Apoio Escolar/Cuidador", "Intérprete de Libras", "Brailista", "Outro (Digitar)"], g("APOIO_PEDAGOGICO_TIPO"))
            apoio_sel = ee3.selectbox("Apoio Pedagógico (Tipo)", op_apoio, index=idx_opt(op_apoio, g("APOIO_PEDAGOGICO_TIPO")), key=f"{form_uid}_apoio_sel")
            if apoio_sel == "Outro (Digitar)":
                apoio_tipo = ee3.text_input("Especifique o Apoio Pedagógico", value="", key=f"{form_uid}_apoio_outro")
            else:
                apoio_tipo = apoio_sel
        else:
            apoio_tipo = ""

        st.markdown("**Condições Específicas (Habilita seleção múltipla quando marcado 'Sim')**")
        ed1, ed2 = st.columns([1, 2.5])
        possui_def = ed1.selectbox("Possui Deficiência?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_DEFICIENCIA", "Não")), key=f"{form_uid}_possui_def")
        if possui_def == "Sim":
            tipo_def = multiselect_com_outro(
                ed2, "Tipo de Deficiência",
                [
                    "Baixa Visão", "Cegueira", "Surdez", "Deficiência Auditiva",
                    "Surdocegueira", "Deficiência Física", "Deficiência Intelectual",
                    "Deficiência Múltipla", "Transtorno do Espectro Autista (TEA)"
                ],
                g("TIPO_DEFICIENCIA"), "def"
            )
        else:
            tipo_def = ""

        tgd_inicial = "Sim" if g("TRANSTORNO_GLOBAL_DESENV") else "Não"
        ed3, ed4 = st.columns([1, 2.5])
        possui_tgd = ed3.selectbox("Transtorno Global do Desenvolvimento?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], tgd_inicial), key=f"{form_uid}_possui_tgd")
        if possui_tgd == "Sim":
            tgd = multiselect_com_outro(
                ed4, "Transtorno Global do Desenvolvimento",
                [
                    "Autismo Clássico / Condutas Típicas", "Síndrome de Asperger",
                    "Síndrome de Rett", "Transtorno Desintegrativo da Infância (Psicose Infantil)"
                ],
                g("TRANSTORNO_GLOBAL_DESENV"), "tgd"
            )
        else:
            tgd = ""

        ah_inicial = "Sim" if g("ALTAS_HABILIDADES") else "Não"
        ed5, ed6 = st.columns([1, 2.5])
        possui_ah = ed5.selectbox("Altas Habilidades / Superdotação?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], ah_inicial), key=f"{form_uid}_possui_ah")
        if possui_ah == "Sim":
            altas_hab = multiselect_com_outro(
                ed6, "Altas Habilidades / Superdotação",
                [
                    "Altas Habilidades / Superdotação",
                    "Intelectual / Acadêmica", "Criativa / Produtiva", "Liderança",
                    "Artes (Visuais, Música, Dança, Teatro)", "Psicomotora"
                ],
                g("ALTAS_HABILIDADES"), "ah"
            )
        else:
            altas_hab = ""

        ta_inicial = "Sim" if g("TRANSTORNO_APRENDIZAGEM") else "Não"
        ed7, ed8 = st.columns([1, 2.5])
        possui_ta = ed7.selectbox("Transtorno de Aprendizagem?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], ta_inicial), key=f"{form_uid}_possui_ta")
        if possui_ta == "Sim":
            transt_apr = multiselect_com_outro(
                ed8, "Transtorno de Aprendizagem",
                [
                    "Dislexia", "Disgrafia", "Disortografia", "Discalculia", "TDAH",
                    "Dislalia / Transtorno da Linguagem e Comunicação",
                    "Transtorno do Processamento Auditivo Central"
                ],
                g("TRANSTORNO_APRENDIZAGEM"), "ta"
            )
        else:
            transt_apr = ""

        laudo_med = st.selectbox("Possui Laudo Médico?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_LAUDO_MEDICO", "Não")), key=f"{form_uid}_laudo_med")

        st.divider()
        st.subheader("Saúde e Restrições Nutricionais")
        s1, s2, s3 = st.columns(3)
        op_sangue = ["Não informado", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]
        tipo_sangue = s1.selectbox("Tipo Sanguíneo", op_sangue, index=idx_opt(op_sangue, g("TIPO_SANGUINEO", "Não informado")), key=f"{form_uid}_sangue")
        asmatico = s2.selectbox("É asmático?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("EH_ASMATICO", "Não")), key=f"{form_uid}_asma")
        usa_insulina = s3.selectbox("Faz uso de insulina?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("FAZ_USO_INSULINA", "Não")), key=f"{form_uid}_insulina")

        def campo_sim_qual_cond(col_a, col_b, label_s, key_s, key_q, uid_campo):
            v_s = col_a.selectbox(label_s, ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g(key_s, "Não")), key=f"{form_uid}_{uid_campo}_s")
            if v_s == "Sim":
                v_q = col_b.text_input(f"Qual? ({label_s})", value=g(key_q), key=f"{form_uid}_{uid_campo}_q")
            else:
                v_q = ""
            return v_s, v_q

        sa1, sa2, sa3, sa4 = st.columns([1, 1.5, 1, 1.5])
        p_alergia, q_alergia = campo_sim_qual_cond(sa1, sa2, "Possui alergia?", "POSSUI_ALERGIA", "QUAL_ALERGIA", "alergia")
        p_rest, q_rest = campo_sim_qual_cond(sa3, sa4, "Restrição alimentar?", "POSSUI_RESTRICAO_ALIMENTAR", "QUAL_RESTRICAO_ALIMENTAR", "rest")

        def campo_sim_lista_cond(col_p, col_q, label_p, col_bd_p, col_bd_q, opcoes_lista, permite_outro, key_prefix):
            val_p_ini = str(aluno_dict.get(col_bd_p, "Não") or "Não").strip()
            if val_p_ini not in ["Não", "Sim"]:
                val_p_ini = "Não"
            p_val = col_p.selectbox(label_p, ["Não", "Sim"], index=["Não", "Sim"].index(val_p_ini), key=f"{form_uid}_p_{key_prefix}")
            
            if p_val == "Sim":
                val_q_ini = str(aluno_dict.get(col_bd_q, "") or "").strip()
                if val_q_ini in opcoes_lista:
                    idx_q = opcoes_lista.index(val_q_ini)
                elif val_q_ini != "" and permite_outro:
                    idx_q = opcoes_lista.index("Outro (digitar)")
                else:
                    idx_q = 0
                
                sel_q = col_q.selectbox("Qual?", opcoes_lista, index=idx_q, key=f"{form_uid}_q_sel_{key_prefix}")
                if permite_outro and sel_q == "Outro (digitar)":
                    txt_ini = val_q_ini if val_q_ini not in opcoes_lista else ""
                    q_val = col_q.text_input("Especifique:", value=txt_ini, key=f"{form_uid}_q_txt_{key_prefix}")
                else:
                    q_val = sel_q
            else:
                col_q.text_input("Qual?", value="", disabled=True, key=f"{form_uid}_q_dis_{key_prefix}")
                q_val = ""
            return p_val, q_val


        sa5, sa6, sa7, sa8 = st.columns([1, 1.5, 1, 1.5])
        p_lac, q_lac = campo_sim_lista_cond(
            sa5, sa6, "Intolerância à lactose?", "INTOLERANCIA_LACTOSE", "QUAL_LACTOSE",
            ["Primária", "Secundária", "Congênita", "Outro (digitar)"], True, "lac"
        )
        p_glu, q_glu = campo_sim_qual_cond(sa7, sa8, "Intolerância ao glúten?", "INTOLERANCIA_GLUTEN", "QUAL_GLUTEN", "glu")

        sa9, sa10, sa11, sa12 = st.columns([1, 1.5, 1, 1.5])
        p_hip, q_hip = campo_sim_lista_cond(
            sa9, sa10, "Hipertensão arterial?", "HIPERTENSAO_ARTERIAL", "QUAL_HIPERTENSAO",
            ["Estágio 1 (Leve)", "Estágio 2 (Moderado)", "Estágio 3 (Grave)", "Outro (digitar)"], True, "hip"
        )
        p_obe, q_obe = campo_sim_lista_cond(
            sa11, sa12, "Apresenta obesidade?", "APRESENTA_OBESIDADE", "QUAL_OBESIDADE",
            ["Grau 1 (30,0 a 34,9 Kg/m²)", "Grau 2 (35,0 a 39,9 Kg/m²)", "Grau 3 (Grave/Mórbida maior ou igual 40,0 Kg/m²)"], False, "obe"
        )

        sa13, sa14, sa15, sa16 = st.columns([1, 1.5, 1, 1.5])
        p_diab, q_diab = campo_sim_lista_cond(
            sa13, sa14, "É diabético?", "EH_DIABETICO", "QUAL_DIABETES",
            ["Tipo 1", "Tipo 2", "Tipo 3"], False, "diab"
        )
        p_med, q_med = campo_sim_qual_cond(sa15, sa16, "Medicamento controlado?", "USA_MEDICAMENTO_CONTROLADO", "QUAL_MEDICAMENTO_CONTROLADO", "med")

        st.warning("📌 **OBS.:** Na hora da matrícula é obrigatório a apresentação de Laudo Médico que comprove a Necessidade Nutricional Específica.")
    else:
        mao = st.session_state.get(f"{form_uid}_mao", g("MAO_ESCRITA", "Destro"))
        nec_aee = st.session_state.get(f"{form_uid}_nec_aee", g("NECESSITA_AEE", "Não"))
        apoio_tipo = st.session_state.get(f"{form_uid}_apoio_sel", g("APOIO_PEDAGOGICO_TIPO")) if nec_aee == "Sim" else ""
        possui_def = st.session_state.get(f"{form_uid}_possui_def", g("POSSUI_DEFICIENCIA", "Não"))
        tipo_def = ", ".join(st.session_state.get(f"{form_uid}_def_ms", [])) if possui_def == "Sim" else g("TIPO_DEFICIENCIA")
        tgd = ", ".join(st.session_state.get(f"{form_uid}_tgd_ms", [])) if st.session_state.get(f"{form_uid}_possui_tgd") == "Sim" else g("TRANSTORNO_GLOBAL_DESENV")
        altas_hab = ", ".join(st.session_state.get(f"{form_uid}_ah_ms", [])) if st.session_state.get(f"{form_uid}_possui_ah") == "Sim" else g("ALTAS_HABILIDADES")
        transt_apr = ", ".join(st.session_state.get(f"{form_uid}_ta_ms", [])) if st.session_state.get(f"{form_uid}_possui_ta") == "Sim" else g("TRANSTORNO_APRENDIZAGEM")
        laudo_med = st.session_state.get(f"{form_uid}_laudo_med", g("POSSUI_LAUDO_MEDICO", "Não"))
        tipo_sangue = st.session_state.get(f"{form_uid}_sangue", g("TIPO_SANGUINEO", "Não informado"))
        asmatico = st.session_state.get(f"{form_uid}_asma", g("EH_ASMATICO", "Não"))
        usa_insulina = st.session_state.get(f"{form_uid}_insulina", g("FAZ_USO_INSULINA", "Não"))
        p_alergia = st.session_state.get(f"{form_uid}_alergia_s", g("POSSUI_ALERGIA", "Não"))
        q_alergia = st.session_state.get(f"{form_uid}_alergia_q", g("QUAL_ALERGIA")) if p_alergia == "Sim" else ""
        p_rest = st.session_state.get(f"{form_uid}_rest_s", g("POSSUI_RESTRICAO_ALIMENTAR", "Não"))
        q_rest = st.session_state.get(f"{form_uid}_rest_q", g("QUAL_RESTRICAO_ALIMENTAR")) if p_rest == "Sim" else ""
        p_lac = st.session_state.get(f"{form_uid}_lac_s", g("INTOLERANCIA_LACTOSE", "Não"))
        q_lac = st.session_state.get(f"{form_uid}_lac_q", g("QUAL_LACTOSE")) if p_lac == "Sim" else ""
        p_glu = st.session_state.get(f"{form_uid}_glu_s", g("INTOLERANCIA_GLUTEN", "Não"))
        q_glu = st.session_state.get(f"{form_uid}_glu_q", g("QUAL_GLUTEN")) if p_glu == "Sim" else ""
        p_hip = st.session_state.get(f"{form_uid}_hip_s", g("HIPERTENSAO_ARTERIAL", "Não"))
        q_hip = st.session_state.get(f"{form_uid}_hip_q", g("QUAL_HIPERTENSAO")) if p_hip == "Sim" else ""
        p_obe = st.session_state.get(f"{form_uid}_obe_s", g("APRESENTA_OBESIDADE", "Não"))
        q_obe = st.session_state.get(f"{form_uid}_obe_q", g("QUAL_OBESIDADE")) if p_obe == "Sim" else ""
        p_diab = st.session_state.get(f"{form_uid}_diab_s", g("EH_DIABETICO", "Não"))
        q_diab = st.session_state.get(f"{form_uid}_diab_q", g("QUAL_DIABETES")) if p_diab == "Sim" else ""
        p_med = st.session_state.get(f"{form_uid}_med_s", g("USA_MEDICAMENTO_CONTROLADO", "Não"))
        q_med = st.session_state.get(f"{form_uid}_med_q", g("QUAL_MEDICAMENTO_CONTROLADO")) if p_med == "Sim" else ""


    # ==========================================
    # ABA 6 (6/6): PROGRAMAS & TRANSPORTE
    # ==========================================
    if etapa_atual == 6:
        st.subheader("6/6 — Programas Sociais e Socioeducativos")
        ps1, ps2, ps3, ps4 = st.columns(4)
        bpc = ps1.selectbox("Atendido pelo BPC (Benefício de Prestação Continuada)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_BPC", "Não")), key=f"{form_uid}_bpc")
        pbf = ps2.selectbox("Bolsa Família (PBF)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_PBF", "Não")), key=f"{form_uid}_pbf")
        saberes_eja = ps3.selectbox("Saberes da Terra / EJA?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PARTICIPA_SABERES_EJA", "Não")), key=f"{form_uid}_eja")
        peti = ps4.selectbox("Atendido pelo PETI?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ATENDIDO_PETI", "Não")), key=f"{form_uid}_peti")

        ps5, ps6, ps7, ps8 = st.columns(4)
        ppl = ps5.selectbox("Aluno PPL (Pessoa Privada de Liberdade)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("ALUNO_PPL", "Não")), key=f"{form_uid}_ppl")
        psico = ps6.selectbox("Reeducação Psicomotora?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("REEDUCACAO_PSICOMOTORA", "Não")), key=f"{form_uid}_psico")
        jovem_apr = ps7.selectbox("Jovem Aprendiz?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PROGRAMA_JOVEM_APRENDIZ", "Não")), key=f"{form_uid}_ja")
        polo_esp = ps8.selectbox("Polo Esportivo?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("PARTICIPA_POLO_ESPORTIVO", "Não")), key=f"{form_uid}_polo")

        ps9, ps10 = st.columns([1, 2])
        cumpre_mse = ps9.selectbox("Cumpre Medida Socioeducativa (MSE)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("CUMPRE_MSE", "Não")), key=f"{form_uid}_mse")
        if cumpre_mse == "Sim":
            op_mse = opcoes_com_valor([
                "",
                "PSC (Prestação de Serviço à Comunidade)",
                "Internação",
                "Semiliberdade",
                "LA (Liberdade Assistida)",
                "Internação Provisória"
            ], g("TIPO_MSE"))
            tipo_mse = ps10.selectbox("Tipo de MSE", op_mse, index=idx_opt(op_mse, g("TIPO_MSE")), key=f"{form_uid}_tipo_mse")
        else:
            tipo_mse = ""

        st.divider()
        st.subheader("Transporte Escolar")
        tr1, tr2 = st.columns(2)
        mun_trans = tr1.selectbox("Município oferece transporte?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("MUNICIPIO_OFERECE_TRANSPORTE", "Não")), key=f"{form_uid}_mun_trans")
        util_trans = tr2.selectbox("Utiliza Transporte Escolar?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("UTILIZA_TRANSPORTE_ESCOLAR", "Não")), key=f"{form_uid}_util_trans")

        if util_trans == "Sim" or mun_trans == "Sim":
            tr3, tr4 = st.columns(2)
            op_poder = opcoes_com_valor(["", "Estadual", "Municipal"], g("PODER_PUBLICO_TRANSPORTE"))
            poder_pub = tr3.selectbox("Poder Público Responsável", op_poder, index=idx_opt(op_poder, g("PODER_PUBLICO_TRANSPORTE")), key=f"{form_uid}_poder_pub")

            op_percurso = opcoes_com_valor([
                "", "Não se aplica","Zona Rural/Urbana", "Zona Urbana/Rural", "Zona Rural/Rural", "Zona Urbana/Urbana"
            ], g("PERCURSO_TRANSPORTE"))
            percurso = tr4.selectbox("Percurso / Rota", op_percurso, index=idx_opt(op_percurso, g("PERCURSO_TRANSPORTE")), key=f"{form_uid}_percurso")

            op_veic = [
                "Não se aplica",
                "Rodoviário – Vans/Kombis",
                "Rodoviário – Micro-ônibus",
                "Rodoviário – Ônibus",
                "Rodoviário – Bicicleta",
                "Rodoviário – Tração Animal",
                "Rodoviário – Outro",
                "Ferroviário – Trem/Metrô",
                "Aquaviário/Embarcação – Capacidade de até 5 Alunos",
                "Aquaviário/Embarcação – Capacidade entre 5 a 15 Alunos",
                "Aquaviário/Embarcação – Capacidade entre 15 a 35 Alunos",
                "Aquaviário/Embarcação – Capacidade acima de 35 Alunos"
            ]
            tipo_veic = multiselect_com_outro(st, "Tipo de Veículo de Transporte", op_veic, g("TIPO_VEICULO_TRANSPORTE"), "veic")
        else:
            poder_pub = ""
            percurso = ""
            tipo_veic = ""

        st.divider()
        confirmou_revisao = st.checkbox(
            "✅ Confirmo que revisei todas as 6 abas da ficha de matrícula antes de salvar.",
            key=f"chk_rev_{form_uid}_{protocolo_final}"
        )
    else:
        bpc = st.session_state.get(f"{form_uid}_bpc", g("ATENDIDO_BPC", "Não"))
        pbf = st.session_state.get(f"{form_uid}_pbf", g("ATENDIDO_PBF", "Não"))
        saberes_eja = st.session_state.get(f"{form_uid}_eja", g("PARTICIPA_SABERES_EJA", "Não"))
        peti = st.session_state.get(f"{form_uid}_peti", g("ATENDIDO_PETI", "Não"))
        ppl = st.session_state.get(f"{form_uid}_ppl", g("ALUNO_PPL", "Não"))
        psico = st.session_state.get(f"{form_uid}_psico", g("REEDUCACAO_PSICOMOTORA", "Não"))
        jovem_apr = st.session_state.get(f"{form_uid}_ja", g("PROGRAMA_JOVEM_APRENDIZ", "Não"))
        polo_esp = st.session_state.get(f"{form_uid}_polo", g("PARTICIPA_POLO_ESPORTIVO", "Não"))
        cumpre_mse = st.session_state.get(f"{form_uid}_mse", g("CUMPRE_MSE", "Não"))
        tipo_mse = st.session_state.get(f"{form_uid}_tipo_mse", g("TIPO_MSE")) if cumpre_mse == "Sim" else ""
        mun_trans = st.session_state.get(f"{form_uid}_mun_trans", g("MUNICIPIO_OFERECE_TRANSPORTE", "Não"))
        util_trans = st.session_state.get(f"{form_uid}_util_trans", g("UTILIZA_TRANSPORTE_ESCOLAR", "Não"))
        if util_trans == "Sim" or mun_trans == "Sim":
            poder_pub = st.session_state.get(f"{form_uid}_poder_pub", g("PODER_PUBLICO_TRANSPORTE"))
            percurso = st.session_state.get(f"{form_uid}_percurso", g("PERCURSO_TRANSPORTE"))
            tipo_veic = ", ".join(st.session_state.get(f"{form_uid}_veic_ms", [])) or g("TIPO_VEICULO_TRANSPORTE")
        else:
            poder_pub = ""
            percurso = ""
            tipo_veic = ""
        confirmou_revisao = st.session_state.get(f"chk_rev_{form_uid}_{protocolo_final}", False)

    st.divider()
    nav1, nav2, nav3, nav4 = st.columns([1.2, 1.5, 1.5, 1.2])

   
    nav1.button(
        "⬅️ Etapa Anterior",
        disabled=(etapa_atual == 1),
        key=f"{form_uid}_btn_ant",
        on_click=mudar_etapa,
        args=(etapa_atual - 1,),
        use_container_width=True
    )

    clicou_rascunho = nav2.button(
        "💾 Salvar Rascunho Parcial",
        help="Grava o progresso atual na planilha para evitar perda em caso de queda de energia.",
        key=f"{form_uid}_btn_rascunho",
        use_container_width=True
    )

    if etapa_atual == 6:
        clicou_salvar = nav3.button(texto_botao, type="primary", key=f"{form_uid}_btn_salvar", use_container_width=True)
    else:
        clicou_salvar = False
        nav3.info(f"Etapa {etapa_atual}/6 • Avance até 6/6 para finalizar")

    clicou_proxima = nav4.button(
        "Próxima Etapa ➡️",
        type="primary",
        disabled=(etapa_atual == 6),
        key=f"{form_uid}_btn_prox",
        use_container_width=True
    )


    cpf_aluno = st.session_state.get(f"{form_uid}_cpf_aluno", formatar_cpf(g("CPF")))
    _loc = locals()
    _defaults_seg = {
        "nis_aluno": g("NIS_ALUNO"), "eh_gemeo": g("EH_GEMEO", "Não"), "sexo": g("SEXO", "Masculino"),
        "genero": g("GENERO"), "usa_social": g("USA_PRE_NOME_SOCIAL", "Não"), "pre_nome": g("PRE_NOME_SOCIAL"),
        "raca_cor": g("RACA_COR", "Parda"), "etnia_povo": g("ETNIA_POVO"), "nome_resp": g("NOME_RESPONSAVEL"),
        "email_resp": g("EMAIL_RESPONSAVEL"), "parentesco": g("PARENTESCO_RESPONSAVEL"),
        "cpf_mae": g("CPF_MAE"), "prof_mae": g("PROFISSAO_MAE"), "nome_pai": g("NOME_PAI"),
        "cpf_pai": g("CPF_PAI"), "prof_pai": g("PROFISSAO_PAI"), "nacionalidade": g("NACIONALIDADE", "Brasileira"),
        "pais_origem": g("PAIS_ORIGEM", "BRASIL"), "cidade_nasc": g("CIDADE_NASCIMENTO"),
        "estado_nasc": g("ESTADO_NASCIMENTO", "PA"), "com_quil": g("COMUNIDADE_QUILOMBOLA", "Não"),
        "com_rib": g("COMUNIDADE_RIBEIRINHA", "Não"), "com_ind": g("COMUNIDADE_INDIGENA", "Não"),
        "possui_rg": g("POSSUI_IDENTIDADE", "Não"), "num_rg": g("NUMERO_IDENTIDADE"),
        "comp_rg": g("COMPLEMENTO_IDENTIDADE"), "orgao_rg": g("ORGAO_EMISSOR_RG"), "uf_rg": g("UF_RG"),
        "data_exp_rg": g("DATA_EXPEDICAO_RG"), "tipo_cert": g("TIPO_CERTIDAO", "Nascimento"),
        "num_cert": g("NUMERO_CERTIDAO"), "livro_cert": g("LIVRO_CERTIDAO"), "folha_cert": g("FOLHA_CERTIDAO"),
        "data_cert": g("DATA_EMISSAO_CERTIDAO"), "mat_civil": g("MATRICULA_REGISTRO_CIVIL"),
        "nome_cart": g("NOME_CARTORIO"), "mun_cart": g("MUNICIPIO_CARTORIO"), "uf_cart": g("UF_CARTORIO", "PA"),
        "zona": g("LOCALIZACAO_ZONA", "Urbana"), "endereco": g("ENDERECO"), "num_res": g("NUMERO_RESIDENCIA"),
        "comp_end": g("COMPLEMENTO_ENDERECO"), "cep": g("CEP"), "bairro": g("BAIRRO"),
        "mun_end": g("MUNICIPIO_ENDERECO", "OEIRAS DO PARÁ"), "uc_energia": g("UNIDADE_CONSUMIDORA"),
        "contato_1": g("CONTATO_1"), "contato_2": g("CONTATO_2"), "mao": g("MAO_ESCRITA", "Destro"),
        "nec_aee": g("NECESSITA_AEE", "Não"), "apoio_tipo": g("APOIO_PEDAGOGICO_TIPO"),
        "possui_def": g("POSSUI_DEFICIENCIA", "Não"), "tipo_def": g("TIPO_DEFICIENCIA"),
        "tgd": g("TRANSTORNO_GLOBAL_DESENV"), "altas_hab": g("ALTAS_HABILIDADES"),
        "transt_apr": g("TRANSTORNO_APRENDIZAGEM"), "laudo_med": g("POSSUI_LAUDO_MEDICO", "Não"),
        "tipo_sangue": g("TIPO_SANGUINEO", "Não informado"), "p_alergia": g("POSSUI_ALERGIA", "Não"),
        "q_alergia": g("QUAL_ALERGIA"), "p_rest": g("POSSUI_RESTRICAO_ALIMENTAR", "Não"),
        "q_rest": g("QUAL_RESTRICAO_ALIMENTAR"), "p_lac": g("INTOLERANCIA_LACTOSE", "Não"),
        "q_lac": g("QUAL_LACTOSE"), "p_glu": g("INTOLERANCIA_GLUTEN", "Não"), "q_glu": g("QUAL_GLUTEN"),
        "p_hip": g("HIPERTENSAO_ARTERIAL", "Não"), "q_hip": g("QUAL_HIPERTENSAO"),
        "p_obe": g("APRESENTA_OBESIDADE", "Não"), "q_obe": g("QUAL_OBESIDADE"),
        "p_diab": g("EH_DIABETICO", "Não"), "q_diab": g("QUAL_DIABETES"),
        "usa_insulina": g("FAZ_USO_INSULINA", "Não"), "asmatico": g("EH_ASMATICO", "Não"),
        "p_med": g("USA_MEDICAMENTO_CONTROLADO", "Não"), "q_med": g("QUAL_MEDICAMENTO_CONTROLADO"),
        "bpc": g("ATENDIDO_BPC", "Não"), "pbf": g("ATENDIDO_PBF", "Não"),
        "saberes_eja": g("PARTICIPA_SABERES_EJA", "Não"), "peti": g("ATENDIDO_PETI", "Não"),
        "ppl": g("ALUNO_PPL", "Não"), "psico": g("REEDUCACAO_PSICOMOTORA", "Não"),
        "jovem_apr": g("PROGRAMA_JOVEM_APRENDIZ", "Não"), "polo_esp": g("PARTICIPA_POLO_ESPORTIVO", "Não"),
        "cumpre_mse": g("CUMPRE_MSE", "Não"), "tipo_mse": g("TIPO_MSE"),
        "mun_trans": g("MUNICIPIO_OFERECE_TRANSPORTE", "Não"), "poder_pub": g("PODER_PUBLICO_TRANSPORTE"),
        "util_trans": g("UTILIZA_TRANSPORTE_ESCOLAR", "Não"), "percurso": g("PERCURSO_TRANSPORTE"),
        "tipo_veic": g("TIPO_VEICULO_TRANSPORTE"), "confirmou_revisao": False
    }
    for _vk, _vv in _defaults_seg.items():
        if _vk not in _loc:
            _loc[_vk] = _vv

    return {
        "ID EDUCACENSO": str(id_educacenso).strip(),
        "TURMA": str(turma_ant).strip().upper(),
        "TURNO": str(turno_ant).strip().upper(),
        "TURNO": str(turno_ant).strip().upper(),
        "NOME DO ALUNO": str(nome_aluno).strip().upper(),
        "CPF": formatar_cpf(cpf_aluno),
        "DATA NASCIMENTO": formatar_data_br(data_nasc),
        "IDADE": idade_calc,
        "NOME DA MÃE": str(nome_mae).strip().upper(),
        "SITUAÇÃO": situacao,
        "Data da Confirmação": data_conf_prev,
        "TURNO Q VAI ESTURDAR": turno_estudar,
        "Protocolo de Atendimento": protocolo_final,
        "NO SIGEP": no_sigep,
        "NIS_ALUNO": str(nis_aluno).strip(),
        "EH_GEMEO": eh_gemeo,
        "SEXO": sexo,
        "GENERO": str(genero).strip(),
        "USA_PRE_NOME_SOCIAL": usa_social,
        "PRE_NOME_SOCIAL": str(pre_nome).strip().upper() if usa_social == "Sim" else "",
        "RACA_COR": raca_cor,
        "ETNIA_POVO": str(etnia_povo).strip().upper() if raca_cor == "Indígena" else "",
        "NOME_RESPONSAVEL": str(nome_resp).strip().upper(),
        "EMAIL_RESPONSAVEL": str(email_resp).strip().lower(),
        "PARENTESCO_RESPONSAVEL": str(parentesco).strip().upper(),
        "CPF_MAE": formatar_cpf(cpf_mae),
        "PROFISSAO_MAE": str(prof_mae).strip().upper(),
        "NOME_PAI": str(nome_pai).strip().upper(),
        "CPF_PAI": formatar_cpf(cpf_pai),
        "PROFISSAO_PAI": str(prof_pai).strip().upper(),
        "NACIONALIDADE": nacionalidade,
        "PAIS_ORIGEM": str(pais_origem).strip().upper(),
        "CIDADE_NASCIMENTO": str(cidade_nasc).strip().upper(),
        "ESTADO_NASCIMENTO": str(estado_nasc).strip().upper(),
        "COMUNIDADE_QUILOMBOLA": com_quil,
        "COMUNIDADE_RIBEIRINHA": com_rib,
        "COMUNIDADE_INDIGENA": com_ind,
        "POSSUI_IDENTIDADE": possui_rg,
        "NUMERO_IDENTIDADE": str(num_rg).strip() if possui_rg == "Sim" else "",
        "COMPLEMENTO_IDENTIDADE": str(comp_rg).strip() if possui_rg == "Sim" else "",
        "ORGAO_EMISSOR_RG": str(orgao_rg).strip().upper() if possui_rg == "Sim" else "",
        "UF_RG": str(uf_rg).strip().upper() if possui_rg == "Sim" else "",
        "DATA_EXPEDICAO_RG": formatar_data_br(data_exp_rg) if possui_rg == "Sim" else "",
        "TIPO_CERTIDAO": tipo_cert,
        "NUMERO_CERTIDAO": str(num_cert).strip(),
        "LIVRO_CERTIDAO": str(livro_cert).strip(),
        "FOLHA_CERTIDAO": str(folha_cert).strip(),
        "DATA_EMISSAO_CERTIDAO": formatar_data_br(data_cert),
        "MATRICULA_REGISTRO_CIVIL": str(mat_civil).strip(),
        "NOME_CARTORIO": str(nome_cart).strip().upper(),
        "MUNICIPIO_CARTORIO": str(mun_cart).strip().upper(),
        "UF_CARTORIO": str(uf_cart).strip().upper(),
        "LOCALIZACAO_ZONA": zona,
        "ENDERECO": str(endereco).strip().upper(),
        "NUMERO_RESIDENCIA": str(num_res).strip(),
        "COMPLEMENTO_ENDERECO": str(comp_end).strip().upper(),
        "CEP": formatar_cep(cep),
        "BAIRRO": str(bairro).strip().upper(),
        "MUNICIPIO_ENDERECO": str(mun_end).strip().upper(),
        "UNIDADE_CONSUMIDORA": str(uc_energia).strip(),
        "CONTATO_1": formatar_telefone(contato_1),
        "CONTATO_2": formatar_telefone(contato_2),
        "MAO_ESCRITA": mao,
        "NECESSITA_AEE": nec_aee,
        "APOIO_PEDAGOGICO_TIPO": str(apoio_tipo).strip(),
        "POSSUI_DEFICIENCIA": possui_def,
        "TIPO_DEFICIENCIA": str(tipo_def).strip(),
        "TRANSTORNO_GLOBAL_DESENV": str(tgd).strip(),
        "ALTAS_HABILIDADES": str(altas_hab).strip(),
        "TRANSTORNO_APRENDIZAGEM": str(transt_apr).strip(),
        "POSSUI_LAUDO_MEDICO": laudo_med,
        "TIPO_SANGUINEO": tipo_sangue,
        "POSSUI_ALERGIA": p_alergia,
        "QUAL_ALERGIA": str(q_alergia).strip(),
        "POSSUI_RESTRICAO_ALIMENTAR": p_rest,
        "QUAL_RESTRICAO_ALIMENTAR": str(q_rest).strip(),
        "INTOLERANCIA_LACTOSE": p_lac,
        "QUAL_LACTOSE": str(q_lac).strip(),
        "INTOLERANCIA_GLUTEN": p_glu,
        "QUAL_GLUTEN": str(q_glu).strip(),
        "HIPERTENSAO_ARTERIAL": p_hip,
        "QUAL_HIPERTENSAO": str(q_hip).strip(),
        "APRESENTA_OBESIDADE": p_obe,
        "QUAL_OBESIDADE": str(q_obe).strip(),
        "EH_DIABETICO": p_diab,
        "QUAL_DIABETES": str(q_diab).strip(),
        "FAZ_USO_INSULINA": usa_insulina,
        "EH_ASMATICO": asmatico,
        "USA_MEDICAMENTO_CONTROLADO": p_med,
        "QUAL_MEDICAMENTO_CONTROLADO": str(q_med).strip(),
        "ATENDIDO_BPC": bpc,
        "ATENDIDO_PBF": pbf,
        "PARTICIPA_SABERES_EJA": saberes_eja,
        "ATENDIDO_PETI": peti,
        "ALUNO_PPL": ppl,
        "REEDUCACAO_PSICOMOTORA": psico,
        "PROGRAMA_JOVEM_APRENDIZ": jovem_apr,
        "PARTICIPA_POLO_ESPORTIVO": polo_esp,
        "CUMPRE_MSE": cumpre_mse,
        "TIPO_MSE": str(tipo_mse).strip(),
        "MUNICIPIO_OFERECE_TRANSPORTE": mun_trans,
        "PODER_PUBLICO_TRANSPORTE": poder_pub,
        "UTILIZA_TRANSPORTE_ESCOLAR": util_trans,
        "PERCURSO_TRANSPORTE": str(percurso).strip(),
        "TIPO_VEICULO_TRANSPORTE": str(tipo_veic).strip(),
        "PROCEDENCIA_OUTRA_REDE": proc_outra,
        "NOME_ESCOLA_ANTERIOR": str(escola_ant).strip().upper(),
        "NIVEL_ENSINO": nivel_ensino,
        "SERIE_ETAPA_SEMESTRE": str(serie_etapa).strip(),
        "ANO_ATUAL": str(ano_atual).strip(),
        "SERIE_ATUAL": str(serie_atual).strip(),
        "CURSO_ATUAL": str(curso_atual).strip(),
        "TURNO_ATUAL": str(turno_atual).strip().upper(),
        "TURMA_ATUAL": str(turma_atual).strip().upper(),
        "PROCEDENCIA_ATUAL": str(proc_atual).strip().upper(),
        "SITUACAO_MATRICULA_FICHA": str(sit_ficha).strip().upper(),
        "_CLICOU_SALVAR": clicou_salvar,
        "_CLICOU_RASCUNHO": clicou_rascunho,
        "_CONFIRMOU_REVISAO": confirmou_revisao,
        "_CLICOU_SALVAR": clicou_salvar,
        "_CLICOU_RASCUNHO": clicou_rascunho,
        "_CLICOU_PROXIMA": clicou_proxima,
        "_PROXIMA_ETAPA_FN": lambda: mudar_etapa(etapa_atual + 1, atualizar_radio=False),
        "_CONFIRMOU_REVISAO": confirmou_revisao
    }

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

top1, top2, top3 = st.columns([4.5, 1.1, 1])
top1.title("🎓 Sistema de Matrícula Escolar — E.E. Raimundo Ribeiro da Costa")
top2.write("")
if top2.button("🔄 Sincronizar Base", help="Atualiza dados salvos por outros computadores", use_container_width=True):
    st.cache_data.clear()
    st.rerun()
top3.write("")
if top3.button("🚪 Sair", help="Encerrar sessão do sistema", use_container_width=True):
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    st.rerun()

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

    st.markdown("""
    <style>
    .st-key-campo_busca {
        background-color: #172554;
        border: 2px solid #3b82f6;
        border-radius: 10px;
        padding: 14px 16px;
        box-shadow: 0 4px 14px rgba(59, 130, 246, 0.25);
        margin-bottom: 12px;
    }
    .st-key-campo_busca label p {
        color: #93c5fd !important;
        font-weight: 700 !important;
        font-size: 1.05rem !important;
    }
    .st-key-campo_busca input {
        background-color: #0f172a !important;
        color: #ffffff !important;
        border: 1px solid #60a5fa !important;
        font-size: 1.05rem !important;
    }
    </style>
    """, unsafe_allow_html=True)
    busca = st.text_input("🔍 Pesquisar aluno por Nome (com ou sem acento) ou CPF:", placeholder="Digite o nome ou CPF do aluno aqui...", key="campo_busca").strip()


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
            st.markdown("""
            <style>
            .st-key-select_aluno_busca {
                background-color: #064e3b;
                border: 2px solid #10b981;
                border-radius: 10px;
                padding: 14px 16px;
                box-shadow: 0 4px 14px rgba(16, 185, 129, 0.25);
                margin-bottom: 14px;
            }
            .st-key-select_aluno_busca label p {
                color: #6ee7b7 !important;
                font-weight: 700 !important;
                font-size: 1.05rem !important;
            }
            .st-key-select_aluno_busca div[data-baseweb="select"] > div {
                background-color: #022c22 !important;
                border: 1px solid #34d399 !important;
            }
            .st-key-select_aluno_busca div[data-baseweb="select"] span,
            .st-key-select_aluno_busca div[data-baseweb="select"] div {
                color: #ffffff !important;
                font-weight: 600 !important;
            }

            }
            </style>
            """, unsafe_allow_html=True)
            indice_escolhido = st.selectbox(
                "Selecione o aluno:",
                opcoes,
                key="select_aluno_busca",
                format_func=lambda idx: f"{df.loc[idx, 'NOME DO ALUNO']} | Mãe: {df.loc[idx, 'NOME DA MÃE'] or 'Não informada'} | CPF: {formatar_cpf(df.loc[idx, 'CPF']) or 'Sem CPF'} (Turma: {df.loc[idx, 'TURMA']})"
            )

            aluno_dict = df.loc[indice_escolhido].to_dict()
            uid_aluno = f"edit_{int(aluno_dict['_LINHA_SHEET'])}"

            dados_form = renderizar_formulario_ficha(
                aluno_dict, agora_br, hoje_br, df,
                is_novo=False,
                texto_botao="💾 Salvar Ficha Completa e Gerar Word",
                form_uid=uid_aluno
            )

            if dados_form["_CLICOU_RASCUNHO"] or dados_form["_CLICOU_PROXIMA"] or dados_form["_CLICOU_SALVAR"]:
                eh_rascunho = dados_form["_CLICOU_RASCUNHO"] or dados_form["_CLICOU_PROXIMA"]
                if not eh_rascunho and not dados_form["_CONFIRMOU_REVISAO"]:
                    st.warning("⚠️ Antes de finalizar, marque a caixa de confirmação de revisão na Etapa 6/6.")
                elif not dados_form["NOME DO ALUNO"]:
                    st.error("❌ O campo Nome Completo do Aluno é obrigatório.")
                elif dados_form["CPF"] and not validar_cpf(dados_form["CPF"]):
                    st.error("❌ O CPF do aluno informado é inválido.")
                elif dados_form["CPF_MAE"] and not validar_cpf(dados_form["CPF_MAE"]):
                    st.error("❌ O CPF da mãe informado é inválido.")
                elif dados_form["CPF_PAI"] and not validar_cpf(dados_form["CPF_PAI"]):
                    st.error("❌ O CPF do pai informado é inválido.")
                else:
                    linha_planilha = int(aluno_dict["_LINHA_SHEET"])
                    erro_dup = verificar_duplicidade_tempo_real(sheet, dados_form, linha_atual=linha_planilha)
                    if erro_dup:
                        st.error(f"🚫 **Bloqueio Anti-Duplicidade:** {erro_dup}")
                    else:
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
                        st.cache_data.clear()

                        if dados_form["_CLICOU_PROXIMA"]:
                            dados_form["_PROXIMA_ETAPA_FN"]()
                            st.rerun()

                        elif eh_rascunho:
                            st.success(f"💾 Rascunho de **{dados_form['NOME DO ALUNO']}** salvo com segurança na planilha!")
                        else:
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

            dados_form = renderizar_formulario_ficha(
                dados_iniciais_novo, agora_br, hoje_br, df,
                is_novo=True,
                turmas_existentes=turmas_existentes,
                texto_botao="💾 Cadastrar Aluno e Gerar Ficha Word",
                form_uid="novo_aluno"
            )

            if dados_form["_CLICOU_RASCUNHO"] or dados_form["_CLICOU_PROXIMA"] or dados_form["_CLICOU_SALVAR"]:
                eh_rascunho = dados_form["_CLICOU_RASCUNHO"] or dados_form["_CLICOU_PROXIMA"]
                if not eh_rascunho and not dados_form["_CONFIRMOU_REVISAO"]:
                    st.warning("⚠️ Antes de finalizar, marque a caixa de confirmação de revisão na Etapa 6/6.")
                elif not dados_form["NOME DO ALUNO"]:
                    st.error("❌ O campo Nome Completo do Aluno é obrigatório.")
                elif dados_form["CPF"] and not validar_cpf(dados_form["CPF"]):
                    st.error("❌ O CPF do aluno informado é inválido.")
                elif dados_form["CPF_MAE"] and not validar_cpf(dados_form["CPF_MAE"]):
                    st.error("❌ O CPF da mãe informado é inválido.")
                elif dados_form["CPF_PAI"] and not validar_cpf(dados_form["CPF_PAI"]):
                    st.error("❌ O CPF do pai informado é inválido.")
                else:
                    linha_novo_salva = st.session_state.get("linha_rascunho_novo")
                    erro_dup = verificar_duplicidade_tempo_real(sheet, dados_form, linha_atual=linha_novo_salva)
                    if erro_dup:
                        st.error(f"🚫 **Bloqueio Anti-Duplicidade:** {erro_dup} Clique em 'Sincronizar Base' no topo para carregar o cadastro.")
                    else:
                        if eh_rascunho and not dados_form["SITUAÇÃO"]:
                            dados_form["SITUAÇÃO"] = "PENDENTE"
                        valores_limpos = [
                            "" if pd.isna(dados_form.get(col, "")) or dados_form.get(col) is None else str(dados_form.get(col, ""))
                            for col in TODAS_COLUNAS
                        ]
                        proxima_linha = linha_novo_salva if linha_novo_salva else (len(sheet.get_all_values()) + 1)
                        ultima_celula = rowcol_to_a1(proxima_linha, len(valores_limpos))
                        sheet.update(
                            range_name=f"A{proxima_linha}:{ultima_celula}",
                            values=[valores_limpos],
                            value_input_option="USER_ENTERED"
                        )
                        st.session_state["linha_rascunho_novo"] = proxima_linha
                        st.cache_data.clear()

                        if dados_form["_CLICOU_PROXIMA"]:
                            if callable(dados_form.get("_PROXIMA_ETAPA_FN")):
                                dados_form["_PROXIMA_ETAPA_FN"]()
                            st.rerun()

                        elif eh_rascunho:
                            st.success(f"💾 Rascunho de **{dados_form['NOME DO ALUNO']}** gravado na planilha! Para continuar editando depois, pesquise o nome dele na busca.")
                        else:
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
                            st.session_state.pop("linha_rascunho_novo", None)
                            st.session_state["dados_ultimo_comp"] = dados_form
                            st.session_state["msg_sucesso"] = f"✅ Aluno {dados_form['NOME DO ALUNO']} cadastrado! Protocolo: {dados_form['Protocolo de Atendimento']}"
                            st.session_state["limpar_busca"] = True
                            st.rerun()

with aba_comprovantes:
    st.subheader("🧾 Reimprimir Comprovante ou Gerar Ficha Word (.docx)")
    busca_comp = st.text_input("Buscar aluno por Nome, CPF ou Protocolo:", key="busca_reimp").strip()
    if busca_comp:
        b_norm = remover_acentos(busca_comp)
        b_dig = limpar_digitos(busca_comp)
        m_nome = df["NOME DO ALUNO"].apply(remover_acentos).str.contains(re.escape(b_norm), na=False)
        m_cpf = df["CPF"].apply(limpar_digitos).str.contains(b_dig, na=False) if b_dig else pd.Series(False, index=df.index)
        m_prot = df["Protocolo de Atendimento"].astype(str).str.contains(re.escape(busca_comp), na=False)
        res_comp = df[m_nome | m_cpf | m_prot]
        if not res_comp.empty:
            idx_c = st.selectbox(
                "Selecione o registro:",
                res_comp.index.tolist(),
                format_func=lambda i: f"{df.loc[i, 'NOME DO ALUNO']} | Protocolo: {df.loc[i, 'Protocolo de Atendimento'] or 'Sem protocolo'} | Situação: {df.loc[i, 'SITUAÇÃO']}"
            )
            exibir_comprovante_e_ficha(df.loc[idx_c].to_dict(), chave_unica=f"reimp_{idx_c}")
        else:
            st.warning("Nenhum aluno encontrado com esse filtro.")

with aba_relatorios:
    st.subheader("📊 Relatórios e Pendentes por Turma")
    col_r1, col_r2 = st.columns(2)
    filtro_turma = col_r1.selectbox("Filtrar por Turma:", ["TODAS"] + sorted([t for t in df["TURMA"].unique() if str(t).strip()]))
    filtro_sit = col_r2.selectbox("Filtrar por Situação:", ["TODAS", "CONFIRMADA", "PENDENTE"])

    df_rel = df.copy()
    if filtro_turma != "TODAS":
        df_rel = df_rel[df_rel["TURMA"] == filtro_turma]
    if filtro_sit != "TODAS":
        df_rel = df_rel[df_rel["SITUAÇÃO"].astype(str).str.strip().str.upper() == filtro_sit]

    cols_exibir = ["ID EDUCACENSO", "NOME DO ALUNO", "CPF", "TURMA", "TURNO Q VAI ESTURDAR", "SITUAÇÃO", "Data da Confirmação", "Protocolo de Atendimento", "NO SIGEP"]
    st.dataframe(df_rel[cols_exibir], use_container_width=True, hide_index=True)

    csv_bytes = df_rel[cols_exibir].to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "⬇️ Exportar Relatório Filtrado (.csv / Excel)",
        data=csv_bytes,
        file_name=f"relatorio_matriculas_{agora_br.strftime('%d%m%Y')}.csv",
        mime="text/csv"
    )

