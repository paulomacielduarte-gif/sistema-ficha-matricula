import streamlit as st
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
    div[data-testid="stAlert"] {
        border-radius: 8px !important;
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
        "proc_sim": _chk(proc_sim),
        "proc_nao": _chk(not proc_sim),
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

def renderizar_formulario_ficha(dados_iniciais, agora_br, hoje_br, df_ref, is_novo=False, turmas_existentes=None, texto_botao="💾 Salvar Ficha Completa e Gerar Word", form_uid="edit"):
    g = lambda k, padrao="": str(dados_iniciais.get(k, "")).strip() or padrao

    def opcoes_com_valor(lista_base, val_atual):
        v = str(val_atual).strip()
        lista = list(lista_base)
        if v and all(item.upper() != v.upper() for item in lista):
            lista.append(v)
        return lista

    def idx_opt(lista, val, padrao=0):
        v = str(val).strip()
        for i, item in enumerate(lista):
            if item.upper() == v.upper():
                return i
        return padrao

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
        if full_k not in st.session_state:
            st.session_state[full_k] = cval

    etapa_key = f"{form_uid}_etapa_atual"
    if etapa_key not in st.session_state:
        st.session_state[etapa_key] = 1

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

    escolha_etapa = st.radio(
        "Navegação Rápida entre Abas:",
        options=[1, 2, 3, 4, 5, 6],
        index=etapa_atual - 1,
        format_func=lambda n: f"{n}/6 • {nomes_etapas[n - 1]}",
        horizontal=True,
        key=f"{form_uid}_nav_radio"
    )
    if escolha_etapa != etapa_atual:
        st.session_state[etapa_key] = escolha_etapa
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

    # ==========================================
    # ABA 1 (1/6): CONFIRMAÇÃO & ESCOLARIDADE
    # ==========================================
    if etapa_atual == 1:
        st.subheader("1/6 — Confirmação de Matrícula")
        c1, c2, c3 = st.columns(3)
        id_educacenso = c1.text_input("1. Código INEP / ID EDUCACENSO", value=g("ID EDUCACENSO"), key=f"{form_uid}_id_inep")
        turno_estudar = c2.selectbox("2. Turno que vai estudar *", op_turno, index=idx_opt(op_turno, turno_sug), placeholder="Selecione...", key=f"{form_uid}_turno_estudar")
        situacao = c3.selectbox("3. Situação *", op_sit, index=idx_opt(op_sit, g("SITUAÇÃO", "CONFIRMADA")), placeholder="Selecione...", key=f"{form_uid}_situacao")

        c4, c5, c6 = st.columns(3)
        if situacao == "CONFIRMADA" and sit_ant != "CONFIRMADA":
            data_conf_prev = hoje_br
        else:
            data_conf_prev = data_conf_ant if data_conf_ant else hoje_br
        c4.text_input("4. Data de Confirmação (Automática)", value=data_conf_prev, disabled=True, key=f"{form_uid}_data_conf")
        c5.text_input("5. Protocolo de Atendimento", value=protocolo_final, disabled=True, key=f"{form_uid}_protocolo")
        no_sigep = c6.selectbox("6. No Sigep", op_sigep, index=idx_opt(op_sigep, g("NO SIGEP", "PENDENTE")), placeholder="Selecione...", key=f"{form_uid}_sigep")

        st.divider()
        st.subheader("Procedência e Dados Escolares")
        e1, e2, e3 = st.columns(3)
        if is_novo:
            op_turmas = ["NÃO PACTUADO"] + (turmas_existentes or [])
            turma_ant = e1.selectbox("Turma (Ano Anterior)", op_turmas, placeholder="Selecione...", key=f"{form_uid}_turma_ant")
        else:
            turma_ant = e1.text_input("Turma (Ano Anterior)", value=g("TURMA"), key=f"{form_uid}_turma_ant")
        turno_ant = e2.selectbox("Turno (Ano Anterior)", ["MANHÃ", "TARDE", "NOITE", ""], index=idx_opt(["MANHÃ", "TARDE", "NOITE", ""], g("TURNO")), placeholder="Selecione...", key=f"{form_uid}_turno_ant")
        escola_ant = e3.text_input("Nome da Escola Anterior", value=g("NOME_ESCOLA_ANTERIOR"), key=f"{form_uid}_escola_ant")

        proc_outra = st.selectbox(
            "É aluno(a) Procedente de outra rede de Ensino, após a 1ª avaliação, com parâmetros diferenciados da SEDUC-PA?",
            op_proc,
            index=idx_opt(op_proc, val_proc),
            placeholder="Selecione...",
            key=f"{form_uid}_proc_outra"
        )

        e4, e5 = st.columns(2)
        nivel_ensino = e4.selectbox("Nível de Ensino", op_nivel, index=idx_opt(op_nivel, g("NIVEL_ENSINO")), placeholder="Selecione...", key=f"{form_uid}_nivel")
        serie_etapa = e5.selectbox("Série / Etapa / Semestre", op_serie_etapa, index=idx_opt(op_serie_etapa, g("SERIE_ETAPA_SEMESTRE")), placeholder="Selecione...", key=f"{form_uid}_serie_etapa")

        st.markdown("**Quadro da Turma Atual**")
        t1, t2, t3, t4 = st.columns(4)
        ano_atual = t1.text_input("Ano", value=g("ANO_ATUAL", str(agora_br.year)), key=f"{form_uid}_ano_atual")
        serie_atual = t2.selectbox("Série", op_serie_etapa, index=idx_opt(op_serie_etapa, g("SERIE_ATUAL")), placeholder="Selecione...", key=f"{form_uid}_serie_atual")
        curso_atual = t3.selectbox("Curso", op_curso, index=idx_opt(op_curso, g("CURSO_ATUAL")), placeholder="Selecione...", key=f"{form_uid}_curso_atual")
        turno_atual = t4.selectbox("Turno", op_turno_atual, index=idx_opt(op_turno_atual, g("TURNO_ATUAL")), placeholder="Selecione...", key=f"{form_uid}_turno_atual")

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

    # ==========================================
    # ABA 5 (5/6): EDUCAÇÃO ESPECIAL & SAÚDE
    # ==========================================
    if etapa_atual == 5:
        st.subheader("5/6 — Educação Especial / Inclusão")
        ee1, ee2, ee3 = st.columns(3)
        mao = ee1.selectbox("Mão utilizada para escrita", ["Destro", "Canhoto", "Ambidestro"], index=idx_opt(["Destro", "Canhoto", "Ambidestro"], g("MAO_ESCRITA", "Destro")), placeholder="Selecione...", key=f"{form_uid}_mao")
        nec_aee = ee2.selectbox("Necessita atendimento especializado?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("NECESSITA_AEE", "Não")), placeholder="Selecione...", key=f"{form_uid}_nec_aee")

        if nec_aee == "Sim":
            op_apoio = opcoes_com_valor(["", "Apoio Escolar/Cuidador", "Intérprete de Libras", "Brailista", "Outro (Digitar)"], g("APOIO_PEDAGOGICO_TIPO"))
            apoio_sel = ee3.selectbox("Apoio Pedagógico (Tipo)", op_apoio, index=idx_opt(op_apoio, g("APOIO_PEDAGOGICO_TIPO")), placeholder="Selecione...", key=f"{form_uid}_apoio_sel")
            if apoio_sel == "Outro (Digitar)":
                apoio_tipo = ee3.text_input("Especifique o Apoio Pedagógico", value="", key=f"{form_uid}_apoio_outro")
            else:
                apoio_tipo = apoio_sel
        else:
            apoio_tipo = ""

        st.markdown("**Condições Específicas (Habilita seleção múltipla quando marcado 'Sim')**")
        ed1, ed2 = st.columns([1, 2.5])
        possui_def = ed1.selectbox("Possui Deficiência?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_DEFICIENCIA", "Não")), placeholder="Selecione...", key=f"{form_uid}_possui_def")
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
        possui_tgd = ed3.selectbox("Transtorno Global do Desenvolvimento?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], tgd_inicial), placeholder="Selecione...", key=f"{form_uid}_possui_tgd")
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
        possui_ah = ed5.selectbox("Altas Habilidades / Superdotação?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], ah_inicial), placeholder="Selecione...", key=f"{form_uid}_possui_ah")
        if possui_ah == "Sim":
            altas_hab = multiselect_com_outro(
                ed6, "Altas Habilidades / Superdotação",
                [
                    "Altas Habilidades / Superdotação",
                    "Intelectual / Acadêmica",
                    "Criativa / Produtiva",
                    "Liderança",
                    "Artes (Visuais, Música, Dança, Teatro)",
                    "Psicomotora"
                ],
                g("ALTAS_HABILIDADES"), "ah"
            )
        else:
            altas_hab = ""

        ta_inicial = "Sim" if g("TRANSTORNO_APRENDIZAGEM") else "Não"
        ed7, ed8 = st.columns([1, 2.5])
        possui_ta = ed7.selectbox("Transtorno de Aprendizagem?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], ta_inicial), placeholder="Selecione...", key=f"{form_uid}_possui_ta")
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

        laudo_med = st.selectbox("Possui Laudo Médico?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_LAUDO_MEDICO", "Não")), placeholder="Selecione...", key=f"{form_uid}_laudo_med")

        st.divider()
        st.subheader("Saúde e Restrições Nutricionais")
        s1, s2, s3 = st.columns(3)
        op_sangue = ["Não informado", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]
        tipo_sangue = s1.selectbox("Tipo Sanguíneo", op_sangue, index=idx_opt(op_sangue, g("TIPO_SANGUINEO", "Não informado")), placeholder="Selecione...", key=f"{form_uid}_sangue")
        asmatico = s2.selectbox("É asmático?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("EH_ASMATICO", "Não")), placeholder="Selecione...", key=f"{form_uid}_asma")
        usa_insulina = s3.selectbox("Faz uso de insulina?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("FAZ_USO_INSULINA", "Não")), placeholder="Selecione...", key=f"{form_uid}_insulina")

        def campo_sim_qual_cond(col_a, col_b, label_s, key_s, key_q, uid_campo):
            v_s = col_a.selectbox(label_s, ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g(key_s, "Não")), placeholder="Selecione...", key=f"{form_uid}_{uid_campo}_s")
            if v_s == "Sim":
                v_q = col_b.text_input(f"Qual? ({label_s})", value=g(key_q), key=f"{form_uid}_{uid_campo}_q")
            else:
                v_q = ""
            return v_s, v_q

        sa1, sa2, sa3, sa4 = st.columns([1, 1.5, 1, 1.5])
        p_alergia, q_alergia = campo_sim_qual_cond(sa1, sa2, "Possui alergia?", "POSSUI_ALERGIA", "QUAL_ALERGIA", "alergia")
        p_rest, q_rest = campo_sim_qual_cond(sa3, sa4, "Restrição alimentar?", "POSSUI_RESTRICAO_ALIMENTAR", "QUAL_RESTRICAO_ALIMENTAR", "rest")

        sa5, sa6, sa7, sa8 = st.columns([1, 1.5, 1, 1.5])
        p_lac, q_lac = campo_sim_qual_cond(sa5, sa6, "Intolerância à lactose?", "INTOLERANCIA_LACTOSE", "QUAL_LACTOSE", "lac")
        p_glu, q_glu = campo_sim_qual_cond(sa7, sa8, "Intolerância ao glúten?", "INTOLERANCIA_GLUTEN", "QUAL_GLUTEN", "glu")

        sa9, sa10, sa11, sa12 = st.columns([1, 1.5, 1, 1.5])
        p_hip, q_hip = campo_sim_qual_cond(sa9, sa10, "Hipertensão arterial?", "HIPERTENSAO_ARTERIAL", "QUAL_HIPERTENSAO", "hip")
        p_obe, q_obe = campo_sim_qual_cond(sa11, sa12, "Apresenta obesidade?", "APRESENTA_OBESIDADE", "QUAL_OBESIDADE", "obe")

        sa13, sa14, sa15, sa16 = st.columns([1, 1.5, 1, 1.5])
        p_diab, q_diab = campo_sim_qual_cond(sa13, sa14, "É diabético?", "EH_DIABETICO", "QUAL_DIABETES", "diab")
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

