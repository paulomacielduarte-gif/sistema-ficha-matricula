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

# ==========================================
# FUNÇÕES UTILITÁRIAS, MÁSCARAS E VALIDAÇÕES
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

    # ==========================================
    # ABA 1 (1/6): CONFIRMAÇÃO & ESCOLARIDADE
    # ==========================================
    op_turno = ["MANHÃ", "TARDE", "NOITE"]
    turno_sug = g("TURNO Q VAI ESTURDAR") or g("TURNO")
    op_sit = ["CONFIRMADA", "PENDENTE"]
    sit_ant = g("SITUAÇÃO").upper()
    data_conf_ant = g("Data da Confirmação")
    prot_atual = g("Protocolo de Atendimento")
    protocolo_final = prot_atual if prot_atual else gerar_protocolo_unico(agora_br)

    # ==========================================
    # ABA 2 (2/6): IDENTIFICAÇÃO & FILIAÇÃO
    # ==========================================
    if etapa_atual == 2:
        st.subheader("2/6 — Identificação do Aluno")
        i1, i2, i3 = st.columns([2, 1, 1])
        nome_aluno = i1.text_input("Nome Completo do Aluno *", value=g("NOME DO ALUNO"), key=f"{form_uid}_nome_aluno")
        nis_aluno = i2.text_input("NIS do Aluno", value=g("NIS_ALUNO"), key=f"{form_uid}_nis")
        eh_gemeo = i3.selectbox("É gêmeo?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("EH_GEMEO", "Não")), key=f"{form_uid}_gemeo")

        i4, i5, i6, i7 = st.columns(4)
        data_nasc = i4.text_input(
            "Data Nascimento (DD/MM/AAAA)",
            key=f"{form_uid}_data_nasc",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_data_nasc", formatar_data_br)
        )
        idade_calc = calcular_idade(data_nasc, agora_br) or g("IDADE")
        i5.text_input("Idade (Automática)", value=idade_calc, disabled=True, key=f"{form_uid}_idade_disp")
        sexo = i6.selectbox("Sexo", ["Masculino", "Feminino"], index=idx_opt(["Masculino", "Feminino"], g("SEXO", "Masculino")), key=f"{form_uid}_sexo")

        op_genero = opcoes_com_valor(["", "Trans. Masculino", "Trans. Feminino", "Outros"], g("GENERO"))
        genero = i7.selectbox("Gênero", op_genero, index=idx_opt(op_genero, g("GENERO")), key=f"{form_uid}_genero")

        i8, i9, i10, i11 = st.columns(4)
        usa_social = i8.selectbox("Utiliza pré-nome social?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("USA_PRE_NOME_SOCIAL", "Não")), key=f"{form_uid}_usa_social")
        pre_nome = i9.text_input("Pré-Nome Social", value=g("PRE_NOME_SOCIAL"), disabled=(usa_social != "Sim"), key=f"{form_uid}_pre_nome")
        op_raca = ["Parda", "Branca", "Preta", "Amarela", "Indígena", "Não Declarado"]
        raca_cor = i10.selectbox("Raça / Cor", op_raca, index=idx_opt(op_raca, g("RACA_COR", "Parda")), key=f"{form_uid}_raca")
        etnia_povo = i11.text_input("Etnia / Povo (se indígena)", value=g("ETNIA_POVO"), disabled=(raca_cor != "Indígena"), key=f"{form_uid}_etnia")

        st.divider()
        st.subheader("Responsável e Filiação")
        r1, r2, r3 = st.columns([2, 2, 1.2])
        nome_resp = r1.text_input("Nome do Responsável pela Matrícula", value=g("NOME_RESPONSAVEL"), key=f"{form_uid}_nome_resp")
        email_resp = r2.text_input("E-mail do Responsável pela Matrícula", value=g("EMAIL_RESPONSAVEL"), key=f"{form_uid}_email_resp")
        op_parentesco = opcoes_com_valor([
            "", "Mãe", "Pai", "O(A) Próprio(a)", "Avô", "Avó", "Irmão", "Irmã",
            "Padrasto", "Madrasta", "Cunhado", "Cunhada", "Padrinho", "Madrinha",
            "Tutor", "Tutora", "Outros"
        ], g("PARENTESCO_RESPONSAVEL"))
        parentesco = r3.selectbox("Parentesco do Responsável", op_parentesco, index=idx_opt(op_parentesco, g("PARENTESCO_RESPONSAVEL")), key=f"{form_uid}_parentesco")

        m1, m2, m3 = st.columns([2, 1, 1.5])
        nome_mae = m1.text_input("Filiação 1 (Nome da Mãe)", value=g("NOME DA MÃE"), key=f"{form_uid}_nome_mae")
        cpf_mae = m2.text_input(
            "CPF da Mãe",
            key=f"{form_uid}_cpf_mae",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_mae", formatar_cpf)
        )
        prof_mae = m3.text_input("Profissão da Mãe", value=g("PROFISSAO_MAE"), key=f"{form_uid}_prof_mae")

        p1, p2, p3 = st.columns([2, 1, 1.5])
        nome_pai = p1.text_input("Filiação 2 (Nome do Pai)", value=g("NOME_PAI"), key=f"{form_uid}_nome_pai")
        cpf_pai = p2.text_input(
            "CPF do Pai",
            key=f"{form_uid}_cpf_pai",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_pai", formatar_cpf)
        )
        prof_pai = p3.text_input("Profissão do Pai", value=g("PROFISSAO_PAI"), key=f"{form_uid}_prof_pai")
    else:
        nome_aluno = st.session_state.get(f"{form_uid}_nome_aluno", g("NOME DO ALUNO"))
        nis_aluno = st.session_state.get(f"{form_uid}_nis", g("NIS_ALUNO"))
        eh_gemeo = st.session_state.get(f"{form_uid}_gemeo", g("EH_GEMEO", "Não"))
        data_nasc = st.session_state.get(f"{form_uid}_data_nasc", g("DATA NASCIMENTO"))
        idade_calc = calcular_idade(data_nasc, agora_br) or g("IDADE")
        sexo = st.session_state.get(f"{form_uid}_sexo", g("SEXO", "Masculino"))
        genero = st.session_state.get(f"{form_uid}_genero", g("GENERO"))
        usa_social = st.session_state.get(f"{form_uid}_usa_social", g("USA_PRE_NOME_SOCIAL", "Não"))
        pre_nome = st.session_state.get(f"{form_uid}_pre_nome", g("PRE_NOME_SOCIAL"))
        raca_cor = st.session_state.get(f"{form_uid}_raca", g("RACA_COR", "Parda"))
        etnia_povo = st.session_state.get(f"{form_uid}_etnia", g("ETNIA_POVO"))
        nome_resp = st.session_state.get(f"{form_uid}_nome_resp", g("NOME_RESPONSAVEL"))
        email_resp = st.session_state.get(f"{form_uid}_email_resp", g("EMAIL_RESPONSAVEL"))
        parentesco = st.session_state.get(f"{form_uid}_parentesco", g("PARENTESCO_RESPONSAVEL"))
        nome_mae = st.session_state.get(f"{form_uid}_nome_mae", g("NOME DA MÃE"))
        cpf_mae = st.session_state.get(f"{form_uid}_cpf_mae", g("CPF_MAE"))
        prof_mae = st.session_state.get(f"{form_uid}_prof_mae", g("PROFISSAO_MAE"))
        nome_pai = st.session_state.get(f"{form_uid}_nome_pai", g("NOME_PAI"))
        cpf_pai = st.session_state.get(f"{form_uid}_cpf_pai", g("CPF_PAI"))
        prof_pai = st.session_state.get(f"{form_uid}_prof_pai", g("PROFISSAO_PAI"))

    # ==========================================
    # ABA 3 (3/6): ORIGEM & DOCUMENTOS
    # ==========================================
    if etapa_atual == 3:
        st.subheader("3/6 — Origem e Comunidades Tradicionais")
        o1, o2, o3, o4 = st.columns(4)
        op_nac = ["Brasileira", "Brasileira (Naturalizado)", "Estrangeira"]
        nacionalidade = o1.selectbox("Nacionalidade", op_nac, index=idx_opt(op_nac, g("NACIONALIDADE", "Brasileira")), key=f"{form_uid}_nac")
        pais_origem = o2.text_input("País de Origem", value=g("PAIS_ORIGEM", "BRASIL"), key=f"{form_uid}_pais")
        cidade_nasc = o3.text_input("Cidade de Nascimento", value=g("CIDADE_NASCIMENTO"), key=f"{form_uid}_cid_nasc")
        estado_nasc = o4.text_input("Estado (UF)", value=g("ESTADO_NASCIMENTO", "PA"), key=f"{form_uid}_uf_nasc")

        cm1, cm2, cm3 = st.columns(3)
        com_quil = cm1.selectbox("Comunidade Quilombola?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_QUILOMBOLA", "Não")), key=f"{form_uid}_quil")
        com_rib = cm2.selectbox("Comunidade Ribeirinha?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_RIBEIRINHA", "Não")), key=f"{form_uid}_rib")
        com_ind = cm3.selectbox("Comunidade Indígena?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("COMUNIDADE_INDIGENA", "Não")), key=f"{form_uid}_ind")

        st.divider()
        st.subheader("Documentos Civis do Aluno")
        d1, d2, d3, d4 = st.columns(4)
        possui_rg = d1.selectbox("Possui Identidade (RG)?", ["Não", "Sim"], index=idx_opt(["Não", "Sim"], g("POSSUI_IDENTIDADE", "Não")), key=f"{form_uid}_possui_rg")
        num_rg = d2.text_input("Nº da Identidade", value=g("NUMERO_IDENTIDADE"), disabled=(possui_rg != "Sim"), key=f"{form_uid}_num_rg")
        comp_rg = d3.text_input("Complemento RG", value=g("COMPLEMENTO_IDENTIDADE"), disabled=(possui_rg != "Sim"), key=f"{form_uid}_comp_rg")
        cpf_aluno = d4.text_input(
            "CPF do Aluno",
            key=f"{form_uid}_cpf_aluno",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_cpf_aluno", formatar_cpf)
        )

        d5, d6, d7 = st.columns(3)
        orgao_rg = d5.text_input("Órgão Emissor", value=g("ORGAO_EMISSOR_RG"), disabled=(possui_rg != "Sim"), key=f"{form_uid}_orgao_rg")
        uf_rg = d6.text_input("UF do RG", value=g("UF_RG"), disabled=(possui_rg != "Sim"), key=f"{form_uid}_uf_rg")
        data_exp_rg = d7.text_input(
            "Data Expedição RG",
            disabled=(possui_rg != "Sim"),
            key=f"{form_uid}_data_exp_rg",
            on_change=aplicar_mascara_key,
            args=(f"{form_uid}_data_exp_rg", formatar_data_br)
        )

        st.markdown("**Certidão Civil**")
        modelo_padrao_idx = 1 if (not g("MATRICULA_REGISTRO_CIVIL") and (g("NUMERO_CERTIDAO") or g("LIVRO_CERTIDAO"))) else 0
        c_mod1, c_mod2 = st.columns([1.2, 2.5])
        tipo_cert = c_mod1.selectbox("Tipo de Certidão", ["Nascimento", "Casamento"], index=idx_opt(["Nascimento", "Casamento"], g("TIPO_CERTIDAO", "Nascimento")), key=f"{form_uid}_tipo_cert")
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
            num_cert = ca1.text_input("Nº da Certidão", value=g("NUMERO_CERTIDAO"), key=f"{form_uid}_num_cert")
            livro_cert = ca2.text_input("Livro", value=g("LIVRO_CERTIDAO"), key=f"{form_uid}_livro_cert")
            folha_cert = ca3.text_input("Folha", value=g("FOLHA_CERTIDAO"), key=f"{form_uid}_folha_cert")
            mat_civil = ""

