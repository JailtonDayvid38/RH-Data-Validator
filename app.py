import streamlit as st
import pandas as pd
import numpy as np
import re

from io import BytesIO
from datetime import date

from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)

from openpyxl.utils import get_column_letter


# =========================================================
# CONFIGURAÇÃO
# =========================================================

st.set_page_config(
    page_title="RH Data Validator",
    page_icon="✅",
    layout="wide"
)

st.title("✅ RH Data Validator")

st.write(
    """
    Ferramenta para validação preventiva de bases de
    Recursos Humanos e Departamento Pessoal antes de
    importações, integrações, processamento ou auditoria.
    """
)

st.caption(
    """
    O sistema identifica inconsistências cadastrais,
    dados obrigatórios ausentes, duplicidades e possíveis
    problemas que devem ser revisados antes da utilização da base.
    """
)

st.divider()


# =========================================================
# CONSTANTES
# =========================================================

COLUNAS_OBRIGATORIAS = [
    "Matrícula",
    "Nome",
    "CPF",
    "Admissão",
    "Cargo",
    "Setor",
    "Unidade",
    "Salário",
    "Status"
]

STATUS_VALIDOS = [
    "Ativo",
    "Desligado",
    "Afastado",
    "Férias"
]


# =========================================================
# FUNÇÕES AUXILIARES
# =========================================================

def texto_vazio(valor):

    if pd.isna(valor):
        return True

    texto = str(valor).strip()

    return texto == "" or texto.lower() in [
        "nan",
        "none",
        "null"
    ]


def normalizar_matricula(valor):
    """
    Evita situações como:
    1017 -> 1017
    1017.0 -> 1017
    """

    if texto_vazio(valor):
        return ""

    if isinstance(
        valor,
        (
            int,
            np.integer
        )
    ):
        return str(
            int(valor)
        )

    if isinstance(
        valor,
        (
            float,
            np.floating
        )
    ):

        if np.isnan(valor):
            return ""

        if float(valor).is_integer():

            return str(
                int(valor)
            )

    texto = str(valor).strip()

    if re.fullmatch(
        r"\d+\.0+",
        texto
    ):
        texto = texto.split(
            "."
        )[0]

    return texto


def limpar_cpf(valor):
    """
    Normaliza CPFs provenientes de Excel/CSV.

    Exemplos:
    10000000001
    10000000001.0
    100.000.000-01
    """

    if texto_vazio(valor):
        return ""

    # Número inteiro
    if isinstance(
        valor,
        (
            int,
            np.integer
        )
    ):

        return str(
            int(valor)
        )

    # Número decimal vindo do Excel
    if isinstance(
        valor,
        (
            float,
            np.floating
        )
    ):

        if np.isnan(valor):
            return ""

        if float(valor).is_integer():

            return str(
                int(valor)
            )

    texto = str(
        valor
    ).strip()

    # Corrige strings como:
    # 10000000001.0
    if re.fullmatch(
        r"\d+\.0+",
        texto
    ):

        texto = texto.split(
            "."
        )[0]

    # Mantém somente números
    cpf = re.sub(
        r"\D",
        "",
        texto
    )

    return cpf


def converter_salario(valor):

    if texto_vazio(valor):
        return np.nan

    if isinstance(
        valor,
        (
            int,
            float,
            np.integer,
            np.floating
        )
    ):

        return float(valor)

    texto = str(
        valor
    ).strip()

    texto = texto.replace(
        "R$",
        ""
    )

    texto = texto.replace(
        " ",
        ""
    )

    # Padrão brasileiro:
    # 3.500,50
    if "," in texto:

        texto = texto.replace(
            ".",
            ""
        )

        texto = texto.replace(
            ",",
            "."
        )

    try:

        return float(
            texto
        )

    except Exception:

        return np.nan


def normalizar_status(valor):

    if texto_vazio(valor):
        return ""

    texto = (
        str(valor)
        .strip()
        .lower()
    )

    mapa = {
        "ativo": "Ativo",
        "ativa": "Ativo",
        "desligado": "Desligado",
        "desligada": "Desligado",
        "afastado": "Afastado",
        "afastada": "Afastado",
        "ferias": "Férias",
        "férias": "Férias"
    }

    return mapa.get(
        texto,
        str(valor).strip()
    )


# =========================================================
# REGISTRO DE ERROS
# =========================================================

def registrar_erro(
    lista,
    indice,
    linha,
    campo,
    regra,
    severidade,
    valor,
    mensagem
):

    lista.append(
        {
            "Linha Excel": indice + 2,

            "Matrícula":
                normalizar_matricula(
                    linha.get(
                        "Matrícula",
                        ""
                    )
                ),

            "Nome":
                linha.get(
                    "Nome",
                    ""
                ),

            "Campo": campo,

            "Regra": regra,

            "Severidade":
                severidade,

            "Valor Encontrado":
                valor,

            "Mensagem":
                mensagem
        }
    )


# =========================================================
# PLANILHA MODELO
# =========================================================

def gerar_modelo():

    dados_modelo = [

        # =================================================
        # REGISTROS CORRETOS
        # =================================================

        {
            "Matrícula": "1001",
            "Nome": "Ana Beatriz Silva",
            "CPF": "10000000001",
            "Admissão": "10/01/2024",
            "Cargo": "Analista de RH",
            "Setor": "Recursos Humanos",
            "Unidade": "Matriz",
            "Salário": 4500.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1002",
            "Nome": "Carlos Henrique Lima",
            "CPF": "10000000002",
            "Admissão": "15/03/2023",
            "Cargo": "Assistente Administrativo",
            "Setor": "Administrativo",
            "Unidade": "Matriz",
            "Salário": 3200.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1003",
            "Nome": "Fernanda Costa",
            "CPF": "10000000003",
            "Admissão": "20/06/2022",
            "Cargo": "Analista Financeiro",
            "Setor": "Financeiro",
            "Unidade": "Recife",
            "Salário": 5200.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1004",
            "Nome": "João Paulo Souza",
            "CPF": "10000000004",
            "Admissão": "08/05/2025",
            "Cargo": "Auxiliar Administrativo",
            "Setor": "Administrativo",
            "Unidade": "Natal",
            "Salário": 2800.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1005",
            "Nome": "Patrícia Melo",
            "CPF": "10000000005",
            "Admissão": "01/02/2025",
            "Cargo": "Assistente de RH",
            "Setor": "RH",
            "Unidade": "Brasília",
            "Salário": 3900.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1006",
            "Nome": "Ricardo Alves",
            "CPF": "10000000006",
            "Admissão": "18/04/2024",
            "Cargo": "Analista de Sistemas",
            "Setor": "TI",
            "Unidade": "Matriz",
            "Salário": 6500.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1007",
            "Nome": "Juliana Ferreira",
            "CPF": "10000000007",
            "Admissão": "22/07/2023",
            "Cargo": "Assistente de RH",
            "Setor": "RH",
            "Unidade": "Natal",
            "Salário": 3500.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1008",
            "Nome": "Roberto Lima",
            "CPF": "10000000008",
            "Admissão": "10/09/2022",
            "Cargo": "Coordenador Administrativo",
            "Setor": "Administrativo",
            "Unidade": "Matriz",
            "Salário": 6800.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1009",
            "Nome": "Sônia Ribeiro",
            "CPF": "10000000009",
            "Admissão": "10/10/2022",
            "Cargo": "Assistente de DP",
            "Setor": "Departamento Pessoal",
            "Unidade": "Matriz",
            "Salário": 3700.00,
            "Status": "Férias"
        },


        # =================================================
        # REGISTROS COM INCONSISTÊNCIAS
        # =================================================

        {
            "Matrícula": "",
            "Nome": "Luciana Gomes",
            "CPF": "",
            "Admissão": "15/11/2024",
            "Cargo": "Analista de DP",
            "Setor": "DP",
            "Unidade": "Matriz",
            "Salário": 4900.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1011",
            "Nome": "",
            "CPF": "10000000011",
            "Admissão": "03/01/2025",
            "Cargo": "Analista de RH",
            "Setor": "RH",
            "Unidade": "Natal",
            "Salário": 4200.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1012",
            "Nome": "Marcos Antônio",
            "CPF": "10000000012",
            "Admissão": "data errada",
            "Cargo": "Técnico de Segurança",
            "Setor": "Segurança",
            "Unidade": "Obra Natal",
            "Salário": 4100.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1013",
            "Nome": "Eduardo Rocha",
            "CPF": "10000000013",
            "Admissão": "19/10/2023",
            "Cargo": "",
            "Setor": "Financeiro",
            "Unidade": "Recife",
            "Salário": 3400.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1014",
            "Nome": "Pedro Henrique",
            "CPF": "10000000014",
            "Admissão": "10/05/2024",
            "Cargo": "Auxiliar Administrativo",
            "Setor": "",
            "Unidade": "Natal",
            "Salário": 2700.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1015",
            "Nome": "Marina Duarte",
            "CPF": "10000000015",
            "Admissão": "10/07/2025",
            "Cargo": "Analista de RH",
            "Setor": "RH",
            "Unidade": "",
            "Salário": 4700.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1016",
            "Nome": "Marina Duarte",
            "CPF": "10000000016",
            "Admissão": "05/03/2023",
            "Cargo": "Analista de Sistemas",
            "Setor": "TI",
            "Unidade": "Matriz",
            "Salário": "",
            "Status": "Ativo"
        },

        {
            "Matrícula": "1017",
            "Nome": "Paulo Mendes",
            "CPF": "10000000017",
            "Admissão": "17/01/2024",
            "Cargo": "Assistente Administrativo",
            "Setor": "Administrativo",
            "Unidade": "Recife",
            "Salário": 3100.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1017",
            "Nome": "Camila Nunes",
            "CPF": "10000000018",
            "Admissão": "11/06/2025",
            "Cargo": "Assistente de RH",
            "Setor": "RH",
            "Unidade": "Natal",
            "Salário": 3300.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1019",
            "Nome": "Bruno Oliveira",
            "CPF": "10000000018",
            "Admissão": "31/12/2030",
            "Cargo": "Analista Administrativo",
            "Setor": "Administrativo",
            "Unidade": "Matriz",
            "Salário": -2500.00,
            "Status": "Ativo"
        },

        {
            "Matrícula": "1020",
            "Nome": "Aline Martins",
            "CPF": "12345",
            "Admissão": "12/04/2024",
            "Cargo": "Analista de RH",
            "Setor": "RH",
            "Unidade": "Brasília",
            "Salário": 4800.00,
            "Status": "TRABALHANDO"
        }
    ]


    df = pd.DataFrame(
        dados_modelo
    )

    buffer = BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            sheet_name="Colaboradores",
            index=False
        )

        ws = writer.book[
            "Colaboradores"
        ]

        azul = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        branco = Font(
            color="FFFFFF",
            bold=True
        )

        for celula in ws[1]:

            celula.fill = azul
            celula.font = branco

        ws.freeze_panes = "A2"

        ws.auto_filter.ref = (
            ws.dimensions
        )

        for coluna in ws.columns:

            tamanho = 0

            letra = (
                get_column_letter(
                    coluna[0].column
                )
            )

            for celula in coluna:

                if celula.value is not None:

                    tamanho = max(
                        tamanho,
                        len(
                            str(
                                celula.value
                            )
                        )
                    )

            ws.column_dimensions[
                letra
            ].width = min(
                tamanho + 3,
                35
            )

    return buffer.getvalue()


# =========================================================
# MOTOR DE VALIDAÇÃO
# =========================================================

def validar_base(
    dados,
    data_referencia
):

    inconsistencias = []


    # =====================================================
    # MATRÍCULA
    # =====================================================

    matriculas = dados[
        "Matrícula"
    ].apply(
        normalizar_matricula
    )


    # MATRÍCULA VAZIA

    for indice in dados.index:

        linha = dados.loc[
            indice
        ]

        if matriculas.loc[
            indice
        ] == "":

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Matrícula",
                "Matrícula obrigatória",
                "🔴 Crítico",
                "",
                "Matrícula não informada."
            )


    # MATRÍCULA DUPLICADA

    duplicadas = (
        matriculas.ne("")
        &
        matriculas.duplicated(
            keep=False
        )
    )

    for indice in dados[
        duplicadas
    ].index:

        linha = dados.loc[
            indice
        ]

        registrar_erro(
            inconsistencias,
            indice,
            linha,
            "Matrícula",
            "Matrícula duplicada",
            "🔴 Crítico",
            matriculas.loc[
                indice
            ],
            "A matrícula aparece em mais de um registro."
        )


    # =====================================================
    # NOME
    # =====================================================

    for indice, linha in dados.iterrows():

        if texto_vazio(
            linha["Nome"]
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Nome",
                "Nome obrigatório",
                "🔴 Crítico",
                "",
                "Nome do colaborador não informado."
            )


    nomes = (
        dados["Nome"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
    )

    nomes_duplicados = (
        nomes.ne("")
        &
        nomes.duplicated(
            keep=False
        )
    )

    for indice in dados[
        nomes_duplicados
    ].index:

        linha = dados.loc[
            indice
        ]

        registrar_erro(
            inconsistencias,
            indice,
            linha,
            "Nome",
            "Nome duplicado",
            "🟡 Atenção",
            linha["Nome"],
            (
                "Existem dois ou mais registros com o mesmo nome. "
                "Revisar se são pessoas distintas."
            )
        )


    # =====================================================
    # CPF
    # =====================================================

    cpfs = dados[
        "CPF"
    ].apply(
        limpar_cpf
    )


    # CPF VAZIO

    for indice in dados.index:

        linha = dados.loc[
            indice
        ]

        cpf = cpfs.loc[
            indice
        ]

        if cpf == "":

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "CPF",
                "CPF obrigatório",
                "🔴 Crítico",
                "",
                "CPF não informado."
            )


    # CPF COM QUANTIDADE INVÁLIDA DE DÍGITOS

    for indice in dados.index:

        linha = dados.loc[
            indice
        ]

        cpf = cpfs.loc[
            indice
        ]

        if (
            cpf != ""
            and len(cpf) != 11
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "CPF",
                "Formato de CPF",
                "🔴 Crítico",
                linha["CPF"],
                "CPF deve possuir 11 dígitos."
            )


    # CPF DUPLICADO

    cpf_duplicado = (
        cpfs.ne("")
        &
        cpfs.duplicated(
            keep=False
        )
    )

    for indice in dados[
        cpf_duplicado
    ].index:

        linha = dados.loc[
            indice
        ]

        registrar_erro(
            inconsistencias,
            indice,
            linha,
            "CPF",
            "CPF duplicado",
            "🔴 Crítico",
            cpfs.loc[
                indice
            ],
            "O CPF aparece em mais de um registro."
        )


    # =====================================================
    # ADMISSÃO
    # =====================================================

    admissoes = pd.to_datetime(
        dados["Admissão"],
        dayfirst=True,
        errors="coerce"
    )


    for indice in dados.index:

        linha = dados.loc[
            indice
        ]

        valor_original = linha[
            "Admissão"
        ]

        data_convertida = (
            admissoes.loc[
                indice
            ]
        )


        if texto_vazio(
            valor_original
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Admissão",
                "Admissão obrigatória",
                "🔴 Crítico",
                "",
                "Data de admissão não informada."
            )


        elif pd.isna(
            data_convertida
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Admissão",
                "Data inválida",
                "🔴 Crítico",
                valor_original,
                "Data de admissão inválida."
            )


        elif (
            data_convertida
            > data_referencia
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Admissão",
                "Admissão futura",
                "🟡 Atenção",
                data_convertida.strftime(
                    "%d/%m/%Y"
                ),
                (
                    "Data de admissão posterior "
                    "à data de referência."
                )
            )


    # =====================================================
    # CARGO
    # =====================================================

    for indice, linha in dados.iterrows():

        if texto_vazio(
            linha["Cargo"]
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Cargo",
                "Cargo obrigatório",
                "🔴 Crítico",
                "",
                "Cargo não informado."
            )


    # =====================================================
    # SETOR
    # =====================================================

    for indice, linha in dados.iterrows():

        if texto_vazio(
            linha["Setor"]
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Setor",
                "Setor obrigatório",
                "🔴 Crítico",
                "",
                "Setor não informado."
            )


    # =====================================================
    # UNIDADE
    # =====================================================

    for indice, linha in dados.iterrows():

        if texto_vazio(
            linha["Unidade"]
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Unidade",
                "Unidade obrigatória",
                "🔴 Crítico",
                "",
                "Unidade não informada."
            )


    # =====================================================
    # SALÁRIO
    # =====================================================

    salarios = dados[
        "Salário"
    ].apply(
        converter_salario
    )


    for indice in dados.index:

        linha = dados.loc[
            indice
        ]

        valor_original = linha[
            "Salário"
        ]

        salario = salarios.loc[
            indice
        ]


        if texto_vazio(
            valor_original
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Salário",
                "Salário obrigatório",
                "🔴 Crítico",
                "",
                "Salário não informado."
            )


        elif pd.isna(
            salario
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Salário",
                "Salário inválido",
                "🔴 Crítico",
                valor_original,
                (
                    "Valor salarial não pôde "
                    "ser convertido para número."
                )
            )


        elif salario <= 0:

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Salário",
                "Salário inválido",
                "🔴 Crítico",
                valor_original,
                (
                    "Salário deve possuir "
                    "valor maior que zero."
                )
            )


    # =====================================================
    # STATUS
    # =====================================================

    for indice, linha in dados.iterrows():

        status_original = linha[
            "Status"
        ]

        status = normalizar_status(
            status_original
        )


        if texto_vazio(
            status_original
        ):

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Status",
                "Status obrigatório",
                "🔴 Crítico",
                "",
                "Status não informado."
            )


        elif status not in STATUS_VALIDOS:

            registrar_erro(
                inconsistencias,
                indice,
                linha,
                "Status",
                "Status inválido",
                "🔴 Crítico",
                status_original,
                (
                    "Status não reconhecido. "
                    "Valores aceitos: "
                    + ", ".join(
                        STATUS_VALIDOS
                    )
                    + "."
                )
            )


    # =====================================================
    # RESULTADO
    # =====================================================

    colunas = [
        "Linha Excel",
        "Matrícula",
        "Nome",
        "Campo",
        "Regra",
        "Severidade",
        "Valor Encontrado",
        "Mensagem"
    ]

    return pd.DataFrame(
        inconsistencias,
        columns=colunas
    )


# =========================================================
# BASE ANALISADA
# =========================================================

def preparar_base_analisada(
    dados,
    inconsistencias
):

    resultado = dados.copy()

    resultado.insert(
        0,
        "Linha Excel",
        range(
            2,
            len(resultado) + 2
        )
    )


    if inconsistencias.empty:

        resultado[
            "Qtd. Inconsistências"
        ] = 0

        resultado[
            "Status Validação"
        ] = "✅ OK"

        return resultado


    quantidade = (
        inconsistencias
        .groupby(
            "Linha Excel"
        )
        .size()
        .to_dict()
    )


    linhas_criticas = set(
        inconsistencias[
            inconsistencias[
                "Severidade"
            ]
            == "🔴 Crítico"
        ][
            "Linha Excel"
        ]
        .tolist()
    )


    linhas_atencao = set(
        inconsistencias[
            inconsistencias[
                "Severidade"
            ]
            == "🟡 Atenção"
        ][
            "Linha Excel"
        ]
        .tolist()
    )


    resultado[
        "Qtd. Inconsistências"
    ] = (
        resultado[
            "Linha Excel"
        ]
        .map(
            quantidade
        )
        .fillna(0)
        .astype(int)
    )


    def definir_status(
        linha_excel
    ):

        if linha_excel in linhas_criticas:
            return "🔴 Revisar"

        if linha_excel in linhas_atencao:
            return "🟡 Atenção"

        return "✅ OK"


    resultado[
        "Status Validação"
    ] = resultado[
        "Linha Excel"
    ].apply(
        definir_status
    )


    return resultado


# =========================================================
# EXPORTAÇÃO EXCEL
# =========================================================

def gerar_excel(
    indicadores,
    resumo_regras,
    inconsistencias,
    base_analisada
):

    buffer = BytesIO()


    with pd.ExcelWriter(
        buffer,
        engine="openpyxl"
    ) as writer:


        pd.DataFrame(
            indicadores.items(),
            columns=[
                "Indicador",
                "Valor"
            ]
        ).to_excel(
            writer,
            sheet_name="Resumo",
            index=False
        )


        inconsistencias.to_excel(
            writer,
            sheet_name="Inconsistencias",
            index=False
        )


        resumo_regras.to_excel(
            writer,
            sheet_name="Resumo Regras",
            index=False
        )


        base_analisada.to_excel(
            writer,
            sheet_name="Base Analisada",
            index=False
        )


        azul = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        branco = Font(
            color="FFFFFF",
            bold=True
        )

        vermelho = PatternFill(
            fill_type="solid",
            fgColor="F4CCCC"
        )

        amarelo = PatternFill(
            fill_type="solid",
            fgColor="FFF2CC"
        )

        verde = PatternFill(
            fill_type="solid",
            fgColor="D9EAD3"
        )

        borda = Border(
            bottom=Side(
                style="thin",
                color="D9D9D9"
            )
        )


        for nome_aba in writer.book.sheetnames:

            ws = writer.book[
                nome_aba
            ]

            ws.sheet_state = "visible"

            ws.freeze_panes = "A2"


            if (
                ws.max_row >= 1
                and ws.max_column >= 1
            ):

                ws.auto_filter.ref = (
                    ws.dimensions
                )


            for celula in ws[1]:

                celula.fill = azul
                celula.font = branco

                celula.alignment = (
                    Alignment(
                        horizontal="center",
                        vertical="center"
                    )
                )


            for coluna in ws.columns:

                tamanho = 0

                letra = (
                    get_column_letter(
                        coluna[
                            0
                        ].column
                    )
                )


                for celula in coluna:

                    celula.border = borda

                    valor = celula.value


                    if valor is not None:

                        tamanho = max(
                            tamanho,
                            len(
                                str(
                                    valor
                                )
                            )
                        )


                    if valor in [
                        "🔴 Crítico",
                        "🔴 Revisar"
                    ]:

                        celula.fill = vermelho


                    elif valor in [
                        "🟡 Atenção"
                    ]:

                        celula.fill = amarelo


                    elif valor == "✅ OK":

                        celula.fill = verde


                ws.column_dimensions[
                    letra
                ].width = min(
                    tamanho + 3,
                    50
                )


    buffer.seek(0)

    return buffer.getvalue()


# =========================================================
# PLANILHA MODELO
# =========================================================

st.subheader(
    "1. Planilha modelo"
)

st.write(
    """
    Baixe uma base fictícia preparada com registros
    corretos e inconsistências propositais para testar
    o sistema.
    """
)


modelo = gerar_modelo()


st.download_button(
    label="📥 Baixar planilha modelo",
    data=modelo,
    file_name="modelo_rh_data_validator.xlsx",
    mime=(
        "application/"
        "vnd.openxmlformats-officedocument."
        "spreadsheetml.sheet"
    )
)


st.divider()


# =========================================================
# IMPORTAÇÃO
# =========================================================

st.subheader(
    "2. Importar base para validação"
)


arquivo = st.file_uploader(
    "Selecione um arquivo Excel ou CSV",
    type=[
        "xlsx",
        "csv"
    ]
)


if arquivo is not None:


    # =====================================================
    # LEITURA
    # =====================================================

    try:

        if arquivo.name.lower().endswith(
            ".xlsx"
        ):

            dados = pd.read_excel(
                arquivo,
                dtype=object
            )


        else:

            dados = pd.read_csv(
                arquivo,
                sep=None,
                engine="python",
                dtype=object
            )


        st.success(
            f"Arquivo '{arquivo.name}' carregado com sucesso!"
        )


    except Exception as erro:

        st.error(
            "Não foi possível carregar o arquivo."
        )

        st.code(
            str(
                erro
            )
        )

        st.stop()


    # =====================================================
    # NOMES DAS COLUNAS
    # =====================================================

    dados.columns = [
        str(
            coluna
        ).strip()
        for coluna
        in dados.columns
    ]


    # =====================================================
    # ESTRUTURA
    # =====================================================

    faltantes = [
        coluna
        for coluna
        in COLUNAS_OBRIGATORIAS
        if coluna
        not in dados.columns
    ]


    if faltantes:

        st.error(
            "❌ A estrutura da base possui problemas."
        )

        st.write(
            "Colunas obrigatórias ausentes:"
        )


        for coluna in faltantes:

            st.write(
                f"• {coluna}"
            )


        st.info(
            """
            Utilize a planilha modelo para conferir
            a estrutura esperada pelo sistema.
            """
        )

        st.stop()


    # =====================================================
    # PARÂMETROS
    # =====================================================

    st.sidebar.header(
        "⚙️ Parâmetros"
    )


    data_ref = pd.Timestamp(
        st.sidebar.date_input(
            "Data de referência",
            value=date.today()
        )
    )


    # =====================================================
    # VALIDAÇÃO
    # =====================================================

    inconsistencias = validar_base(
        dados=dados,
        data_referencia=data_ref
    )


    base_analisada = (
        preparar_base_analisada(
            dados=dados,
            inconsistencias=inconsistencias
        )
    )


    # =====================================================
    # INDICADORES
    # =====================================================

    total_registros = len(
        dados
    )


    total_inconsistencias = len(
        inconsistencias
    )


    if inconsistencias.empty:

        criticos = 0
        atencoes = 0
        registros_com_problema = 0

    else:

        criticos = (
            inconsistencias[
                inconsistencias[
                    "Severidade"
                ]
                == "🔴 Crítico"
            ]
            .shape[0]
        )


        atencoes = (
            inconsistencias[
                inconsistencias[
                    "Severidade"
                ]
                == "🟡 Atenção"
            ]
            .shape[0]
        )


        registros_com_problema = (
            inconsistencias[
                "Linha Excel"
            ]
            .nunique()
        )


    registros_ok = max(
        total_registros
        - registros_com_problema,
        0
    )


    # =====================================================
    # SCORE
    # =====================================================

    """
    Crítico possui peso 2.
    Atenção possui peso 1.

    A penalização é proporcional ao tamanho da base,
    evitando que bases pequenas sejam automaticamente
    classificadas com score zero.
    """

    peso_inconsistencias = (
        criticos * 2
        + atencoes
    )


    capacidade_penalizacao = max(
        total_registros * 4,
        1
    )


    percentual_penalizacao = (
        peso_inconsistencias
        / capacidade_penalizacao
    ) * 100


    score = round(
        max(
            0,
            100
            - percentual_penalizacao
        )
    )


    if score >= 90:

        classificacao = (
            "🟢 Excelente"
        )

    elif score >= 75:

        classificacao = (
            "🟢 Boa"
        )

    elif score >= 50:

        classificacao = (
            "🟡 Atenção"
        )

    else:

        classificacao = (
            "🔴 Crítica"
        )


    # =====================================================
    # RESUMO DAS REGRAS
    # =====================================================

    if inconsistencias.empty:

        resumo_regras = (
            pd.DataFrame(
                columns=[
                    "Regra",
                    "Quantidade"
                ]
            )
        )


    else:

        resumo_regras = (
            inconsistencias[
                "Regra"
            ]
            .value_counts()
            .reset_index()
        )


        resumo_regras.columns = [
            "Regra",
            "Quantidade"
        ]


    # =====================================================
    # DASHBOARD
    # =====================================================

    st.divider()

    st.subheader(
        "📊 Resultado da validação"
    )


    c1, c2, c3, c4 = (
        st.columns(4)
    )


    c1.metric(
        "Registros analisados",
        total_registros
    )


    c2.metric(
        "Registros OK",
        registros_ok
    )


    c3.metric(
        "Registros com problema",
        registros_com_problema
    )


    c4.metric(
        "Inconsistências",
        total_inconsistencias
    )


    c5, c6, c7, c8 = (
        st.columns(4)
    )


    c5.metric(
        "🔴 Críticos",
        criticos
    )


    c6.metric(
        "🟡 Atenções",
        atencoes
    )


    c7.metric(
        "Score da base",
        f"{score}/100"
    )


    c8.metric(
        "Classificação",
        classificacao
    )


    st.progress(
        score / 100
    )


    st.caption(
        """
        O score é um indicador operacional criado
        para facilitar a visualização da qualidade
        cadastral da base. Não representa certificação
        técnica ou jurídica.
        """
    )


    # =====================================================
    # ABAS
    # =====================================================

    (
        tab1,
        tab2,
        tab3,
        tab4
    ) = st.tabs(
        [
            "📊 Visão Geral",
            "⚠️ Inconsistências",
            "✅ Base Analisada",
            "🗂️ Base Original"
        ]
    )


    # =====================================================
    # VISÃO GERAL
    # =====================================================

    with tab1:

        esquerda, direita = (
            st.columns(2)
        )


        with esquerda:

            st.subheader(
                "Inconsistências por regra"
            )


            if resumo_regras.empty:

                st.success(
                    "Nenhuma inconsistência encontrada."
                )


            else:

                st.bar_chart(
                    resumo_regras
                    .set_index(
                        "Regra"
                    )[
                        "Quantidade"
                    ]
                )


        with direita:

            st.subheader(
                "Severidade"
            )


            if inconsistencias.empty:

                st.success(
                    "Base sem pendências."
                )


            else:

                severidade = (
                    inconsistencias[
                        "Severidade"
                    ]
                    .value_counts()
                )


                st.bar_chart(
                    severidade
                )


        st.subheader(
            "📋 Resumo das validações"
        )


        st.dataframe(
            resumo_regras,
            use_container_width=True,
            hide_index=True
        )


    # =====================================================
    # INCONSISTÊNCIAS
    # =====================================================

    with tab2:

        st.subheader(
            "⚠️ Central de inconsistências"
        )


        if inconsistencias.empty:

            st.success(
                """
                Parabéns! Nenhuma inconsistência
                foi identificada na base.
                """
            )


        else:

            filtro1, filtro2 = (
                st.columns(2)
            )


            with filtro1:

                filtro_severidade = (
                    st.multiselect(
                        "Severidade",
                        sorted(
                            inconsistencias[
                                "Severidade"
                            ]
                            .unique()
                            .tolist()
                        )
                    )
                )


            with filtro2:

                filtro_regra = (
                    st.multiselect(
                        "Regra",
                        sorted(
                            inconsistencias[
                                "Regra"
                            ]
                            .unique()
                            .tolist()
                        )
                    )
                )


            resultado_filtrado = (
                inconsistencias.copy()
            )


            if filtro_severidade:

                resultado_filtrado = (
                    resultado_filtrado[
                        resultado_filtrado[
                            "Severidade"
                        ].isin(
                            filtro_severidade
                        )
                    ]
                )


            if filtro_regra:

                resultado_filtrado = (
                    resultado_filtrado[
                        resultado_filtrado[
                            "Regra"
                        ].isin(
                            filtro_regra
                        )
                    ]
                )


            st.write(
                f"""
                **{len(resultado_filtrado)}
                ocorrência(s) encontrada(s)
                com os filtros atuais.**
                """
            )


            st.dataframe(
                resultado_filtrado,
                use_container_width=True,
                hide_index=True
            )


    # =====================================================
    # BASE ANALISADA
    # =====================================================

    with tab3:

        st.subheader(
            "✅ Base com resultado da validação"
        )


        st.write(
            """
            Cada registro é apresentado com a quantidade
            de inconsistências encontradas e seu respectivo
            status de validação.
            """
        )


        st.dataframe(
            base_analisada,
            use_container_width=True,
            hide_index=True
        )


    # =====================================================
    # BASE ORIGINAL
    # =====================================================

    with tab4:

        st.subheader(
            "🗂️ Base original importada"
        )


        st.dataframe(
            dados,
            use_container_width=True,
            hide_index=True
        )


    # =====================================================
    # RELATÓRIO
    # =====================================================

    st.divider()

    st.subheader(
        "📥 Relatório de Validação"
    )


    indicadores = {

        "Arquivo analisado":
            arquivo.name,

        "Data de referência":
            data_ref.strftime(
                "%d/%m/%Y"
            ),

        "Registros analisados":
            total_registros,

        "Registros OK":
            registros_ok,

        "Registros com problema":
            registros_com_problema,

        "Total de inconsistências":
            total_inconsistencias,

        "Ocorrências críticas":
            criticos,

        "Ocorrências de atenção":
            atencoes,

        "Score da base":
            score,

        "Classificação":
            classificacao
    }


    try:

        excel = gerar_excel(
            indicadores=indicadores,
            resumo_regras=resumo_regras,
            inconsistencias=inconsistencias,
            base_analisada=base_analisada
        )


        st.download_button(
            label="📊 Baixar relatório de validação em Excel",
            data=excel,
            file_name="rh_data_validator_relatorio.xlsx",
            mime=(
                "application/"
                "vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )


    except Exception as erro:

        st.error(
            "Erro ao gerar relatório Excel."
        )

        st.code(
            str(
                erro
            )
        )


    # =====================================================
    # REGRAS
    # =====================================================

    with st.expander(
        "🔎 Regras de validação utilizadas"
    ):

        st.markdown(
            """
            O sistema atualmente verifica:

            - Matrícula não informada
            - Matrícula duplicada
            - Nome não informado
            - Nome duplicado
            - CPF não informado
            - CPF com quantidade incorreta de dígitos
            - CPF duplicado
            - Data de admissão não informada
            - Data de admissão inválida
            - Data de admissão futura
            - Cargo não informado
            - Setor não informado
            - Unidade não informada
            - Salário não informado
            - Salário inválido
            - Salário igual ou inferior a zero
            - Status não informado
            - Status inválido
            """
        )


    st.info(
        """
        💡 Esta ferramenta pode ser utilizada como etapa
        preventiva antes da importação de dados para sistemas
        de RH, folha de pagamento, ERP ou processos de integração.
        """
    )