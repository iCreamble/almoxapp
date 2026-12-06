# app_almoxarifado.py
# Sistema inicial de gestão de almoxarifado
# Executar: streamlit run app_almoxarifado.py
#%%
from datetime import datetime
from pathlib import Path
import sys, os, glob, time
import pandas as pd
import streamlit as st
from io import StringIO
from io import BytesIO
import unicodedata
import pyodbc
import re
import psycopg
from psycopg.rows import dict_row


st.set_page_config(page_title="Gestão de Almoxarifado", page_icon="📦", layout="wide")

import xml.etree.ElementTree as ET

#a

@st.cache_data
def juntar_ekpo_ekko(ekko, ekpo):
    colunas_ekko = [
        "Purchasing Document",
        "Company Code",
        "Purch. Doc. Category",
        "Purchasing Doc. Type",
        "Deletion Indicator",
        "Status",
        "Created On",
        "Created By",
        "Supplier",
        "Terms of Payment",
        "Purch. Organization",
        "Purchasing Group",
        "Currency",
        "Exchange Rate",
        "Document Date",
        "Supplying Vendor",
        "Supplying Plant",
        "Incoterms",
        "Incoterms (Part 2)",
        "Complete Delivery",
        "Release group",
        "Release Strategy",
        "Release indicator",
        "Release State",
        "Subject to Release",
        "Purchasing doc. processing state"
    ]

    # EKPO: informações de cada item do pedido
    colunas_ekpo = [
        "Purchasing Document",
        "Item",
        "Deletion Indicator",
        "Last Changed on",
        "Short Text",
        "Material",
        "Material_2",
        "Company Code",
        "Plant",
        "Storage Location",
        "Req. Tracking Number",
        "Material Group",
        "Purchasing Info Rec.",
        "Vendor Material Number",
        "Order Quantity",
        "Order Unit",
        "Net Order Price",
        "Price Unit",
        "Net Order Value",
        "Gross order value",
        "GR processing time",
        "Tax Code",
        "Overdeliv. Tolerance",
        "Underdel. Tolerance",
        "Delivery Completed",
        "Final Invoice",
        "Item category",
        "Acct Assignment Cat.",
        "Goods Receipt",
        "Invoice Receipt",
        "GR-Based Inv. Verif.",
        "Acknowledgment Reqd",
        "Order Acknowledgment",
        "Planned Deliv. Time",
        "Net Weight",
        "Unit of Weight"
    ]

    # Permite que o código continue funcionando caso alguma coluna
    # não esteja presente em uma extração futura.
    colunas_ekko = [c for c in colunas_ekko if c in ekko.columns]
    colunas_ekpo = [c for c in colunas_ekpo if c in ekpo.columns]

    ekko_reduzido = ekko[colunas_ekko].copy()
    ekpo_reduzido = ekpo[colunas_ekpo].copy()


    # ============================================================
    # 3. PADRONIZAÇÃO DA CHAVE
    # ============================================================

    for df in [ekko_reduzido, ekpo_reduzido]:
        df["Purchasing Document"] = (
            df["Purchasing Document"]
            .astype("string")
            .str.strip()
            .str.replace(r"\.0$", "", regex=True)
            .str.zfill(10)
        )

    # Item SAP normalmente possui cinco posições
    if "Item" in ekpo_reduzido.columns:
        ekpo_reduzido["Item"] = (
            ekpo_reduzido["Item"]
            .astype("string")
            .str.strip()
            .str.replace(r"\.0$", "", regex=True)
            .str.zfill(5)
        )


    # ============================================================
    # 4. TRATAMENTO DE DUPLICIDADES NO EKKO
    # ============================================================

    # Deve existir apenas um cabeçalho por Purchasing Document.
    duplicados_ekko = ekko_reduzido[
        ekko_reduzido.duplicated(
            subset=["Purchasing Document"],
            keep=False
        )
    ].copy()

    # Se houver duplicidade, mantém o registro mais recente.
    if "Created On" in ekko_reduzido.columns:
        ekko_reduzido["Created On"] = pd.to_datetime(
            ekko_reduzido["Created On"],
            errors="coerce"
        )

        ekko_reduzido = (
            ekko_reduzido
            .sort_values("Created On")
            .drop_duplicates(
                subset=["Purchasing Document"],
                keep="last"
            )
        )
    else:
        ekko_reduzido = ekko_reduzido.drop_duplicates(
            subset=["Purchasing Document"],
            keep="last"
        )


    # ============================================================
    # 5. JOIN INTELIGENTE
    # ============================================================

    pedidos = ekpo_reduzido.merge(
        ekko_reduzido,
        on="Purchasing Document",
        how="left",
        validate="many_to_one",
        suffixes=("_item", "_cabecalho"),
        indicator=True
    )

    # Situação do vínculo entre item e cabeçalho
    pedidos["Status do join"] = pedidos["_merge"].map({
        "both": "Item e cabeçalho encontrados",
        "left_only": "Item sem cabeçalho no EKKO",
        "right_only": "Cabeçalho sem item no EKPO"
    })

    pedidos.drop(columns="_merge", inplace=True)


    # ============================================================
    # 6. CONVERSÃO DE CAMPOS NUMÉRICOS E DATAS
    # ============================================================

    colunas_numericas = [
        "Order Quantity",
        "Net Order Price",
        "Net Order Value",
        "Gross order value",
        "Price Unit",
        "Planned Deliv. Time",
        "GR processing time",
        "Exchange Rate"
    ]

    for coluna in colunas_numericas:
        if coluna in pedidos.columns:
            pedidos[coluna] = pd.to_numeric(
                pedidos[coluna]
                    .astype("string")
                    .str.replace(" ", "", regex=False)
                    .str.replace(",", ".", regex=False),
                errors="coerce"
            )

    colunas_datas = [
        "Created On",
        "Document Date",
        "Last Changed on"
    ]

    for coluna in colunas_datas:
        if coluna in pedidos.columns:
            pedidos[coluna] = pd.to_datetime(
                pedidos[coluna],
                errors="coerce"
            )


    # ============================================================
    # 7. INDICADORES ÚTEIS
    # ============================================================

    pedidos["Pedido excluído"] = (
        pedidos.get("Deletion Indicator_cabecalho", "")
        .fillna("")
        .ne("")
    )

    pedidos["Item excluído"] = (
        pedidos.get("Deletion Indicator_item", "")
        .fillna("")
        .ne("")
    )

    if "Delivery Completed" in pedidos.columns:
        pedidos["Entrega concluída"] = (
            pedidos["Delivery Completed"]
            .fillna("")
            .eq("X")
        )

    # Chave única para análises ou relacionamentos no Power BI
    pedidos["Chave pedido-item"] = (
        pedidos["Purchasing Document"].fillna("")
        + "-"
        + pedidos["Item"].fillna(""))
    pedidos['Purchasing Document'] = pedidos['Purchasing Document'].astype(int).astype(str)
    pedidos['Item'] = pedidos['Item'].astype(int).astype(str)

    return pedidos



def importar_nfe_com_pedido():

    # Pasta XMLs no mesmo diretório do app Streamlit
    pasta_xml = Path(__file__).parent / "XMLs"
    pasta_raiz = pasta_xml
    if not pasta_raiz.is_dir():
        st.error(f"Pasta nao encontrada: {pasta_raiz}")
        return None, []

    opcoes = {}
    try:
        subpastas = sorted(
            (p for p in pasta_raiz.rglob("*") if p.is_dir()),
            key=lambda p: str(p).casefold(),
        )
    except OSError as exc:
        st.error(f"Erro ao listar subpastas: {exc}")
        return None, []

    for pasta in subpastas:
        opcoes[str(pasta.relative_to(pasta_raiz))] = pasta

    escolha = st.selectbox(
        "Selecione a pasta dos XMLs",
        options=list(opcoes),
        key="pasta_xml_nfe",
    )
    pasta_xml = opcoes[escolha]
    try:
        arquivos = sorted(
            (p for p in pasta_xml.iterdir()
                if p.is_file() and p.suffix.lower() == ".xml"),
            key=lambda p: p.name.casefold(),
        )
    except OSError as exc:
        st.error(f"Erro ao ler XMLs da pasta: {exc}")
        return pasta_xml, []

    st.caption(f"Pasta selecionada: {pasta_xml} | XMLs encontrados: {len(arquivos)}")
    if not arquivos:
        st.warning("Nenhum XML encontrado na pasta selecionada.")

    if not pasta_xml.exists():
        st.error(f"Pasta não encontrada: {pasta_xml}")
        return
    # pasta_xml = Path(r"J:\PCP\Dept\XMLs")

    # if not pasta_xml.exists():
    #     st.error(f"Pasta não encontrada: {pasta_xml}")
    #     return

    arquivos = list(pasta_xml.glob("*.xml"))

    if not arquivos:
        st.warning("Nenhum arquivo XML encontrado na pasta XMLs.")
        return

    ns = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

    notas = []
    itens = []
    erros = []

    def texto(elemento, caminho):
        if elemento is None:
            return None

        resultado = elemento.findtext(caminho, namespaces=ns)

        if resultado is None:
            return None

        return resultado.strip()

    def numero(valor):
        try:
            return float(valor) if valor else 0.0
        except (ValueError, TypeError):
            return 0.0

    # --------------------------------------------------
    # LEITURA DOS XMLs
    # --------------------------------------------------

    for arquivo in arquivos:

        try:
            tree = ET.parse(arquivo)
            root = tree.getroot()

            # Localiza a estrutura principal da NF-e
            inf_nfe = root.find(".//nfe:infNFe", ns)

            if inf_nfe is None:
                erros.append({
                    "arquivo": arquivo.name,
                    "erro": "Estrutura infNFe não encontrada"
                })
                continue

            ide = inf_nfe.find("nfe:ide", ns)
            emit = inf_nfe.find("nfe:emit", ns)
            total = inf_nfe.find(
                "nfe:total/nfe:ICMSTot", ns
            )

            #rodape
            inf_adic = inf_nfe.find("nfe:infAdic", ns)

            informacoes_complementares = texto(
                inf_adic, "nfe:infCpl"
            )

            informacoes_fisco = texto(
                inf_adic, "nfe:infAdFisco"
            )

            # Chave de acesso
            id_nfe = inf_nfe.attrib.get("Id", "")
            chave = id_nfe.replace("NFe", "")

            numero_nf = texto(ide, "nfe:nNF")
            serie = texto(ide, "nfe:serie")
            emissao = (
                texto(ide, "nfe:dhEmi")
                or texto(ide, "nfe:dEmi")
            )

            fornecedor = texto(emit, "nfe:xNome")
            cnpj = (
                texto(emit, "nfe:CNPJ")
                or texto(emit, "nfe:CPF")
            )

            valor_total = numero(
                texto(total, "nfe:vNF")
            )

            # --------------------------------------------------
            # ITENS DA NOTA
            # --------------------------------------------------

            itens_nota = []

            for det in inf_nfe.findall("nfe:det", ns):

                prod = det.find("nfe:prod", ns)

                if prod is None:
                    continue

                pedido = texto(prod, "nfe:xPed")
                try:
                    pedido = str(re.sub(r"\D", "", pedido))
                except:
                    pass
                item_pedido = texto(prod, "nfe:nItemPed")

                item = {
                    "chave": chave,
                    "numero_nf": numero_nf,
                    "fornecedor": fornecedor,
                    "cnpj_fornecedor": cnpj,
                    "pedido_compra": pedido,
                    "item_pedido": item_pedido,
                    "codigo_fornecedor": texto(prod, "nfe:cProd"),
                    "descricao": texto(prod, "nfe:xProd"),
                    "NCM": texto(prod, "nfe:NCM"),
                    "CFOP": texto(prod, "nfe:CFOP"),
                    "unidade": texto(prod, "nfe:uCom"),
                    "quantidade": numero(texto(prod, "nfe:qCom")),
                    "valor_unitario": numero(texto(prod, "nfe:vUnCom")),
                    "valor_total_item": numero(texto(prod, "nfe:vProd")),
                    "arquivo": arquivo.name
                }

                itens_nota.append(item)

            # Só considera NF-e que tenha pelo menos
            # um item com referência a pedido de compra.
            itens_com_pedido = [
                item for item in itens_nota
                if item["pedido_compra"]
            ]

            # if not itens_com_pedido:
            #     continue

            notas.append({
                "chave": chave,
                "numero_nf": numero_nf,
                "serie": serie,
                "emissao": emissao,
                "fornecedor": fornecedor,
                "cnpj_fornecedor": cnpj,
                "valor_total": valor_total,
                "qtd_itens": len(itens_nota),
                "qtd_itens_com_pedido": len(itens_com_pedido),
                "informacoes_complementares": informacoes_complementares,
                "informacoes_fisco": informacoes_fisco,
                "arquivo": arquivo.name
            })

            # Mantém todos os itens da nota.
            # Assim conseguimos identificar itens sem pedido.
            itens.extend(itens_nota)

        except Exception as e:
            erros.append({
                "arquivo": arquivo.name,
                "erro": str(e)
            })

    # --------------------------------------------------
    # DATAFRAMES
    # --------------------------------------------------

    df_notas = pd.DataFrame(notas)
    df_itens = pd.DataFrame(itens)

    # --------------------------------------------------
    # INTERFACE
    # --------------------------------------------------

    st.subheader("Importação de NF-e com pedido de compra")

    st.caption(
        f"Pasta analisada: {pasta_xml}"
    )

    col1, col2, col3 = st.columns(3)

    col1.metric("XMLs encontrados", len(arquivos))
    col2.metric("NF-e com pedido", len(df_notas))
    col3.metric("Erros de leitura", len(erros))

    if df_notas.empty:
        st.info(
            "Nenhuma NF-e com referência a pedido de compra foi encontrada."
        )

        if erros:
            with st.expander("Ver erros de leitura"):
                st.dataframe(pd.DataFrame(erros), use_container_width=True)

        return

    # --------------------------------------------------
    # TABELA DE NOTAS
    # --------------------------------------------------

    st.markdown("### Notas encontradas")

    st.dataframe(
        df_notas[
            [
                "numero_nf",
                "serie",
                "emissao",
                "fornecedor",
                "cnpj_fornecedor",
                "valor_total",
                "qtd_itens",
                "qtd_itens_com_pedido"
            ]
        ],
        use_container_width=True,
        hide_index=True
    )

    # --------------------------------------------------
    # SELEÇÃO DA NOTA
    # --------------------------------------------------

    opcoes = {
        (
            f"NF {row['numero_nf']} | "
            f"{row['fornecedor']} | "
            f"R$ {row['valor_total']:,.2f}"
        ): row["chave"]
        for _, row in df_notas.iterrows()
    }

    nota_selecionada = st.selectbox(
        "Selecione uma nota para visualizar os itens",
        options=['Todos'] + list(opcoes.keys())
    )

    if nota_selecionada == 'Todos':
        df_itens_nota = df_itens
        nota_dados = df_notas
    else:
        chave_selecionada = opcoes[nota_selecionada]
        df_itens_nota = df_itens[
            df_itens["chave"] == chave_selecionada
        ].copy()
        nota_dados = df_notas[
            df_notas["chave"] == chave_selecionada
        ].iloc[0]
    

    

    df_itens_nota['item_pedido'] = df_itens_nota['item_pedido'].fillna(0).astype(int).astype(str)

    st.markdown("### Itens da nota selecionada")

    # Identifica itens sem pedido de compra
    # df_itens_nota["situacao_pedido"] = (
    #     df_itens_nota["pedido_compra"]
    #     .apply(
    #         lambda x: "Com pedido" if x else "Sem pedido"
    #     )
    # )

    
    df_itens_nota = pd.merge(
        df_itens_nota,
        pedidos,
        left_on=['pedido_compra', 'item_pedido'],
        right_on=['Purchasing Document', 'Item'],
        how='left')

    # Total da nota fiscal
    df_itens_nota['total_nota'] = (
        df_itens_nota.groupby('numero_nf')['valor_total_item']
        .transform('sum'))

    # Total do pedido de compra
    totais_pedidos = (
        pedidos.groupby('Purchasing Document')['Gross order value']
        .sum())

    df_itens_nota['total_pedido'] = (
        df_itens_nota['pedido_compra'].map(totais_pedidos))

    # Match somente pelo pedido, independentemente do item
    pedidos_existentes = pedidos['Purchasing Document'].dropna().unique()

    df_itens_nota['match_pedido'] = (
        df_itens_nota['pedido_compra'].notna()
        & df_itens_nota['pedido_compra'].isin(pedidos_existentes)
    )
    # df_itens_nota['pedido_compra'] = df_itens_nota['pedido_compra'].fillna(0).astype(float)
    # st.dataframe(df_itens_nota)
    st.dataframe(
        df_itens_nota[
            [
                "numero_nf",
                "codigo_fornecedor",
                "descricao",
                "pedido_compra",
                "item_pedido",
                "quantidade",
                "unidade",
                "valor_unitario",
                "valor_total_item",
                "Gross order value",
                'Material',
                'Supplier',
                'match_pedido',
                'total_nota',
                'total_pedido'
            ]
        ],
        use_container_width=True,
        hide_index=True)


    st.markdown("### Informações adicionais da NF-e")

    if nota_selecionada == 'Todos':
        pass
    else:
        st.text_area(
            "Informações complementares",
            value=nota_dados["informacoes_complementares"] or "",
            height=150,
            disabled=True)

        if nota_dados["informacoes_fisco"]:
            st.text_area(
                "Informações adicionais do Fisco",
                value=nota_dados["informacoes_fisco"],
                height=100,
                disabled=True)

    # --------------------------------------------------
    # DOWNLOAD EXCEL
    # --------------------------------------------------

    # from io import BytesIO

    # buffer = BytesIO()

    # with pd.ExcelWriter(buffer, engine="openpyxl") as writer:

    #     df_notas.to_excel(
    #         writer,
    #         sheet_name="Notas",
    #         index=False
    #     )

    #     df_itens.to_excel(
    #         writer,
    #         sheet_name="Itens",
    #         index=False
    #     )

    # st.download_button(
    #     label="Baixar relatório Excel",
    #     data=buffer.getvalue(),
    #     file_name="relatorio_nfe.xlsx",
    #     mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    # )

    # --------------------------------------------------
    # ERROS
    # --------------------------------------------------

    if erros:
        with st.expander("Arquivos com erro de leitura"):

            st.dataframe(
                pd.DataFrame(erros),
                use_container_width=True,
                hide_index=True
            )

    return df_itens_nota[
                [
                    "codigo_fornecedor",
                    "descricao",
                    "pedido_compra",
                    "item_pedido",
                    "quantidade",
                    "unidade",
                    "valor_unitario",
                    "valor_total_item"
                ]
            ]


# ----------------------------- BANCO DE DADOS -----------------------------

def sql_query(query, environment="prod"):

    servidores = {
        "test": (
            st.secrets["SQL_SERVER_TEST"],
            st.secrets["SQL_PASSWORD_TEST"]
        ),
        "prod": (
            st.secrets["SQL_SERVER_PROD"],
            st.secrets["SQL_PASSWORD_PROD"]
        )
    }

    server, password = servidores[environment]

    conn_str = (
        "DRIVER={SQL Server};"
        f"SERVER={server};"
        "DATABASE=thingworx_data;"
        f"UID={st.secrets['SQL_UID']};"
        f"PWD={password};"
    )

    with pyodbc.connect(conn_str, timeout=30) as conn:

        return pd.read_sql_query(
            query,
            conn
        )

    
def coluna_para_query(coluna):
    valores = coluna.dropna().unique().tolist()
    return str(tuple(valores)).replace(",)", ")")

def get_conn():
    return psycopg.connect(
        st.secrets["DATABASE_URL"],
        row_factory=dict_row,
        connect_timeout=10
    )

#a
def init_db():
    comandos = [
        """
        CREATE TABLE IF NOT EXISTS requests (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            requester TEXT NOT NULL,
            department TEXT DEFAULT '',
            active INTEGER NOT NULL,
            inactive_at TEXT DEFAULT '',
            inactive_motive TEXT DEFAULT '',
            req_type INTEGER NOT NULL,
            cc_or_work TEXT DEFAULT '',
            precolet INTEGER NOT NULL,
            notes TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Pendente',
            created_at TEXT NOT NULL,
            start_sep_at TEXT,
            finish_sep_at TEXT,
            sap_at TEXT
        )
        """,

        """
        CREATE TABLE IF NOT EXISTS request_lines (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            request_id INTEGER NOT NULL,
            item_sku TEXT NOT NULL,
            quantity_requested DOUBLE PRECISION NOT NULL,
            quantity_issued DOUBLE PRECISION NOT NULL DEFAULT 0,
            FOREIGN KEY(request_id) REFERENCES requests(id)
        )
        """,

        """
        CREATE TABLE IF NOT EXISTS ajuste_inventario (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            item_sku TEXT NOT NULL,
            created_at TEXT NOT NULL,
            quantity_count DOUBLE PRECISION NOT NULL,
            quantity_sap DOUBLE PRECISION NOT NULL,
            done INTEGER NOT NULL DEFAULT 0,
            done_at TEXT
        )
        """,

        """
        CREATE TABLE IF NOT EXISTS sugestoes (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            usuario TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            sugestao TEXT
        )
        """,

        """
        CREATE TABLE IF NOT EXISTS multiplos (
            item_sku TEXT PRIMARY KEY,
            multiplo DOUBLE PRECISION NOT NULL CHECK (multiplo > 0),
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """,

        "CREATE INDEX IF NOT EXISTS idx_requests_active ON requests(active)",
        "CREATE INDEX IF NOT EXISTS idx_requests_status ON requests(status)",
        "CREATE INDEX IF NOT EXISTS idx_requests_sap ON requests(sap_at)",
        "CREATE INDEX IF NOT EXISTS idx_request_lines_request ON request_lines(request_id)",
        "CREATE INDEX IF NOT EXISTS idx_request_lines_sku ON request_lines(item_sku)"]

    with get_conn() as conn:
        for comando in comandos:
            conn.execute(comando)



def now():
    return datetime.now().isoformat(timespec="seconds")


def query_df(sql, params=()):
    # Aceita temporariamente consultas antigas com ? e converte para %s.
    sql = sql.replace("?", "%s")

    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
            columns = [desc.name for desc in cur.description]

    return pd.DataFrame(rows, columns=columns)



@st.dialog("Ajuste de requisição", width="large")
def popup_ajuste(request_id):
    # Busca os dados atuais no PostgreSQL
    df = query_df(
        "SELECT * FROM requests WHERE id = %s AND active = 1",
        (request_id,)
    )
    dflines = query_df(
        """SELECT item_sku AS Material,
                  quantity_requested AS solicitado,
                  quantity_issued AS separado
           FROM request_lines
           WHERE request_id = %s""",
        (request_id,)
    )
    descriptions = (dfmerge2[dfmerge2['Material'].isin(dflines['Material'])][['Material', 'Material Description', 'Unrestricted_x']])
    dflines = pd.merge(
        dflines,
        descriptions,
        on='Material',
        how='left')
    dflines = dflines[['Material', 'Material Description', 'Unrestricted_x', 'solicitado', 'separado']]
    dflines = dflines.rename(columns={'Unrestricted_x':'Disponível'})


    if df.empty:
        st.error("Requisição não encontrada.")
        return


    df['created_at'] = pd.to_datetime(df['created_at']).dt.strftime("%d/%m/%Y %H:%M")
    request = df.iloc[0]

    st.write(f"**Request ID:** {request_id}")
    st.write(f"**Solicitante:** {request['requester']}")
    st.write(f"**Departamento:** {request['department']}")
    st.write(f"**Criada em:** {request['created_at']}")
    st.write('**Linhas solicitadas:**')
    st.dataframe(dflines)
    st.divider()

    # Campos editáveis
    # status = st.selectbox(
    #     "Status",
    #     ["Pendente", "Em separação", "Separada"],
    #     index=["Pendente", "Em separação", "Separada"].index(request["status"])
    # )

    if request['req_type'] == 0:
        cc_work_order = st.text_input('Centro de custo:', value=request['cc_or_work'], max_chars=4)
    if request['req_type'] == 1:
        cc_work_order = st.text_input('Ordem de manutenção:', value=request['cc_or_work'], max_chars=9)
    if request['req_type'] == 2:
        cc_work_order = st.text_input('Número DSP ID / Ordem manut:', value=request['cc_or_work'], max_chars=9)

    notes = st.text_area(
        "Observações",
        value=request["notes"] if pd.notna(request["notes"]) else ""
    )

    # Botões
    col1, col2 = st.columns(2)

    with col1:
        if st.button("Salvar alterações", type="primary", use_container_width=True):

            # if status == 'Pendente':
            with get_conn() as conn:
                conn.execute("""
                    UPDATE requests
                    SET notes = %s, cc_or_work = %s
                    WHERE id = %s
                """, (notes, cc_work_order, request_id))
            # elif status == 'Em separação':
            #     conn.execute("""
            #         UPDATE requests
            #         SET status = %s, notes = %s, cc_or_work = %s, finish_sep_at = Null
            #         WHERE id = %s
            #     """, (status, notes, cc_work_order, request_id))
            #     conn.commit()

            st.success("Requisição atualizada!")
            time.sleep(2)
            st.rerun()

    with col2:
        if st.button("Cancelar requisição", use_container_width=True):
            st.session_state.confirmar_cancelamento = True

        if st.session_state.confirmar_cancelamento == True:
            inactive_motive = st.text_area('Digite o motivo do cancelamento:')
            if st.button('Confirmar cancelamento', use_container_width=True):
                if inactive_motive == '':
                    st.error('É necessario preencher algum motivo.')
                elif request['sap_at'] == None:
                    # conn.execute("""delete from request_lines 
                    #             where request_id = %s""", (request_id,))
                    # conn.commit()
                    with get_conn() as conn:
                        conn.execute("""
                            UPDATE requests
                            SET active = 0, inactive_at = %s, inactive_motive = %s
                            WHERE id = %s
                        """, (now(), inactive_motive, request_id))
                    st.success("Requisição atualizada!")
                    time.sleep(2)
                    st.rerun()
                else:
                    st.error('Não é possivel cancelar solicitações que já foram baixadas no SAP')
                    time.sleep(2)


@st.dialog("Registrar divergência de inventário", width="large")
def ajuste_inventario(material):

    # Buscar informações do material
    dados = dfestoque[
        dfestoque['Material'].astype(str) == str(material)
    ]

    if dados.empty:
        st.error("Material não encontrado na base de estoque.")
        return

    qtd_separada = query_df("""select reql.item_sku, sum(reql.quantity_issued) as qtd_reservada
        from requests req
        left join request_lines reql on req.id = reql.request_id
        where 1=1 and req.active = 1
        and finish_sep_at is not null
        and sap_at is null
        and item_sku = %s
        group by reql.item_sku""", params=(material,))

    
    try:
        qtdsep = qtd_separada.iloc[0, 1]
    except:
        qtdsep = 0

    item = dados.iloc[0]

    descricao = item['Material Description']
    quantidade_sap = float(item['Unrestricted_x'])

    # Identificação do material
    st.write(f"**Material:** {material}")
    st.write(f"**Descrição:** {descricao}")

    st.divider()

    cols = st.columns(5)

    # Saldo atual
    cols[0].metric(
        "Saldo atual no SAP",
        f"{quantidade_sap:g}"
    )

    cols[1].metric(
        "Saldo ja separado sem baixar SAP",
        f"{qtdsep:g}"
    )

    # Quantidade física encontrada
    quantidade_count = st.number_input(
        "Quantidade encontrada no inventário:",
        value=quantidade_sap-qtdsep,
        step=1.0
    )

    # Mostrar divergência em tempo real
    divergencia = quantidade_count - quantidade_sap + qtdsep

    if divergencia == 0:
        st.success("Nenhuma divergência identificada.")
    elif divergencia < 0:
        st.error(f"Divergência: {divergencia:g} unidades")
    else:
        st.warning(f"Divergência: +{divergencia:g} unidades")

    st.divider()

    if st.button(
        "Registrar divergência",
        type="primary",
        use_container_width=True,
        disabled=(divergencia == 0)
    ):

        with get_conn() as conn:

            conn.execute("""
                INSERT INTO ajuste_inventario (
                    item_sku,
                    created_at,
                    quantity_count,
                    quantity_sap
                )
                VALUES (%s, %s, %s, %s)
            """, (
                str(material),
                now(),
                quantidade_count,
                quantidade_sap-qtdsep
            ))

        st.success("Divergência registrada com sucesso!")
        time.sleep(1)
        st.rerun()



@st.dialog("Separação de materiais", width="large")
def popup_separacao(request_id):

    req = query_df("""
        SELECT *
        FROM requests
        WHERE id = %s AND active = 1
    """, (request_id,))

    items = query_df("""
        SELECT
            item_sku AS Material,
            request_id AS request_id,
            quantity_requested AS Quantidade_solicitada,
            quantity_issued AS quantity_issued
        FROM request_lines
        WHERE request_id = %s
    """, (request_id,))

    if req.empty:
        st.error("Requisição não encontrada.")
        return

    r = req.iloc[0]

    st.write(f"**Solicitante:** {r['requester']}")
    st.write(f"**Departamento:** {r['department']}")
    st.write(f"**Centro de custo / Ordem:** {r['cc_or_work']}")
    st.write(f"**Observações:** {r['notes']}")

    st.divider()

    st.markdown("### Materiais solicitados")

    for i, item in items.iterrows():

        c1, c2, c3, c4, c5, c6, c7 = st.columns([1, 2, 1, 1, 1, 1, 1])

        c1.write(item["Material"])

        desc = dfmerge.loc[
            (dfmerge["Material"].astype(str).str.strip()
            == str(item["Material"]).strip()),
            "Material Description"
        ]
        c2.write(desc.iloc[0] if not desc.empty else "Descrição não encontrada")
        
        local = dfmerge.loc[
            (dfmerge["Material"].astype(str).str.strip()
            == str(item["Material"]).strip()) & (dfmerge["Storage Bin"].notna()),
            "Storage Bin"
        ]
        c3.write(local.iloc[0] if not local.empty else "Local não encontrado")

        qtddisp = dfmerge2.loc[
            dfmerge2["Material"].astype(str).str.strip()
            == str(item["Material"]).strip(),
            "Unrestricted_x"].sum()
        
        c4.metric(
                    "Disponivel total",
                    qtddisp)
        
        qtdrese = dfreserva.loc[
            dfreserva["item_sku"].astype(str).str.strip()
            == str(item["Material"]).strip(),
            "qtd_reservada"].sum()
        
        c5.metric(
                    "Reservado",
                    qtdrese
                )
        
        c6.metric(
            "Solicitado",
            item["Quantidade_solicitada"]
        )

        c7.number_input(
            "Separado",
            min_value=0.0,
            max_value=float(item["Quantidade_solicitada"])+100,
            value=item['quantity_issued'],
            step=1.0,
            key=f"separado_{request_id}_{i}"
        )

    if st.button("Salvar separação", type="primary"):

        # Aqui posteriormente podemos gravar as quantidades
        # separadas no banco de dados.

        with get_conn() as conn:
            # Atualizar cada item da requisição
            for i, item in items.iterrows():
                key = f"separado_{request_id}_{i}"
                quantidade = st.session_state[key]
                conn.execute("""
                update request_lines
                set quantity_issued = %s
                where request_id = %s
                and item_sku = %s
                """, (quantidade, item['request_id'], item["Material"], ))

        #atualizar header
        with get_conn() as conn:
            conn.execute("""
                UPDATE requests
                SET status = 'Separada', finish_sep_at = %s
                WHERE id = %s and status = 'Em separação'
            """, (now(), request_id,))

        st.success("Separação finalizada!")
        time.sleep(2)
        st.rerun()



@st.cache_data
def load_df_excel(path2, text):
    script_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), f'{path2}')
    # st.write(script_dir)
    file_path = glob.glob(os.path.join(script_dir, f'{text}*'))[0]
    # st.write(file_path)
    df = pd.read_excel(file_path, engine='openpyxl')#, sheet_name='Sheet1'a
    return df


def multiplo_valido(qtd, multiplo):
    if multiplo <= 0:
        return False

    return abs(qtd / multiplo - round(qtd / multiplo)) < 1e-9


def remover_acentos(texto):
    texto = str(texto)
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )



# ----------------------------- INTERFACE -----------------------------
@st.cache_data
def agreg_batches(dfmerge):
    return (dfmerge.groupby('Material')['Batch']
                    .agg(lambda x: ' / '.join(x.dropna().astype(str).unique()))
                    .reset_index()
                )



init_db()
# dfMARD = load_df_excel('scripts', 'mard_b')
# dfMB52 = load_df_excel('scripts', 'mb52_b')
# dfusers = load_df_excel('','SIG_Users')
# ekko = load_df_excel('scripts', 'ekko_b')
# ekpo = load_df_excel('scripts', 'ekpo_b')
# eban = load_df_excel('scripts', 'eban_b')
dfMARD = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/mard_base.xlsx"
dfMB52 = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/mb52_base.xlsx"
dfusers = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/SIG_Users.xlsx"
ekko = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/ekko_base.xlsx"
ekpo = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/ekpo_base.xlsx"
eban = "https://raw.githubusercontent.com/iCreamble/AlmoxAPP/main/Dados/eban_base.xlsx"


pedidos = juntar_ekpo_ekko(ekko, ekpo)

dfusers = dfusers[(dfusers['Active']==True) & (dfusers['Location']=='Curitiba')].sort_values(by='Username')
# st.dataframe(dfusers)

dfmerge = pd.merge(
    dfMB52,
    dfMARD,
    left_on=['Material', 'Plant', 'Storage Location'],
    right_on=['Material', 'Plant', 'Storage Location'],
    how='left'
)
dfmerge = dfmerge[['Material', 'Material Description', 'Plant', 'Storage Location', 'Special stock number', 'Storage Bin', 'Batch', 'Base Unit of Measure', 'Currency', 'Value Unrestricted', 'Unrestricted_x', ]]
dfmerge['Material'] = dfmerge['Material'].dropna().astype(float).astype("Int64").astype(str)
dfmerge['Material Description'] = dfmerge['Material Description'].str.upper()

dfreserva = query_df("""select item_sku, sum(qtd_reservada) as qtd_reservada from (select reql.item_sku, sum(reql.quantity_issued) as qtd_reservada
                from requests req
                left join request_lines reql on req.id = reql.request_id
                where 1=1 and req.active = 1
                and finish_sep_at is not null
                and sap_at is null
                group by reql.item_sku
                union all
                select reql.item_sku, sum(reql.quantity_requested) as qtd_reservada
                from requests req
                left join request_lines reql on req.id = reql.request_id
                where 1=1 and req.active = 1
                and finish_sep_at is null
                and sap_at is null
                group by reql.item_sku) AS reservas group by item_sku""")
dfmerge = pd.merge(
    dfmerge,
    dfreserva,
    left_on=['Material'],
    right_on=['item_sku'],
    how='left'
)
dfmerge = dfmerge.drop(columns=['item_sku'])

dfmerge2 = dfmerge.copy()
dfmerge2 = dfmerge2[dfmerge2['Unrestricted_x']>0]
dfmerge2 = dfmerge2[dfmerge2['Storage Location']!='']
dfmerge2 = dfmerge2[dfmerge2['Batch']!='DEFEKT']
# st.dataframe(dfmerge2)
# dfmerge2 = (
#     dfmerge2.groupby(["Material", "Material Description"], as_index=False)
#     [["Unrestricted_x", 'qtd_reservada']].sum())
dfmerge2 = (
    dfmerge2
    .groupby(
        ["Material", "Material Description", 'Base Unit of Measure'],
        as_index=False)
    .agg({
        "Unrestricted_x": "sum",
        "qtd_reservada": "first"}))

dfmerge2["qtd_reservada"] = (
    dfmerge2["qtd_reservada"].fillna(0))

dfestoque = dfmerge[
    (dfmerge['Storage Location'].fillna('') != '') &
    (dfmerge['Batch'].fillna('') != 'DEFEKT')].copy()

dfestoque = (
    dfestoque.groupby(
        ['Material', 'Material Description'],
        as_index=False
    )['Unrestricted_x'].sum())


dfmerge_batches = agreg_batches(dfmerge)


with st.sidebar:
    st.title("📦 Almoxarifado")
    page = st.radio(
        "Menu",
        [
            # "Dashboard",
            "Consulta materiais",
            "Nova requisição",
            "Requisições",
            "Ajuste de inventário",
            "Gestão de multiplos",
            "Importar NF-e",
            "Consulta pedidos",
            "Consulta requisições de compra",
            "📊 Dashboard",
            "📖 Ajuda / Como utilizar"
            # "Entrada de materiais",
            # "Ajuste de estoque",
            # "Movimentações",
            # "Inventário / Exportação",
        ],
    )

    st.divider()
    
    senhaalmox = st.text_input('Senha p/ almox', type='password', autocomplete='off')
    if senhaalmox == st.secrets["SENHA_ALMOX"]:
        almoxpass = 1
        st.write('Acesso almoxarife')
    else:
        almoxpass = 0
        st.write('Acesso requisitante')

    st.divider()

    #sugestoes
    # sugestusr = st.selectbox("Nome do usuário (opcional):", ['-- Escolha --'] + dfusers['Username'].to_list(), index=0)
    sugestao = st.text_area('Dicas/Sugestões ao APP:', key='sugestao', value='')
    # st.dataframe(query_df('select * from sugestoes'))

    def limpar_st():
        if st.session_state['sugestao'] != '':
            with get_conn() as conn:
                conn.execute("""
                    INSERT into sugestoes (created_at, sugestao) values (%s, %s)""", 
                    (now(), st.session_state['sugestao']))
            st.sidebar.success('Sugestão enviada com sucesso')
            time.sleep(2)
        else:
            st.sidebar.warning('Campo de sugestões vazio')
            time.sleep(2)
        st.session_state['sugestao'] = ''

    c1, c2 = st.columns(2)

    if c1.button('Enviar sugestão', type='primary', on_click=limpar_st):
        st.rerun()

    if almoxpass == 1:
        if c2.button('Baixar sugestões', type='primary'):
            df_export = query_df('select * from sugestoes')
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_export.to_excel(writer, index=False, sheet_name='Relatório')
                ws = writer.sheets['Relatório']
                # Cabeçalho azul e branco
                # for cell in ws[1]:
                #     cell.font = Font(bold=True, color='FFFFFF')
                #     cell.fill = PatternFill('solid', fgColor='1F4E78')
                # Congelar cabeçalho
                ws.freeze_panes = 'A2'
                # Ativar filtros
                ws.auto_filter.ref = ws.dimensions
                # Largura padrão
                ws.column_dimensions['A'].width = 30

            output.seek(0)
            st.download_button(
                label="📥 Baixar sugestoes em excel",
                data=output,
                file_name="sugestoes.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)
       

    st.divider()

    if st.button('Atualizar base de dados'):
        st.cache_data.clear()

    # st.divider()
    # user_df = query_df(
    #     "SELECT username, display_name, role FROM users WHERE active=1 ORDER BY display_name"
    # )
    # user_map = {f"{r.display_name} ({r.role})": r.username for r in user_df.itertuples()}
    # current_user_label = st.selectbox("Operador", list(user_map) or ["admin"])
    # current_user = user_map.get(current_user_label, "admin")
    st.caption("Banco de dados: Supabase PostgreSQL")


# ----------------------------- DASHBOARD -----------------------------

if 1==0:
    pass



# ----------------------------- CADASTRO DE MATERIAIS -----------------------------




elif page == "Consulta materiais":
    st.title('Consulta de materiais, saldos e posições')
    ncols = 3
    cols = st.columns([1,2])
    skufilter = cols[0].text_input('Busca por código:')
    skufiltermult = cols[1].text_area('Busca varios códigos (copia/cola do excel):')
    cols = st.columns(ncols)
    for a in range(0, ncols):
        descfilter = cols[a].text_input(f'Busca por texto {a}:', '',key=f'descfilter{a}')
    cols = st.columns(ncols)
    posfilter = cols[0].text_input('Busca por posição:')

    # Cria versão sem acentos da descrição
    descricao_normalizada = dfmerge['Material Description'].fillna('').apply(remover_acentos)

    # Aplica os filtros
    #desc filters
    # filters = [
    #     st.session_state[f'descfilter{i}']
    #     for i in range(ncols)
    #     if st.session_state[f'descfilter{i}'].strip()
    #     ]
    # for f in filters:
    #     dfmerge = dfmerge[
    #         dfmerge['Material Description'].str.contains(
    #             f, case=False, na=False, regex=False)]
    # Aplica os filtros
    filters = [
        st.session_state[f'descfilter{i}']
        for i in range(ncols)
        if st.session_state[f'descfilter{i}'].strip()
    ]

    for f in filters:
        dfmerge = dfmerge[
            descricao_normalizada.loc[dfmerge.index].str.contains(
                remover_acentos(f),
                case=False,
                na=False,
                regex=False
            )
        ]


    #skufilters
    if skufilter.strip():
        dfmerge = dfmerge[
                    dfmerge['Material'].str.contains(
                        skufilter, case=False, na=False, regex=False)]
        
    if skufiltermult.strip():
        materiais = pd.read_csv(
            StringIO(skufiltermult),
            sep="\t",
            header=None,
            dtype=str
        )[0].tolist()

        dfmerge = dfmerge[
            dfmerge["Material"].astype(str).isin(materiais)
        ]
    #pos filters
    if posfilter.strip():
        dfmerge = dfmerge[
                dfmerge['Storage Bin'].str.contains(
                    posfilter, case=False, na=False, regex=False)]

    

    #saldo filters
    c1, c2, c3 = st.columns([1, 1, 3])
    apenassaldo = c1.toggle('Apenas itens com saldo', value=True)
    apenasdisp = c2.toggle('Apenas itens disponiveis', value=True)
    st.divider()
    if apenassaldo:
        dfmerge = dfmerge[dfmerge['Unrestricted_x']>0]
    if apenasdisp:
        dfmerge = dfmerge[dfmerge['Storage Location'].notna()]
        dfmerge = dfmerge[dfmerge['Batch']!='DEFEKT']

    st.markdown(
                f"**Requisições encontradas: {len(dfmerge)}**"
            )
    st.markdown(
                f"**Total estoque: {(dfmerge['Unrestricted_x'].sum())}**"
            )

    event = st.dataframe(dfmerge, width="stretch", height=350, selection_mode='single-row', on_select='rerun', hide_index=True)
    if event.selection.rows and almoxpass == 1:

        selected_index = event.selection.rows[0]

        material_selecionado = (
            dfmerge.iloc[selected_index]['Material']
        )

        if st.button('Anotar ajuste de inventário', type='primary'):
            ajuste_inventario(material_selecionado)




# ----------------------------- NOVA REQUISIÇÃO -----------------------------



elif page == "Nova requisição":
    st.title("Nova requisição de materiais do almoxarifado")
    descricao_normalizada = dfmerge2['Material Description'].fillna('').apply(remover_acentos)
    # opts = ['Código: ' + dfmerge2['Material'] + ' // Desc: ' + descricao_normalizada.loc[dfmerge2.index] + ' // Saldo disponível: ' + (dfmerge2['Unrestricted_x']-dfmerge2['qtd_reservada']).astype(str)][0].dropna().unique().tolist()
    mask = (dfmerge2['Unrestricted_x'] - dfmerge2['qtd_reservada']) > 0
    opts = ('Código: ' + dfmerge2.loc[mask, 'Material'].astype(str)
        + ' // Desc: ' + descricao_normalizada.loc[mask].astype(str)
        + ' // Unidade: ' + dfmerge2.loc[mask, 'Base Unit of Measure'].astype(str)
        + ' // Saldo disponível: '
        + (dfmerge2.loc[mask, 'Unrestricted_x'] - dfmerge2.loc[mask, 'qtd_reservada']).astype(str)).dropna().unique().tolist()
    
    if not opts:
        st.info("Cadastre materiais antes de criar requisições.")
    else:
        tipoopts = ['Centro de custo', 'Manut. preventiva', 'Manut. corretiva']
        tiporeq = st.selectbox('Tipo de requisição', ['-- Escolha --']+tipoopts)

        dfmultiplos = query_df("""
            SELECT item_sku, multiplo
            FROM multiplos""")
        dict_multiplos = dict(
            zip(dfmultiplos["item_sku"].astype(str),
                dfmultiplos["multiplo"].astype(float)))
        
        if tiporeq != '-- Escolha --':
            tiporeqidx = tipoopts.index(tiporeq)
            # with st.form("request_form", clear_on_submit=True):
            with st.container():
                c1, c2 = st.columns(2)
                requester = c1.selectbox("Solicitante", ['-- Escolha --'] + dfusers['Username'].to_list())
                department = c2.selectbox("Setor / departamento", ['EXTRUSAO' ,'PRINT', 'FINISHING', 'LOGISTICA', 'ADM', 'TERCEIROS', 'OUTROS'], accept_new_options=True)
                c1, c2 = st.columns(2)
                if tiporeqidx==0:
                    work_cc_order = c1.text_input("Centro de custo", max_chars=4)
                elif tiporeqidx == 1:
                    work_cc_order = c1.text_input("Ordem de manutenção", max_chars=9)
                elif tiporeqidx == 2:
                    work_cc_order = c1.text_input("Número DSP ID / Ordem manut:", max_chars=9)
                precolet = st.toggle('Material pego pelo requisitante (almox não precisa separar, só dar baixa)')
                notes = st.text_area('Observações:')
                st.markdown("**Itens solicitados**")
                st.markdown("<p style='color:orange;'>Atenção! O campo de quantidades aparece apos a seleção do item</p>", unsafe_allow_html=True)
                lines = []
                problema = 0
                for i in range(1, 6):
                    a, b = st.columns([3, 1])
                    label = a.selectbox(
                        f"Material {i}", ["— Não adicionar —"] + (opts),
                        key=f"req_item_{i}")
                    
                    if label != "— Não adicionar —":
                        item_sku = label.split(' // ')[0].replace('Código: ', '')
                        multiplo = dict_multiplos.get(item_sku, 1.0)
                        saldo_disponivel = float(label.split('Saldo disponível: ')[1])
                        qty = b.number_input(f"Quantidade {i}", min_value=0.0, max_value=float(saldo_disponivel), step=float(multiplo), key=f"req_qty_{i}")
                        lines.append((label[8:16], qty))
                        if qty > saldo_disponivel or qty == 0:
                            problema = 1

                # submit_req = st.form_submit_button("Criar requisição", type="primary")
                # if submit_req:
                if st.button("Criar requisição", type="primary"):
                    if requester == '-- Escolha --':
                        st.error("Informe o solicitante.")
                    elif tiporeqidx == 0 and work_cc_order == '':
                        st.error('Informe o centro de custo')
                    elif tiporeqidx == 1 and work_cc_order == '':
                        st.error('Informe a ordem de manutenção')
                    elif not lines:
                        st.error("Adicione pelo menos um item com quantidade maior que zero.")
                    elif problema == 1:
                        st.error('Verifique as quantidades, não é possível solicitar mais do que tem disponível ou solicitar zero.')
                    else:
                        with get_conn() as conn:
                            if precolet:
                                statusreq = 'Separada'
                                finishsepat = now()
                            else:
                                statusreq = 'Pendente'
                                finishsepat = None
                            cur = conn.execute("""
                                INSERT INTO requests
                                (requester, department, req_type, cc_or_work, precolet, notes, status, created_at, active, finish_sep_at)
                                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, 1, %s)
                                RETURNING id
                            """, (requester, department, tiporeqidx, work_cc_order, int(precolet), notes, statusreq, now(), finishsepat))
                            request_id = cur.fetchone()["id"]
                            for item_sku, qty in lines:
                                multiplo = dict_multiplos.get(str(item_sku), 1.0)
                                if not multiplo_valido(qty, multiplo):
                                    st.error(f"Quantidade do item {item_sku} deve ser múltipla de {multiplo}.")
                                    st.stop()

                                if precolet:
                                    qtdsep = qty
                                else:
                                    qtdsep = 0
                                conn.execute("""
                                    INSERT INTO request_lines(request_id, item_sku, quantity_requested, quantity_issued)
                                    VALUES (%s, %s, %s, %s)
                                """, (request_id, item_sku, qty, qtdsep))
                        st.success(f"Requisição #{request_id} criada com status Pendente.")
                        time.sleep(1)
                        st.rerun()







# ----------------------------- REQUISIÇÕES -----------------------------







elif page == "Requisições":
    st.title("Requisições abertas")

    # Carregar requisições e seus respectivos itens

    dfreq = query_df("""
        SELECT
            r.id AS "Requisição",
            r.requester AS "Solicitante",
            r.department AS "Departamento",
            CASE
                WHEN r.req_type = 0 THEN 'Centro de custo'
                WHEN r.req_type = 1 THEN 'Manut. preventiva'
                ELSE 'Manut. corretiva'
            END AS "Tipo",
            r.cc_or_work AS "Centro_Ordem",
            r.created_at AS "Data_abertura",
            r.status AS "Status",
            r.active AS "Ativo",
            r.sap_at AS "Baixa_SAP"
        FROM requests r
        ORDER BY r.created_at DESC
    """)

    if dfreq.empty:
        st.info("Não existem requisições abertas.")
    else:
        # Converter data
        dfreq["Data_abertura"] = pd.to_datetime(
            dfreq["Data_abertura"], errors="coerce"
        )

        st.markdown("### Filtros")

        c1, c2 = st.columns(2)

        # Filtro por solicitante
        solicitantes = ["Todos"] + sorted(
            dfreq["Solicitante"].dropna().unique().tolist()
        )
        f_solicitante = c1.selectbox(
            "Solicitante",
            solicitantes
        )

        # Filtro por departamento
        departamentos = ["Todos"] + sorted(
            dfreq["Departamento"].dropna().unique().tolist()
        )
        f_departamento = c2.selectbox(
            "Departamento",
            departamentos
        )

        c1, c2 = st.columns(2)

        # Filtro por centro de custo / ordem
        # centros = ["Todos"] + sorted(
        #     dfreq["Centro_Ordem"].dropna().unique().tolist()
        # )
        # f_centro = c1.selectbox(
        #     "Centro de custo / Ordem",
        #     centros
        # )
        centros = (
            ["Apenas preenchidos", 'Vazios']
            + sorted(
                dfreq["Centro_Ordem"]
                .dropna()
                .astype(str)
                .loc[lambda x: x.str.strip() != ""]
                .unique()
                .tolist()))

        f_centro = c1.multiselect(
            "Centro de custo / Ordem",
            options=centros,
            placeholder="Todos")



        # Filtro por data
        datas_validas = dfreq["Data_abertura"].dropna()

        if not datas_validas.empty:
            data_inicio, data_fim = c2.date_input(
                "Período de abertura",
                value=(
                    datas_validas.min().date(),
                    datas_validas.max().date()
                ),
                format="DD/MM/YYYY"
            )
        else:
            data_inicio = None
            data_fim = None


        c1, c2 = st.columns(2)

        # Filtro por status
        statuses = ["Todos"] + sorted(
            dfreq["Status"].dropna().unique().tolist()
        )
        f_statuses = c1.selectbox(
            "Status de separação",
            statuses
        )

        # Filtro por tipo
        tipos = ["Todos"] + sorted(
            dfreq["Tipo"].dropna().unique().tolist()
        )
        f_tipos = c2.multiselect(
            "Tipos",
            tipos
        )

        c1, c2 = st.columns(2)
        # Filtro por ativo
        ativo = ["Todos"] + sorted(
            dfreq["Ativo"].dropna().unique().tolist()
        )
        f_ativo = c1.selectbox(
            "Ativo",
            ativo, 2
        )


        separado_sap = ["Todos", "Baixado", "Não baixado"]
        
        f_separado_sap = c2.selectbox('Separado sap', separado_sap, 0)

        # Aplicar filtros
        st.divider()

        dfview = dfreq.copy()

        if f_solicitante != "Todos":
            dfview = dfview[
                dfview["Solicitante"] == f_solicitante
            ]

        if f_departamento != "Todos":
            dfview = dfview[
                dfview["Departamento"] == f_departamento
            ]

        if f_statuses != "Todos":
                dfview = dfview[
                    dfview["Status"] == f_statuses
                ]

        if "Todos" not in f_tipos and f_tipos:
            dfview = dfview[
                dfview["Tipo"].isin(f_tipos)
            ]
        elif not f_tipos:
            pass  # No filter applied


        if "Apenas preenchidos" in f_centro:
            dfview = dfview[
                dfview["Centro_Ordem"].notna()
                & dfview["Centro_Ordem"].astype(str).str.strip().ne("")]
        elif "Vazios" in f_centro:
            dfview = dfview[
                dfview["Centro_Ordem"]=='']
        elif f_centro:
            dfview = dfview[
                dfview["Centro_Ordem"].astype(str).isin(f_centro)]


        if data_inicio and data_fim:
            dfview = dfview[
                dfview["Data_abertura"].dt.date.between(
                    data_inicio, data_fim
                )
            ]

        if f_ativo != "Todos":
            dfview = dfview[
                dfview["Ativo"] == f_ativo
            ]

        if f_separado_sap == 'Baixado':
            dfview = dfview[dfview['Baixa_SAP'].notna()]
        elif f_separado_sap == 'Não baixado':
            dfview = dfview[dfview['Baixa_SAP'].isna()]
        else:
            pass

        # Exibir resultados
        # st.divider()

        st.markdown(
            f"**Requisições encontradas: {len(dfview)}**"
        )

        dfview["Data_abertura"] = dfview[
            "Data_abertura"
        ].dt.strftime("%d/%m/%Y %H:%M")

        
        event = st.dataframe(
            dfview.reset_index(drop=True),
            width="stretch",
            hide_index=True,
            on_select="rerun",
            selection_mode='multi-row',
            key="req_table",
            column_config={
                "Requisição": st.column_config.NumberColumn("Nº Requisição"),
                "Data_abertura": st.column_config.TextColumn("Data de abertura"),
                "Centro_Ordem": st.column_config.TextColumn("Centro de custo / Ordem"),
                "Itens": st.column_config.TextColumn("Itens solicitados", width="large"),
                "Observações": st.column_config.TextColumn("Observações", width="large")
            }
        )

        # Verificar se uma linha foi selecionada

        if 'confirmar_cancelamento' not in st.session_state:
            st.session_state.confirmar_cancelamento = False

        cols = st.columns(5)
        if event.selection.rows:
                
                    selected_index = event.selection.rows[0]
                    
                    selected_request = int(
                        dfview.reset_index(drop=True).iloc[selected_index]["Requisição"]
                    )
        
                    selected_status = (
                        dfview.reset_index(drop=True).iloc[selected_index]["Status"]
                    )
        
                    if cols[0].button("Ajustar solicitação", type="primary"):
                        if selected_status == 'SAP':
                            st.error('Não é possivel alterar itens ja ajustados no SAP')
                        else:
                            st.session_state.confirmar_cancelamento = False
                            popup_ajuste(selected_request)


                            
        if event.selection.rows and almoxpass == 1:

            selected_index = event.selection.rows[0]

            selected_rows = dfview.reset_index(drop=True).iloc[list(event.selection.rows)]

            selected_request = int(
                dfview.reset_index(drop=True).iloc[selected_index]["Requisição"]
            )

            # selected_status = (
            #     dfview.reset_index(drop=True).iloc[selected_index]["Status"]
            # )

            if cols[1].button("Iniciar / verificar separação", type="primary"):
                with get_conn() as conn:
                    conn.execute("""
                        UPDATE requests
                        SET status = 'Em separação', start_sep_at = %s
                        WHERE id = %s
                        and status = 'Pendente'
                    """, (now(), selected_request, ))
                popup_separacao(selected_request)

            if cols[2].button("Ajustar data baixa SAP", type="primary"):
                for _, row in selected_rows.iterrows():
                    selected_request = int(row["Requisição"])
                    selected_status = row["Status"]
                    with get_conn() as conn:
                        conn.execute("""
                            UPDATE requests
                            set sap_at = %s
                            WHERE id = %s
                            and status = 'Separada'
                            and sap_at is null
                            and active = 1
                        """, (now(), selected_request))
                st.rerun()



        if almoxpass == 1:#download
            from openpyxl.styles import Font, PatternFill
            st.divider()
            df_export = query_df(f"""select * from requests req 
                        left join request_lines reql on req.id = reql.request_id
                        where 1=1
                        and req.id in {coluna_para_query(dfview['Requisição'])}""")
            df_export = df_export.merge(
                dfmerge[['Material', 'Material Description']].dropna().drop_duplicates(),
                left_on='item_sku',
                right_on='Material',
                how='left'
            )
            # df_export = df_export.merge(
            #     dfmerge[['Material', 'Storage Bin']].dropna().drop_duplicates(),
            #     on='Material',
            #     how='left'
            # )
            df_export = df_export.merge(
                dfmerge[['Material', 'qtd_reservada']].dropna().drop_duplicates(),
                on='Material',
                how='left'
            )

            df_export = df_export.merge(
                dfmerge_batches[['Material', 'Batch']].dropna().drop_duplicates(),
                on='Material',
                how='left'
            )

            tipoopts = ['Centro de custo', 'Manut. preventiva', 'Manut. corretiva']
            df_export['req_type'] = df_export['req_type'].map(dict(enumerate(tipoopts)))

            df_export['created_at'] = pd.to_datetime(df_export['created_at'])
            df_export['start_sep_at'] = pd.to_datetime(df_export['start_sep_at'])
            df_export['finish_sep_at'] = pd.to_datetime(df_export['finish_sep_at'])
            df_export['sap_at'] = pd.to_datetime(df_export['sap_at'])
            df_export['inactive_at'] = pd.to_datetime(df_export['inactive_at'])
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_export.to_excel(writer, index=False, sheet_name='Relatório')
                ws = writer.sheets['Relatório']
                # Cabeçalho azul e branco
                for cell in ws[1]:
                    cell.font = Font(bold=True, color='FFFFFF')
                    cell.fill = PatternFill('solid', fgColor='1F4E78')
                # Congelar cabeçalho
                ws.freeze_panes = 'A2'
                # Ativar filtros
                ws.auto_filter.ref = ws.dimensions
                # Largura padrão
                ws.column_dimensions['A'].width = 30

            output.seek(0)
            st.download_button(
                label="📥 Baixar solicitações em excel",
                data=output,
                file_name="relatorio.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

            if st.button("📥 Gerar relatório DSP", use_container_width=True):
                df_export = sql_query("""SELECT * From PCRFeatures.HistoricalDowntime 
                    Where 1=1
                    -- and Linked is NULL 
                    -- and ServiceOrder is NULL 
                    -- and OperatorName != 'NA' 
                    and StartDatetime > '11/01/26'""")
                output = BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    df_export.to_excel(writer, index=False, sheet_name='DSP_base')
                    ws = writer.sheets['DSP_base']
                    # Cabeçalho azul e branco
                    for cell in ws[1]:
                        cell.font = Font(bold=True, color='FFFFFF')
                        cell.fill = PatternFill('solid', fgColor='1F4E78')
                    # Congelar cabeçalho
                    ws.freeze_panes = 'A2'
                    # Ativar filtros
                    ws.auto_filter.ref = ws.dimensions
                    # Largura padrão
                    for col in ws.iter_cols(min_col=1, max_col=50):
                        ws.column_dimensions[col[0].column_letter].width = 30

                output.seek(0)
                st.download_button(
                    label="📥 Baixar relatório DSP",
                    data=output,
                    file_name="dsp_base.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            

        
# elif page == 'Ajuste de inventário' and almoxpass == 1:
#     st.title('Gestão de ajustes de inventário')
#     st.write('Itens com pendência de ajuste:')
#     dfajustes = query_df("""select * from ajuste_inventario""")
#     dfajustes = pd.merge(
#         dfajustes,
#         dfmerge[['Material', 'Material Description']].drop_duplicates(),
#         left_on=['item_sku'],
#         right_on=['Material'],
#         how='left'
#     )
#     event = st.dataframe(dfajustes, width="stretch", selection_mode='multi-row', on_select='rerun', hide_index=True)

#     if event.selection.rows and almoxpass == 1:
#                 selected_index = event.selection.rows[0]
#                 selected_rows = dfajustes.reset_index(drop=True).iloc[list(event.selection.rows)]#
#                 # st.write(selected_rows)
#                 if st.button("Concluir ajustes", type="primary"):
#                     for _, row in selected_rows.iterrows():
#                         selected_request = int(row["id"])
#                         with get_conn() as conn:
#                             conn.execute("""
#                                 UPDATE ajuste_inventario
#                                 set done = 1, done_at = %s
#                                 WHERE id = %s
#                             """, (now(), selected_request,))
#                             conn.commit()
#                     st.rerun()


elif page == 'Ajuste de inventário' and almoxpass == 1:

    st.title('Gestão de ajustes de inventário')

    # ==========================================================
    # 1. CARREGAR DADOS
    # ==========================================================

    dfajustes = query_df("""
        SELECT
            id,
            item_sku,
            created_at,
            quantity_count,
            quantity_sap,
            done,
            done_at
        FROM ajuste_inventario
    """)

    if dfajustes.empty:
        st.info("Nenhum ajuste de inventário registrado.")
    else:

        # Adicionar descrição dos materiais
        descricoes = (
            dfmerge[['Material', 'Material Description']]
            .drop_duplicates(subset=['Material'])
        )

        dfajustes = dfajustes.merge(
            descricoes,
            left_on='item_sku',
            right_on='Material',
            how='left',
            validate='many_to_one'
        )

        dfajustes = dfajustes.merge(
            dfmerge_batches[['Material', 'Batch']].drop_duplicates(),
            on='Material',
            how='left'
        )

        # st.dataframe(dfajustes)

        # Tratamento dos dados
        dfajustes['created_at'] = pd.to_datetime(
            dfajustes['created_at'], errors='coerce'
        )

        dfajustes['done_at'] = pd.to_datetime(
            dfajustes['done_at'], errors='coerce'
        )

        dfajustes['done'] = (
            dfajustes['done'].fillna(0).astype(int)
        )

        dfajustes['Divergência'] = (
            dfajustes['quantity_count']
            - dfajustes['quantity_sap']
        )

        # ======================================================
        # 2. INDICADORES
        # ======================================================

        pendentes = dfajustes[dfajustes['done'] == 0]
        concluidos = dfajustes[dfajustes['done'] == 1]

        c1, c2, c3, c4 = st.columns(4)

        c1.metric(
            'Ajustes pendentes',
            len(pendentes)
        )

        c2.metric(
            'Ajustes concluídos',
            len(concluidos)
        )

        c3.metric(
            'Materiais pendentes',
            pendentes['item_sku'].nunique()
        )

        c4.metric(
            'Divergência pendente',
            f"{pendentes['Divergência'].abs().sum():g}"
        )

        st.divider()

        # ======================================================
        # 3. FILTROS
        # ======================================================

        c1, c2 = st.columns([1, 2])

        visualizacao = c1.selectbox(
            'Visualização',
            [
                'Pendentes',
                'Concluídos',
                'Todos'
            ]
        )

        busca = c2.text_input(
            'Buscar material ou descrição',
            placeholder='Código ou descrição...'
        )

        dfview = dfajustes.copy()

        if visualizacao == 'Pendentes':
            dfview = dfview[dfview['done'] == 0]

        elif visualizacao == 'Concluídos':
            dfview = dfview[dfview['done'] == 1]

        if busca.strip():

            mask = (
                dfview['item_sku'].astype(str).str.contains(
                    busca, case=False, na=False
                )
                |
                dfview['Material Description'].fillna('').str.contains(
                    busca, case=False, na=False
                )
            )

            dfview = dfview[mask]

        # Mais antigos primeiro
        dfview = dfview.sort_values(
            'created_at',
            ascending=True
        ).reset_index(drop=True)

        st.markdown(
            f"**{len(dfview)} registros encontrados**"
        )

        # ======================================================
        # 4. TABELA
        # ======================================================

        dfmostrar = dfview.rename(columns={
            'id': 'ID',
            # 'item_sku': 'Material',
            'Material Description': 'Descrição',
            'created_at': 'Data do inventário',
            'quantity_count': 'Quantidade física',
            'quantity_sap': 'Quantidade SAP',
            'done': 'Concluído',
            'done_at': 'Data conclusão'
        })

        colunas = [
            'ID',
            'Material',
            'Descrição',
            'Batch',
            'Data do inventário',
            'Quantidade física',
            'Quantidade SAP',
            'Divergência',
            'Concluído',
            'Data conclusão'
        ]

        event = st.dataframe(
            dfmostrar[colunas],
            width='stretch',
            height=450,
            hide_index=True,
            selection_mode='multi-row',
            on_select='rerun',
            key='tabela_ajustes',
            column_config={
                'ID': st.column_config.NumberColumn(
                    'ID', format='%d'
                ),
                'Data do inventário': st.column_config.DatetimeColumn(
                    'Data do inventário',
                    format='DD/MM/YYYY HH:mm'
                ),
                'Data conclusão': st.column_config.DatetimeColumn(
                    'Data conclusão',
                    format='DD/MM/YYYY HH:mm'
                ),
                'Quantidade física': st.column_config.NumberColumn(
                    'Quantidade física',
                    format='%.3f'
                ),
                'Quantidade SAP': st.column_config.NumberColumn(
                    'Quantidade SAP',
                    format='%.3f'
                ),
                'Divergência': st.column_config.NumberColumn(
                    'Divergência',
                    format='%+.3f'
                ),
                'Concluído': st.column_config.CheckboxColumn(
                    'Concluído'
                )
            }
        )

        # ======================================================
        # 5. CONCLUIR AJUSTES SELECIONADOS
        # ======================================================

        if event.selection.rows:

            selected_rows = dfview.iloc[
                list(event.selection.rows)
            ]

            selected_ids = (
                selected_rows['id']
                .astype(int)
                .tolist()
            )

            st.divider()

            st.write(
                f"**{len(selected_ids)} ajuste(s) selecionado(s)**"
            )

            if st.button(
                'Concluir ajustes selecionados',
                type='primary',
                use_container_width=True
            ):

                with get_conn() as conn:

                    with conn.cursor() as cur:
                        cur.executemany("""
                        UPDATE ajuste_inventario
                        SET
                            done = 1,
                            done_at = %s
                        WHERE id = %s
                        AND done = 0
                    """, [
                        (now(), ajuste_id)
                        for ajuste_id in selected_ids
                        ])

                st.success(
                    f"{len(selected_ids)} ajuste(s) processado(s)!"
                )

                st.rerun()

        else:
            st.caption(
                'Selecione uma ou mais linhas para concluir os ajustes.'
            )


elif page == 'Ajuste de inventário' and almoxpass == 0:
    st.title('Sem acesso para essa função')



elif page == 'Ajuste de inventário' and almoxpass == 0:
    st.title('Sem acesso para essa função')




elif page == "📖 Ajuda / Como utilizar":

    st.title("📖 Guia rápido – Gestão de Almoxarifado")

    st.markdown("""
    Bem-vindo ao sistema!

    Utilize este guia para aprender a consultar materiais,
    criar requisições e acompanhar solicitações.

    """)

    with st.expander("🔎 1. Consulta materiais", expanded=True):
        st.markdown("""
        Consulte códigos, descrições, saldos e posições dos materiais.

        - Pesquise pelo código ou descrição.
        - Cole vários códigos diretamente do Excel.
        - Utilize os filtros de saldo e disponibilidade.
        """)

    with st.expander("📝 2. Nova requisição"):
        st.markdown("""
        - Escolha o tipo de requisição.
        - Informe solicitante e departamento.
        - Preencha centro de custo ou ordem.
        - Selecione os materiais e quantidades.
        - Adicione observações, se necessário.
        - Clique em **Criar requisição**.

        Se já retirou o material, marque
        **Material pego pelo requisitante**.
        """)

    with st.expander("📋 3. Requisições"):
        st.markdown("""
        Consulte suas solicitações utilizando os filtros.

        Selecione uma requisição para ajustar informações
        ou acompanhar seu andamento.
        """)

    with st.expander("📦 4. Separação de materiais"):
        st.markdown("""
        Funcionalidade exclusiva do almoxarife.

        - Selecione a requisição.
        - Clique em Iniciar / verificar separação.
        - Confira os materiais e quantidades.
        - Informe o que foi separado.
        - Salve a separação.
        """)

    with st.expander("📊 5. Ajuste de inventário"):
        st.markdown("""
        Funcionalidade exclusiva do almoxarife.

        Compare a quantidade física com o saldo do SAP
        e registre eventuais divergências.

        Registre divergencias ao selecionar um item na tela de consulta a materiais
        """)

    with st.expander("💡 6. Dicas e sugestões"):
        st.markdown("""
        Utilize o campo de sugestões no menu lateral
        para enviar ideias ou relatar dificuldades.
        """)

    st.info(
        "Em caso de dúvidas, procure o responsável pelo almoxarifado: Artur Luiz Zanon Filho"
    )



# ----------------------------- DASHBOARD -----------------------------

elif page == "📊 Dashboard":

    st.title("📊 Dashboard do Almoxarifado")

    # ===================== FILTRO DE PERÍODO =====================

    from datetime import timedelta

    hoje = datetime.now().date()

    c1, c2, c3 = st.columns([2, 1, 1])

    periodo = c1.date_input(
        "Período de análise",
        value=(hoje - timedelta(days=30), hoje),
        format="DD/MM/YYYY"
    )

    if len(periodo) == 2:
        data_inicio, data_fim = periodo
    else:
        data_inicio = periodo[0]
        data_fim = periodo[0]

    # ===================== CARREGAR DADOS =====================

    dfreq = query_df("""
        SELECT *
        FROM requests
    """)

    dflines = query_df("""
        SELECT
            r.id,
            r.created_at,
            r.active,
            rl.item_sku,
            rl.quantity_requested,
            rl.quantity_issued
        FROM requests r
        JOIN request_lines rl
            ON r.id = rl.request_id
    """)

    dfajustes = query_df("""
        SELECT *
        FROM ajuste_inventario
    """)

    # Conversão de datas
    date_cols = [
        'created_at',
        'start_sep_at',
        'finish_sep_at',
        'sap_at'
    ]

    for col in date_cols:
        dfreq[col] = pd.to_datetime(
            dfreq[col], errors='coerce'
        )

    dfajustes['created_at'] = pd.to_datetime(
        dfajustes['created_at'], errors='coerce'
    )

    # Requisições criadas no período
    dfperiodo = dfreq[
        dfreq['created_at'].dt.date.between(
            data_inicio, data_fim
        )
    ].copy()

    # Requisições atualmente abertas
    dfabertas = dfreq[
        dfreq['active'] == 1
    ].copy()

    # ===================== INDICADORES PRINCIPAIS =====================

    pendentes = dfabertas[
        dfabertas['status'] == 'Pendente'
    ]

    separacao = dfabertas[
        dfabertas['status'] == 'Em separação'
    ]

    aguardando_sap = dfabertas[
        dfabertas['finish_sep_at'].notna()
        & dfabertas['sap_at'].isna()
    ]

    baixadas_periodo = dfperiodo[
        dfperiodo['sap_at'].notna()
    ]

    # Calcular tempo parado desde a última etapa
    dfabertas['ultima_etapa'] = (
        dfabertas['finish_sep_at']
        .combine_first(dfabertas['start_sep_at'])
        .combine_first(dfabertas['created_at'])
    )

    dfabertas['horas_parado'] = (
        pd.Timestamp.now() - dfabertas['ultima_etapa']
    ).dt.total_seconds() / 3600

    atrasadas = dfabertas[
        dfabertas['horas_parado'] > 24
    ]

    st.divider()
    st.subheader("Visão geral da operação")

    c1, c2, c3, c4, c5 = st.columns(5)

    c1.metric(
        "Requisições abertas",
        len(dfabertas)
    )

    c2.metric(
        "Pendentes",
        len(pendentes)
    )

    c3.metric(
        "Em separação",
        len(separacao)
    )

    c4.metric(
        "Aguardando SAP",
        len(aguardando_sap)
    )

    c5.metric(
        "Atrasadas (+24h)",
        len(atrasadas)
    )

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Criadas no período",
        len(dfperiodo)
    )

    c2.metric(
        "Baixadas SAP no período",
        len(baixadas_periodo)
    )

    c3.metric(
        "Canceladas no período",
        len(dfperiodo[dfperiodo['active'] == 0])
    )

    # ===================== EVOLUÇÃO DAS REQUISIÇÕES =====================

    st.divider()
    st.subheader("Evolução das requisições")

    col1, col2 = st.columns(2)

    with col1:

        st.markdown("**Volume semanal**")

        dfsemana = dfperiodo.copy()

        if not dfsemana.empty:

            dfsemana['Semana'] = (
                dfsemana['created_at']
                .dt.to_period('W')
                .astype(str)
            )

            dfsemana = (
                dfsemana.groupby('Semana')
                .size()
                .reset_index(name='Requisições')
            )

            st.line_chart(
                dfsemana.set_index('Semana'),
                height=280
            )

        else:
            st.info("Sem requisições no período.")

    with col2:

        st.markdown("**Demanda por departamento**")

        dfdept = (
            dfperiodo.groupby('department')
            .size()
            .reset_index(name='Requisições')
            .sort_values('Requisições', ascending=False)
        )

        if not dfdept.empty:

            st.bar_chart(
                dfdept.set_index('department'),
                height=280
            )

        else:
            st.info("Sem dados no período.")

        
    st.markdown("**Volume Diario**")

    dfsemana = dfperiodo.copy()

    if not dfsemana.empty:

        dfsemana['Dia'] = (
            dfsemana['created_at']
            .dt.to_period('D')
            .astype(str)
        )

        dfsemana = (
            dfsemana.groupby('Dia')
            .size()
            .reset_index(name='Requisições')
        )

        st.line_chart(
            dfsemana.set_index('Dia'),
            height=280
        )

    else:
        st.info("Sem requisições no período.")

    # ===================== DESEMPENHO OPERACIONAL =====================

    st.divider()
    st.subheader("Desempenho operacional")

    # Excluir requisições em que o próprio requisitante
    # retirou o material (precolet = 1)
    dfsep = dfperiodo[
        dfperiodo['finish_sep_at'].notna()
        & (dfperiodo['precolet'] == 0)
    ].copy()

    dfsep['tempo_separacao'] = (
        dfsep['finish_sep_at']
        - dfsep['created_at']
    ).dt.total_seconds() / 3600

    # Tempo entre separação e baixa SAP
    dfsap = dfperiodo[
        dfperiodo['finish_sep_at'].notna()
        & dfperiodo['sap_at'].notna()
    ].copy()

    dfsap['tempo_sap'] = (
        dfsap['sap_at']
        - dfsap['finish_sep_at']
    ).dt.total_seconds() / 3600

    # Tempo até iniciar separação
    dfinicio = dfperiodo[
        dfperiodo['start_sep_at'].notna()
        & (dfperiodo['precolet'] == 0)
    ].copy()

    dfinicio['tempo_inicio'] = (
        dfinicio['start_sep_at']
        - dfinicio['created_at']
    ).dt.total_seconds() / 3600

    def media_segura(df, coluna):
        if df.empty:
            return 0
        return df[coluna].mean()

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Tempo médio até iniciar",
        f"{media_segura(dfinicio, 'tempo_inicio'):.1f} h"
    )

    c2.metric(
        "Tempo médio de atendimento",
        f"{media_segura(dfsep, 'tempo_separacao'):.1f} h"
    )

    c3.metric(
        "Tempo médio até baixa SAP",
        f"{media_segura(dfsap, 'tempo_sap'):.1f} h"
    )

    # ===================== PENDÊNCIAS =====================

    st.divider()
    st.subheader("⚠️ Requisições que precisam de atenção")

    dfatrasadas = dfabertas[
        (dfabertas['horas_parado'] > 24) & (dfabertas['sap_at'].isna())
    ].copy()

    if not dfatrasadas.empty:

        dfatrasadas['Horas parado'] = (
            dfatrasadas['horas_parado'].round(1)
        )

        dfatrasadas = dfatrasadas.sort_values(
            'Horas parado', ascending=False
        )

        dfatrasadas['Data abertura'] = (
            dfatrasadas['created_at']
            .dt.strftime('%d/%m/%Y %H:%M')
        )

        st.dataframe(
            dfatrasadas[[
                'id',
                'requester',
                'department',
                'status',
                'Data abertura',
                'Horas parado',
                'sap_at'
            ]],
            hide_index=True,
            use_container_width=True
        )

    else:
        st.success("Nenhuma requisição atrasada.")

    # ===================== MATERIAIS =====================

    st.divider()
    st.subheader("📦 Gestão de materiais")

    # Ranking de materiais requisitados no período
    dfmat = dflines[
        (dflines['active'] == 1)
    ].copy()

    dfmat['created_at'] = pd.to_datetime(
        dfmat['created_at'], errors='coerce'
    )

    dfmat = dfmat[
        dfmat['created_at'].dt.date.between(
            data_inicio, data_fim
        )
    ]

    df_top = (
        dfmat.groupby('item_sku')
        ['quantity_requested']
        .sum()
        .reset_index()
        .sort_values(
            'quantity_requested',
            ascending=False
        )
        .head(10)
    )

    # col1, col2 = st.columns(2)

    # with col1:

    st.markdown("**Top 10 materiais requisitados**")

    if not df_top.empty:

        st.bar_chart(
            df_top.set_index('item_sku'),
            height=320
        )

    else:
        st.info("Sem dados no período.")

    # with col2:

    #     st.markdown("**Disponibilidade do estoque**")

    #     dfestoque_kpi = dfmerge2.copy()

    #     dfestoque_kpi['qtd_reservada'] = (
    #         dfestoque_kpi['qtd_reservada'].fillna(0)
    #     )

    #     dfestoque_kpi['Disponível'] = (
    #         dfestoque_kpi['Unrestricted_x']
    #         - dfestoque_kpi['qtd_reservada']
    #     )

    #     total_reservado = min(
    #         dfestoque_kpi['qtd_reservada'].sum(),
    #         dfestoque_kpi['Unrestricted_x'].sum()
    #     )

    #     total_disponivel = max(
    #         0,
    #         dfestoque_kpi['Unrestricted_x'].sum()
    #         - total_reservado
    #     )

    #     st.bar_chart(
    #         pd.DataFrame({
    #             'Quantidade': [
    #                 total_disponivel,
    #                 total_reservado
    #             ]
    #         }, index=['Disponível', 'Reservado']),
    #         height=320
    #     )

    # # Materiais com menor saldo disponível
    # st.markdown("**Materiais com menor disponibilidade**")

    # dfcriticos = dfestoque_kpi[
    #     dfestoque_kpi['Unrestricted_x'] > 0
    # ].sort_values('Disponível').head(10)

    # st.dataframe(
    #     dfcriticos[[
    #         'Material',
    #         'Material Description',
    #         'Unrestricted_x',
    #         'qtd_reservada',
    #         'Disponível'
    #     ]],
    #     hide_index=True,
    #     use_container_width=True
    # )

    # ===================== INVENTÁRIO =====================

    st.divider()
    st.subheader("📋 Controle de inventário")

    dfajperiodo = dfajustes[
        dfajustes['created_at'].dt.date.between(
            data_inicio, data_fim
        )
    ].copy()

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Divergências registradas",
        len(dfajperiodo)
    )

    c2.metric(
        "Pendentes",
        len(dfajperiodo[dfajperiodo['done'] == 0])
    )

    c3.metric(
        "Concluídas",
        len(dfajperiodo[dfajperiodo['done'] == 1])
    )

    if not dfajperiodo.empty:

        dfajperiodo['Divergência'] = (
            dfajperiodo['quantity_count']
            - dfajperiodo['quantity_sap']
        )

        dfajperiodo['Situação'] = (
            dfajperiodo['done']
            .map({0: 'Pendente', 1: 'Concluído'})
        )

        st.dataframe(
            dfajperiodo[[
                'item_sku',
                'created_at',
                'quantity_sap',
                'quantity_count',
                'Divergência',
                'Situação'
            ]].loc[dfajperiodo['Situação']=='Pendente'],
            hide_index=True,
            use_container_width=True
        )

    else:
        st.info("Nenhuma divergência registrada no período.")

    # ===================== ATIVIDADES RECENTES =====================

    st.divider()
    st.subheader("🕒 Últimas requisições")

    dfrecentes = dfreq.sort_values(
        'created_at', ascending=False
    ).head(10).copy()

    if not dfrecentes.empty:

        dfrecentes['Data'] = (
            dfrecentes['created_at']
            .dt.strftime('%d/%m/%Y %H:%M')
        )

        st.dataframe(
            dfrecentes[[
                'id',
                'requester',
                'department',
                'status',
                'Data'
            ]],
            hide_index=True,
            use_container_width=True
        )

    else:
        st.info("Nenhuma requisição cadastrada.")

# ----------------------------- MULTIPLOS DE PEDIDO -----------------------------

elif page == "Gestão de multiplos" and almoxpass == 1:

    st.title("Controle de múltiplos de pedido")

    st.write(
        "Cadastre os materiais e seus respectivos múltiplos "
        "para utilização em futuras análises."
    )

    st.divider()

    # ===================== CADASTRO =====================

    st.subheader("Cadastrar / atualizar múltiplo")

    with st.form("form_multiplo", clear_on_submit=True):

        c1, c2 = st.columns([2, 1])

        material = c1.text_input(
            "Código do material"
        ).strip()

        multiplo = c2.number_input(
            "Múltiplo de pedido",
            min_value=0.000001,
            value=1.0,
            step=1.0
        )

        salvar = st.form_submit_button(
            "Salvar cadastro",
            type="primary",
            use_container_width=True
        )

        if salvar:

            if material == "":
                st.error("Informe o código do material.")

            else:

                with get_conn() as conn:

                    conn.execute("""
                        INSERT INTO multiplos
                        (item_sku, multiplo, created_at, updated_at)
                        VALUES (%s, %s, %s, %s)

                        ON CONFLICT(item_sku)
                        DO UPDATE SET
                            multiplo = excluded.multiplo,
                            updated_at = excluded.updated_at

                    """, (
                        material,
                        multiplo,
                        now(),
                        now()
                    ))

                st.success("Múltiplo cadastrado/atualizado!")

                st.rerun()

    st.divider()

    # ===================== CONSULTA =====================

    st.subheader("Materiais cadastrados")

    dfmultiplos = query_df("""
        SELECT *
        FROM multiplos
        ORDER BY item_sku
    """)

    if not dfmultiplos.empty:

        # Adicionar descrição do SAP
        descricoes = (
            dfmerge[['Material', 'Material Description', 'Base Unit of Measure']]
            .drop_duplicates('Material')
        )

        dfmultiplos = dfmultiplos.merge(
            descricoes,
            left_on='item_sku',
            right_on='Material',
            how='left'
        )

        dfmultiplos = dfmultiplos[[
            'item_sku',
            'Material Description',
            'Base Unit of Measure',
            'multiplo',
            'created_at',
            'updated_at'
        ]]

        dfmultiplos = dfmultiplos.rename(columns={
            'item_sku': 'Material',
            'Material Description': 'Descrição',
            'Base Unit of Measure': 'UnidadeMedida',
            'multiplo': 'Múltiplo',
            'created_at': 'Criado em',
            'updated_at': 'Atualizado em'
        })

        st.metric(
            "Materiais cadastrados",
            len(dfmultiplos)
        )

        event = st.dataframe(
            dfmultiplos,
            use_container_width=True,
            hide_index=True,
            selection_mode='single-row',
            on_select='rerun',
            key='tabela_multiplos'
        )

        # ===================== EXCLUSÃO =====================

        if event.selection.rows:

            selected_index = event.selection.rows[0]

            material_selecionado = (
                dfmultiplos.iloc[selected_index]['Material']
            )

            if st.button(
                "Excluir múltiplo selecionado",
                type="secondary"
            ):

                with get_conn() as conn:

                    conn.execute("""
                        DELETE FROM multiplos
                        WHERE item_sku = %s
                    """, (material_selecionado,))

                st.success("Cadastro excluído!")

                st.rerun()

    else:

        st.info("Nenhum múltiplo cadastrado.")

elif page == "Gestão de multiplos" and almoxpass == 0:
    st.title("Sem acesso para essa função")



# ----------------------------- NFE -----------------------------
elif page == "Importar NF-e" and almoxpass == 1:
    df_itens_nota = importar_nfe_com_pedido()
    st.markdown("### Informações de pedido dessa NF")
    st.dataframe(pedidos.loc[pedidos['Purchasing Document'].isin(df_itens_nota['pedido_compra'])])
elif page == "Importar NF-e" and almoxpass == 0:
    st.title("Sem acesso para essa função")





# ----------------------------- CONSULTA DE PEDIDOS -----------------------------
elif page == "Consulta pedidos":
    st.title("Consulta e análise de pedidos de compra")
    st.caption("Base consolidada dos cabeçalhos EKKO com os itens EKPO.")

    dfped = pedidos.copy()

    # Garante tipos consistentes para pesquisa e filtros.
    for coluna in ["Purchasing Document", "Item", "Material", "Supplier"]:
        if coluna in dfped.columns:
            dfped[coluna] = (
                dfped[coluna]
                .astype("string")
                .fillna("")
                .str.strip()
                .str.replace(r"\.0$", "", regex=True)
            )

    for coluna in ["Document Date", "Created On", "Last Changed on"]:
        if coluna in dfped.columns:
            dfped[coluna] = pd.to_datetime(dfped[coluna], errors="coerce")

    dfped["Data prevista"] = (pd.to_datetime(dfped["Document Date"], errors="coerce")
    + pd.to_timedelta(
        pd.to_numeric(dfped["Planned Deliv. Time"], errors="coerce"),
        unit="D"))

    st.markdown("### Pesquisa e filtros")
    c1, c2 = st.columns(2)
    busca_pedido = c1.text_input("Pedido", placeholder="Ex.: 4500123456")
    busca_material = c2.text_input("Material", placeholder="Código do material")

    c1, c2, c3 = st.columns(3)
    busca_texto1 = c1.text_input("Descrição do item 1", placeholder="Parte da descrição")
    busca_texto2 = c2.text_input("Descrição do item 2", placeholder="Parte da descrição")
    busca_texto3 = c3.text_input("Descrição do item 3", placeholder="Parte da descrição")

    c1, c2, c3, c4 = st.columns(4)

    fornecedores = sorted(dfped.get("Supplier", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_fornecedores = c1.multiselect("Supplier", fornecedores)

    plantas = sorted(dfped.get("Plant", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_plantas = c2.multiselect("Planta", plantas)

    grupos = sorted(dfped.get("Purchasing Group", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_grupos = c3.multiselect("Grupo de compras", grupos)

    tipos = sorted(dfped.get("Purchasing Doc. Type", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_tipos = c4.multiselect("Tipo de pedido", tipos)

    c1, c2, c3, c4 = st.columns(4)
    orgs = sorted(dfped.get("Purch. Organization", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_orgs = c1.multiselect("Organização de compras", orgs)

    statuses = sorted(dfped.get("Status", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_status = c2.multiselect("Status", statuses)
    
    releases = sorted(dfped.get("Release indicator", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_release = c3.multiselect("Indicador de liberação", releases)

    somente_ativos = c4.toggle("Somente pedidos/itens ativos", value=True)

    c1, c2 = st.columns(2)
    datas_validas = dfped.get("Document Date", pd.Series(dtype="datetime64[ns]")).dropna()
    if not datas_validas.empty:
        periodo = c1.date_input(
            "Período da data do pedido",
            value=(datas_validas.min().date(), datas_validas.max().date()),
            min_value=datas_validas.min().date(),
            max_value=datas_validas.max().date(),
            format="DD/MM/YYYY",
            key="periodo_pedidos"
        )
    else:
        periodo = ()

    dfped['Delivery Completed'] = dfped['Delivery Completed'].fillna('Pendente')
    entrega = sorted(dfped.get("Delivery Completed", pd.Series(dtype=str)).dropna().astype(str).loc[lambda s: s.ne("")].unique().tolist())
    f_entrega = c2.multiselect("Entrega finalizada", entrega, default=['Pendente'])

    dfview = dfped.copy()

    if busca_pedido.strip():
        dfview = dfview[dfview["Purchasing Document"].str.contains(busca_pedido.strip(), case=False, na=False, regex=False)]
    if busca_material.strip() and "Material" in dfview.columns:
        dfview = dfview[dfview["Material"].str.contains(busca_material.strip(), case=False, na=False, regex=False)]
    if busca_texto1.strip() and "Short Text" in dfview.columns:
        texto_normalizado = dfview["Short Text"].fillna("").apply(remover_acentos)
        dfview = dfview[texto_normalizado.str.contains(remover_acentos(busca_texto1.strip()), case=False, na=False, regex=False)]
    if busca_texto2.strip() and "Short Text" in dfview.columns:
        texto_normalizado = dfview["Short Text"].fillna("").apply(remover_acentos)
        dfview = dfview[texto_normalizado.str.contains(remover_acentos(busca_texto2.strip()), case=False, na=False, regex=False)]
    if busca_texto3.strip() and "Short Text" in dfview.columns:
        texto_normalizado = dfview["Short Text"].fillna("").apply(remover_acentos)
        dfview = dfview[texto_normalizado.str.contains(remover_acentos(busca_texto3.strip()), case=False, na=False, regex=False)]
    if f_fornecedores:
        dfview = dfview[dfview["Supplier"].isin(f_fornecedores)]
    if f_plantas:
        dfview = dfview[dfview["Plant"].astype(str).isin(f_plantas)]
    if f_grupos:
        dfview = dfview[dfview["Purchasing Group"].astype(str).isin(f_grupos)]
    if f_tipos:
        dfview = dfview[dfview["Purchasing Doc. Type"].astype(str).isin(f_tipos)]
    if f_orgs:
        dfview = dfview[dfview["Purch. Organization"].astype(str).isin(f_orgs)]
    if f_status:
        dfview = dfview[dfview["Status"].astype(str).isin(f_status)]
    if f_release:
        dfview = dfview[dfview["Release indicator"].astype(str).isin(f_release)]
    if f_entrega:
        dfview = dfview[dfview["Delivery Completed"].astype(str).isin(f_entrega)]
    if somente_ativos:
        if "Pedido excluído" in dfview.columns:
            dfview = dfview[~dfview["Pedido excluído"].fillna(False)]
        if "Item excluído" in dfview.columns:
            dfview = dfview[~dfview["Item excluído"].fillna(False)]
    if len(periodo) == 2 and "Document Date" in dfview.columns:
        # dfview = dfview[dfview["Document Date"].dt.date.between(periodo[0], periodo[1])]
        dfview = dfview[
        (dfview["Document Date"] >= pd.Timestamp(periodo[0])) &
        (dfview["Document Date"] < pd.Timestamp(periodo[1]) + pd.Timedelta(days=1))]

    st.divider()
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Pedidos", dfview["Purchasing Document"].nunique())
    c2.metric("Itens", len(dfview))
    c3.metric("Materiais", dfview["Material"].replace("", pd.NA).nunique() if "Material" in dfview.columns else 0)
    c4.metric("Suppliers", dfview["Supplier"].replace("", pd.NA).nunique() if "Supplier" in dfview.columns else 0)
    valor_total = pd.to_numeric(dfview.get("Net Order Value", 0), errors="coerce").sum()
    moeda = dfview["Currency"].dropna().astype(str).unique().tolist() if "Currency" in dfview.columns else []
    rotulo_valor = "Valor líquido" if len(moeda) <= 1 else "Valor líquido (várias moedas)"
    c5.metric(rotulo_valor, f"{valor_total:,.2f}")

    colunas_exibir = [
        "Purchasing Document", "Item", "Document Date", 'Data prevista', "Planned Deliv. Time", "Supplier",
        "Purchasing Group", "Purch. Organization", "Plant", "Storage Location",
        "Material", "Short Text", "Order Quantity", "Order Unit",
        "Net Order Price", "Price Unit", "Net Order Value", "Gross order value", "Currency", "Delivery Completed", "Release indicator",
        "Status", "Pedido excluído", "Item excluído", "Status do join"
    ]
    colunas_exibir = [c for c in colunas_exibir if c in dfview.columns]

    ordem = [c for c in ["Document Date", "Purchasing Document", "Item"] if c in dfview.columns]
    if ordem:
        dfview = dfview.sort_values(ordem, ascending=[False, False, True][:len(ordem)])

    st.markdown(f"**{len(dfview):,} itens encontrados em {dfview['Purchasing Document'].nunique():,} pedidos.**")
    st.dataframe(
        dfview[colunas_exibir].reset_index(drop=True),
        use_container_width=True,
        hide_index=True,
        height=520,
        column_config={
            "Document Date": st.column_config.DateColumn("Data do pedido", format="DD/MM/YYYY"),
            "Data prevista": st.column_config.DateColumn("Data prevista", format="DD/MM/YYYY"),
            "Net Order Price": st.column_config.NumberColumn("Preço líquido", format="%.2f"),
            "Net Order Value": st.column_config.NumberColumn("Valor líquido", format="%.2f"),
            "Order Quantity": st.column_config.NumberColumn("Quantidade", format="%.3f")
        }
    )

    output_pedidos = BytesIO()
    with pd.ExcelWriter(output_pedidos, engine="openpyxl") as writer:
        dfview[colunas_exibir].to_excel(writer, index=False, sheet_name="Pedidos filtrados")
        ws = writer.sheets["Pedidos filtrados"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    output_pedidos.seek(0)
    st.download_button(
        "📥 Baixar pedidos filtrados",
        data=output_pedidos.getvalue(),
        file_name="pedidos_filtrados.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )




# ----------------------------- CONSULTA DE REQUISIÇÕES DE COMPRA -----------------------------
elif page == "Consulta requisições de compra":
    st.title("Consulta e análise de requisições de compra")
    st.caption("Base EBAN. Uma requisição é considerada em aberto quando Purchasing Info Rec. e Purchase order estão vazios.")

    dfreq_compra = eban.copy()
    # dfreq_compra['Fixed Vendor'] = dfreq_compra['Fixed Vendor'].fillna(0).astype(int).astype(str)

    # Normalização básica
    colunas_texto = [
        "Purchase Requisition", "Item of requisition", "Material", "Short Text",
        "Plant", "Storage Location", "Purchasing Group", "Requisitioner",
        "Desired Vendor", "Fixed Vendor", "Purchasing Info Rec.", "Purchase order",
        "Processing status", "Release indicator", "Document Type"
    ]
    for coluna in colunas_texto:
        if coluna in dfreq_compra.columns:
            dfreq_compra[coluna] = dfreq_compra[coluna].astype("string").fillna("").str.strip().str.replace(r"\.0$", "", regex=True)

    for coluna in ["Requisition Date", "Delivery Date", "Release Date", "Changed On", "Purchase Order Date"]:
        if coluna in dfreq_compra.columns:
            dfreq_compra[coluna] = pd.to_datetime(dfreq_compra[coluna], errors="coerce")

    for coluna in ["Quantity requested", "Quantity ordered", "Shortage quantity", "Valuation Price"]:
        if coluna in dfreq_compra.columns:
            dfreq_compra[coluna] = pd.to_numeric(dfreq_compra[coluna], errors="coerce")

    info_rec_vazio = dfreq_compra["Purchasing Info Rec."].eq("")
    pedido_vazio = dfreq_compra["Purchase order"].eq("")
    dfreq_compra["Requisição em aberto"] = info_rec_vazio & pedido_vazio

    st.markdown("### Pesquisa e filtros")
    c1, c2, c3 = st.columns(3)
    busca_req = c1.text_input("Requisição", placeholder="Ex.: 10012345", key="busca_req_compra")
    busca_material = c2.text_input("Material", placeholder="Código do material", key="busca_material_req")
    busca_texto = c3.text_input("Descrição", placeholder="Parte da descrição", key="busca_texto_req")

    c1, c2, c3, c4 = st.columns(4)
    situacao = c1.radio("Situação", ["Em aberto", "Todas", "Com pedido"], horizontal=True)

    plantas = sorted(dfreq_compra.get("Plant", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_plantas = c2.multiselect("Centro", plantas, key="f_plantas_req")

    grupos = sorted(dfreq_compra.get("Purchasing Group", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_grupos = c3.multiselect("Grupo de compras", grupos, key="f_grupos_req")

    requisitantes = sorted(dfreq_compra.get("Requisitioner", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_requisitantes = c4.multiselect("Requisitante", requisitantes, key="f_requisitantes_req")

    c1, c2, c3, c4 = st.columns(4)
    status = sorted(dfreq_compra.get("Processing status", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_status = c1.multiselect("Status de processamento", status, key="f_status_req")

    releases = sorted(dfreq_compra.get("Release indicator", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_releases = c2.multiselect("Indicador de liberação", releases, key="f_release_req")

    tipos = sorted(dfreq_compra.get("Document Type", pd.Series(dtype=str)).loc[lambda x: x.ne("")].unique().tolist())
    f_tipos = c3.multiselect("Tipo de documento", tipos, key="f_tipos_req")

    somente_ativos = c4.toggle("Excluir itens eliminados/fechados", value=True, key="ativos_req")

    datas = dfreq_compra.get("Requisition Date", pd.Series(dtype="datetime64[ns]")).dropna()
    if not datas.empty:
        periodo = st.date_input(
            "Período da requisição",
            value=(datas.min().date(), datas.max().date()),
            min_value=datas.min().date(), max_value=datas.max().date(),
            format="DD/MM/YYYY", key="periodo_req_compra"
        )
    else:
        periodo = ()

    dfview = dfreq_compra.copy()
    if situacao == "Em aberto":
        dfview = dfview[dfview["Requisição em aberto"]]
    elif situacao == "Com pedido":
        dfview = dfview[dfview["Purchase order"].ne("")]

    if busca_req.strip():
        dfview = dfview[dfview["Purchase Requisition"].str.contains(busca_req.strip(), case=False, na=False, regex=False)]
    if busca_material.strip():
        dfview = dfview[dfview["Material"].str.contains(busca_material.strip(), case=False, na=False, regex=False)]
    if busca_texto.strip():
        desc = dfview["Short Text"].fillna("").apply(remover_acentos)
        dfview = dfview[desc.str.contains(remover_acentos(busca_texto.strip()), case=False, na=False, regex=False)]
    if f_plantas:
        dfview = dfview[dfview["Plant"].isin(f_plantas)]
    if f_grupos:
        dfview = dfview[dfview["Purchasing Group"].isin(f_grupos)]
    if f_requisitantes:
        dfview = dfview[dfview["Requisitioner"].isin(f_requisitantes)]
    if f_status:
        dfview = dfview[dfview["Processing status"].isin(f_status)]
    if f_releases:
        dfview = dfview[dfview["Release indicator"].isin(f_releases)]
    if f_tipos:
        dfview = dfview[dfview["Document Type"].isin(f_tipos)]
    if somente_ativos:
        if "Deletion Indicator" in dfview.columns:
            dfview = dfview[dfview["Deletion Indicator"].fillna("").astype(str).str.strip().eq("")]
        if "Closed" in dfview.columns:
            dfview = dfview[dfview["Closed"].fillna("").astype(str).str.strip().eq("")]
    if len(periodo) == 2:
        dfview = dfview[dfview["Requisition Date"].dt.date.between(periodo[0], periodo[1])]

    st.divider()
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Requisições", dfview["Purchase Requisition"].nunique())
    c2.metric("Itens", len(dfview))
    c3.metric("Materiais", dfview["Material"].replace("", pd.NA).nunique())
    c4.metric("Em aberto", int(dfview["Requisição em aberto"].sum()))
    valor_estimado = (dfview["Quantity requested"].fillna(0) * dfview["Valuation Price"].fillna(0)).sum()
    c5.metric("Valor estimado", f"{valor_estimado:,.2f}")

    colunas_exibir = [
        "Purchase Requisition", "Item of requisition", "Material", "Short Text",
        "Quantity requested", "Requisition Date", "Delivery Date",
        "Requisição em aberto", "Processing status", "Release indicator", "Purchasing Group",
        "Requisitioner", "Plant", "Storage Location", "Unit of Measure", "Valuation Price", "Desired Vendor",
        "Fixed Vendor", "Purchasing Info Rec.", "Purchase order", "Purchase order item",
        "Purchase Order Date", "Quantity ordered", "Deletion Indicator", "Closed"
    ]
    colunas_exibir = [c for c in colunas_exibir if c in dfview.columns]
    ordem = [c for c in ["Requisition Date", "Purchase Requisition", "Item of requisition"] if c in dfview.columns]
    if ordem:
        dfview = dfview.sort_values(ordem, ascending=[False, False, True][:len(ordem)])

    st.markdown(f"**{len(dfview):,} itens encontrados em {dfview['Purchase Requisition'].nunique():,} requisições.**")
    st.dataframe(
        dfview[colunas_exibir].reset_index(drop=True),
        use_container_width=True, hide_index=True, height=520,
        column_config={
            "Requisition Date": st.column_config.DateColumn("Data da requisição", format="DD/MM/YYYY"),
            "Delivery Date": st.column_config.DateColumn("Data necessária", format="DD/MM/YYYY"),
            "Purchase Order Date": st.column_config.DateColumn("Data do pedido", format="DD/MM/YYYY"),
            "Quantity requested": st.column_config.NumberColumn("Quantidade solicitada", format="%.3f"),
            "Valuation Price": st.column_config.NumberColumn("Preço de avaliação", format="%.2f")
        }
    )

    output_req = BytesIO()
    with pd.ExcelWriter(output_req, engine="openpyxl") as writer:
        dfview[colunas_exibir].to_excel(writer, index=False, sheet_name="Requisições filtradas")
        ws = writer.sheets["Requisições filtradas"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    output_req.seek(0)
    st.download_button(
        "📥 Baixar requisições filtradas", data=output_req.getvalue(),
        file_name="requisicoes_compra_filtradas.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True)
    

st.sidebar.divider()
# st.sidebar.caption("Versão inicial — faça backup periódico do arquivo almoxarifado.db.")
#%%