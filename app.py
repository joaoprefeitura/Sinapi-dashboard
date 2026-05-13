"""
=========================================================
SINAPI Dashboard Pro
Criado por: João Luiz (joaoprefeitura)
Ano: 2026
Repositório original: https://github.com/joaoprefeitura/Sinapi-dashboard
Todos os direitos reservados.
=========================================================
"""
import streamlit as st
import pandas as pd
import openpyxl
from text_unidecode import unidecode
import re
import io

# 1. Configuração da página para ocupar a largura total
st.set_page_config(page_title="SINAPI Dashboard Pro", layout="wide", page_icon="🏗️")

# --- Constantes ---
ESTADOS = ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA",
           "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN",
           "RO", "RR", "RS", "SC", "SE", "SP", "TO"]

TIPOS_ANALISE = {
    'Composições': ['CSD', 'CCD', 'CSE'],
    'Insumos': ['ISD', 'ICD', 'ISE']
}

# --- Funções de Processamento ---

def formatar_valor_br(valor):
    if pd.isna(valor) or valor == 0: return "---"
    try:
        return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except:
        return valor

@st.cache_data(show_spinner=True) # Deixei o spinner ativado para mostrar que está carregando
def carregar_dados_upload(uploaded_file):
    """Lê o ficheiro carregado pelo usuário e pré-processa os dados para busca rápida"""
    dados = {}
    try:
        content = uploaded_file.read()
        wb_formulas = openpyxl.load_workbook(io.BytesIO(content), data_only=False)
        
        with pd.ExcelFile(io.BytesIO(content)) as xls:
            for tipo, abas in TIPOS_ANALISE.items():
                for aba in abas:
                    if aba in xls.sheet_names:
                        df = pd.read_excel(xls, sheet_name=aba, skiprows=9)
                        df.columns = [str(c) for c in df.columns]
                        df = df.rename(columns={
                            df.columns[1]: "Código",
                            df.columns[2]: "Descrição",
                            df.columns[3]: "Unidade"
                        })
                        
                        ws = wb_formulas[aba]
                        codigos_reais = []
                        
                        for i in range(len(df)):
                            row_excel = i + 11
                            val_celula = str(ws.cell(row=row_excel, column=2).value).strip()
                            
                            if val_celula.upper().startswith('=HIPERLINK') or val_celula.upper().startswith('=HYPERLINK'):
                                match = re.search(r'[;,]\s*"?([^";,)]+)"?\s*\)$', val_celula)
                                if match:
                                    val_celula = match.group(1).strip()
                                    
                            if val_celula == 'None' or val_celula == '':
                                val_celula = str(df["Código"].iloc[i]).strip()
                                
                            codigos_reais.append(val_celula)
                            
                        df["Código"] = codigos_reais
                        
                        # OTIMIZAÇÃO: Já limpa a descrição (sem acento, minúscula) no carregamento e salva no cache!
                        df["_desc_limpa"] = df["Descrição"].astype(str).str.lower().apply(unidecode)
                        
                        dados[aba] = df
        return dados
    except Exception as e:
        st.error(f"Erro ao processar o ficheiro: {e}")
        return None

# --- Interface ---

def main():
    st.sidebar.title("🏗️ SINAPI Manager")
    
    st.sidebar.subheader("1. Base de Dados")
    uploaded_file = st.sidebar.file_uploader(
        "Clique para escolher a planilha SINAPI", 
        type=["xlsx"],
        help="Selecione o arquivo Excel do SINAPI do seu diretório."
    )

    if uploaded_file:
        with st.spinner("Extraindo e otimizando base de dados (Isso ocorre só 1 vez)..."):
            dados = carregar_dados_upload(uploaded_file)
        
        if dados:
            st.title(f"Consulta SINAPI: {uploaded_file.name}")
            
            with st.sidebar.expander("Filtros de Busca", expanded=True):
                tipo_sel = st.selectbox("Tipo de Análise:", list(TIPOS_ANALISE.keys()))
                estado_sel = st.selectbox("Estado (UF):", ESTADOS, index=ESTADOS.index('MT'))
                
                st.divider()
                filtro_codigo = st.text_input("Filtrar por Código:")
                termos_contem = st.text_input("Contém (Parcial):")
                termos_nao_contem = st.text_input("Não contém (Palavra Exata):")

            abas_alvo = TIPOS_ANALISE[tipo_sel]
            lista_dfs = []

            for aba in abas_alvo:
                if aba in dados:
                    temp = dados[aba].copy()
                    is_comp = (tipo_sel == 'Composições')
                    idx_uf = ESTADOS.index(estado_sel)
                    col_idx = (idx_uf * 2 + 4) if is_comp else (idx_uf + 5)
                    nome_col_preco = f"Preço_{aba}"
                    temp[nome_col_preco] = temp[temp.columns[col_idx]]
                    # Incluímos a coluna otimizada "_desc_limpa" para não ter que calcular na hora
                    lista_dfs.append(temp[["Código", "Descrição", "_desc_limpa", "Unidade", nome_col_preco]])

            if lista_dfs:
                res = lista_dfs[0]
                for d in lista_dfs[1:]:
                    res = res.merge(d, on=["Código", "Descrição", "_desc_limpa", "Unidade"], how="left")

                # ======================================================================
                # NOVA LÓGICA: SÓ MOSTRA SE TIVER PREENCHIDO ALGUM FILTRO
                # ======================================================================
                if not (filtro_codigo or termos_contem or termos_nao_contem):
                    st.info("👆 Planilha carregada! Digite algo nos **Filtros de Busca** ao lado para encontrar os itens.")
                else:
                    if filtro_codigo:
                        res = res[res['Código'].astype(str).str.contains(filtro_codigo.strip())]

                    if termos_contem:
                        for t in [unidecode(x.strip().lower()) for x in termos_contem.split(',') if x.strip()]:
                            res = res[res["_desc_limpa"].str.contains(t, na=False)]
                    
                    if termos_nao_contem:
                        for t in [unidecode(x.strip().lower()) for x in termos_nao_contem.split(',') if x.strip()]:
                            res = res[~res["_desc_limpa"].str.contains(rf'\b{t}\b', na=False)]
                    
                    # Remove a coluna de filtro invisível antes de mostrar na tela
                    res_exibicao = res.drop(columns=["_desc_limpa"])

                    for col in res_exibicao.columns:
                        if "Preço_" in col:
                            res_exibicao[col] = res_exibicao[col].apply(formatar_valor_br)

                    st.write(f"**Itens encontrados:** {len(res_exibicao)}")
                    
                    if len(res_exibicao) == 0:
                        st.warning("Nenhum item encontrado com essas restrições.")
                    else:
                        # Exibição com st.table para forçar quebra de linha!
                        if len(res_exibicao) > 500:
                            st.warning(f"⚠️ A busca encontrou {len(res_exibicao)} resultados. Mostrando apenas os 500 primeiros na tela para não travar. Seja mais específico ou baixe o CSV.")
                            st.table(res_exibicao.head(500).reset_index(drop=True))
                        else:
                            st.table(res_exibicao.reset_index(drop=True))
                    
                    csv = res_exibicao.to_csv(index=False).encode('utf-8-sig')
                    st.download_button("📂 Baixar CSV Completo", csv, "extração_sinapi.csv", "text/csv")
    else:
        st.info("👋 Olá! Clique no botão à esquerda para carregar a sua planilha SINAPI (.xlsx) e começar.")

    # --- ASSINATURA NA BARRA LATERAL ---
    st.sidebar.divider()
    st.sidebar.caption("© 2026 | Desenvolvido por **João Luiz - Engenheiro Civil (joaoluiz@outlook.com)**")

if __name__ == "__main__":
    main()
