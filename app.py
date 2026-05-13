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

@st.cache_data(show_spinner=False)
def carregar_dados_upload(uploaded_file):
    """Lê o ficheiro carregado pelo usuário via botão"""
    dados = {}
    try:
        # Lendo o ficheiro em memória
        content = uploaded_file.read()
        
        # LER FÓRMULAS: Usamos o openpyxl direto para capturar o texto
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
                        
                        # Conecta na mesma aba lida pelo openpyxl
                        ws = wb_formulas[aba]
                        codigos_reais = []
                        
                        # Varre linha por linha substituindo o 0 pela extração da fórmula real
                        for i in range(len(df)):
                            row_excel = i + 11
                            val_celula = str(ws.cell(row=row_excel, column=2).value).strip()
                            
                            # Verifica tanto HIPERLINK quanto HYPERLINK
                            if val_celula.upper().startswith('=HIPERLINK') or val_celula.upper().startswith('=HYPERLINK'):
                                match = re.search(r'[;,]\s*"?([^";,)]+)"?\s*\)$', val_celula)
                                if match:
                                    val_celula = match.group(1).strip()
                                    
                            # Fallback de segurança
                            if val_celula == 'None' or val_celula == '':
                                val_celula = str(df["Código"].iloc[i]).strip()
                                
                            codigos_reais.append(val_celula)
                            
                        df["Código"] = codigos_reais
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
                    lista_dfs.append(temp[["Código", "Descrição", "Unidade", nome_col_preco]])

            if lista_dfs:
                res = lista_dfs[0]
                for d in lista_dfs[1:]:
                    res = res.merge(d, on=["Código", "Descrição", "Unidade"], how="left")

                if filtro_codigo:
                    res = res[res['Código'].str.contains(filtro_codigo.strip())]

                if termos_contem or termos_nao_contem:
                    res["_desc_limpa"] = res["Descrição"].str.lower().apply(unidecode)
                    
                    if termos_contem:
                        for t in [unidecode(x.strip().lower()) for x in termos_contem.split(',') if x.strip()]:
                            res = res[res["_desc_limpa"].str.contains(t, na=False)]
                    
                    if termos_nao_contem:
                        for t in [unidecode(x.strip().lower()) for x in termos_nao_contem.split(',') if x.strip()]:
                            res = res[~res["_desc_limpa"].str.contains(rf'\b{t}\b', na=False)]
                    
                    res = res.drop(columns=["_desc_limpa"])

                for col in res.columns:
                    if "Preço_" in col:
                        res[col] = res[col].apply(formatar_valor_br)

                st.write(f"**Itens encontrados:** {len(res)}")
                
                st.dataframe(
                    res.reset_index(drop=True), 
                    use_container_width=True
                )
                
                csv = res.to_csv(index=False).encode('utf-8-sig')
                st.download_button("📂 Baixar CSV", csv, "extração_sinapi.csv", "text/csv")
    else:
        st.info("👋 Olá! Clique no botão à esquerda para carregar a sua planilha SINAPI (.xlsx) e começar.")

    # --- ASSINATURA NA BARRA LATERAL ---
    st.sidebar.divider()
    st.sidebar.caption("© 2026 | Desenvolvido por **João Luiz - Engenheiro Civil (joaoluiz@outlook.com)**")

if __name__ == "__main__":
    main()
