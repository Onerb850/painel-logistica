import streamlit as st
import pandas as pd
import os

st.set_page_config(page_title="Painel Estoque e Produção", layout="wide")

# --- FUNÇÕES AUXILIARES ---
def parse_data(d):
    """Converte datas em formatos variados para o padrão Datetime do Python"""
    d_str = str(d).split('.')[0] 
    if d_str.isdigit() and len(d_str) >= 7:
        d_str = d_str.zfill(8) 
        try:
            return pd.to_datetime(f"{d_str[4:]}-{d_str[2:4]}-{d_str[:2]}")
        except:
            pass
    return pd.to_datetime(d, errors='coerce')

def prioridade_fabrica(fab):
    """Garante que as fábricas focais fiquem sempre no topo das tabelas"""
    f = str(fab).lower()
    if any(x in f for x in ['pernambuco', 'aquiraz', 'teresina', 'joão pessoa', 'joao pessoa']):
        return 1
    return 2 

def limpar_nome_produto(nome):
    """Remove o código numérico e a barra, deixando só a descrição textual do produto"""
    nome_str = str(nome)
    if '|' in nome_str:
        return nome_str.split('|')[1].strip()
    return nome_str.strip()

def extrair_codigo(nome_original):
    """Extrai apenas o código numérico que vem antes da barra"""
    nome_str = str(nome_original)
    if '|' in nome_str:
        return nome_str.split('|')[0].strip()
    return "---"

# --- FUNÇÃO DE CORES (TONS ULTRA-CLAROS DO STREAMLIT) ---
def destacar_fabricas(row):
    """Aplica uma cor de fundo super suave à linha inteira"""
    fab = str(row['Fabrica']).lower()
    
    if 'aquiraz' in fab:
        cor = 'background-color: #E8F4F8; color: #000000;' # Azul super claro
    elif 'teresina' in fab:
        cor = 'background-color: #E6F4EA; color: #000000;' # Verde super claro
    elif 'pernambuco' in fab:
        cor = 'background-color: #FEF7E0; color: #000000;' # Amarelo super claro
    elif 'joão pessoa' in fab or 'joao pessoa' in fab:
        cor = 'background-color: #F4F0F8; color: #000000;' # Lilás super claro
    else:
        cor = '' # Sem cor para as restantes
        
    return [cor] * len(row)

# --- 1. FUNÇÕES DE LIMPEZA DOS DADOS (COM CACHE DE NUVEM E NOVO FORMATO) ---
@st.cache_data(ttl=300) # Atualiza sozinho do Google Drive a cada 5 minutos
def carregar_dados(caminho_arquivo):
    # ==========================================
    # TRATAMENTO DA ABA: ESTOQUE LIVRE
    # ==========================================
    df_est_raw = pd.read_excel(caminho_arquivo, sheet_name='Estoque Livre', header=None)
    
    linha_cabecalho_est = 0
    for i in range(15):
        # Agora procura pelo formato antigo ou pelo novo ("Cod. | Desc.")
        if any('Desc. Prod' in str(val) or 'Cod. | Desc.' in str(val) for val in df_est_raw.iloc[i].tolist()):
            linha_cabecalho_est = i
            break
            
    df_estoque = df_est_raw.iloc[linha_cabecalho_est + 1:].copy()
    df_estoque.columns = df_est_raw.iloc[linha_cabecalho_est].astype(str).str.strip()
    
    # Mapeamento flexível das colunas do Estoque
    col_fab_est = next((c for c in df_estoque.columns if 'Fab' in c or 'Fábrica' in c or 'Fabrica' in c), None)
    col_prod_est = next((c for c in df_estoque.columns if 'Desc. Prod' in c or 'Cod. | Desc.' in c), None)
    col_tot_est = next((c for c in df_estoque.columns if 'Total' in c or 'Estoque' in c), None)

    df_estoque = df_estoque[[col_fab_est, col_prod_est, col_tot_est]]
    df_estoque.columns = ['Fabrica', 'Produto', 'Estoque_Livre']
    
    df_estoque['Fabrica'] = df_estoque['Fabrica'].ffill()
    df_estoque = df_estoque.dropna(subset=['Produto'])
    df_estoque = df_estoque[~df_estoque['Fabrica'].astype(str).str.contains('Total', na=False, case=False)]
    df_estoque = df_estoque[~df_estoque['Produto'].astype(str).str.contains('Total', na=False, case=False)]
    df_estoque['Estoque_Livre'] = pd.to_numeric(df_estoque['Estoque_Livre'], errors='coerce').fillna(0)

    df_estoque['Nome_Limpo'] = df_estoque['Produto'].apply(limpar_nome_produto)

    # ==========================================
    # TRATAMENTO DA ABA: PRODUÇÃO
    # ==========================================
    df_prod_raw = pd.read_excel(caminho_arquivo, sheet_name='Produção', header=None)
    
    linha_cabecalho_prod = 0
    for i in range(15):
        if any('Desc. Prod' in str(val) or 'Cod. | Desc.' in str(val) for val in df_prod_raw.iloc[i].tolist()):
            linha_cabecalho_prod = i
            break
            
    df_prod = df_prod_raw.iloc[linha_cabecalho_prod + 1:].copy()
    df_prod.columns = df_prod_raw.iloc[linha_cabecalho_prod].astype(str).str.strip()
    
    # Mapeamento flexível das colunas da Produção
    col_fab_p = next((c for c in df_prod.columns if 'Fab' in c or 'Fábrica' in c or 'Fabrica' in c), None)
    col_prod_p = next((c for c in df_prod.columns if 'Desc. Prod' in c or 'Cod. | Desc.' in c), None)

    df_prod[col_fab_p] = df_prod[col_fab_p].ffill()
    df_prod = df_prod.dropna(subset=[col_prod_p])
    df_prod = df_prod[~df_prod[col_fab_p].astype(str).str.contains('Total', na=False, case=False)]
    df_prod = df_prod[~df_prod[col_prod_p].astype(str).str.contains('Total', na=False, case=False)]
    
    idx_prod = list(df_prod.columns).index(col_prod_p)
    colunas_datas_brutas = list(df_prod.columns)[idx_prod + 1:]
    
    # Adicionada a regra para ignorar a nova coluna "Grand Total"
    colunas_datas = [c for c in colunas_datas_brutas if str(c).strip().lower() not in ['data', 'nan', 'total', 'none', 'grand total']]
    
    df_prod_melt = pd.melt(df_prod, 
                           id_vars=[col_fab_p, col_prod_p], 
                           value_vars=colunas_datas, 
                           var_name='Data_Producao', 
                           value_name='Qtd_Produzida')
    
    df_prod_melt.rename(columns={col_fab_p: 'Fabrica', col_prod_p: 'Produto'}, inplace=True)
    
    df_prod_melt['Qtd_Produzida'] = pd.to_numeric(df_prod_melt['Qtd_Produzida'], errors='coerce')
    df_prod_melt = df_prod_melt.dropna(subset=['Qtd_Produzida'])
    df_prod_melt = df_prod_melt[df_prod_melt['Qtd_Produzida'] > 0]
    
    df_prod_melt['Data_Producao'] = df_prod_melt['Data_Producao'].apply(parse_data)
    df_prod_melt = df_prod_melt.dropna(subset=['Data_Producao'])

    df_prod_melt['Nome_Limpo'] = df_prod_melt['Produto'].apply(limpar_nome_produto)

    return df_estoque, df_prod_melt


# --- 2. INTERFACE DO STREAMLIT ---
st.title("📦 Painel Estoque e Produção")

# --- BOTÃO LATERAL PARA ATUALIZAÇÃO MANUAL ---
with st.sidebar:
    st.markdown("### Sincronização")
    st.write("O painel atualiza sozinho a cada 5 minutos. Clique abaixo se precisar de atualizar imediatamente após alterar no Drive.")
    if st.button("🔄 Puxar Dados do Drive Agora"):
        st.cache_data.clear() # Limpa a memória e obriga o Python a ir ao Google Drive
        st.success("Painel atualizado!")

# --- CONEXÃO COM O GOOGLE DRIVE ---
# O ID que copiou do seu Google Drive
id_do_ficheiro = "10tFQQr-iRRXOdZb26wb2riXByjOmtZuj" 
url_excel = f"https://drive.google.com/uc?export=download&id={id_do_ficheiro}"

try:
    df_estoque, df_prod = carregar_dados(url_excel)
    
    lista_nomes_limpos = pd.concat([df_estoque['Nome_Limpo'], df_prod['Nome_Limpo']]).dropna().unique().tolist()
    lista_nomes_limpos.sort()
    
    mapa_pesquisa = {}
    for nome in lista_nomes_limpos:
        cods_est = df_estoque[df_estoque['Nome_Limpo'] == nome]['Produto'].apply(extrair_codigo).unique()
        cods_prod = df_prod[df_prod['Nome_Limpo'] == nome]['Produto'].apply(extrair_codigo).unique()
        
        str_est = " / ".join(cods_est) if len(cods_est) > 0 else "---"
        str_prod = " / ".join(cods_prod) if len(cods_prod) > 0 else "---"
        
        string_visual = f"{str_est} / {str_prod} - {nome}"
        mapa_pesquisa[string_visual] = nome
    
    st.subheader("🔍 Pesquise o Produto")
    
    produto_selecionado_visual = st.selectbox(
        "Pesquise digitando o Código (Estoque/Produção) ou o Nome da cerveja:", 
        options=list(mapa_pesquisa.keys()),
        index=None,
        placeholder="Ex: 98209 ou Stella Artois..."
    )
    
    if produto_selecionado_visual:
        produto_selecionado = mapa_pesquisa[produto_selecionado_visual]
        
        st.markdown(f"### Análise para: **{produto_selecionado_visual}**")
        
        estoque_filtrado = df_estoque[df_estoque['Nome_Limpo'] == produto_selecionado]
        prod_filtrada = df_prod[df_prod['Nome_Limpo'] == produto_selecionado]
        
        col1, col2 = st.columns(2)
        
        # --- COLUNA 1: ESTOQUE ---
        with col1:
            st.info("📊 **Estoque Atual Disponível (Fábrica)**")
            if not estoque_filtrado.empty:
                resumo_estoque = estoque_filtrado.groupby('Fabrica')['Estoque_Livre'].sum().reset_index()
                
                resumo_estoque['Ordem_Fab'] = resumo_estoque['Fabrica'].apply(prioridade_fabrica)
                resumo_estoque = resumo_estoque.sort_values(
                    by=['Ordem_Fab', 'Estoque_Livre'], 
                    ascending=[True, False] 
                ).drop(columns=['Ordem_Fab'])
                
                resumo_estoque_disp = resumo_estoque.copy()
                resumo_estoque_disp['Estoque_Livre'] = resumo_estoque_disp['Estoque_Livre'].apply(
                    lambda x: f"{int(x):,} hl".replace(',', '.')
                )
                
                tabela_estoque_colorida = resumo_estoque_disp.style.apply(destacar_fabricas, axis=1)
                st.dataframe(tabela_estoque_colorida, use_container_width=True, hide_index=True)
            else:
                st.warning("Sem estoque livre no momento.")

        # --- COLUNA 2: PRODUÇÃO (MATRIZ) ---
        with col2:
            st.success("🏭 **Matriz de Produções Programadas**")
            if not prod_filtrada.empty:
                pivot_prod = prod_filtrada.pivot_table(
                    index='Fabrica',
                    columns='Data_Producao',
                    values='Qtd_Produzida',
                    aggfunc='sum'
                ).fillna(0)
                
                pivot_prod.columns = [col.strftime('%d/%m') if isinstance(col, pd.Timestamp) else col for col in pivot_prod.columns]
                pivot_prod = pivot_prod.reset_index()
                
                pivot_prod['Ordem_Fab'] = pivot_prod['Fabrica'].apply(prioridade_fabrica)
                pivot_prod = pivot_prod.sort_values(
                    by=['Ordem_Fab', 'Fabrica'],
                    ascending=[True, True]
                ).drop(columns=['Ordem_Fab'])
                
                for col in pivot_prod.columns:
                    if col != 'Fabrica':
                        pivot_prod[col] = pivot_prod[col].apply(
                            lambda x: f"{int(x):,}".replace(',', '.') if x > 0 else "-"
                        )
                
                tabela_prod_colorida = pivot_prod.style.apply(destacar_fabricas, axis=1)
                st.dataframe(tabela_prod_colorida, use_container_width=True, hide_index=True)
            else:
                st.warning("Nenhuma produção programada encontrada para este produto.")

except Exception as e:
    st.error(f"Erro ao processar os dados do Google Drive. Detalhe: {e}")
