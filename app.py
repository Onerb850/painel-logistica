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

# --- 1. FUNÇÕES DE LIMPEZA DOS DADOS E FILTRO DE FÁBRICAS (COM BLINDAGEM ANTI-ERRO) ---
@st.cache_data(ttl=300) 
def carregar_dados(caminho_arquivo):
    
    # FILTRO: Apenas as fábricas solicitadas em todos os visuais
    fabricas_alvo = ['pernambuco', 'aquiraz', 'teresina', 'maranhão', 'maranhao', 'fonte da mata']
    pattern_fabricas = '|'.join(fabricas_alvo)

    # Função auxiliar interna para destrinchar o Layout Compacto do Excel
    def classificar_linha(val):
        val_str = str(val).lower()
        if '|' in val_str:
            return 'Produto'
        if 'f.' in val_str or 'cdr' in val_str or any(f in val_str for f in fabricas_alvo):
            return 'Fabrica'
        return 'Ignorar'

    # ==========================================
    # TRATAMENTO DA ABA: ESTOQUE LIVRE
    # ==========================================
    df_est_raw = pd.read_excel(caminho_arquivo, sheet_name='Estoque Livre', header=None)
    
    # Procura onde está o cabeçalho real, independentemente do formato
    linha_cabecalho_est = 0
    for i in range(15):
        linha_atual = str(df_est_raw.iloc[i].tolist()).lower()
        if 'row labels' in linha_atual or 'rótulos' in linha_atual or 'desc. prod' in linha_atual or 'cod.' in linha_atual:
            linha_cabecalho_est = i
            break
            
    df_estoque = df_est_raw.iloc[linha_cabecalho_est + 1:].copy()
    df_estoque.columns = df_est_raw.iloc[linha_cabecalho_est].astype(str).str.strip()
    
    # DEFESA 1: Lendo o formato "Compacto" (Tudo na coluna Row Labels)
    if 'Row Labels' in df_estoque.columns or 'Rótulos de Linha' in df_estoque.columns:
        col_mista = 'Row Labels' if 'Row Labels' in df_estoque.columns else 'Rótulos de Linha'
        col_tot = next((c for c in df_estoque.columns if 'Estoque' in c or 'Total' in c), df_estoque.columns[1])
        
        df_estoque['Tipo'] = df_estoque[col_mista].apply(classificar_linha)
        df_estoque['Fabrica'] = df_estoque.apply(lambda row: row[col_mista] if row['Tipo'] == 'Fabrica' else None, axis=1).ffill()
        df_estoque = df_estoque[df_estoque['Tipo'] == 'Produto']
        df_estoque = df_estoque.rename(columns={col_mista: 'Produto', col_tot: 'Estoque_Livre'})
        
    # DEFESA 2: Lendo o formato "Tabular" normal (Versões antigas)
    else:
        col_fab = next((c for c in df_estoque.columns if 'Fab' in c or 'Fábrica' in c or 'Fabrica' in c), None)
        col_prod = next((c for c in df_estoque.columns if 'Desc. Prod' in c or 'Cod. | Desc.' in c), None)
        col_tot = next((c for c in df_estoque.columns if 'Total' in c or 'Estoque' in c), None)
        df_estoque = df_estoque.rename(columns={col_fab: 'Fabrica', col_prod: 'Produto', col_tot: 'Estoque_Livre'})
        df_estoque['Fabrica'] = df_estoque['Fabrica'].ffill()

    # Aplica os filtros logísticos
    df_estoque = df_estoque[['Fabrica', 'Produto', 'Estoque_Livre']].dropna(subset=['Produto'])
    df_estoque = df_estoque[df_estoque['Fabrica'].astype(str).str.lower().str.contains(pattern_fabricas, na=False)]
    df_estoque['Estoque_Livre'] = pd.to_numeric(df_estoque['Estoque_Livre'], errors='coerce').fillna(0)
    df_estoque['Nome_Limpo'] = df_estoque['Produto'].apply(limpar_nome_produto)

    # ==========================================
    # TRATAMENTO DA ABA: PRODUÇÃO
    # ==========================================
    df_prod_raw = pd.read_excel(caminho_arquivo, sheet_name='Produção', header=None)
    
    linha_cabecalho_prod = 0
    for i in range(15):
        linha_atual = str(df_prod_raw.iloc[i].tolist()).lower()
        if 'row labels' in linha_atual or 'rótulos' in linha_atual or 'desc. prod' in linha_atual or 'cod.' in linha_atual:
            linha_cabecalho_prod = i
            break
            
    df_prod = df_prod_raw.iloc[linha_cabecalho_prod + 1:].copy()
    df_prod.columns = df_prod_raw.iloc[linha_cabecalho_prod].astype(str).str.strip()
    
    # DEFESA 1: Lendo o formato "Compacto"
    if 'Row Labels' in df_prod.columns or 'Rótulos de Linha' in df_prod.columns:
        col_mista = 'Row Labels' if 'Row Labels' in df_prod.columns else 'Rótulos de Linha'
        
        df_prod['Tipo'] = df_prod[col_mista].apply(classificar_linha)
        df_prod['Fabrica'] = df_prod.apply(lambda row: row[col_mista] if row['Tipo'] == 'Fabrica' else None, axis=1).ffill()
        df_prod = df_prod[df_prod['Tipo'] == 'Produto']
        df_prod = df_prod.rename(columns={col_mista: 'Produto'})
        
        colunas_datas = [c for c in df_prod.columns if str(c).strip().lower() not in ['produto', 'tipo', 'fabrica', 'nan', 'total', 'none', 'grand total', 'column labels']]
        
    # DEFESA 2: Lendo o formato "Tabular" normal
    else:
        col_fab = next((c for c in df_prod.columns if 'Fab' in c or 'Fábrica' in c or 'Fabrica' in c), None)
        col_prod = next((c for c in df_prod.columns if 'Desc. Prod' in c or 'Cod. | Desc.' in c), None)
        df_prod = df_prod.rename(columns={col_fab: 'Fabrica', col_prod: 'Produto'})
        df_prod['Fabrica'] = df_prod['Fabrica'].ffill()
        
        idx_prod = list(df_prod.columns).index('Produto')
        colunas_datas = [c for c in list(df_prod.columns)[idx_prod + 1:] if str(c).strip().lower() not in ['data', 'nan', 'total', 'none', 'grand total']]

    # Aplica os filtros logísticos e converte datas
    df_prod = df_prod.dropna(subset=['Produto'])
    df_prod = df_prod[df_prod['Fabrica'].astype(str).str.lower().str.contains(pattern_fabricas, na=False)]
    
    df_prod_melt = pd.melt(df_prod, 
                           id_vars=['Fabrica', 'Produto'], 
                           value_vars=colunas_datas, 
                           var_name='Data_Producao', 
                           value_name='Qtd_Produzida')
    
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
        st.cache_data.clear() 
        st.success("Painel atualizado!")

# --- CONEXÃO COM O GOOGLE DRIVE ---
id_do_ficheiro = "10tFQQr-iRRXOdZb26wb2riXByjOmtZuj" 
url_excel = f"https://drive.google.com/uc?export=download&id={id_do_ficheiro}"

try:
    df_estoque, df_prod = carregar_dados(url_excel)
    
    # --- SISTEMA DE ABAS ---
    aba_pesquisa, aba_oportunidades = st.tabs(["🔍 Pesquisa por Produto", "🚀 Oportunidades de Puxada"])
    
    # ==========================================
    # ABA 1: PESQUISA ESPECÍFICA
    # ==========================================
    with aba_pesquisa:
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
        
        st.subheader("Pesquise o Produto")
        
        produto_selecionado_visual = st.selectbox(
            "Digite o Código (Estoque/Produção) ou o Nome da cerveja:", 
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
            
            with col1:
                st.info("📊 **Estoque Atual Disponível (Fábrica)**")
                if not estoque_filtrado.empty:
                    resumo_estoque = estoque_filtrado.groupby('Fabrica')['Estoque_Livre'].sum().reset_index()
                    resumo_estoque = resumo_estoque.sort_values(by=['Estoque_Livre'], ascending=[False]) 
                    
                    resumo_estoque_disp = resumo_estoque.copy()
                    resumo_estoque_disp['Estoque_Livre'] = resumo_estoque_disp['Estoque_Livre'].apply(
                        lambda x: f"{int(x):,} hl".replace(',', '.')
                    )
                    
                    st.dataframe(resumo_estoque_disp, use_container_width=True, hide_index=True)
                else:
                    st.warning("Sem registro de estoque para este produto nas fábricas selecionadas.")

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
                    
                    for col in pivot_prod.columns:
                        if col != 'Fabrica':
                            pivot_prod[col] = pivot_prod[col].apply(
                                lambda x: f"{int(x):,}".replace(',', '.') if x > 0 else "-"
                            )
                    
                    st.dataframe(pivot_prod, use_container_width=True, hide_index=True)
                else:
                    st.warning("Nenhuma produção programada encontrada para este produto nas fábricas selecionadas.")

    # ==========================================
    # ABA 2: OPORTUNIDADES DE PUXADA (MAIORES ESTOQUES)
    # ==========================================
    with aba_oportunidades:
        st.subheader("Monitoramento de Oportunidades")
        st.write("Aqui você visualiza rapidamente os produtos com maior volume de estoque disponível nas fábricas focais.")
        
        # Agrupa pelo código original completo + fábrica
        df_oportunidades = df_estoque.groupby(['Fabrica', 'Produto'])['Estoque_Livre'].sum().reset_index()
        
        # Filtra apenas volumes maiores que 100 hl
        df_oportunidades = df_oportunidades[df_oportunidades['Estoque_Livre'] > 100]
        
        lista_fabs_disp = sorted(df_oportunidades['Fabrica'].unique())
        fab_oportunidade = st.selectbox(
            "Filtre por uma Fábrica específica (ou deixe em 'Todas'):", 
            options=["Todas as Fábricas"] + lista_fabs_disp
        )
        
        if fab_oportunidade != "Todas as Fábricas":
            df_oportunidades = df_oportunidades[df_oportunidades['Fabrica'] == fab_oportunidade]
            
        df_oportunidades = df_oportunidades.sort_values(by='Estoque_Livre', ascending=False)
        
        # Renomeia e formata para a visualização limpa
        df_oportunidades.rename(columns={'Produto': 'Produto (Código | Descrição)', 'Estoque_Livre': 'Volume Disponível (hl)'}, inplace=True)
        df_oportunidades_disp = df_oportunidades.copy()
        
        df_oportunidades_disp['Volume Disponível (hl)'] = df_oportunidades_disp['Volume Disponível (hl)'].apply(
            lambda x: f"{int(x):,}".replace(',', '.')
        )
        
        st.dataframe(df_oportunidades_disp, use_container_width=True, hide_index=True)

except Exception as e:
    st.error(f"Erro ao processar os dados do Google Drive. Detalhe: {e}")
