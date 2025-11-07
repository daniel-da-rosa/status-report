import streamlit as st
import pandas as pd
import altair as alt
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Inches
import io

# --- 0. Definições de Cores e Ordem ---

# Cores para Status (Concluído, Em Andamento, Não Iniciado)
domain_status = ["Concluído", "Em Andamento", "Não Iniciado"]
range_status = ["#0C0F3D", "#2998D9", "#FFA500"] # Azul, amarelo, azul claro

# Cores para Horas (Horas Entregues, Saldo)
domain_horas = ["Horas Entregues", "Saldo"]
range_horas = ["#4682B4", "#8FBC8F"] # Azul Aço, Verde Mar

# Mapas de ordenação para forçar a ordem de empilhamento
status_sort_map = { "Concluído": 1, "Em Andamento": 2, "Não Iniciado": 3 }
horas_sort_map = { "Horas Entregues": 1, "Saldo": 2 }

# Caminho para o template
TEMPLATE_PATH = "./templates/Modelo_status_report.docx" 


# --- 1. Funções de Processamento de Dados ---

def get_status_agregado(row):
    """Categoriza o status de uma atividade para os gráficos empilhados."""
    if row['Concluído'] == 'SIM':
        return 'Concluído'
    if row['Concluído'] == 'NÃO' and row['Situação'] == 'OK':
        return 'Não Iniciado'
    return 'Em Andamento'

@st.cache_data
def carregar_dados_excel(arquivo_excel):
    """
    Carrega dados do Excel e CRIA AS LINHAS DE 'ACOMPANHAMENTO' (Intervalo).
    """
    try:
        # 1.1 Ler KPIs da aba PROJETO (Linhas 1-8)
        df_projeto_kpi = pd.read_excel(arquivo_excel, 
                                     sheet_name="PROJETO", 
                                     header=None, 
                                     nrows=8)
        df_projeto = df_projeto_kpi.set_index(0)[1].to_dict()

        # 1.2 Ler dados do Gantt da aba PROJETO (Linhas 9-15+, Colunas A,B,C)
        df_gantt = pd.read_excel(arquivo_excel, 
                                 sheet_name="PROJETO", 
                                 header=None, 
                                 skiprows=8, # Pula as primeiras 8 linhas (KPIs)
                                 usecols="A:C") # Usa apenas colunas A, B, C
        df_gantt.columns = ['Fase', 'Inicio', 'Fim']
        df_gantt = df_gantt.dropna(subset=['Fase', 'Inicio', 'Fim'])
        
        # Limpeza de datas
        df_gantt['Inicio'] = pd.to_datetime(df_gantt['Inicio'], errors='coerce')
        df_gantt['Fim'] = df_gantt['Fim'].astype(str).str.replace(r'(\d{2}/\d{2})(\d{4})', r'\1/\2', regex=True)
        df_gantt['Fim'] = pd.to_datetime(df_gantt['Fim'], errors='coerce', dayfirst=True)
        df_gantt = df_gantt.dropna(subset=['Inicio', 'Fim'])
        
        df_gantt = df_gantt.sort_values(by='Inicio').reset_index(drop=True)

        # *** Criar linhas de "Acompanhamento" ***
        new_rows = []
        for i in range(len(df_gantt)):
            fase_atual = df_gantt.iloc[i]
            new_rows.append(fase_atual.to_dict())
            
            if i < len(df_gantt) - 1:
                fase_seguinte = df_gantt.iloc[i+1]
                fim_atual = fase_atual['Fim']
                inicio_seguinte = fase_seguinte['Inicio']
                
                if inicio_seguinte > fim_atual:
                    new_rows.append({
                        'Fase': 'Acompanhamento', # RENOMEADO DE 'INTERVALO'
                        'Inicio': fim_atual,
                        'Fim': inicio_seguinte
                    })
        
        df_gantt_final = pd.DataFrame(new_rows)
        
        # 1.3 Carregar as outras abas
        df_atividade = pd.read_excel(arquivo_excel, sheet_name="ATIVIDADE")
        df_areas = pd.read_excel(arquivo_excel, sheet_name="AREAS")
        df_pontos_atencao = pd.read_excel(arquivo_excel, sheet_name="PONTOS_ATENCAO")
        df_riscos = pd.read_excel(arquivo_excel, sheet_name="RISCOS")
        
        # 1.4 Criar a coluna de Status Agregado para os gráficos
        df_atividade['Status_Agregado'] = df_atividade.apply(get_status_agregado, axis=1)
        
        return df_projeto, df_gantt_final, df_atividade, df_areas, df_pontos_atencao, df_riscos
    
    except Exception as e:
        st.error(f"Ocorreu um erro ao ler o arquivo Excel: {e}")
        return None, None, None, None, None, None

def criar_grafico_geral(df_atividade):
    if df_atividade.empty: return alt.Chart(pd.DataFrame()).mark_bar()
    
    df_counts = df_atividade['Status_Agregado'].value_counts().reset_index()
    df_counts.columns = ['Status_Agregado', 'Contagem']
    
    total_contagem = df_counts['Contagem'].sum()
    if total_contagem > 0:
        df_counts['Percentual'] = df_counts['Contagem'] / total_contagem
    else:
        df_counts['Percentual'] = 0
        
    df_counts['Projeto'] = 'Evolução Geral'
    df_counts['sort_order'] = df_counts['Status_Agregado'].map(status_sort_map)

    # Lógica de posicionamento do texto
    df_counts = df_counts.sort_values('sort_order')
    df_counts['Percentual_Acumulado'] = df_counts['Percentual'].cumsum()
    df_counts['Percentual_Anterior'] = df_counts['Percentual_Acumulado'].shift(1).fillna(0)
    df_counts['Posicao_Texto'] = df_counts['Percentual_Anterior'] + (df_counts['Percentual'] / 2)
    
    # Camada de BARRAS (com size=80)
    bars = alt.Chart(df_counts).mark_bar(size=80).encode(
        x=alt.X('Contagem', stack='normalize', axis=alt.Axis(title='Percentual', format='%')),
        y=alt.Y('Projeto', axis=None),
        color=alt.Color('Status_Agregado', title='Status',
                        scale=alt.Scale(domain=domain_status, range=range_status),
                        legend=alt.Legend(orient="bottom")),
        order=alt.Order('sort_order'),
        tooltip=['Status_Agregado', 'Contagem', alt.Tooltip('Percentual', format='.1%')]
    ).properties(title='Evolução Geral do Projeto')

    # Camada de TEXTO
    text = alt.Chart(df_counts).mark_text(
        align='center',
        baseline='middle',
        fontSize=14
    ).encode(
        x=alt.X('Posicao_Texto', axis=None),
        y=alt.Y('Projeto', axis=None),
        text=alt.Text('Percentual', format='.1%'),
        color=alt.value('white') 
    )

    # Filtra o texto para exibir somente se o percentual for > 1%
    text_filtrado = text.transform_filter(
        alt.datum.Percentual > 0.01
    )

    return bars + text_filtrado

def criar_grafico_areas(df_atividade):
    if df_atividade.empty: return alt.Chart(pd.DataFrame()).mark_bar()
    
    df_area_counts = df_atividade.groupby(['AREA', 'Status_Agregado']).size().reset_index(name='Contagem')
    df_area_counts['sort_order'] = df_area_counts['Status_Agregado'].map(status_sort_map)

    # Lógica de Largura Forçada
    barra_largura = 80 
    n_areas = df_area_counts['AREA'].nunique()
    largura_total_calculada = (n_areas * barra_largura) + 40
    
    chart = alt.Chart(df_area_counts).mark_bar().encode( 
        
        # Eixo X (Horizontal) = Categoria
        x=alt.X('AREA', 
              title='Área', 
              sort=None, 
              axis=alt.Axis(labelAngle=-45),
              # Força as barras a preencherem o espaço
              scale=alt.Scale(paddingInner=0.2) 
             ),
        
        # Eixo Y (Vertical) = Valor
        y=alt.Y('Contagem', stack='normalize', axis=alt.Axis(title='Percentual', format='%')),
        
        color=alt.Color('Status_Agregado', title='Status',
                        scale=alt.Scale(domain=domain_status, range=range_status),
                        legend=alt.Legend(orient="bottom")),
        
        order=alt.Order('sort_order'),
        
        tooltip=['AREA', 'Status_Agregado', 'Contagem']
        
    ).properties(
        title='Evolução por Área',
        
        # Define a largura total do painel
        width=largura_total_calculada,
        
        # *** ESTA É A NOVA CORREÇÃO DE ALTURA ***
        height=500 
    )
    
    return chart

def criar_grafico_horas(df_projeto):
    horas_contrato = float(df_projeto.get('HORAS_CONTRATO', 0))
    horas_utilizada = float(df_projeto.get('HORAS_UTILIZADA', 0))
    saldo_horas = horas_contrato - horas_utilizada
    data = pd.DataFrame([
        {'Tipo': 'Horas Entregues', 'Horas': horas_utilizada},
        {'Tipo': 'Saldo', 'Horas': saldo_horas}
    ])
    data['Projeto'] = 'Horas'
    data['sort_order'] = data['Tipo'].map(horas_sort_map)
    
    # *** CORREÇÃO DE CONSISTÊNCIA: Adicionado size=80 ***
    chart = alt.Chart(data).mark_bar(size=80).encode(
        x=alt.X('Horas', title='Horas'),
        y=alt.Y('Projeto', axis=None),
        color=alt.Color('Tipo', title='Horas',
                        scale=alt.Scale(domain=domain_horas, range=range_horas),
                        legend=alt.Legend(orient="bottom")),
        order=alt.Order('sort_order'),
        tooltip=['Tipo', 'Horas']
    ).properties(title='Balanço de Horas')
    return chart

def criar_grafico_gantt(df_gantt_com_dummy):
    """
    Cria o cronograma como uma BARRA ÚNICA EMPILHADA.
    """
    if df_gantt_com_dummy.empty:
        return alt.Chart(pd.DataFrame()).mark_bar()

    color_fase = "#4682B4"      # Azul Aço
    color_intervalo = "#D3D3D3" # Cinza Claro

    # *** CORREÇÃO DE CONSISTÊNCIA: Adicionado size=80 ***
    chart = alt.Chart(df_gantt_com_dummy).mark_bar(size=80).encode(
        x=alt.X('Inicio:T', title='Data', axis=alt.Axis(format="%Y-%m-%d")),
        x2=alt.X2('Fim:T'),
        y=alt.Y('Projeto:N', axis=None, title=None), 
        
        color=alt.condition(
            alt.datum.Fase == 'Acompanhamento', 
            alt.value(color_intervalo),  # Cor para 'Acompanhamento'
            alt.value(color_fase)        # Cor para todas as outras fases
        ),
        
        tooltip=[
            alt.Tooltip('Fase'),
            alt.Tooltip('Inicio', format="%Y-%m-%d"),
            alt.Tooltip('Fim', format="%Y-%m-%d")
        ]
    ).properties(
        title='Cronograma das Fases do Projeto'
    ).interactive()
    
    return chart

# --- 3. Função para Gerar o Relatório DOCX ---
def gerar_relatorio_docx(projeto, atividade, areas, pontos_atencao, riscos, 
                         chart_geral, chart_areas, chart_gantt, chart_horas):
    try:
        doc = DocxTemplate(TEMPLATE_PATH)

        def salvar_chart_png(chart):
            bio = io.BytesIO()
            chart.save(bio, format='png', engine='vl-convert')
            bio.seek(0)
            return InlineImage(doc, bio, width=Inches(6))

        img_geral = salvar_chart_png(chart_geral)
        img_areas = salvar_chart_png(chart_areas)
        img_gantt = salvar_chart_png(chart_gantt)
        img_horas = salvar_chart_png(chart_horas)

        contexto = {
            'cliente_nome': projeto.get('CLIENTE'),
            'portifolio_num': projeto.get('PORTIFOLIO'),
            'projeto_num': projeto.get('PROJETO'),
            'lider_nome': projeto.get('LIDER'),
            'periodo_inicio': projeto.get('PERIODO INICIO'),
            'periodo_fim': projeto.get('PERIODO FIM'),
            
            'grafico_geral': img_geral,
            'grafico_areas': img_areas,
            'grafico_gantt': img_gantt,
            'grafico_horas': img_horas,
            
            'status_areas': areas.to_dict(orient='records'),
            'atividades_concluidas': atividade[atividade['Concluído'] == 'SIM'].to_dict(orient='records'),
            'atividades_iniciadas': atividade[atividade['Status_Agregado'] == 'Em Andamento'].to_dict(orient='records'),
            'pontos_atencao': pontos_atencao.to_dict(orient='records'),
            'riscos': riscos.to_dict(orient='records'),
        }

        doc.render(contexto)
        bio_doc = io.BytesIO()
        doc.save(bio_doc)
        return bio_doc.getvalue()

    except FileNotFoundError:
        st.error(f"ERRO: Arquivo de template '{TEMPLATE_PATH}' não encontrado.")
        st.error("Certifique-se que o caminho está correto e o arquivo existe.")
        return None
    except Exception as e:
        st.error(f"Erro ao gerar o documento DOCX: {e}")
        st.error("ERRO FATAL: Verifique se o 'Modelo_status_report.docx' existe e se TODOS os placeholders ({{ }}) e loops ({% for %}) estão corretos.")
        return None

# --- 4. Interface do Streamlit (COM SIDEBAR) ---
st.set_page_config(layout="wide")

# --- Sidebar para Upload ---
with st.sidebar:
    st.header("Configuração do Relatório")
    uploaded_file = st.file_uploader("Faça o upload do arquivo Excel 'escopo'", type=["xlsx"])
    st.info(f"O template (com placeholders {{ }}) deve estar em: '{TEMPLATE_PATH}'")


if uploaded_file is not None:
    
    df_projeto, df_gantt, df_atividade, df_areas, df_pontos_atencao, df_riscos = carregar_dados_excel(uploaded_file)

    if df_projeto is not None:
        # --- Página Principal ---
        st.title(f"Projeto: {df_projeto.get('CLIENTE', 'N/A')}")
        
        # --- Seção de KPIs ---
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Líder", df_projeto.get('LIDER', 'N/A'))
        horas_contrato = float(df_projeto.get('HORAS_CONTRATO', 0))
        horas_utilizada = float(df_projeto.get('HORAS_UTILIZADA', 0))
        saldo_horas = horas_contrato - horas_utilizada
        col3.metric("Horas Contratadas", f"{horas_contrato:.0f}")
        col4.metric("Horas Utilizadas", f"{horas_utilizada:.0f}", delta=f"{saldo_horas:.0f} restantes", delta_color="normal")

        st.divider()

        # --- Seção de Gráficos (Altair) ---
        
        chart_geral = criar_grafico_geral(df_atividade)
        chart_areas = criar_grafico_areas(df_atividade)
        
        df_gantt_com_dummy = df_gantt.copy()
        df_gantt_com_dummy['Projeto'] = 'Cronograma' 
        chart_gantt = criar_grafico_gantt(df_gantt_com_dummy)
        
        chart_horas = criar_grafico_horas(df_projeto)
        
        # Exibir os gráficos
        st.altair_chart(chart_geral, use_container_width=True)
        
        # Correto: sem use_container_width
        st.altair_chart(chart_areas) 
        
        st.altair_chart(chart_gantt, use_container_width=True)
        st.altair_chart(chart_horas, use_container_width=True) 

        st.divider()

        # --- Seção de Tabelas ---
        st.header("Detalhes do Projeto")
        tab1, tab2, tab3 = st.tabs(["Pontos de Atenção", "Riscos", "Status por Área (Detalhado)"])
        with tab1: st.dataframe(df_pontos_atencao, use_container_width=True)
        with tab2: st.dataframe(df_riscos, use_container_width=True)
        with tab3: st.dataframe(df_areas, use_container_width=True)

        st.divider()

        # --- Seção de Download ---
        st.header("Gerar Relatório Atualizado")
        
        docx_bytes = gerar_relatorio_docx(df_projeto, df_atividade, df_areas, 
                                          df_pontos_atencao, df_riscos, 
                                          chart_geral, chart_areas, chart_gantt, chart_horas)

        if docx_bytes:
            st.download_button(
                label="Baixar Relatorio_Atualizado.docx",
                data=docx_bytes,
                file_name="Relatorio_Atualizado.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
else:
    # Mensagem de boas-vindas na página principal
    st.warning("⬅️ Por favor, faça o upload do arquivo 'escopo.xlsx' na barra lateral para começar.")