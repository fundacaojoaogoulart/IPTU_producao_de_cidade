import pandas as pd
import unicodedata
import json
import plotly.express as px
import numpy as np
import os # Usado para verificar se o arquivo existe

print("Iniciando a criação do mapa interativo...")

# --- 1. Função de Normalização ---
def normalize_string(s):
    """
    Converte para minúsculas, remove acentos e caracteres especiais
    para padronizar os nomes dos bairros.
    """
    if not isinstance(s, str):
        return s
    s = s.lower().strip()
    # Remove acentos (NFD descompõe, Mn filtra marcas não-espaçadas)
    s = ''.join(c for c in unicodedata.normalize('NFD', s)
              if unicodedata.category(c) != 'Mn')
    return s

# --- 2. Carregar e Combinar Dados do Excel ---

# Nome do seu arquivo Excel único
excel_file = 'esforco_fiscal_por_ano_v2.xlsx' 
all_data = []

print(f"Tentando carregar o arquivo: {excel_file}")

# Verificar se o arquivo existe
if not os.path.exists(excel_file):
    print(f"Erro: Arquivo '{excel_file}' não encontrado.")
    print("Por favor, verifique se o script está na mesma pasta do arquivo Excel.")
else:
    try:
        # sheet_name=None lê TODAS as abas (sheets) em um dicionário
        all_sheets = pd.read_excel(excel_file, sheet_name=None)
        print(f"Arquivo Excel lido com sucesso. Encontradas {len(all_sheets)} abas.")

        for sheet_name, df in all_sheets.items():
            # sheet_name é o nome da aba (ex: "2014", "2015")
            try:
                # Tenta converter o nome da aba para um ano (int)
                year = int(sheet_name) 
                df['ano'] = year # Adiciona a coluna 'ano'
                all_data.append(df)
                print(f"Aba '{sheet_name}' (Ano {year}) processada.")
            except ValueError:
                # Ignora abas que não têm um ano como nome (ex: "Instruções")
                print(f"Ignorando aba '{sheet_name}' (não parece ser um ano).")
    
    except Exception as e:
        print(f"Erro ao ler o arquivo Excel: {e}")
        print("Verifique se o arquivo não está corrompido e se a biblioteca 'openpyxl' está instalada.")

if not all_data:
    print("Nenhum dado foi carregado das abas. Abortando.")
else:
    # Combina todos os dataframes de cada aba em um só
    df_total = pd.concat(all_data, ignore_index=True)
    print("Todas as abas do Excel foram combinadas.")

    # Verificar se a coluna 'esforco_fiscal (parcelado)' existe
    if 'esforco_fiscal (parcelado)' not in df_total.columns:
        print("Erro: A coluna 'esforco_fiscal (parcelado)' não foi encontrada nos dados combinados.")
        print("Colunas disponíveis:", df_total.columns)
    else:
        print("Coluna 'esforco_fiscal (parcelado)' encontrada.")
        
        # Limpar os dados para o mapa
        df_total['esforco_fiscal (parcelado)'] = pd.to_numeric(df_total['esforco_fiscal (parcelado)'], errors='coerce')
        
        # Remover valores infinitos (divisão por zero)
        df_total.replace([np.inf, -np.inf], np.nan, inplace=True)
        
        # Filtrar dados nulos na coluna chave (necessário para o Plotly)
        df_total_mapa = df_total.dropna(subset=['bairro_norm', 'esforco_fiscal (parcelado)', 'ano'])
        
        # Ordenar por ano para o slider funcionar corretamente
        df_total_mapa = df_total_mapa.sort_values(by='ano')
        # Garantir que 'ano' seja tratado como string para o slider
        df_total_mapa['ano'] = df_total_mapa['ano'].astype(str)

        print("Dados de esforço fiscal preparados.")

        # --- 3. Carregar e Preparar GeoJSON ---
        geojson_file = 'Limite_de_Bairros_limpo.geojson'
        try:
            with open(geojson_file, 'r', encoding='utf-8') as f:
                geojson_data = json.load(f)
            print("GeoJSON carregado.")

            # Normalizar nomes dos bairros no GeoJSON
            count_features = 0
            for feature in geojson_data['features']:
                if 'nome' in feature['properties']:
                    nome_original = feature['properties']['nome']
                    nome_normalizado = normalize_string(nome_original)
                    feature['properties']['bairro_norm'] = nome_normalizado
                    count_features += 1
                else:
                    print("Feature sem propriedade 'nome' encontrada.")
            
            print(f"{count_features} features do GeoJSON foram normalizadas.")

            # --- 4. Calcular Valores para o Mapa ---
            center_lat = -22.9068
            center_lon = -43.1729
            
            # Definir a escala de cor (min e max) usando quantil
            min_val = df_total_mapa['esforco_fiscal (parcelado)'].quantile(0.01)
            max_val = df_total_mapa['esforco_fiscal (parcelado)'].quantile(0.99)
            
            if pd.isna(min_val) or pd.isna(max_val) or min_val == max_val:
                min_val = 0
                max_val = 1
                
            print(f"Range de cor (quantil 1%-99%): {min_val} a {max_val}")

            # --- 5. Gerar o Mapa com Plotly ---
            print("Gerando o mapa com Plotly Express...")
            fig = px.choropleth_mapbox(
                df_total_mapa,
                geojson=geojson_data,
                locations='bairro_norm',                # Coluna do DataFrame
                featureidkey='properties.bairro_norm',  # Chave no GeoJSON
                color='esforco_fiscal (parcelado)',     # Coluna para a cor
                animation_frame='ano',                  # Coluna para o slider de tempo
                
                color_continuous_scale="Viridis",
                range_color=(min_val, max_val),
                mapbox_style="carto-positron",
                center={"lat": center_lat, "lon": center_lon},
                zoom=9,
                
                hover_name='bairro',
                hover_data={
                    'bairro_norm': False,
                    'ano': False,
                    'esforco_fiscal (parcelado)': ':.4f'
                },
                labels={'esforco_fiscal (parcelado)': 'Esforço Fiscal (Parcelado)'}
            )

            fig.update_layout(
                title_text='Mapa Interativo: Esforço Fiscal (Parcelado) por Bairro e Ano',
                margin={"r":0,"t":40,"l":0,"b":0}
            )

            # Salvar o mapa como HTML
            output_html = "mapa_esforco_fiscal_interativo.html"
            fig.write_html(output_html)
            print(f"Mapa salvo com sucesso como '{output_html}'")

        except FileNotFoundError:
            print(f"Erro: Arquivo GeoJSON não encontrado em '{geojson_file}'")
            print("Por favor, certifique-se de que ele está na mesma pasta do script.")
        except Exception as e:
            print(f"Ocorreu um erro inesperado durante a criação do mapa: {e}")