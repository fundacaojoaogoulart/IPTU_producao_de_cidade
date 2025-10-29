import pandas as pd
import unicodedata
import re
import numpy as np
import os

# Função para normalizar os nomes dos bairros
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

# --- 1. Carregar e Preparar Dados de IPTU ---

iptu_file = 'base/arrecadacao_iptu_tipologia_e_bairro.xlsx'
print(f"Carregando arquivo IPTU: {iptu_file}")

try:
    df_iptu_raw = pd.read_excel(iptu_file) 
    print("Colunas do arquivo IPTU:", df_iptu_raw.columns)
    
    # ALTERAÇÃO 1: Incluir a coluna 'qtd' na seleção
    df_iptu = df_iptu_raw[['bairro', 'ano', 'iptu', 'qtd']].copy()
    
    # Converter colunas numéricas, tratando erros
    df_iptu['iptu'] = pd.to_numeric(df_iptu['iptu'], errors='coerce').fillna(0)
    df_iptu['qtd'] = pd.to_numeric(df_iptu['qtd'], errors='coerce').fillna(0) # Adicionado para 'qtd'
    df_iptu['ano'] = pd.to_numeric(df_iptu['ano'], errors='coerce')
    
    # Remover linhas onde 'bairro' or 'ano' são nulos
    df_iptu = df_iptu.dropna(subset=['bairro', 'ano'])
    
    # Aplicar normalização do nome do bairro
    df_iptu['bairro_norm'] = df_iptu['bairro'].apply(normalize_string)
    
    print("Dados de IPTU (com QTD) carregados e preparados.")

except Exception as e:
    print(f"Erro ao carregar ou processar o arquivo IPTU {iptu_file}: {e}")
    df_iptu = pd.DataFrame(columns=['bairro', 'ano', 'iptu', 'qtd', 'bairro_norm']) # Dataframe vazio


# --- 2. Iterar por Ano, Carregar Renda, Calcular e Salvar ---

anos = range(2014, 2025)
renda_excel_file = 'base/renda_media_per_capita.xlsx'
output_excel_file = 'esforco_fiscal_por_ano_v2.xlsx' # Novo nome de arquivo para não sobrescrever

if df_iptu.empty and 'df_iptu' in locals():
     print("Não foi possível carregar os dados de IPTU. A análise não pode continuar.")
else:
    with pd.ExcelWriter(output_excel_file, engine='xlsxwriter') as writer:
        print(f"Iniciando processamento. Arquivo de saída: {output_excel_file}")
        print(f"Lendo dados de renda de: {renda_excel_file}")

        for ano in anos:
            print(f"\n--- Processando Ano: {ano} ---")
            
            try:
                # Carregar dados de renda da aba correta
                df_renda_raw = pd.read_excel(
                    renda_excel_file, 
                    sheet_name=str(ano),
                    header=0
                )
                
                if 'Bairro' not in df_renda_raw.columns or 'Renda média ajustada' not in df_renda_raw.columns:
                    print(f"Colunas 'Bairro' ou 'Renda média ajustada' não encontradas na aba '{ano}'. Pulando ano {ano}.")
                    continue

                df_renda = df_renda_raw[['Bairro', 'Renda média ajustada']].copy()
                df_renda.columns = ['bairro', 'renda_media_ajustada']
                
                df_renda['renda_media_ajustada'] = pd.to_numeric(df_renda['renda_media_ajustada'], errors='coerce').fillna(0)
                df_renda = df_renda.dropna(subset=['bairro'])
                df_renda['bairro_norm'] = df_renda['bairro'].apply(normalize_string)
                df_renda = df_renda.drop_duplicates(subset=['bairro_norm'])
                
                # --- 3. Processar IPTU para o Ano Corrente ---
                
                df_iptu_ano = df_iptu[df_iptu['ano'] == ano]
                
                # ALTERAÇÃO 2: Agrupar e somar 'iptu' e 'qtd'
                iptu_agrupado = df_iptu_ano.groupby('bairro_norm')[['iptu', 'qtd']].sum().reset_index()
                iptu_agrupado.columns = ['bairro_norm', 'iptu_total_ano', 'qtd_total']
                
                # --- 4. Juntar Renda e IPTU ---
                
                df_merged = pd.merge(
                    df_renda,
                    iptu_agrupado,
                    on='bairro_norm',
                    how='left'
                )
                
                # Preencher com 0 bairros que não têm dados de IPTU/QTD
                df_merged['iptu_total_ano'] = df_merged['iptu_total_ano'].fillna(0)
                df_merged['qtd_total'] = df_merged['qtd_total'].fillna(0)
                
                # --- 5. Calcular Índice "Esforço Fiscal" ---
                
                # ALTERAÇÃO 3: Nova fórmula
                
                # Calcular o "IPTU médio por QTD" primeiro
                # (iptu_total_ano / qtd_total)
                df_merged['iptu_medio_por_qtd'] = df_merged['iptu_total_ano'] / df_merged['qtd_total']
                
                # Lidar com divisão por zero (caso qtd_total seja 0)
                df_merged['iptu_medio_por_qtd'] = df_merged['iptu_medio_por_qtd'].replace([np.inf, -np.inf], np.nan)
                
                # Agora, calcular o índice final
                # renda_media_ajustada / (iptu_medio_por_qtd)
                df_merged['esforco_fiscal'] = (df_merged['iptu_medio_por_qtd'] / df_merged['renda_media_ajustada']) * 100
                
                # Lidar com divisão por zero (caso iptu_medio_por_qtd seja 0 ou NaN)
                df_merged['esforco_fiscal'] = df_merged['esforco_fiscal'].replace([np.inf, -np.inf], np.nan)
                
                # --- 6. Salvar no Excel ---
                
                # ALTERAÇÃO 4: Adicionar novas colunas ao output
                output_cols = [
                    'bairro',
                    'bairro_norm',
                    'renda_media_ajustada',
                    'iptu_total_ano',
                    'qtd_total',        
                    'iptu_medio_por_qtd',
                    'esforco_fiscal'
                ]
                df_final_ano = df_merged[output_cols]
                
                df_final_ano.to_excel(writer, sheet_name=str(ano), index=False)
                
                print(f"Dados do ano {ano} processados e adicionados à planilha.")

            except Exception as e:
                if "No sheet named" in str(e):
                    print(f"Aba '{ano}' não encontrada no arquivo {renda_excel_file}. Pulando ano {ano}.")
                else:
                    print(f"Erro ao processar a aba '{ano}': {e}")

    print(f"\nProcessamento concluído. O arquivo '{output_excel_file}' foi gerado com sucesso.")