"""
Script para consolidar arquivos Excel da pasta "Bases SINAPI/composicoes_analitico"

Este script:
1. Lê todos os arquivos Excel na pasta "Bases SINAPI/composicoes_analitico"
2. Para cada arquivo:
   - Extrai os últimos 7 caracteres da célula A3
   - Cria uma nova coluna com esse valor
   - Remove as 7 primeiras linhas
   - Ajusta o cabeçalho conforme a estrutura especificada
3. Consolida tudo em um único dataframe padronizado
"""

import pandas as pd
import os
import time
import threading
from pathlib import Path
from datetime import datetime, timedelta

# Tentar importar tqdm para barra de progresso
try:
    from tqdm import tqdm
    HAS_TQDM = True
except ImportError:
    HAS_TQDM = False

def ler_celula_a3(caminho_arquivo):
    """
    Lê o valor da célula A3 do arquivo Excel.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        
    Returns:
        Valor da célula A3 como string ou None
    """
    valor_a3 = None
    
    # Método 1: Tentar com openpyxl (para .xlsx)
    try:
        from openpyxl import load_workbook
        wb = load_workbook(caminho_arquivo, data_only=True, read_only=True)
        ws = wb.active
        valor_a3 = ws['A3'].value
        wb.close()
        if valor_a3 is not None:
            return str(valor_a3)
    except Exception as e:
        print(f"  AVISO: Erro ao ler A3 com openpyxl: {str(e)}")
    
    # Método 2: Ler com pandas e acessar célula específica
    try:
        # Ler apenas as primeiras linhas para acessar A3
        df_temp = pd.read_excel(caminho_arquivo, nrows=3, header=None, engine='openpyxl')
        if len(df_temp) > 2:
            valor_a3 = df_temp.iloc[2, 0]  # Linha 3 (0-indexed = 2), coluna A (0-indexed = 0)
            if pd.notna(valor_a3):
                return str(valor_a3)
    except Exception as e:
        print(f"  AVISO: Erro ao ler A3 com pandas: {str(e)}")
    
    return None


def processar_arquivo_excel(caminho_arquivo):
    """
    Processa um arquivo Excel individual conforme as especificações.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        
    Returns:
        DataFrame processado ou None em caso de erro
    """
    try:
        # 1. Ler a célula A3 antes de processar o dataframe completo
        valor_a3 = ler_celula_a3(caminho_arquivo)
        
        if valor_a3 is None:
            print(f"AVISO: Não foi possível ler a célula A3 do arquivo {os.path.basename(caminho_arquivo)}")
            valor_a3 = ""
        
        # Extrair os últimos 7 caracteres
        ultimos_7_chars = valor_a3[-7:] if len(valor_a3) >= 7 else valor_a3
        
        # 2. Ler o arquivo Excel completo
        try:
            df = pd.read_excel(caminho_arquivo, engine='openpyxl', header=None)
        except:
            df = pd.read_excel(caminho_arquivo, header=None)
        
        # 3. Ler o cabeçalho da linha 5 (antes de remover as linhas)
        # A linha 5 (0-indexed) contém os nomes das colunas
        if len(df) > 5:
            cabecalho = df.iloc[5].values
        else:
            print(f"AVISO: Arquivo {caminho_arquivo} não tem linha de cabeçalho (linha 6)")
            return None
        
        # 4. Remover as 7 primeiras linhas (linhas 0-6)
        if len(df) > 7:
            df = df.iloc[7:].reset_index(drop=True)
        else:
            print(f"AVISO: Arquivo {caminho_arquivo} tem menos de 7 linhas")
            return None
        
        # 5. Aplicar o cabeçalho (garantindo nomes únicos)
        if len(df) > 0:
            # Garantir que os nomes das colunas sejam únicos
            # Converter para lista para poder modificar
            cabecalho_lista = []
            contadores = {}
            
            for i, nome_col in enumerate(cabecalho):
                # Tratar valores NaN ou None
                if pd.isna(nome_col) or nome_col is None or str(nome_col).strip() == '':
                    nome_col = f'Coluna_{i}'
                else:
                    nome_col = str(nome_col).strip()
                
                # Se o nome já existe, adicionar sufixo numérico
                if nome_col in contadores:
                    contadores[nome_col] += 1
                    nome_col = f'{nome_col}_{contadores[nome_col]}'
                else:
                    contadores[nome_col] = 0
                
                cabecalho_lista.append(nome_col)
            
            # Definir o cabeçalho com nomes únicos
            df.columns = cabecalho_lista
        else:
            print(f"AVISO: Arquivo {caminho_arquivo} ficou vazio após remover as 7 primeiras linhas")
            return None
        
        # 6. Criar nova coluna com o valor extraído (últimos 7 caracteres de A3)
        df['Codigo_Arquivo'] = ultimos_7_chars
        
        # Adicionar nome do arquivo para rastreabilidade
        nome_arquivo = os.path.basename(caminho_arquivo)
        df['Nome_Arquivo'] = nome_arquivo
        
        print(f"[OK] Processado: {nome_arquivo} - Codigo extraido: {ultimos_7_chars}")
        
        return df
        
    except Exception as e:
        print(f"ERRO ao processar {caminho_arquivo}: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


def ajustar_colunas(df_consolidado):
    """
    Ajusta as colunas do dataframe consolidado conforme a estrutura especificada.
    
    Args:
        df_consolidado: DataFrame consolidado
        
    Returns:
        DataFrame com colunas ajustadas
    """
    # Lista de colunas esperadas (na ordem especificada)
    # Nota: 'CUSTO TOTAL' aparece duas vezes - trataremos como colunas diferentes
    colunas_esperadas = [
        'DESCRICAO DA CLASSE',
        'SIGLA DA CLASSE',
        'DESCRICAO DO TIPO 1',
        'SIGLA DO TIPO 1',
        'CODIGO DO AGRUPADOR',
        'DESCRICAO DO AGRUPADOR',
        'CODIGO DA COMPOSICAO',
        'DESCRICAO DA COMPOSICAO',
        'UNIDADE',
        'ORIGEM DE PREÇO',
        'CUSTO TOTAL',  # Primeira ocorrência
        'TIPO ITEM',
        'CODIGO ITEM',
        'DESCRIÇÃO ITEM',
        'UNIDADE ITEM',
        'ORIGEM DE PREÇO ITEM',
        'COEFICIENTE',
        'PRECO UNITARIO',
        'CUSTO TOTAL',  # Segunda ocorrência (será tratada como duplicata)
        'CUSTO MAO DE OBRA',
        '% MAO DE OBRA',
        'CUSTO MATERIAL',
        '% MATERIAL',
        'CUSTO EQUIPAMENTO',
        '% EQUIPAMENTO',
        'CUSTO SERVICOS TERCEIROS',
        '% SERVICOS TERCEIROS',
        'CUSTO OUTROS',
        '% OUTROS',
        '% ATRIBUIDO SP',
        'VINCULO'
    ]
    
    # Separar colunas de metadados das colunas de dados
    colunas_metadados = ['Codigo_Arquivo', 'Nome_Arquivo']
    colunas_dados = [col for col in df_consolidado.columns if col not in colunas_metadados]
    
    # Função para normalizar nomes de colunas
    def normalizar_nome(nome):
        if pd.isna(nome) or nome is None:
            return ""
        nome_str = str(nome).strip().upper()
        # Remover acentos e caracteres especiais para melhor correspondência
        nome_str = nome_str.replace('Ç', 'C').replace('Ã', 'A').replace('Õ', 'O')
        return nome_str
    
    # Criar mapeamento: para cada coluna esperada, encontrar a coluna original correspondente
    mapeamento_colunas = {}  # {indice_esperada: coluna_original}
    colunas_originais_usadas = set()  # Para evitar mapear a mesma coluna duas vezes
    
    for idx, col_esperada in enumerate(colunas_esperadas):
        col_esperada_norm = normalizar_nome(col_esperada)
        encontrado = False
        
        # Tentar correspondência exata primeiro
        for col_orig in colunas_dados:
            if col_orig in colunas_originais_usadas:
                continue
            col_orig_norm = normalizar_nome(col_orig)
            if col_orig_norm == col_esperada_norm:
                mapeamento_colunas[idx] = col_orig
                colunas_originais_usadas.add(col_orig)
                encontrado = True
                break
        
        # Se não encontrou correspondência exata, tentar parcial
        if not encontrado:
            for col_orig in colunas_dados:
                if col_orig in colunas_originais_usadas:
                    continue
                col_orig_norm = normalizar_nome(col_orig)
                # Verificar se o nome esperado está contido no nome original ou vice-versa
                if col_esperada_norm in col_orig_norm or col_orig_norm in col_esperada_norm:
                    # Verificar se não é uma correspondência muito genérica
                    if len(col_esperada_norm) > 3:  # Evitar correspondências muito curtas
                        mapeamento_colunas[idx] = col_orig
                        colunas_originais_usadas.add(col_orig)
                        encontrado = True
                        break
        
        if not encontrado:
            print(f"  AVISO: Coluna '{col_esperada}' (posicao {idx+1}) nao encontrada - sera criada vazia")
    
    # Criar novo dataframe com as colunas na ordem esperada
    df_ajustado = pd.DataFrame(index=df_consolidado.index)
    
    # Tratar duplicatas de 'CUSTO TOTAL' - pandas não permite nomes duplicados
    # Vamos renomear a segunda ocorrência para 'CUSTO TOTAL ITEM'
    custo_total_count = 0
    for idx, col_esperada in enumerate(colunas_esperadas):
        # Determinar o nome final da coluna (tratando duplicatas)
        if col_esperada == 'CUSTO TOTAL':
            custo_total_count += 1
            if custo_total_count == 1:
                col_esperada_final = 'CUSTO TOTAL'
            else:
                col_esperada_final = 'CUSTO TOTAL ITEM'  # Renomear segunda ocorrência
        else:
            col_esperada_final = col_esperada
        
        # Mapear dados da coluna original para a coluna esperada
        if idx in mapeamento_colunas:
            col_original = mapeamento_colunas[idx]
            df_ajustado[col_esperada_final] = df_consolidado[col_original]
        else:
            # Criar coluna vazia se não encontrada
            df_ajustado[col_esperada_final] = None
    
    # Adicionar colunas de metadados no final
    for col_meta in colunas_metadados:
        if col_meta in df_consolidado.columns:
            df_ajustado[col_meta] = df_consolidado[col_meta]
    
    return df_ajustado


def consolidar_bases_sinapi(pasta_base="Bases SINAPI/composicoes_analitico"):
    """
    Consolida todos os arquivos Excel da pasta "Bases SINAPI/composicoes_analitico".
    
    Args:
        pasta_base: Caminho para a pasta "Bases SINAPI/composicoes_analitico"
        
    Returns:
        DataFrame consolidado
    """
    # Verificar se a pasta existe
    pasta_path = Path(pasta_base)
    if not pasta_path.exists():
        raise FileNotFoundError(f"Pasta '{pasta_base}' não encontrada!")
    
    # Listar todos os arquivos Excel (.xlsx)
    arquivos_excel = list(pasta_path.glob("*.xlsx"))
    
    if not arquivos_excel:
        raise ValueError(f"Nenhum arquivo Excel encontrado na pasta '{pasta_base}'!")
    
    print(f"Encontrados {len(arquivos_excel)} arquivo(s) Excel para processar.\n")
    
    # Processar cada arquivo
    dataframes = []
    for arquivo in arquivos_excel:
        df_processado = processar_arquivo_excel(arquivo)
        if df_processado is not None:
            dataframes.append(df_processado)
    
    if not dataframes:
        raise ValueError("Nenhum arquivo foi processado com sucesso!")
    
    # Consolidar todos os dataframes
    df_consolidado = pd.concat(dataframes, ignore_index=True)
    
    print(f"\n[OK] Consolidacao inicial concluida!")
    print(f"  Total de linhas: {len(df_consolidado)}")
    print(f"  Total de colunas antes do ajuste: {len(df_consolidado.columns)}")
    
    # Ajustar colunas conforme estrutura especificada
    print(f"\nAjustando colunas conforme estrutura especificada...")
    df_final = ajustar_colunas(df_consolidado)
    
    print(f"  Total de colunas após ajuste: {len(df_final.columns)}")
    print(f"  Colunas finais: {list(df_final.columns)}")
    
    return df_final


if __name__ == "__main__":
    # Executar a consolidação
    try:
        df_final = consolidar_bases_sinapi()
        
        # Verificar se o DataFrame não está vazio
        if df_final.empty:
            raise ValueError("DataFrame consolidado está vazio!")
        
        # Remover linhas onde CUSTO MAO DE OBRA está em branco
        print(f"\nFiltrando linhas...")
        print(f"  Total de linhas antes da filtragem: {len(df_final):,}")
        
        # Identificar a coluna CUSTO MAO DE OBRA (pode ter nomes ligeiramente diferentes)
        coluna_custo_mo = None
        for col in df_final.columns:
            col_str = str(col).upper().strip()
            if 'CUSTO MAO DE OBRA' in col_str:
                coluna_custo_mo = col
                print(f"  Coluna encontrada: '{col}'")
                break
        
        if coluna_custo_mo:
            # Remover linhas onde a coluna está vazia (NaN, None, ou string vazia)
            linhas_antes = len(df_final)
            # Filtrar: manter apenas linhas onde o valor não é NaN e não é string vazia
            df_final = df_final[df_final[coluna_custo_mo].notna()]
            df_final = df_final[df_final[coluna_custo_mo].astype(str).str.strip() != '']
            df_final = df_final[df_final[coluna_custo_mo].astype(str).str.strip().str.upper() != 'NAN']
            linhas_depois = len(df_final)
            linhas_removidas = linhas_antes - linhas_depois
            print(f"  Linhas removidas (CUSTO MAO DE OBRA vazio): {linhas_removidas:,}")
            print(f"  Total de linhas após filtragem: {linhas_depois:,}")
        else:
            print(f"  AVISO: Coluna 'CUSTO MAO DE OBRA' não encontrada. Nenhuma linha será removida.")
            print(f"  Colunas disponíveis: {list(df_final.columns)[:10]}...")
        
        # Verificar novamente se o DataFrame não está vazio após filtragem
        if df_final.empty:
            raise ValueError("DataFrame ficou vazio após a filtragem!")
        
        # Limpar dados problemáticos antes de salvar
        # Substituir valores infinitos e NaN problemáticos
        import numpy as np
        df_final = df_final.replace([np.inf, -np.inf], None)
        
        # Garantir que todas as colunas tenham nomes válidos (sem caracteres inválidos para Excel)
        # Excel tem limite de 31 caracteres para nomes de colunas
        novos_nomes = []
        for col in df_final.columns:
            nome = str(col)
            # Remover caracteres inválidos para Excel: \ / ? * [ ]
            nome = nome.replace('\\', '_').replace('/', '_').replace('?', '_').replace('*', '_').replace('[', '_').replace(']', '_')
            # Limitar tamanho
            if len(nome) > 31:
                nome = nome[:31]
            novos_nomes.append(nome)
        df_final.columns = novos_nomes
        
        # Salvar o resultado em um arquivo Excel
        arquivo_saida = "Base SINAPI_MAO_DE_OBRA - composicao_analitico.xlsx"
        
        # Remover arquivo antigo se existir (pode estar corrompido)
        if os.path.exists(arquivo_saida):
            try:
                os.remove(arquivo_saida)
                print(f"Arquivo antigo removido.")
            except:
                pass
        
        # Salvar com tratamento de erros e garantia de fechamento
        try:
            print(f"\nSalvando arquivo Excel ({len(df_final):,} linhas)...")
            print("=" * 60)
            
            # Iniciar cronômetro
            inicio_tempo = time.time()
            salvando = True
            
            # Função para mostrar progresso em thread separada
            def mostrar_progresso():
                contador = 0
                while salvando:
                    tempo_decorrido = time.time() - inicio_tempo
                    tempo_formatado = str(timedelta(seconds=int(tempo_decorrido)))
                    contador += 1
                    simbolos = ['|', '/', '-', '\\']
                    simbolo = simbolos[contador % 4]
                    
                    # Calcular estimativa de tempo restante (aproximada)
                    if tempo_decorrido > 5:  # Após 5 segundos, tentar estimar
                        # Estimativa baseada em arquivos similares (aproximação)
                        linhas_por_segundo = len(df_final) / tempo_decorrido if tempo_decorrido > 0 else 0
                        tempo_restante = (len(df_final) - len(df_final) * 0.8) / linhas_por_segundo if linhas_por_segundo > 0 else 0
                        tempo_restante_formatado = str(timedelta(seconds=int(tempo_restante))) if tempo_restante > 0 else "calculando..."
                        print(f"\r  {simbolo} Salvando... | Tempo: {tempo_formatado} | Restante: ~{tempo_restante_formatado}", end='', flush=True)
                    else:
                        print(f"\r  {simbolo} Salvando... | Tempo decorrido: {tempo_formatado}", end='', flush=True)
                    time.sleep(0.5)
            
            # Iniciar thread de progresso
            thread_progresso = threading.Thread(target=mostrar_progresso, daemon=True)
            thread_progresso.start()
            
            # Salvar usando ExcelWriter
            with pd.ExcelWriter(arquivo_saida, engine='openpyxl') as writer:
                # Salvar o dataframe completo
                df_final.to_excel(writer, index=False, sheet_name='Dados')
            
            # Parar thread de progresso
            salvando = False
            time.sleep(0.6)  # Dar tempo para a thread atualizar
            
            # Calcular tempo total
            tempo_total = time.time() - inicio_tempo
            tempo_formatado = str(timedelta(seconds=int(tempo_total)))
            
            # Formatar tempo de forma mais legível
            horas = int(tempo_total // 3600)
            minutos = int((tempo_total % 3600) // 60)
            segundos = int(tempo_total % 60)
            
            if horas > 0:
                tempo_formatado = f"{horas}h {minutos}m {segundos}s"
            elif minutos > 0:
                tempo_formatado = f"{minutos}m {segundos}s"
            else:
                tempo_formatado = f"{segundos}s"
            
            print(f"\r  ✓ Salvamento concluído! | Tempo total: {tempo_formatado}")
            print(f"\n[OK] DataFrame consolidado salvo em: {arquivo_saida}")
            
            print(f"\n[OK] DataFrame consolidado salvo em: {arquivo_saida}")
            
            # Verificar se o arquivo foi criado corretamente
            if os.path.exists(arquivo_saida):
                tamanho = os.path.getsize(arquivo_saida)
                if tamanho > 0:
                    print(f"  Tamanho do arquivo: {tamanho:,} bytes ({tamanho/1024/1024:.2f} MB)")
                    
                    # Tentar validar o arquivo lendo algumas linhas
                    try:
                        df_teste = pd.read_excel(arquivo_saida, nrows=5, engine='openpyxl')
                        print(f"  Arquivo validado: pode ser lido corretamente ({len(df_teste)} linhas de teste)")
                    except Exception as e_valid:
                        print(f"  AVISO: Arquivo criado mas pode ter problemas: {str(e_valid)}")
                else:
                    print("  AVISO: Arquivo criado mas está vazio!")
            else:
                print("  ERRO: Arquivo não foi criado!")
        except Exception as e:
            print(f"ERRO ao salvar arquivo Excel: {str(e)}")
            import traceback
            traceback.print_exc()
            # Tentar salvar como CSV como fallback
            arquivo_csv = arquivo_saida.replace('.xlsx', '.csv')
            print(f"\nTentando salvar como CSV (formato alternativo): {arquivo_csv}")
            try:
                df_final.to_csv(arquivo_csv, index=False, encoding='utf-8-sig', sep=';')
                print(f"Arquivo CSV salvo com sucesso: {arquivo_csv}")
                print("  Nota: O arquivo CSV pode ser aberto no Excel e convertido para .xlsx")
            except Exception as e_csv:
                print(f"ERRO ao salvar CSV: {str(e_csv)}")
            raise
        
        # Mostrar informações do dataframe
        print("\n" + "="*50)
        print("PRÉVIA DO DATAFRAME CONSOLIDADO")
        print("="*50)
        print(f"\nPrimeiras linhas:")
        print(df_final.head())
        print(f"\nInformações do DataFrame:")
        print(df_final.info())
        print(f"\nColunas: {list(df_final.columns)}")
        print(f"\nTotal de linhas: {len(df_final)}")
        
    except Exception as e:
        print(f"\nERRO: {str(e)}")
        import traceback
        traceback.print_exc()
