"""
Script para consolidar arquivos Excel da pasta "Bases SINAPI" - Aba "CSD"

Este script:
1. Lê todos os arquivos Excel na pasta "Bases SINAPI" que começam com "SINAPI_Referência"
2. Para cada arquivo:
   - Lê o valor da célula B3 da aba "CSD" (ano/período de referência)
   - Cria uma nova coluna dt_ano preenchida com o valor de B3
   - Remove as 10 primeiras linhas
   - Mapeia e padroniza as colunas conforme estrutura especificada:
     * Colunas obrigatórias: Grupo, Código da Composição, Descrição
     * Colunas por UF: [UF] - Custo (R$) e [UF] - %AS (para cada UF)
   - Garante que valores sejam resultados calculados, não fórmulas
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


# Lista de Unidades Federativas (UF) na ordem especificada
UFS = [
    'AC', 'AL', 'AM', 'AP', 'BA', 'CE', 'DF', 'ES', 'GO', 'MA',
    'MG', 'MS', 'MT', 'PA', 'PB', 'PE', 'PI', 'PR', 'RJ', 'RN',
    'RO', 'RR', 'RS', 'SC', 'SE', 'SP', 'TO'
]


def ler_celula_b3(caminho_arquivo, nome_aba="CSD"):
    """
    Lê o valor da célula B3 da aba especificada do arquivo Excel.
    Importante: usa data_only=True para ler valores calculados de fórmulas, não as fórmulas.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        nome_aba: Nome da aba a ser lida (padrão: "CSD")
        
    Returns:
        Valor da célula B3 como string ou None
    """
    valor_b3 = None
    
    # Método 1: Tentar com openpyxl (para .xlsx) - MELHOR para ler valores calculados
    try:
        from openpyxl import load_workbook
        # data_only=True é CRUCIAL para ler valores calculados de fórmulas, não as fórmulas
        wb = load_workbook(caminho_arquivo, data_only=True, read_only=True)
        
        # Tentar acessar a aba especificada
        if nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
        else:
            # Se não encontrar, usar a primeira aba
            ws = wb.active
            print(f"  AVISO: Aba '{nome_aba}' não encontrada. Usando aba '{ws.title}'")
        
        valor_b3 = ws['B3'].value
        wb.close()
        if valor_b3 is not None:
            return str(valor_b3)
    except Exception as e:
        print(f"  AVISO: Erro ao ler B3 com openpyxl: {str(e)}")
    
    # Método 2: Ler com pandas e acessar célula específica
    try:
        # Ler apenas as primeiras linhas para acessar B3
        df_temp = pd.read_excel(caminho_arquivo, sheet_name=nome_aba, nrows=3, header=None, engine='openpyxl')
        if len(df_temp) > 2:
            valor_b3 = df_temp.iloc[2, 1]  # Linha 3 (0-indexed = 2), coluna B (0-indexed = 1)
            if pd.notna(valor_b3):
                return str(valor_b3)
    except Exception as e:
        print(f"  AVISO: Erro ao ler B3 com pandas: {str(e)}")
    
    return None


def processar_arquivo_excel(caminho_arquivo, nome_aba="CSD"):
    """
    Processa um arquivo Excel individual conforme as especificações.
    
    IMPORTANTE: Este método garante que valores sejam resultados calculados,
    não fórmulas, usando openpyxl com data_only=True.
    
    Args:
        caminho_arquivo: Caminho completo para o arquivo Excel
        nome_aba: Nome da aba a ser processada (padrão: "CSD")
        
    Returns:
        DataFrame processado ou None em caso de erro
    """
    try:
        # 1. Ler a célula B3 antes de processar o dataframe completo
        valor_b3 = ler_celula_b3(caminho_arquivo, nome_aba)
        
        if valor_b3 is None:
            print(f"AVISO: Não foi possível ler a célula B3 do arquivo {os.path.basename(caminho_arquivo)}")
            valor_b3 = ""
        
        # 2. Ler o arquivo Excel completo da aba "CSD"
        # IMPORTANTE: Ler valores calculados para todas as colunas, exceto a coluna B que precisa preservar fórmulas HYPERLINK
        try:
            from openpyxl import load_workbook
            
            # Primeiro, ler com data_only=True para obter valores calculados
            wb_valores = load_workbook(caminho_arquivo, data_only=True, read_only=True)
            
            # Tentar acessar a aba especificada
            if nome_aba in wb_valores.sheetnames:
                ws_valores = wb_valores[nome_aba]
            else:
                ws_valores = wb_valores.active
                print(f"  AVISO: Aba '{nome_aba}' não encontrada. Usando aba '{ws_valores.title}'")
            
            # Ler todos os dados da planilha (valores calculados, não fórmulas)
            dados = []
            for row in ws_valores.iter_rows(values_only=True):
                dados.append(row)
            
            # Ler também valores calculados específicos da coluna B e C para garantir
            coluna_b_valores_calculados = []
            for row in ws_valores.iter_rows(min_col=2, max_col=2, values_only=True):
                if len(row) > 0:
                    coluna_b_valores_calculados.append(row[0])
                else:
                    coluna_b_valores_calculados.append(None)
            
            # Ler também valores calculados da coluna C (Descrição) para garantir que não venham None
            coluna_c_valores_calculados = []
            for row in ws_valores.iter_rows(min_col=3, max_col=3, values_only=True):
                if len(row) > 0:
                    coluna_c_valores_calculados.append(row[0])
                else:
                    coluna_c_valores_calculados.append(None)
            
            wb_valores.close()
            
            # Agora ler a coluna B (índice 1) com fórmulas preservadas
            wb_formulas = load_workbook(caminho_arquivo, data_only=False, read_only=True)
            
            if nome_aba in wb_formulas.sheetnames:
                ws_formulas = wb_formulas[nome_aba]
            else:
                ws_formulas = wb_formulas.active
            
            # Extrair fórmulas da coluna B (coluna índice 1)
            coluna_b_formulas = []
            for row in ws_formulas.iter_rows(min_col=2, max_col=2, values_only=False):
                if len(row) > 0:
                    cell = row[0]
                    # Se a célula tem uma fórmula, preservar a fórmula completa
                    if cell.data_type == 'f':  # 'f' significa fórmula
                        # cell.value para fórmula já retorna a string da fórmula
                        formula = str(cell.value) if cell.value else None
                        coluna_b_formulas.append(formula)
                    else:
                        # Se não é fórmula, usar o valor normal (será substituído pelo valor calculado)
                        coluna_b_formulas.append(None)  # None indica que deve usar o valor calculado
                else:
                    coluna_b_formulas.append(None)
            
            wb_formulas.close()
            
            # Substituir os valores da coluna B: usar fórmulas quando disponíveis, senão usar valores calculados
            for i in range(min(len(dados), len(coluna_b_formulas))):
                if i < len(dados) and len(dados[i]) > 1:
                    formula = coluna_b_formulas[i] if i < len(coluna_b_formulas) else None
                    valor_calculado = coluna_b_valores_calculados[i] if i < len(coluna_b_valores_calculados) else None
                    
                    # Se temos uma fórmula, usá-la; senão usar valor calculado
                    if formula is not None:
                        dados[i][1] = formula
                    elif valor_calculado is not None:
                        dados[i][1] = valor_calculado
                    # Se ambos são None, mantém o que já está em dados[i][1]
            
            # Garantir que a coluna C (Descrição, índice 2) tenha valores calculados corretos
            for i in range(min(len(dados), len(coluna_c_valores_calculados))):
                if i < len(dados) and len(dados[i]) > 2:
                    valor_calculado_c = coluna_c_valores_calculados[i] if i < len(coluna_c_valores_calculados) else None
                    if valor_calculado_c is not None:
                        dados[i][2] = valor_calculado_c
                    # Se o valor atual é None mas temos valor calculado, usar o calculado
                    elif dados[i][2] is None and valor_calculado_c is not None:
                        dados[i][2] = valor_calculado_c
            
            # Converter para DataFrame
            df = pd.DataFrame(dados)
            
        except Exception as e:
            print(f"  AVISO: Erro ao ler com openpyxl (data_only=True): {str(e)}")
            # Fallback: tentar com pandas (pode não ler valores calculados corretamente)
            try:
                df = pd.read_excel(caminho_arquivo, sheet_name=nome_aba, engine='openpyxl', header=None)
                print(f"  AVISO: Usando pandas (valores de fórmulas podem não ser calculados corretamente)")
            except Exception as e2:
                print(f"  AVISO: Erro ao ler aba '{nome_aba}': {str(e2)}")
                return None
        
        # Verificar se o dataframe tem dados suficientes (9 linhas iniciais + 1 linha cabeçalho = 10 linhas)
        if len(df) < 11:
            print(f"AVISO: Arquivo {os.path.basename(caminho_arquivo)} tem menos de 11 linhas (após remover 10 linhas ficaria vazio)")
            return None
        
        # 3. Remover as 10 primeiras linhas (9 linhas iniciais + 1 linha de cabeçalho)
        df = df.iloc[10:].reset_index(drop=True)
        
        # Verificar se ainda há dados após remover as linhas
        if len(df) == 0:
            print(f"AVISO: Arquivo {os.path.basename(caminho_arquivo)} ficou vazio após remover as 10 primeiras linhas")
            return None
        
        # 4. As colunas já estão na ordem correta, apenas precisamos aplicar os nomes padronizados
        # Estrutura esperada: Grupo, Código da Composição, Descrição, seguido das colunas de UFs
        ordem_colunas_esperadas = ['Grupo', 'Código da Composição', 'Descrição']
        for uf in UFS:
            ordem_colunas_esperadas.append(f'{uf} - Custo (R$)')
            ordem_colunas_esperadas.append(f'{uf} - %AS')
        
        # Aplicar nomes padronizados na ordem das colunas existentes
        num_colunas_existentes = len(df.columns)
        nomes_colunas = []
        
        for i in range(num_colunas_existentes):
            if i < len(ordem_colunas_esperadas):
                nomes_colunas.append(ordem_colunas_esperadas[i])
            else:
                # Se houver mais colunas do que esperado, manter como Col_X
                nomes_colunas.append(f'Col_{i}')
        
        df.columns = nomes_colunas
        
        # 5. Criar nova coluna dt_ano com o valor de B3 (inserir no início)
        df.insert(0, 'dt_ano', valor_b3)
        
        # 6. Reordenar colunas conforme estrutura especificada (garantir ordem final)
        ordem_colunas_final = ['dt_ano', 'Grupo', 'Código da Composição', 'Descrição']
        for uf in UFS:
            ordem_colunas_final.append(f'{uf} - Custo (R$)')
            ordem_colunas_final.append(f'{uf} - %AS')
        
        # Garantir que todas as colunas esperadas existam
        for col in ordem_colunas_final:
            if col not in df.columns:
                df[col] = None
        
        # Reordenar conforme especificação (manter apenas as colunas esperadas e na ordem correta)
        df_padronizado = df[[col for col in ordem_colunas_final if col in df.columns]]
        
        nome_arquivo = os.path.basename(caminho_arquivo)
        num_colunas_total = len(df_padronizado.columns)
        print(f"[OK] Processado: {nome_arquivo} - dt_ano: {valor_b3} - Total de colunas: {num_colunas_total}")
        
        return df_padronizado
        
    except Exception as e:
        print(f"ERRO ao processar {caminho_arquivo}: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


def ajustar_colunas(df_consolidado):
    """
    Ajusta as colunas do dataframe consolidado conforme a estrutura especificada.
    Remove colunas que não estão na estrutura esperada.
    
    Args:
        df_consolidado: DataFrame consolidado
        
    Returns:
        DataFrame com colunas ajustadas
    """
    # Estrutura esperada de colunas (na ordem)
    ordem_colunas = ['dt_ano', 'Grupo', 'Código da Composição', 'Descrição']
    for uf in UFS:
        ordem_colunas.append(f'{uf} - Custo (R$)')
        ordem_colunas.append(f'{uf} - %AS')
    
    # Verificar quais colunas existem no dataframe
    colunas_existentes = set(df_consolidado.columns)
    colunas_esperadas = set(ordem_colunas)
    
    # Colunas não esperadas
    colunas_remover = colunas_existentes - colunas_esperadas
    if colunas_remover:
        print(f"  Removendo {len(colunas_remover)} coluna(s) não esperada(s): {list(colunas_remover)[:5]}...")
        df_consolidado = df_consolidado.drop(columns=list(colunas_remover))
    
    # Garantir que todas as colunas esperadas existam
    for col in ordem_colunas:
        if col not in df_consolidado.columns:
            print(f"  AVISO: Coluna '{col}' não encontrada - criando vazia")
            df_consolidado[col] = None
    
    # Reordenar conforme especificação
    df_consolidado = df_consolidado[ordem_colunas]
    
    return df_consolidado


def consolidar_bases_sinapi_csd_2025(pasta_base="Bases SINAPI"):
    """
    Consolida todos os arquivos Excel da pasta "Bases SINAPI" que começam com "SINAPI_Referência",
    processando especificamente a aba "CSD".
    
    Args:
        pasta_base: Caminho para a pasta "Bases SINAPI"
        
    Returns:
        DataFrame consolidado
    """
    # Verificar se a pasta existe
    pasta_path = Path(pasta_base)
    if not pasta_path.exists():
        raise FileNotFoundError(f"Pasta '{pasta_base}' não encontrada!")
    
    # Listar todos os arquivos Excel (.xlsx) que começam com "SINAPI_Referência"
    arquivos_excel = list(pasta_path.glob("SINAPI_Referência*.xlsx"))
    
    # Também procurar por .xls (formato antigo do Excel)
    arquivos_excel.extend(list(pasta_path.glob("SINAPI_Referência*.xls")))
    
    if not arquivos_excel:
        raise ValueError(f"Nenhum arquivo Excel começando com 'SINAPI_Referência' encontrado na pasta '{pasta_base}'!")
    
    print(f"Encontrados {len(arquivos_excel)} arquivo(s) Excel para processar.\n")
    
    # Processar cada arquivo
    dataframes = []
    for arquivo in arquivos_excel:
        df_processado = processar_arquivo_excel(arquivo, nome_aba="CSD")
        if df_processado is not None:
            dataframes.append(df_processado)
    
    if not dataframes:
        raise ValueError("Nenhum arquivo foi processado com sucesso!")
    
    # Consolidar todos os dataframes
    df_consolidado = pd.concat(dataframes, ignore_index=True)
    
    print(f"\n[OK] Consolidação inicial concluída!")
    print(f"  Total de linhas: {len(df_consolidado)}")
    print(f"  Total de colunas antes do ajuste: {len(df_consolidado.columns)}")
    
    # Ajustar colunas conforme estrutura especificada
    print(f"\nAjustando colunas conforme estrutura especificada...")
    df_final = ajustar_colunas(df_consolidado)
    
    print(f"  Total de colunas após ajuste: {len(df_final.columns)}")
    print(f"  Estrutura: {len(['dt_ano', 'Grupo', 'Código da Composição', 'Descrição'])} obrigatórias + {len(UFS) * 2} colunas de UFs = {len(df_final.columns)} total")
    
    return df_final


if __name__ == "__main__":
    # Executar a consolidação
    try:
        df_final = consolidar_bases_sinapi_csd_2025()
        
        # Verificar se o DataFrame não está vazio
        if df_final.empty:
            raise ValueError("DataFrame consolidado está vazio!")
        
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
        arquivo_saida = "Base SINAPI - CSD Referência 2025.xlsx"
        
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
                
                # Preservar fórmulas na coluna "Código da Composição" (coluna B, índice 2 após dt_ano)
                worksheet = writer.sheets['Dados']
                
                # Encontrar o índice da coluna "Código da Composição"
                col_idx_codigo = None
                for idx, col_name in enumerate(df_final.columns):
                    if col_name == 'Código da Composição':
                        col_idx_codigo = idx + 1  # +1 porque Excel é 1-indexed
                        break
                
                # Se encontrou a coluna, aplicar fórmulas
                if col_idx_codigo is not None:
                    for row_idx, valor in enumerate(df_final['Código da Composição'], start=2):  # start=2 porque linha 1 é cabeçalho
                        if pd.notna(valor):
                            cell = worksheet.cell(row=row_idx, column=col_idx_codigo)
                            valor_str = str(valor)
                            # Se o valor é uma fórmula (começa com "=" ou é uma fórmula Excel válida)
                            # openpyxl detecta automaticamente se é fórmula quando atribuímos string começando com "="
                            if valor_str.startswith('='):
                                cell.value = valor_str  # openpyxl interpreta como fórmula
                            # Se não começa com "=" mas contém função, pode ser uma fórmula sem o =
                            elif any(func in valor_str.upper() for func in ['HIPERLINK', 'HYPERLINK']):
                                # Adicionar = se não tiver
                                if not valor_str.startswith('='):
                                    cell.value = '=' + valor_str
                                else:
                                    cell.value = valor_str
                            # Se não, manter o valor normal (já foi escrito pelo to_excel, mas sobrescrevemos para garantir)
            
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
        print(f"\nEstrutura de colunas:")
        print(f"  - Colunas obrigatórias: dt_ano, Grupo, Código da Composição, Descrição")
        print(f"  - Colunas de UFs: {len(UFS)} UFs × 2 colunas (Custo e %AS) = {len(UFS) * 2} colunas")
        print(f"  - Total de colunas: {len(df_final.columns)}")
        print(f"\nTotal de linhas: {len(df_final)}")
        
    except Exception as e:
        print(f"\nERRO: {str(e)}")
        import traceback
        traceback.print_exc()
