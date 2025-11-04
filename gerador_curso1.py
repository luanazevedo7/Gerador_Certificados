# gerador_oficinas.py

import pandas as pd
import os
from motor_base import calcular_carga_horaria_e_periodo, substituir_e_gerar, resource_path

# ==============================================================================
# --- PAINEL DE CONTROLE (CONFIGURAÇÕES ESPECÍFICAS DE OFICINAS/ALUNOS) ---
# ==============================================================================
PASTA_DADOS = 'dados'
NOME_ARQUIVO_EXCEL = 'banco_de_dados.xlsx'
NOME_ABA_EXCEL = 'curso1'  # Altere com o nome do curso
PASTA_MODELO = 'modelo'
NOME_ARQUIVO_MODELO = 'modelo_certificado_curso1.docx'  # Nome ajustado
PASTA_SAIDA = 'certificados_curso1_gerados' # Nome da pasta que será criada, renomeie com o nome do curso.
ANO_CERTIFICADO = "2025" # Altere com o ano vigente.

# Colunas da planilha -> Placeholders (marcadores) no documento .docx
CONFIG_MAPA = {
    'prefixo_saida': 'Certificado',
    'coluna_identificadora': 'nome',
    'coluna_auxiliar_nome': 'curso',  # Usado para o nome do arquivo (ex: Certificado_CursoX_NomeAluno.pdf)
    'mapeamento_colunas': {
        'nome': '[nome_completo]',
        'curso': '[nome_curso]',
        # Aqui você adicionaria mais colunas se este certificado tivesse dados exclusivos
    }
}


# ==============================================================================

def motor_gerador_curso1():
    """Função principal que orquestra todo o processo de geração para OFICINAS."""
    print(f"--- Iniciando Motor de Geração de Certificados: Curso1 ({CONFIG_MAPA['prefixo_saida']}) ---")

    caminho_excel = resource_path(os.path.join(PASTA_DADOS, NOME_ARQUIVO_EXCEL))
    caminho_modelo = resource_path(os.path.join(PASTA_MODELO, NOME_ARQUIVO_MODELO))

    # --- 1. CARREGAR DADOS ---
    try:
        df_dados = pd.read_excel(caminho_excel, sheet_name=NOME_ABA_EXCEL)
        df_dados.dropna(how='all', inplace=True)

        # APLICA A FUNÇÃO DE CÁLCULO ESPECÍFICA DE OFICINAS
        if 'data_ingresso' in df_dados.columns:
            df_dados[['carga_horaria', 'mes_inicio', 'mes_final']] = df_dados['data_ingresso'].apply(
                lambda x: pd.Series(calcular_carga_horaria_e_periodo(x))
            )
        else:
            print("\n[AVISO] Coluna 'data_ingresso' não encontrada. Carga horária e período serão N/A.")

        # Preparação dos dados
        cols_to_str = list(CONFIG_MAPA['mapeamento_colunas'].keys()) + [CONFIG_MAPA['coluna_identificadora'],
                                                                        'carga_horaria', 'mes_inicio', 'mes_final']
        for col in cols_to_str:
            if col in df_dados.columns:
                df_dados[col] = df_dados[col].astype(str).str.strip()

    except Exception as e:
        print(f"\n[ERRO] Não foi possível ler o arquivo Excel ou processar dados. Detalhe: {e}")
        return

    # --- 2. APRESENTAR E SELECIONAR ITENS (Lógica de Seleção) ---
    try:
        if df_dados.empty:
            print(f"\n[AVISO] A aba '{NOME_ABA_EXCEL}' está vazia ou não tem dados válidos.")
            return

        print("\n--- Lista de Alunos Disponíveis ---")
        for index, row in df_dados.iterrows():
            carga_hr = row.get('carga_horaria', 'N/A')
            print(f"{index + 1}: {row[CONFIG_MAPA['coluna_identificadora']]} - {row['curso']} ({carga_hr}h)")
    except KeyError as e:
        print(
            f"\n[ERRO] A coluna '{e}' não foi encontrada na planilha. Verifique o mapeamento ou o nome da coluna identificadora.")
        return

    print("\n--- Seleção de Certificados ---")

    escolha_todos = input("Deseja gerar certificados para TODOS os alunos listados? (S/N): ").upper()

    if escolha_todos == 'S':
        indices_selecionados = df_dados.index.tolist()
    else:
        input_usuario = input("Digite os números dos alunos, separados por vírgula: ")
        try:
            indices_selecionados = [int(i.strip()) - 1 for i in input_usuario.split(',')]
        except ValueError:
            print("\n[ERRO] Seleção inválida. Por favor, digite apenas números.")
            return

    # --- 3. LOOP DE GERAÇÃO (Chama a função central) ---
    os.makedirs(PASTA_SAIDA, exist_ok=True)
    total_gerado = 0

    print("\n--- Processando Certificados ---")
    for index in indices_selecionados:
        if index in df_dados.index:
            registro = df_dados.loc[index].to_dict()  # Converte para dict para facilitar o acesso em motor_base
            total_gerado += substituir_e_gerar(
                caminho_modelo,
                PASTA_SAIDA,
                registro,
                CONFIG_MAPA,
                ANO_CERTIFICADO
            )
        else:
            print(f"\n[AVISO] O índice {index} é inválido e será ignorado.")

    print("\n--- Processo Finalizado! ---")
    print(f"{total_gerado} certificado(s) foram gerados na pasta '{PASTA_SAIDA}'.")
    input("\nPressione Enter para sair.")

# if __name__ == '__main__':
#     motor_gerador_curso1() # Removido para ser chamado pelo main.py