import os
import pandas as pd

# ==========================================
# CONFIGURAÇÃO DE CAMINHOS (DINÂMICOS)
# ==========================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Nomes dos ficheiros (ajusta conforme necessário)
FICHEIRO_ENTRADA = os.path.join(BASE_DIR, "matriz_origem.xlsx")
FICHEIRO_SAIDA = os.path.join(BASE_DIR, "matriz_transformada.xlsx")

def transformar_matriz_em_coluna():
    """
    Lê uma matriz de dados em Excel e transforma-a numa lista sequencial 
    em coluna única, preservando a matriz original noutra folha (sheet).
    """
    if not os.path.exists(FICHEIRO_ENTRADA):
        print(f"[ERRO] Ficheiro de entrada não encontrado: {FICHEIRO_ENTRADA}")
        return

    print(f"A ler matriz de: {FICHEIRO_ENTRADA}...")

    # 1. Carregar a matriz original (header=None para não perder a primeira linha)
    df_original = pd.read_excel(FICHEIRO_ENTRADA, header=None)

    # 2. Transpor todas as células para uma única sequência vertical (Flattening)
    # .values.flatten() transforma a grelha 2D num array 1D
    valores_sequenciais = df_original.values.flatten()
    
    # Criar DataFrame com os resultados, removendo valores vazios (NaN) se necessário
    df_coluna_unica = pd.DataFrame(valores_sequenciais, columns=["Dados_Sequenciais"])
    df_coluna_unica = df_coluna_unica.dropna() # Opcional: remove células vazias

    # 3. Gravar o resultado dividido por folhas (Sheets)
    with pd.ExcelWriter(FICHEIRO_SAIDA, engine="openpyxl") as writer:
        df_original.to_excel(
            writer, sheet_name="Matriz Original", index=False, header=False
        )
        df_coluna_unica.to_excel(
            writer, sheet_name="Coluna Unica", index=False, header=True
        )

    print(f"Sucesso! Ficheiro transformado guardado em: {FICHEIRO_SAIDA}")

if __name__ == "__main__":
    transformar_matriz_em_coluna()
