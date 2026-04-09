import os
import pandas as pd
import sys
import traceback
from pathlib import Path


def get_default_csv_dir():
    return Path.home() / "Documents" / "Projeto_Automatizado" / "Dados_CSV"


if len(sys.argv) >= 2:
    caminho2 = sys.argv[1]
else:
    caminho2 = str(get_default_csv_dir())


def tratar_dados(caminho):
    for raiz, pastas, arquivos in os.walk(caminho):
        for arquivo in arquivos:
            if arquivo.endswith(".csv"):
                caminho_arquivo = os.path.join(raiz, arquivo)

                df = pd.read_csv(caminho_arquivo, encoding="utf-8", skiprows=2)

                df.columns = df.columns.str.strip().str.upper()

                if "CFOP" in df.columns and "TOTAL OPERAÇÃO" in df.columns:
                    df_filtrado = df[["CFOP", "TOTAL OPERAÇÃO"]]
                    df_filtrado = df_filtrado.rename(columns={"TOTAL OPERAÇÃO": "VALOR"})

                    df_filtrado["VALOR"] = (
                        df_filtrado["VALOR"]
                        .astype(str)
                        .str.replace(".", "", regex=False)
                        .str.replace(",", ".", regex=False)
                        .astype(float)
                    )

                    resultado = df_filtrado.groupby("CFOP", as_index=False)["VALOR"].sum()
                    novo_caminho = os.path.join(raiz, arquivo)
                    resultado.to_csv(novo_caminho, index=False, encoding="utf-8")
                else:
                    print(f"[AVISO] Colunas esperadas não encontradas em {arquivo}. Colunas disponíveis: {df.columns.tolist()}")


if __name__ == "__main__":
    try:
        tratar_dados(caminho2)
    except Exception as e:
        print(f"[ERRO GERAL] {e}")
        traceback.print_exc()
