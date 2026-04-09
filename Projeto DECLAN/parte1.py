import os
import pandas as pd
import pdfplumber
import sys
import traceback
from pathlib import Path


def get_default_input_dir():
    return Path.home() / "Documents" / "Projeto_Automatizado" / "Entrada_PDFs"


def get_default_csv_dir():
    return Path.home() / "Documents" / "Projeto_Automatizado" / "Dados_CSV"


if len(sys.argv) >= 3:
    caminho = sys.argv[1]
    pasta_csv = sys.argv[2]
else:
    caminho = str(get_default_input_dir())
    pasta_csv = str(get_default_csv_dir())


class CaminhoPDF:
    def __init__(self, caminho, destino_csv):
        self.caminho = caminho
        self.destino_csv = destino_csv

    def extrair_dados_pdf(self):
        os.makedirs(self.destino_csv, exist_ok=True)

        for raiz, _, arquivos in os.walk(self.caminho):
            for arquivo in arquivos:
                if not arquivo.lower().endswith(".pdf"):
                    continue

                try:
                    if "saida" in arquivo.lower():
                        partes = arquivo.split()
                        base = partes[3].split('.')[0]
                        nome_arquivo = f"Saida {partes[0]} {partes[1]} {partes[2]}" if base == 'Saida' else f"{partes[0]} {partes[1]} {partes[2]} {base}"
                    else:
                        partes = arquivo.split()
                        base = partes[2].split('.')[0]
                        nome_arquivo = f"{partes[0]} {partes[1]} {base}"

                    csv_path = os.path.join(self.destino_csv, f"{nome_arquivo}.csv")

                    with pdfplumber.open(os.path.join(raiz, arquivo)) as pdf:
                        for pagina in pdf.pages:
                            tabelas = pagina.extract_tables()
                            if len(tabelas) > 1:
                                df = pd.DataFrame(tabelas[1])
                                df.to_csv(csv_path, index=False, encoding="utf-8")
                                print(f"[OK] Extraído: {csv_path}")
                                break

                except Exception as e:
                    print(f"[ERRO] Falha ao processar {arquivo}: {e}")
                    traceback.print_exc()


if __name__ == "__main__":
    try:
        cp = CaminhoPDF(caminho, pasta_csv)
        cp.extrair_dados_pdf()
    except Exception as e:
        print(f"[ERRO GERAL] {e}")
        traceback.print_exc()
