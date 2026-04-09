import openpyxl as xl
import os
import pandas as pd
import sys
import traceback
import unicodedata
from openpyxl.styles import numbers
import pathlib


def normalize_text(s: str) -> str:
    if s is None:
        return ""
    nf = unicodedata.normalize("NFD", str(s))
    return "".join(ch for ch in nf if unicodedata.category(ch) != "Mn").upper().strip()


def get_default_csv_dir():
    return pathlib.Path.home() / "Documents" / "Projeto_Automatizado" / "Dados_CSV"


def get_default_input_dir():
    return pathlib.Path.home() / "Documents" / "Projeto_Automatizado" / "Entrada_PDFs"


if len(sys.argv) >= 3:
    caminho2 = sys.argv[1]
    caminho = sys.argv[2]
else:
    caminho2 = str(get_default_csv_dir())
    caminho = str(get_default_input_dir())

print(f"[INFO] Pasta CSVs: {caminho2}")
print(f"[INFO] Pasta de entrada: {caminho}")


base_dir = pathlib.Path.home() / "Documents" / "Projeto_Automatizado"
planilha_template = base_dir / "Planilha_Modelo.xlsx"

base_dir.mkdir(parents=True, exist_ok=True)

if not planilha_template.exists():
    print(f"[ERRO] Template 'Planilha_Modelo.xlsx' não encontrado em: {base_dir}")
    print("Coloque o arquivo 'Planilha_Modelo.xlsx' em Documentos/Projeto_Automatizado.")
    sys.exit(1)
else:
    print(f"[INFO] Usando template: {planilha_template}")


class ExcelProcessor:
    def __init__(self, pasta, pasta_entrada, nome_template):
        self.__nome_excel = nome_template
        self._csvs = [os.path.join(pasta, f) for f in os.listdir(pasta) if f.lower().endswith('.csv')]
        self._index = 0
        self.pasta = pasta
        self.pasta_entrada = pasta_entrada

    def extrair_cfop(self, caminho_csv):
        try:
            df = pd.read_csv(caminho_csv, encoding="utf-8")
        except Exception as e:
            print(f"[ERRO] Falha ao ler CSV {caminho_csv}: {e}")
            return {}

        cols = [c.upper() for c in df.columns]
        df.columns = cols

        if "CFOP" not in df.columns or "VALOR" not in df.columns:
            print(f"⚠️ Colunas esperadas não encontradas em {os.path.basename(caminho_csv)}. Colunas disponíveis: {df.columns.tolist()}")
            return {}

        try:
            df["CFOP"] = df["CFOP"].astype(str).str.strip()

            amostra = str(df["VALOR"].iloc[0])
            if "," in amostra and "." in amostra:
                df["VALOR"] = (
                    df["VALOR"].astype(str)
                    .str.replace(".", "", regex=False)
                    .str.replace(",", ".", regex=False)
                )
            elif "," in amostra and "." not in amostra:
                df["VALOR"] = df["VALOR"].astype(str).str.replace(",", ".", regex=False)
            else:
                df["VALOR"] = df["VALOR"].astype(str)

            df["VALOR"] = pd.to_numeric(df["VALOR"], errors="coerce").round(2).fillna(0.0)

        except Exception as e:
            print(f"[ERRO] Ao normalizar colunas em {caminho_csv}: {e}")
            return {}

        resultado = df.groupby("CFOP", as_index=False)["VALOR"].sum()
        cfop_dict = dict(zip(resultado["CFOP"].astype(str), resultado["VALOR"]))
        return cfop_dict

    def reconhecer_mes(self, nome_nota):
        nome_arquivo = os.path.basename(nome_nota)
        parts = nome_arquivo.split()
        parts_lower = [p.lower() for p in parts]

        if any('saida' in p or 'saída' in p for p in parts_lower):
            idx = next((i for i, p in enumerate(parts_lower) if 'saida' in p or 'saída' in p), None)
            try:
                mes_token = parts[idx + 3] if idx is not None and idx + 3 < len(parts) else parts[-1]
                mes = mes_token.split('.')[0]
                unidade = f"{parts[idx+1]} {parts[idx+2]}" if idx is not None and idx + 2 < len(parts) else ""
                return 4 + int(mes), unidade
            except Exception as e:
                print(f"[AVISO] Não foi possível extrair mês/unidade de '{nome_arquivo}': {e}")
                return None, ""
        else:
            try:
                mes_token = parts[2]
                mes = mes_token.split('.')[0]
                unidade = f"{parts[0]} {parts[1]}"
                return 4 + int(mes), unidade
            except Exception as e:
                print(f"[AVISO] Formato inesperado no nome do arquivo '{nome_arquivo}': {e}")
                return None, ""

    def encontrar_cfop(self, wb, cfop_procurado):
        target = str(cfop_procurado).strip()
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    if str(cell.value).strip() == target:
                        return ws.title, cell.column_letter, cell.row
        return None, None, None

    def achar_coluna(self, caminho_csv, mes, cfop_dict):
        try:
            wb = xl.load_workbook(self.__nome_excel)
        except Exception as e:
            print(f"[ERRO] Não foi possível abrir template '{self.__nome_excel}': {e}")
            raise

        l_cell = []
        l_valor = []
        for cfop, valor in cfop_dict.items():
            aba, col, linha = self.encontrar_cfop(wb, cfop)
            if aba:
                l_cell.append(col)
                l_valor.append(valor)
            else:
                print(f"CFOP {cfop} não encontrado em nenhuma aba.")
        return l_cell, l_valor

    def verificar_unidade(self, unidade):
        if not os.path.isdir(self.pasta_entrada):
            print(f"[AVISO] pasta_entrada '{self.pasta_entrada}' não existe.")
            return None
        for pasta in os.listdir(self.pasta_entrada):
            if unidade in pasta:
                return os.path.join(self.pasta_entrada, pasta)
        return None

    def preencher_planilha(self):
        try:
            if not self._csvs:
                print("[AVISO] Nenhum CSV encontrado na pasta:", self.pasta)
                return

            arquivos_por_unidade = {}
            for caminho_csv in self._csvs:
                nome = os.path.basename(caminho_csv).split()
                if len(nome) < 2:
                    print(f"[AVISO] Nome do arquivo com formato inesperado: {os.path.basename(caminho_csv)}")
                    continue

                if nome[0].lower().startswith("saida") or nome[0].lower().startswith("saída"):
                    unidade = nome[1] + " " + nome[2] if len(nome) >= 3 else nome[1]
                else:
                    unidade = nome[0] + " " + nome[1] if len(nome) >= 2 else nome[0]

                arquivos_por_unidade.setdefault(unidade, []).append(caminho_csv)

            for unidade, arquivos in arquivos_por_unidade.items():
                print(f"Processando {unidade}...")
                wb = xl.load_workbook(self.__nome_excel)

                for caminho_csv in arquivos:
                    nome_arquivo = os.path.basename(caminho_csv)
                    mes_unidade = self.reconhecer_mes(caminho_csv)
                    if mes_unidade is None or mes_unidade[0] is None:
                        print(f"[AVISO] Pulando {nome_arquivo} por não conseguir reconhecer mês/unidade.")
                        continue
                    mes, _ = mes_unidade

                    cfop_dict = self.extrair_cfop(caminho_csv)
                    if not cfop_dict:
                        print(f"[AVISO] Sem CFOPs válidos em {nome_arquivo}. Pulando.")
                        continue

                    lista_col, lista_valor = self.achar_coluna(caminho_csv, mes, cfop_dict)

                    if any('saida' in p.lower() or 'saída' in p.lower() for p in nome_arquivo.split()):
                        sheet_name = "SAÍDAS"
                    else:
                        sheet_name = "ENTRADAS"

                    chosen_ws = None
                    for name in wb.sheetnames:
                        if normalize_text(name) == normalize_text(sheet_name):
                            chosen_ws = wb[name]
                            break
                    if chosen_ws is None:
                        print(f"[ERRO] Aba '{sheet_name}' não encontrada no template. Abas disponíveis: {wb.sheetnames}")
                        continue

                    for col, valor in zip(lista_col, lista_valor):
                        try:
                            cell_ref = f"{col}{mes}"
                            cell = chosen_ws[cell_ref]
                            cell.value = float(valor)
                            cell.number_format = numbers.FORMAT_NUMBER_00
                        except Exception as e:
                            print(f"[ERRO] Ao escrever célula {col}{mes} na aba {chosen_ws.title}: {e}")

                pasta_destino = self.verificar_unidade(unidade)
                if pasta_destino:
                    os.makedirs(pasta_destino, exist_ok=True)
                    caminho_excel = os.path.join(pasta_destino, f"Planilha_{unidade}.xlsx")
                else:
                    caminho_excel = os.path.join(base_dir, f"Planilha_{unidade}.xlsx")

                try:
                    wb.save(caminho_excel)
                    wb.close()
                    print(f"Arquivo salvo em: {caminho_excel}")
                except Exception as e:
                    print(f"[ERRO] Falha ao salvar arquivo '{caminho_excel}': {e}")

        except Exception:
            print("[ERRO] Exceção durante preenchimento de planilhas:")
            traceback.print_exc()


if __name__ == "__main__":
    try:
        ex = ExcelProcessor(caminho2, caminho, planilha_template)
        ex.preencher_planilha()
    except Exception as e:
        print(f"[ERRO GERAL] {e}")
        traceback.print_exc()
