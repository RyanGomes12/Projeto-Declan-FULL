import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import sys
import ctypes
from pathlib import Path


def get_documentos_path():
    """Retorna o caminho da pasta 'Documentos' do usuário (em qualquer idioma)."""
    try:
        CSIDL_PERSONAL = 5
        SHGFP_TYPE_CURRENT = 0
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_PERSONAL, None, SHGFP_TYPE_CURRENT, buf) == 0:
            return Path(buf.value)
    except Exception:
        pass
    return Path.home() / "Documents"


# Diretório base genérico
base_dir = get_documentos_path() / "Projeto_Automatizado"
pasta_csvs = base_dir / "Dados_CSV"
arquivo_excel = base_dir / "Planilha_Modelo.xlsx"

os.makedirs(pasta_csvs, exist_ok=True)

print(f"[INFO] Usando pasta dos CSVs: {pasta_csvs}")
print(f"[INFO] Usando arquivo Excel base: {arquivo_excel}")

if not arquivo_excel.exists():
    print(f"[ERRO] Template 'Planilha_Modelo.xlsx' não encontrado em {arquivo_excel}")
    print(f"Coloque o arquivo 'Planilha_Modelo.xlsx' dentro da pasta: {base_dir}")
    sys.exit(1)


class ExcelProcessor:
    def __init__(self, pasta_csvs: str, arquivo_excel: str):
        self.pasta_csvs = pasta_csvs
        self.arquivo_excel = arquivo_excel

    def detectar_aba(self, nome_arquivo: str):
        nome = nome_arquivo.lower()
        if "saida" in nome or "saídas" in nome:
            return "SAÍDAS"
        return "ENTRADAS"

    def extrair_cfops_por_aba(self):
        cfops_por_aba = {"ENTRADAS": set(), "SAÍDAS": set()}

        if not os.path.exists(self.pasta_csvs):
            raise FileNotFoundError(f"[ERROR] Pasta não encontrada: {self.pasta_csvs}")

        for arquivo in os.listdir(self.pasta_csvs):
            if not arquivo.lower().endswith(".csv"):
                continue

            caminho_csv = os.path.join(self.pasta_csvs, arquivo)
            aba = self.detectar_aba(arquivo)

            try:
                df = pd.read_csv(caminho_csv, sep=",", encoding="utf-8")
                df.columns = [c.strip().upper() for c in df.columns]

                if "CFOP" not in df.columns:
                    print(f"[AVISO] Coluna 'CFOP' não encontrada em {arquivo}.")
                    continue

                for val in df["CFOP"].dropna():
                    try:
                        val = str(val).strip().replace(".", "")
                        cfops_por_aba[aba].add(int(val))
                    except ValueError:
                        continue

            except Exception as e:
                print(f"[AVISO] Erro ao ler {arquivo}: {e}")

        return cfops_por_aba

    def aplicar_estilo(self, ws, col):
        fonte = Font(name="Arial", size=11, bold=True)
        alinhamento = Alignment(horizontal="center", vertical="center")
        preenchimento = PatternFill(start_color="DAEEF3", end_color="DAEEF3", fill_type="solid")

        borda_pontilhada = Side(border_style="dotted", color="000000")
        borda_preta_media = Side(border_style="medium", color="000000")

        celula_cfop = ws.cell(row=3, column=col)
        celula_cfop.font = fonte
        celula_cfop.alignment = alinhamento
        celula_cfop.fill = preenchimento

        celula_titulo = ws.cell(row=4, column=col, value="VALOR CONTÁBIL")
        celula_titulo.font = fonte
        celula_titulo.alignment = alinhamento
        celula_titulo.fill = preenchimento
        celula_titulo.border = Border(left=borda_preta_media, right=borda_preta_media)

        for linha in range(5, 18):
            celula = ws.cell(row=linha, column=col)
            celula.font = fonte
            celula.alignment = alinhamento
            celula.fill = preenchimento
            bottom = borda_preta_media if linha == 17 else borda_pontilhada
            celula.border = Border(left=borda_preta_media, right=borda_preta_media, bottom=bottom)

        letra_coluna = get_column_letter(col)
        ws.cell(row=17, column=col).value = f"=SUBTOTAL(9,{letra_coluna}5:{letra_coluna}16)"

    def processar_planilha(self):
        wb = load_workbook(self.arquivo_excel)
        cfops_por_aba = self.extrair_cfops_por_aba()

        for aba, cfops_csv in cfops_por_aba.items():
            if aba not in wb.sheetnames:
                print(f"[AVISO] Aba '{aba}' não encontrada na planilha.")
                continue

            ws = wb[aba]
            cfops_planilha = []
            for col in range(1, ws.max_column + 1):
                valor = ws.cell(row=3, column=col).value
                if valor is None:
                    continue
                try:
                    valor_int = int(str(valor).strip().replace(".", ""))
                    cfops_planilha.append((col, valor_int))
                except ValueError:
                    continue

            if not cfops_planilha:
                print(f"[AVISO] Nenhum CFOP encontrado na aba {aba}.")
                continue

            cfops_existentes = {v for _, v in cfops_planilha}

            for cfop in sorted(cfops_csv):
                if cfop in cfops_existentes:
                    continue

                cfops_numeros = [v for _, v in cfops_planilha]
                mais_proximo = min(cfops_numeros, key=lambda x: abs(x - cfop))
                col_proximo = [col for col, v in cfops_planilha if v == mais_proximo][0]

                nova_coluna = col_proximo if cfop < mais_proximo else col_proximo + 1
                ws.insert_cols(nova_coluna)

                ws.cell(row=3, column=nova_coluna, value=cfop)
                cfops_planilha.append((nova_coluna, cfop))
                cfops_planilha.sort(key=lambda x: x[1])

                self.aplicar_estilo(ws, nova_coluna)

                print(f"[OK] Inserido CFOP {cfop} na aba {aba} (coluna {nova_coluna}).")

        wb.save(self.arquivo_excel)
        print(f"[OK] Arquivo atualizado: {self.arquivo_excel}")


if __name__ == "__main__":
    ExcelProcessor(str(pasta_csvs), str(arquivo_excel)).processar_planilha()
