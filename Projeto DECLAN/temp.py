import os
from pathlib import Path


def get_default_output_dir():
    return Path.home() / "Documents" / "Projeto_Automatizado" / "Saida"


caminho = str(get_default_output_dir())

for raiz, pastas, arquivos in os.walk(caminho):
    for arquivo in arquivos:
        if arquivo.endswith('.xlsx'):
            caminho_arquivo = os.path.join(raiz, arquivo)
            os.remove(caminho_arquivo)
            print(f"🗑️ Arquivo excluído: {caminho_arquivo}")
        else:
            print(f"Arquivo ignorado: {arquivo}")
