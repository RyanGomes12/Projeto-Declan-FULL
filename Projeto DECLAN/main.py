import sys
import customtkinter as ctk
from tkinter import filedialog, messagebox

import runpy
import io
import contextlib
import threading
import queue
import pathlib
import ctypes


ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


def get_documentos_path():
    """Retorna o caminho da pasta Documentos, independente do idioma do Windows."""
    try:
        CSIDL_PERSONAL = 5
        SHGFP_TYPE_CURRENT = 0
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_PERSONAL, None, SHGFP_TYPE_CURRENT, buf) == 0:
            return pathlib.Path(buf.value)
    except Exception:
        pass
    return pathlib.Path.home() / "Documents"


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Automatizador de Planilhas")
        self.geometry("850x650")

        base_dir = get_documentos_path() / "Projeto_Automatizado"
        pasta_padrao = base_dir / "Dados_CSV"
        pasta_padrao.mkdir(parents=True, exist_ok=True)

        self.caminho_csv = ctk.StringVar(value=str(pasta_padrao))
        self.caminho_entrada = ctk.StringVar()

        self.animar_barra = False
        self.tela_inicial()

    def garantir_template(self):
        destino = get_documentos_path() / "Projeto_Automatizado" / "Planilha_Modelo.xlsx"
        destino.parent.mkdir(parents=True, exist_ok=True)

        if destino.exists():
            return

        if getattr(sys, "frozen", False):
            base_exe = pathlib.Path(sys.executable).parent
            candidatos = [
                base_exe / "Planilha_Modelo.xlsx",
                base_exe / "_internal" / "Planilha_Modelo.xlsx",
                base_exe / "Planilha DECLAN.xlsx",
                base_exe / "_internal" / "Planilha DECLAN.xlsx",
            ]
            origem = next((p for p in candidatos if p.exists()), None)
        else:
            candidatos = [
                pathlib.Path(__file__).parent / "Planilha_Modelo.xlsx",
                pathlib.Path(__file__).parent / "Planilha DECLAN.xlsx",
            ]
            origem = next((p for p in candidatos if p.exists()), None)

        if origem is None or not origem.exists():
            raise FileNotFoundError(
                "Template não encontrado.\n"
                f"Destino esperado: {destino}"
            )

        import shutil
        shutil.copy2(origem, destino)

    def limpar_tela(self):
        for widget in self.winfo_children():
            widget.destroy()

    def tela_inicial(self):
        self.limpar_tela()

        titulo = ctk.CTkLabel(self, text="AUTOMATIZADOR DE PLANILHAS", font=ctk.CTkFont(size=24, weight="bold"))
        titulo.pack(pady=20)

        aviso = (
            "Antes de processar, confirme se os arquivos de entrada seguem o padrão de nomes esperado pelo sistema.\n\n"
            "Exemplos:\n"
            " - Entradas: 'UO 08 01'\n"
            " - Saídas: 'Saida UO 08 01'\n\n"
            "Se o seu padrão for diferente, ajuste a lógica de leitura dos nomes nos scripts."
        )
        label_aviso = ctk.CTkLabel(self, text=aviso, justify="center", wraplength=700)
        label_aviso.pack(pady=10)

        frame = ctk.CTkFrame(self)
        frame.pack(pady=20)

        ctk.CTkLabel(frame, text="Pasta dos PDFs:").grid(row=0, column=0, padx=10, pady=10)
        entrada = ctk.CTkEntry(frame, textvariable=self.caminho_entrada, width=400)
        entrada.grid(row=0, column=1, padx=10)
        ctk.CTkButton(frame, text="Selecionar", command=self.selecionar_entrada).grid(row=0, column=2, padx=10)

        botao = ctk.CTkButton(self, text="Próximo passo ▶", command=self.proximo_passo)
        botao.pack(pady=30)

    def selecionar_entrada(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta dos PDFs")
        if pasta:
            self.caminho_entrada.set(pasta)

    def proximo_passo(self):
        if not self.caminho_entrada.get():
            messagebox.showwarning("Campo obrigatório", "Por favor, selecione a pasta com os PDFs antes de continuar.")
            return
        self.tela_processamento("Extraindo e tratando arquivos...", self.executar_scripts_iniciais)

    def tela_processamento(self, mensagem, funcao_processo):
        self.limpar_tela()

        self.label_status = ctk.CTkLabel(self, text=mensagem, font=ctk.CTkFont(size=18))
        self.label_status.pack(pady=20)

        self.barra = ctk.CTkProgressBar(self, width=400)
        self.barra.pack(pady=10)
        self.barra.set(0)

        self.console = ctk.CTkTextbox(self, width=700, height=350, wrap="word")
        self.console.pack(pady=15)
        self.console.insert("end", "🟡 Iniciando processo...\n")
        self.console.configure(state="disabled")

        self.animar_barra = True
        self.atualizar_barra()

        threading.Thread(target=funcao_processo, daemon=True).start()

    def atualizar_barra(self):
        if self.animar_barra:
            valor = self.barra.get() + 0.01
            if valor > 1:
                valor = 0
            self.barra.set(valor)
            self.after(100, self.atualizar_barra)

    def adicionar_log(self, texto: str):
        def _append():
            self.console.configure(state="normal")
            self.console.insert("end", texto)
            self.console.see("end")
            self.console.configure(state="disabled")

        self.after(0, _append)

    def executar_script(self, nome_script, *args) -> int:
        modulo = nome_script.replace(".py", "").strip()
        self.adicionar_log(f"\n[EXECUTANDO] {modulo} {' '.join(map(str, args))}\n")

        q = queue.Queue()
        erro = {"exc": None}

        class QueueWriter(io.TextIOBase):
            def write(self, s):
                if s:
                    q.put(s)
                return len(s)

            def flush(self):
                pass

        writer = QueueWriter()

        def runner():
            old_argv = sys.argv[:]
            try:
                sys.argv = [modulo] + [str(a) for a in args]
                with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                    runpy.run_module(modulo, run_name="__main__")
            except Exception as e:
                erro["exc"] = e
            finally:
                sys.argv = old_argv

        t = threading.Thread(target=runner, daemon=True)
        t.start()

        while t.is_alive():
            try:
                self.adicionar_log(q.get(timeout=0.1))
            except queue.Empty:
                pass

        while not q.empty():
            self.adicionar_log(q.get())

        if erro["exc"] is not None:
            self.adicionar_log(f"\n[ERRO] {modulo}: {erro['exc']}\n")
            return 1

        self.adicionar_log(f"\n[PROCESSO {modulo} finalizado]\n")
        return 0

    def executar_scripts_iniciais(self):
        def worker():
            try:
                self.garantir_template()
                pasta_entrada = self.caminho_entrada.get()
                pasta_csv = self.caminho_csv.get()

                self.after(0, lambda: self.label_status.configure(text="📄 Extraindo PDFs..."))
                rc1 = self.executar_script("parte1.py", pasta_entrada, pasta_csv)
                if rc1 != 0:
                    raise RuntimeError(f"parte1.py retornou código {rc1}")

                self.after(0, lambda: self.label_status.configure(text="📊 Tratando CSVs..."))
                rc2 = self.executar_script("Tratar_csv.py", pasta_csv)
                if rc2 != 0:
                    raise RuntimeError(f"Tratar_csv.py retornou código {rc2}")

                self.after(0, lambda: self.label_status.configure(text="🧾 Ajustando planilha base..."))
                rc3 = self.executar_script("Tratar_excel.py", pasta_csv, pasta_entrada)
                if rc3 != 0:
                    raise RuntimeError(f"Tratar_excel.py retornou código {rc3}")

                self.animar_barra = False
                self.after(0, lambda: (
                    messagebox.showinfo("Etapa concluída", "Extração, tratamento e ajustes da planilha base finalizados!"),
                    self.tela_excel()
                ))

            except Exception as e:
                self.animar_barra = False
                self.adicionar_log(f"\n[ERRO DETALHADO] {e}\n")
                self.after(0, lambda: (
                    messagebox.showerror("Erro", f"Ocorreu um erro durante o processamento:\n\n{e}"),
                    self.label_status.configure(text="❌ Erro detectado — veja o log acima.")
                ))

        threading.Thread(target=worker, daemon=True).start()

    def tela_excel(self):
        self.limpar_tela()
        label = ctk.CTkLabel(self, text="Agora vamos gerar as planilhas Excel finais.", font=ctk.CTkFont(size=18))
        label.pack(pady=30)
        botao = ctk.CTkButton(self, text="Gerar planilhas Excel 📊", command=self.iniciar_excel, width=250)
        botao.pack(pady=20)

    def iniciar_excel(self):
        self.tela_processamento("Gerando planilhas Excel...", self.executar_parte_excel)

    def executar_parte_excel(self):
        def worker():
            try:
                pasta_entrada = self.caminho_entrada.get()
                pasta_csv = self.caminho_csv.get()

                self.after(0, lambda: self.label_status.configure(text="🧮 Preenchendo planilhas Excel..."))
                rc = self.executar_script("parte_excel.py", pasta_csv, pasta_entrada)
                if rc != 0:
                    raise RuntimeError(f"parte_excel.py retornou código {rc}")

                self.animar_barra = False
                self.after(0, lambda: (
                    messagebox.showinfo("Finalizado", "Planilhas Excel geradas com sucesso!"),
                    self.tela_inicial()
                ))
            except Exception as e:
                self.animar_barra = False
                self.adicionar_log(f"\n[ERRO DETALHADO] {e}\n")
                self.after(0, lambda: (
                    messagebox.showerror("Erro", f"Erro ao gerar as planilhas.\n\n{e}\n\nVerifique o log acima."),
                    self.label_status.configure(text="❌ Erro detectado — veja o log acima.")
                ))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
