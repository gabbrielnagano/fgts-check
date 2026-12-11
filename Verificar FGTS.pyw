"""
Verificar FGTS — janela para rodar a verificação com duplo clique.

Substitui o antigo executar_fgts.bat: arquivos .pyw abrem direto pelo Python
(sem prompt de comando) e não passam pelo bloqueio que o Windows aplica a
arquivos .bat baixados da internet.

Requisitos: Python instalado (python.org) e  pip install -r requirements.txt
"""
import contextlib
import io
import os
import queue
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

PASTA = Path(__file__).resolve().parent
sys.path.insert(0, str(PASTA))


def abrir(caminho: Path):
    """Abre arquivo/pasta no programa padrão do sistema."""
    if sys.platform.startswith("win"):
        os.startfile(caminho)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(caminho)])
    else:
        subprocess.Popen(["xdg-open", str(caminho)])


class _Escritor(io.TextIOBase):
    """Envia o que o script imprime para a janela, linha a linha."""

    def __init__(self, fila):
        self.fila = fila

    def write(self, texto):
        self.fila.put(("texto", texto))
        return len(texto)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Verificação de FGTS")
        self.geometry("1000x560")
        self.minsize(700, 420)
        self.fila = queue.Queue()
        self.ok = False

        try:
            import fgts_automacao as fa
            self.fa = fa
        except ImportError as e:
            self.withdraw()
            messagebox.showerror(
                "Dependências ausentes",
                f"Não foi possível carregar o script ({e}).\n\n"
                "Abra o Prompt de Comando nesta pasta e rode:\n"
                "    pip install -r requirements.txt")
            self.destroy()
            return

        self.entrada = tk.StringVar(value=str(fa.PASTA_ENTRADA_PADRAO))
        self.base = Path(fa.ARQUIVO_BASE_PADRAO)
        self._montar_tela()
        self.ok = True
        self.after(100, self._ler_fila)

    # ------------------------------------------------------------------ tela
    def _montar_tela(self):
        topo = ttk.Frame(self, padding=(12, 12, 12, 6))
        topo.pack(fill="x")
        ttk.Label(topo, text="Pasta com as planilhas:").pack(side="left")
        ttk.Entry(topo, textvariable=self.entrada).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(topo, text="Alterar…", command=self._escolher_pasta).pack(side="left")
        ttk.Button(topo, text="Abrir pasta", command=self._abrir_pasta).pack(side="left", padx=(6, 0))

        botoes = ttk.Frame(self, padding=(12, 0, 12, 6))
        botoes.pack(fill="x")
        self.btn_verificar = ttk.Button(botoes, text="▶  Verificar duplicidades", command=self._verificar)
        self.btn_verificar.pack(side="left")
        self.btn_relatorio = ttk.Button(botoes, text="Abrir relatório", command=lambda: abrir(self.base),
                                        state="normal" if self.base.exists() else "disabled")
        self.btn_relatorio.pack(side="left", padx=6)
        self.status = ttk.Label(botoes, text="", font=("Segoe UI", 10, "bold"))
        self.status.pack(side="left", padx=12)

        self.saida = ScrolledText(self, font=("Consolas", 10), wrap="none", state="disabled")
        barra_h = ttk.Scrollbar(self, orient="horizontal", command=self.saida.xview)
        self.saida.configure(xscrollcommand=barra_h.set)
        barra_h.pack(side="bottom", fill="x", padx=12, pady=(0, 12))
        self.saida.pack(fill="both", expand=True, padx=12)
        self._escrever("Coloque as planilhas de FGTS na pasta acima e clique em “Verificar duplicidades”.\n")

    def _escolher_pasta(self):
        pasta = filedialog.askdirectory(initialdir=self.entrada.get())
        if pasta:
            self.entrada.set(pasta)

    def _abrir_pasta(self):
        pasta = Path(self.entrada.get())
        pasta.mkdir(parents=True, exist_ok=True)
        abrir(pasta)

    def _escrever(self, texto):
        self.saida.configure(state="normal")
        self.saida.insert("end", texto)
        self.saida.see("end")
        self.saida.configure(state="disabled")

    # ------------------------------------------------------------- execução
    def _verificar(self):
        self.btn_verificar.configure(state="disabled")
        self.status.configure(text="Verificando…", foreground="")
        self.saida.configure(state="normal")
        self.saida.delete("1.0", "end")
        self.saida.configure(state="disabled")
        argv = ["--entrada", self.entrada.get(), "--base", str(self.base)]
        threading.Thread(target=self._executar, args=(argv,), daemon=True).start()

    def _executar(self, argv):
        escritor = _Escritor(self.fila)
        resumo, erro = None, None
        with contextlib.redirect_stdout(escritor), contextlib.redirect_stderr(escritor):
            try:
                resumo = self.fa.main(argv)
            except SystemExit as e:          # ex.: relatório aberto no Excel
                erro = str(e.code).strip() if e.code else None
            except Exception:
                erro = "Erro inesperado:\n" + traceback.format_exc()
        self.fila.put(("fim", (resumo, erro)))

    def _ler_fila(self):
        try:
            while True:
                tipo, dado = self.fila.get_nowait()
                if tipo == "texto":
                    self._escrever(dado)
                else:
                    self._finalizar(*dado)
        except queue.Empty:
            pass
        self.after(100, self._ler_fila)

    def _finalizar(self, resumo, erro):
        self.btn_verificar.configure(state="normal")
        if self.base.exists():
            self.btn_relatorio.configure(state="normal")
        if erro:
            self._escrever("\n" + erro + "\n")
            self.status.configure(text="Erro — veja a mensagem abaixo", foreground="#B00020")
        elif not resumo or resumo["total"] == 0:
            self.status.configure(text="Nenhum lançamento encontrado", foreground="")
        elif resumo["falhas"]:
            self.status.configure(
                text=f"⚠ {resumo['falhas']} duplicidade(s) em {resumo['funcionarios']} funcionário(s)",
                foreground="#B00020")
        else:
            self.status.configure(text="✔ Nenhuma duplicidade encontrada", foreground="#1B7F3B")


if __name__ == "__main__":
    app = App()
    if app.ok:
        app.mainloop()
