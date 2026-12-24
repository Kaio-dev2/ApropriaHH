"""Janela do ApropriaHH. O gerador roda em outro processo para manter a tela responsiva."""

import os
import subprocess
import sys
import threading
import tkinter as tk
from datetime import date
from tkinter import filedialog, messagebox, ttk

# O atalho usa Documentos/ApropriaHH como diretório de trabalho.
INSTALADO = "--instalado" in sys.argv
PASTA_APP = os.path.dirname(os.path.abspath(__file__))
BASE = os.getcwd() if INSTALADO else PASTA_APP
SCRIPT = os.path.join(PASTA_APP, "gerar_relatorio.py")
RAIZ_PADRAO = os.path.join(BASE if INSTALADO else os.path.dirname(BASE), "exemplos")
PYTHON = sys.executable
if INSTALADO and os.name == "nt":
    ambiente = os.path.dirname(sys.executable)
    os.environ["TCL_LIBRARY"] = os.path.join(ambiente, "tcl", "tcl8.6")
    os.environ["TK_LIBRARY"] = os.path.join(ambiente, "tcl", "tk8.6")
    # O gerador precisa de stdout para enviar o progresso à janela.
    PYTHON = os.path.join(ambiente, "python.exe")
SEM_JANELA = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def monta_args(pasta, mes, de, ate, cliente, saida, usar_cache=True):
    """Monta a lista de argumentos para o gerar_relatorio.py."""
    args = ["--raiz", pasta.strip()]
    if de.strip() and ate.strip():
        args += ["--de", de.strip(), "--ate", ate.strip()]
    else:
        args += ["--mes", mes.strip()]
    if cliente.strip():
        args += ["--cliente", cliente.strip()]
    if saida.strip():
        args += ["--saida", saida.strip()]
    if not usar_cache:
        args += ["--sem-cache"]
    return args


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ApropriaHH | Apropriação de horas")
        self.resizable(False, False)
        self._rodando = False
        hoje = (
            date(2026, 6, 1)
            if os.path.isfile(
                os.path.join(RAIZ_PADRAO, "Aurora", "Aurora 08-06-2026.xlsx")
            )
            else date.today()
        )
        self.var_pasta = tk.StringVar(value=RAIZ_PADRAO)
        self.var_mes = tk.StringVar(value=f"{hoje.year}-{hoje.month:02d}")
        self.var_de = tk.StringVar()
        self.var_ate = tk.StringVar()
        self.var_cli = tk.StringVar()
        self.var_saida = tk.StringVar(value=f"relatorio_{hoje:%Y_%m}.xlsx")
        self.var_cache = tk.BooleanVar(value=True)
        self.var_status = tk.StringVar(value="Pronto.")

        frm = ttk.Frame(self, padding=14)
        frm.grid(sticky="nsew")
        r = 0

        ttk.Label(
            frm, text="ApropriaHH | Apropriação de horas", font=("Segoe UI", 13, "bold")
        ).grid(row=r, column=0, columnspan=3, sticky="w")
        r += 1
        ttk.Label(
            frm,
            text="Varre a pasta e todas as subpastas; usa a data do nome do arquivo.\n"
            "Lê arquivos .xlsx com data no nome (qualquer prefixo).",
            foreground="#595959",
        ).grid(row=r, column=0, columnspan=3, sticky="w", pady=(2, 10))
        r += 1

        ttk.Label(frm, text="Pasta principal:").grid(row=r, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.var_pasta, width=62).grid(
            row=r, column=1, sticky="we", padx=6
        )
        ttk.Button(frm, text="Escolher pasta…", command=self.escolher_pasta).grid(
            row=r, column=2
        )
        r += 1

        ttk.Label(frm, text="Mês (AAAA-MM):").grid(
            row=r, column=0, sticky="w", pady=(8, 0)
        )
        ttk.Entry(frm, textvariable=self.var_mes, width=14).grid(
            row=r, column=1, sticky="w", padx=6, pady=(8, 0)
        )
        r += 1
        ttk.Label(frm, text="De (DD-MM-AAAA):").grid(
            row=r, column=0, sticky="w", pady=(4, 0)
        )
        ttk.Entry(frm, textvariable=self.var_de, width=14).grid(
            row=r, column=1, sticky="w", padx=6, pady=(4, 0)
        )
        ttk.Label(frm, text="Até (DD-MM-AAAA):").grid(
            row=r + 1, column=0, sticky="w", pady=(4, 0)
        )
        ttk.Entry(frm, textvariable=self.var_ate, width=14).grid(
            row=r + 1, column=1, sticky="w", padx=6, pady=(4, 0)
        )
        ttk.Label(
            frm,
            text="Se preencher De/Até, eles valem no lugar do mês.",
            foreground="#595959",
        ).grid(row=r + 2, column=1, sticky="w", padx=6)
        r += 3

        ttk.Label(frm, text="Cliente (opcional):").grid(
            row=r, column=0, sticky="w", pady=(8, 0)
        )
        ttk.Entry(frm, textvariable=self.var_cli, width=22).grid(
            row=r, column=1, sticky="w", padx=6, pady=(8, 0)
        )
        r += 1
        ttk.Label(frm, text="Relatório de saída:").grid(
            row=r, column=0, sticky="w", pady=(4, 0)
        )
        ttk.Entry(frm, textvariable=self.var_saida, width=62).grid(
            row=r, column=1, sticky="we", padx=6, pady=(4, 0)
        )
        ttk.Button(frm, text="Salvar como…", command=self.escolher_arquivo).grid(
            row=r, column=2, sticky="we", pady=(4, 0)
        )
        r += 1

        chk = ttk.Checkbutton(
            frm,
            text="Usar cache (reprocessar só arquivos novos/alterados)",
            variable=self.var_cache,
        )
        chk.grid(row=r, column=0, columnspan=2, sticky="w", pady=(6, 2))
        ttk.Button(frm, text="Limpar cache", command=self.limpar_cache).grid(
            row=r, column=2, sticky="e", pady=(6, 2)
        )
        r += 1
        self.btn = ttk.Button(frm, text="Gerar relatório", command=self.gerar)
        self.btn.grid(row=r, column=0, columnspan=3, sticky="we", pady=(14, 6), ipady=6)
        r += 1
        self.prog = ttk.Progressbar(frm, mode="indeterminate")
        self.prog.grid(row=r, column=0, columnspan=3, sticky="we")
        r += 1
        ttk.Label(frm, textvariable=self.var_status, foreground="#1F3864").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(4, 0)
        )

    def escolher_pasta(self):
        inicial = self.var_pasta.get().strip()
        if not os.path.isdir(inicial):
            inicial = None
        pasta = filedialog.askdirectory(
            title="Selecione a pasta principal das apropriações", initialdir=inicial
        )
        if pasta:
            self.var_pasta.set(os.path.normpath(pasta))

    def escolher_arquivo(self):
        atual = self.var_saida.get().strip() or "relatorio.xlsx"
        pasta = os.path.dirname(os.path.join(BASE, atual))
        destino = filedialog.asksaveasfilename(
            parent=self,
            title="Salvar relatório como",
            initialdir=pasta if os.path.isdir(pasta) else BASE,
            initialfile=os.path.basename(atual),
            defaultextension=".xlsx",
            filetypes=[("Pasta de trabalho Excel", "*.xlsx")],
        )
        # Cancelar o diálogo preserva o destino que a pessoa já havia escolhido.
        if destino:
            self.var_saida.set(os.path.normpath(destino))

    def limpar_cache(self):
        pasta = self.var_pasta.get().strip()
        if not os.path.isdir(pasta):
            messagebox.showwarning("Pasta inválida", "Escolha uma pasta existente.")
            return
        try:
            subprocess.run(
                [
                    PYTHON, "-E", "-s", "-B",
                    "-X",
                    "utf8",
                    "-u",
                    SCRIPT,
                    "--raiz",
                    pasta,
                    "--limpar-cache",
                ],
                cwd=BASE,
                creationflags=SEM_JANELA,
                check=False,
            )
            messagebox.showinfo("Cache", "Cache removido.")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def gerar(self):
        if self._rodando:
            return
        pasta = self.var_pasta.get().strip()
        if not os.path.isdir(pasta):
            messagebox.showwarning("Pasta inválida", "Escolha uma pasta existente.")
            return
        args = monta_args(
            pasta,
            self.var_mes.get(),
            self.var_de.get(),
            self.var_ate.get(),
            self.var_cli.get(),
            self.var_saida.get(),
            self.var_cache.get(),
        )
        self._rodando = True
        self.btn.configure(state="disabled")
        self.prog.start(12)
        self.var_status.set("Lendo os arquivos...")
        threading.Thread(target=self._executar, args=(args,), daemon=True).start()

    def _executar(self, args):
        resumo, saida, erro = "", "", ""
        linhas_log = []
        try:
            p = subprocess.Popen(
                [PYTHON, "-E", "-s", "-B", "-X", "utf8", "-u", SCRIPT] + args,
                cwd=BASE,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=SEM_JANELA,
            )
            for linha in p.stdout:
                linha = linha.rstrip("\r\n")
                linhas_log.append(linha)
                if linha.startswith("linhas="):
                    resumo = linha
                elif linha.startswith("gerado:"):
                    saida = linha.split(":", 1)[1].strip()
                elif linha.startswith("  ["):
                    self.after(0, self.var_status.set, linha.strip())
                elif linha.strip():
                    self.after(0, self.var_status.set, linha.strip())
            p.wait()
            if p.returncode != 0 and not saida:
                uteis = [
                    x.strip()
                    for x in linhas_log
                    if x.strip() and not x.strip().startswith("[")
                ]
                detalhe = uteis[-1] if uteis else f"código de saída {p.returncode}"
                erro = f"O gerador terminou com erro:\n\n{detalhe}"
        except Exception as e:  # noqa: BLE001
            erro = f"Falha ao executar o gerador: {e}"
        self._gravar_log(args, linhas_log)
        self.after(0, self._fim, resumo, saida, erro)

    def _gravar_log(self, args, linhas):
        try:
            with open(
                os.path.join(BASE, "relatorio_log.txt"), "w", encoding="utf-8"
            ) as f:
                f.write("comando: " + " ".join([SCRIPT] + args) + "\n")
                f.write("\n".join(linhas) + "\n")
        except OSError:
            pass

    def _fim(self, resumo, saida, erro):
        self._rodando = False
        self.btn.configure(state="normal")
        self.prog.stop()
        if erro or not saida:
            self.var_status.set("Erro.")
            messagebox.showerror(
                "Erro",
                (erro or "Não foi possível gerar o relatório.")
                + "\n\nLog completo: relatorio_log.txt",
            )
            return
        caminho = saida if os.path.isabs(saida) else os.path.join(BASE, saida)
        self.var_status.set(f"Pronto: {caminho}")
        extra = ""
        if resumo:
            partes = dict(x.split("=", 1) for x in resumo.split() if "=" in x)
            extra = (
                f"\n\n{partes.get('arquivos', '?')} arquivos  ·  "
                f"{partes.get('linhas', '?')} lançamentos  ·  "
                f"total {partes.get('total', '?')} h  ·  "
                f"apropriadas {partes.get('aprop', '?')} h  ·  "
                f"pendências e ausências {partes.get('nao', '?')} h"
            )
        if messagebox.askyesno(
            "Concluído",
            f"Relatório gerado:\n{caminho}{extra}\n\nAbrir o relatório agora?",
        ):
            try:
                os.startfile(caminho)  # noqa: S606
            except OSError:
                messagebox.showinfo("Arquivo", f"Abra manualmente:\n{caminho}")


if __name__ == "__main__":
    App().mainloop()
