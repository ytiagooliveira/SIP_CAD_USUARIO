"""
SIP · Cadastro e Permissões
Aplicativo de janela única: carrega a planilha uma vez e executa
cadastro -> busca do IdUsuario -> atribuição de permissão.
"""
import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter.font as tkfont

import sip_core as core

APP_NOME = "SIP · Cadastro e Permissões"
CONFIG_PATH = Path.home() / ".sip_cadastro_config.json"   # nunca guarda a chave de acesso
AMBIENTES = ("Homologação", "Produção")

AZUL = "#1F4E79"
AZUL_CLARO = "#2E75B6"
CINZA = "#5A6472"


def carregar_config() -> dict:
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def salvar_config(dados: dict) -> None:
    try:
        CONFIG_PATH.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def abrir_no_sistema(caminho) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(caminho))  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(caminho)])
        else:
            subprocess.Popen(["xdg-open", str(caminho)])
    except Exception as e:
        messagebox.showerror(APP_NOME, f"Não consegui abrir:\n{caminho}\n\n{e}")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NOME)
        self.geometry("1060x820")
        self.minsize(960, 740)
        self.cfg = carregar_config()
        self.linhas: list[core.Linha] = []
        self.caminho: Path | None = None
        self.fila: queue.Queue = queue.Queue()
        self.cancelar = threading.Event()
        self.thread: threading.Thread | None = None
        self.relatorio: Path | None = None
        self._debounce = None

        self._estilo()
        self._montar()
        self._trocar_ambiente(inicial=True)
        self.after(100, self._ler_fila)
        self.protocol("WM_DELETE_WINDOW", self._fechar)

    # ------------------------------------------------------------------ visual
    def _estilo(self):
        fonte = "Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans"
        tkfont.nametofont("TkDefaultFont").configure(family=fonte, size=10)
        tkfont.nametofont("TkTextFont").configure(family=fonte, size=10)
        st = ttk.Style(self)
        for tema in ("vista", "clam"):
            if tema in st.theme_names():
                st.theme_use(tema)
                break
        st.configure("Titulo.TLabel", font=(fonte, 17, "bold"), foreground=AZUL)
        st.configure("Sub.TLabel", foreground=CINZA)
        st.configure("Sec.TLabelframe.Label", font=(fonte, 10, "bold"), foreground=AZUL)
        st.configure("Treeview", rowheight=24)
        st.configure("Treeview.Heading", font=(fonte, 9, "bold"))
        self.fonte = fonte

    def _montar(self):
        raiz = ttk.Frame(self, padding=(18, 12))
        raiz.pack(fill="both", expand=True)
        raiz.columnconfigure(0, weight=1)
        raiz.rowconfigure(3, weight=1)   # prévia
        raiz.rowconfigure(4, weight=1)   # execução

        topo = ttk.Frame(raiz)
        topo.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(topo, text="Cadastro de usuários no SIP", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(topo, text="Cadastro  →  busca do ID do usuário  →  atribuição de permissão. "
                             "Carregue a planilha uma vez e clique em Iniciar.",
                  style="Sub.TLabel").pack(anchor="w")

        # ---- conexão + parâmetros lado a lado
        meio = ttk.Frame(raiz)
        meio.grid(row=1, column=0, sticky="ew")
        meio.columnconfigure(0, weight=3)
        meio.columnconfigure(1, weight=2)

        con = ttk.LabelFrame(meio, text=" 1 · Conexão ", style="Sec.TLabelframe", padding=10)
        con.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        con.columnconfigure(1, weight=1)
        ttk.Label(con, text="Ambiente").grid(row=0, column=0, sticky="w", pady=3)
        self.v_amb = tk.StringVar(value=self.cfg.get("ambiente", AMBIENTES[0]))
        cb = ttk.Combobox(con, textvariable=self.v_amb, values=AMBIENTES, state="readonly", width=16)
        cb.grid(row=0, column=1, sticky="w", pady=3)
        cb.bind("<<ComboboxSelected>>", lambda e: self._trocar_ambiente())
        ttk.Label(con, text="URL do serviço").grid(row=1, column=0, sticky="w", pady=3)
        self.v_url = tk.StringVar()
        ttk.Entry(con, textvariable=self.v_url).grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Label(con, text="Chave de acesso").grid(row=2, column=0, sticky="w", pady=3)
        fc = ttk.Frame(con)
        fc.grid(row=2, column=1, sticky="ew", pady=3)
        fc.columnconfigure(0, weight=1)
        self.v_chave = tk.StringVar()
        self.e_chave = ttk.Entry(fc, textvariable=self.v_chave, show="•")
        self.e_chave.grid(row=0, column=0, sticky="ew")
        self.v_mostrar = tk.BooleanVar(value=False)
        ttk.Checkbutton(fc, text="mostrar", variable=self.v_mostrar,
                        command=lambda: self.e_chave.configure(show="" if self.v_mostrar.get() else "•")
                        ).grid(row=0, column=1, padx=(8, 0))
        self.v_ssl = tk.BooleanVar(value=self.cfg.get("verificar_ssl", True))
        ttk.Checkbutton(con, text="Verificar certificado SSL (desmarque só se der erro de certificado)",
                        variable=self.v_ssl).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))
        ttk.Label(con, text="A chave não é gravada: digite-a a cada vez que abrir o aplicativo.",
                  style="Sub.TLabel").grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 0))

        par = ttk.LabelFrame(meio, text=" 2 · Valores padrão ", style="Sec.TLabelframe", padding=10)
        par.grid(row=0, column=1, sticky="nsew")
        par.columnconfigure(1, weight=1)
        self.v_sis = tk.StringVar(value=self.cfg.get("id_sistema", ""))
        self.v_perfil = tk.StringVar(value=self.cfg.get("id_perfil", ""))
        self.v_sta = tk.StringVar(value=self.cfg.get("sta_operacao", "A"))
        for i, (rot, var) in enumerate((("ID do sistema", self.v_sis),
                                        ("ID do perfil", self.v_perfil),
                                        ("StaOperacao (permissão)", self.v_sta))):
            ttk.Label(par, text=rot).grid(row=i, column=0, sticky="w", pady=3)
            ttk.Entry(par, textvariable=var, width=18).grid(row=i, column=1, sticky="ew", pady=3, padx=(8, 0))
            var.trace_add("write", lambda *a: self._agendar_previa())
        ttk.Label(par, text="Usados quando a planilha não tem a coluna\n(ou a célula está vazia).",
                  style="Sub.TLabel").grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))

        # ---- planilha
        pl = ttk.LabelFrame(raiz, text=" 3 · Planilha ", style="Sec.TLabelframe", padding=10)
        pl.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        pl.columnconfigure(1, weight=1)
        ttk.Button(pl, text="Escolher planilha…", command=self._escolher).grid(row=0, column=0, sticky="w")
        self.v_arq = tk.StringVar(value="Nenhuma planilha carregada")
        ttk.Label(pl, textvariable=self.v_arq, style="Sub.TLabel").grid(row=0, column=1, sticky="w", padx=10)
        ttk.Button(pl, text="Baixar modelo", command=self._modelo).grid(row=0, column=2, sticky="e")
        self.v_pular = tk.BooleanVar(value=self.cfg.get("pular_concluidas", True))
        ttk.Checkbutton(pl, text="Pular linhas já CONCLUIDO (ao recarregar um relatório anterior)",
                        variable=self.v_pular, command=self._agendar_previa
                        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        # ---- prévia
        pv = ttk.Frame(raiz)
        pv.grid(row=3, column=0, sticky="nsew", pady=(6, 0))
        pv.columnconfigure(0, weight=1)
        pv.rowconfigure(0, weight=1)
        cols = ("linha", "cpf", "sigla", "nome", "orgao", "unidade", "perfil", "situacao")
        self.tree = ttk.Treeview(pv, columns=cols, show="headings", height=6)
        for c, t, w in (("linha", "Linha", 50), ("cpf", "CPF", 105), ("sigla", "Sigla", 150),
                        ("nome", "Nome", 230), ("orgao", "Órgão", 80), ("unidade", "Unidade", 90),
                        ("perfil", "Perfil", 90), ("situacao", "Situação", 230)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w", stretch=(c in ("nome", "situacao")))
        self.tree.tag_configure("erro", background="#FDE8E8")
        self.tree.tag_configure("aviso", background="#FFF6DD")
        self.tree.tag_configure("ok", background="#E6F4EA")
        self.tree.tag_configure("pulada", foreground="#8A8A8A")
        sb = ttk.Scrollbar(pv, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.v_resumo_previa = tk.StringVar(value="")
        ttk.Label(pv, textvariable=self.v_resumo_previa, style="Sub.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(3, 0))

        # ---- execução
        ex = ttk.LabelFrame(raiz, text=" 4 · Execução ", style="Sec.TLabelframe", padding=10)
        ex.grid(row=4, column=0, sticky="nsew", pady=(8, 0))
        ex.columnconfigure(0, weight=1)
        ex.rowconfigure(3, weight=1)
        barra = ttk.Frame(ex)
        barra.grid(row=0, column=0, sticky="ew")
        self.b_iniciar = tk.Button(barra, text="▶  Iniciar", command=self._iniciar,
                                   bg=AZUL_CLARO, fg="white", activebackground=AZUL, activeforeground="white",
                                   relief="flat", padx=22, pady=6, font=(self.fonte, 10, "bold"), cursor="hand2")
        self.b_iniciar.pack(side="left")
        self.b_cancelar = ttk.Button(barra, text="Cancelar", command=self._cancelar, state="disabled")
        self.b_cancelar.pack(side="left", padx=8)
        self.b_rel = ttk.Button(barra, text="Abrir relatório", command=lambda: abrir_no_sistema(self.relatorio),
                                state="disabled")
        self.b_rel.pack(side="right")
        self.b_pasta = ttk.Button(barra, text="Abrir pasta", command=lambda: abrir_no_sistema(self.relatorio.parent),
                                  state="disabled")
        self.b_pasta.pack(side="right", padx=8)

        self.v_etapa = tk.StringVar(value="Aguardando.")
        ttk.Label(ex, textvariable=self.v_etapa).grid(row=1, column=0, sticky="w", pady=(8, 2))
        self.pb = ttk.Progressbar(ex, mode="determinate", maximum=100)
        self.pb.grid(row=2, column=0, sticky="ew", pady=(0, 2))
        self.log = tk.Text(ex, height=8, wrap="word", state="disabled", relief="solid", borderwidth=1,
                           font=("Consolas" if sys.platform.startswith("win") else "DejaVu Sans Mono", 9))
        self.log.grid(row=3, column=0, sticky="nsew", pady=(6, 0))
        for tag, cor in (("ok", "#1E7B34"), ("erro", "#B3261E"), ("aviso", "#9A6700"), ("etapa", AZUL)):
            self.log.tag_configure(tag, foreground=cor)
        self.log.tag_configure("etapa", foreground=AZUL, font=(self.fonte, 9, "bold"))

    # ------------------------------------------------------------------ ambiente / config
    def _trocar_ambiente(self, inicial=False):
        if not inicial and getattr(self, "_amb_atual", None) == "Produção":
            self.cfg["url_producao"] = self.v_url.get().strip()   # guarda a URL digitada ao sair da produção
        self._amb_atual = self.v_amb.get()
        if self._amb_atual == "Homologação":
            self.v_url.set(core.URL_HOMOLOGACAO)
        else:
            self.v_url.set(self.cfg.get("url_producao", ""))

    def _salvar(self):
        d = dict(self.cfg)
        d.update(ambiente=self.v_amb.get(), id_sistema=self.v_sis.get().strip(),
                 id_perfil=self.v_perfil.get().strip(), sta_operacao=self.v_sta.get().strip(),
                 verificar_ssl=self.v_ssl.get(), pular_concluidas=self.v_pular.get())
        if self.v_amb.get() == "Produção":
            d["url_producao"] = self.v_url.get().strip()
        self.cfg = d
        salvar_config(d)

    def _core_cfg(self) -> core.Config:
        return core.Config(url=self.v_url.get().strip(), chave=self.v_chave.get().strip(),
                           id_sistema=self.v_sis.get().strip(), id_perfil=self.v_perfil.get().strip(),
                           sta_operacao=self.v_sta.get().strip(), verificar_ssl=self.v_ssl.get(),
                           pular_concluidas=self.v_pular.get())

    # ------------------------------------------------------------------ planilha
    def _escolher(self):
        arq = filedialog.askopenfilename(
            title="Escolha a planilha", initialdir=self.cfg.get("ultima_pasta") or str(Path.home()),
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if not arq:
            return
        try:
            self.linhas = core.ler_planilha(arq)
        except core.ErroPlanilha as e:
            messagebox.showerror(APP_NOME, str(e))
            return
        self.caminho = Path(arq)
        self.cfg["ultima_pasta"] = str(self.caminho.parent)
        self.v_arq.set(f"{self.caminho.name}  ·  {len(self.linhas)} linha(s)")
        self._atualizar_previa()

    def _modelo(self):
        destino = filedialog.asksaveasfilename(
            title="Salvar modelo", defaultextension=".xlsx", initialfile="modelo_usuarios.xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")])
        if destino:
            try:
                core.gerar_modelo(destino)
                messagebox.showinfo(APP_NOME, "Modelo salvo.\nPreencha e carregue com 'Escolher planilha…'.")
            except Exception as e:
                messagebox.showerror(APP_NOME, f"Não consegui salvar o modelo:\n{e}")

    def _agendar_previa(self):
        if self._debounce:
            self.after_cancel(self._debounce)
        self._debounce = self.after(300, self._atualizar_previa)

    def _atualizar_previa(self):
        self._debounce = None
        self.tree.delete(*self.tree.get_children())
        if not self.linhas:
            self.v_resumo_previa.set("")
            return
        core.preparar(self.linhas, self._core_cfg())
        n_err = n_av = n_pul = 0
        for l in self.linhas:
            if l.pular:
                sit, tag = "já concluída (será pulada)", "pulada"
                n_pul += 1
            elif l.status_final:   # resultado da última execução
                sit = l.status_final + (f": {l.detalhe}" if l.detalhe else "")
                if l.status_final == "CONCLUIDO":
                    tag = "ok"
                elif l.status_final in ("INTERROMPIDO", "NAO_PROCESSADO", "VERIFICAR_PERMISSAO"):
                    tag = "aviso"
                else:
                    tag = "erro"
                    n_err += 1
            elif l.erros:
                sit, tag = "ERRO: " + "; ".join(l.erros), "erro"
                n_err += 1
            elif l.avisos:
                sit, tag = "aviso: " + "; ".join(l.avisos), "aviso"
                n_av += 1
            else:
                sit, tag = "ok", ""
            self.tree.insert("", "end", tags=(tag,) if tag else (),
                             values=(l.n, l.cpf, l.sigla, l.nome, l.id_orgao, l.id_unidade, l.id_perfil, sit))
        validas = len(self.linhas) - n_err - n_pul
        if any(l.status_final for l in self.linhas if not l.pular):
            ok = sum(1 for l in self.linhas if l.status_final == "CONCLUIDO")
            self.v_resumo_previa.set(f"Resultado: {ok} de {len(self.linhas)} concluída(s) · {n_err} com falha. "
                                     f"Detalhes no relatório.")
        else:
            self.v_resumo_previa.set(f"{len(self.linhas)} linha(s): {validas} para processar · "
                                     f"{n_err} com erro (serão ignoradas) · {n_av} com aviso · {n_pul} puladas")

    # ------------------------------------------------------------------ execução
    def _iniciar(self):
        if self.thread and self.thread.is_alive():
            return
        cfg = self._core_cfg()
        if not self.linhas:
            return messagebox.showwarning(APP_NOME, "Carregue a planilha primeiro.")
        if not cfg.url.lower().startswith("http"):
            return messagebox.showwarning(APP_NOME, "Informe a URL do serviço (começando com https://).")
        if not cfg.chave:
            return messagebox.showwarning(APP_NOME, "Informe a chave de acesso.")
        core.preparar(self.linhas, cfg)
        validas = [l for l in self.linhas if not l.pular and not l.erros]
        com_erro = [l for l in self.linhas if not l.pular and l.erros]
        if not validas:
            self._atualizar_previa()
            return messagebox.showwarning(APP_NOME, "Nenhuma linha válida para processar. Veja a coluna Situação.")
        if com_erro and not messagebox.askyesno(
                APP_NOME, f"{len(com_erro)} linha(s) têm erro e serão ignoradas.\nContinuar com as {len(validas)} válidas?"):
            return
        if self.v_amb.get() == "Produção" and not messagebox.askyesno(
                APP_NOME, f"ATENÇÃO: ambiente de PRODUÇÃO.\n\nSerão cadastrados e receberão permissão "
                          f"{len(validas)} usuário(s) reais.\n\nConfirma?", icon="warning"):
            return

        self._salvar()
        # limpa resultados de execuções anteriores nas linhas
        for l in self.linhas:
            if not l.pular:
                l.st_cadastro = l.st_busca = l.st_permissao = l.status_final = l.detalhe = l.retorno = l.id_sip = ""
        self.cancelar.clear()
        self._limpar_log()
        self._travar(True)
        self.pb["value"] = 0
        self.v_etapa.set("Iniciando…")
        destino = self._destino_relatorio()
        self.thread = threading.Thread(target=self._trabalho, args=(cfg, list(self.linhas), destino), daemon=True)
        self.thread.start()

    def _destino_relatorio(self) -> Path:
        nome = f"relatorio_sip_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        return (self.caminho.parent if self.caminho else Path.home()) / nome

    def _trabalho(self, cfg, linhas, destino):
        def log(msg, nivel="info"):
            self.fila.put(("log", msg, nivel))

        def prog(etapa, atual, total, texto):
            self.fila.put(("prog", etapa, atual, total, texto))

        resumo, erro = {}, None
        try:
            resumo = core.processar(linhas, cfg, log, prog, self.cancelar)
        except Exception as e:  # erro inesperado: ainda tenta salvar o que foi feito
            erro = f"{type(e).__name__}: {e}"
            log(f"Erro inesperado: {erro}", "erro")
        caminho = None
        for alvo in (destino, Path.home() / destino.name):
            try:
                caminho = core.gravar_relatorio(linhas, alvo, cfg, resumo)
                break
            except Exception as e:
                log(f"Não consegui gravar o relatório em {alvo.parent}: {e}", "erro")
        self.fila.put(("fim", resumo, caminho, erro))

    def _cancelar(self):
        self.cancelar.set()
        self.b_cancelar.configure(state="disabled")
        self.v_etapa.set("Cancelando… (termina a chamada em andamento)")

    def _ler_fila(self):
        try:
            while True:
                ev = self.fila.get_nowait()
                if ev[0] == "log":
                    self._log(ev[1], ev[2])
                elif ev[0] == "prog":
                    _, etapa, atual, total, texto = ev
                    base, faixa = {1: (0, 40), 2: (40, 20), 3: (60, 40)}[etapa]
                    self.pb["value"] = base + (atual / total if total else 1) * faixa
                    self.v_etapa.set(texto)
                elif ev[0] == "fim":
                    self._fim(*ev[1:])
        except queue.Empty:
            pass
        self.after(100, self._ler_fila)

    def _fim(self, resumo, caminho, erro):
        self._travar(False)
        self.pb["value"] = 100 if not erro and not self.cancelar.is_set() else self.pb["value"]
        ok = resumo.get("CONCLUIDO", 0)
        outros = {k: v for k, v in resumo.items() if k != "CONCLUIDO"}
        linhas_resumo = [f"Concluídos: {ok} de {sum(resumo.values())}"] + [f"{k}: {v}" for k, v in sorted(outros.items())]
        self.v_etapa.set(" · ".join(linhas_resumo))
        self._log("— " + " · ".join(linhas_resumo), "etapa")
        self._atualizar_previa()
        if caminho:
            self.relatorio = Path(caminho)
            self.b_rel.configure(state="normal")
            self.b_pasta.configure(state="normal")
            self._log(f"Relatório salvo em: {caminho}", "etapa")
        if erro:
            messagebox.showerror(APP_NOME, f"O processo parou por um erro inesperado:\n{erro}")
        else:
            messagebox.showinfo(APP_NOME, "\n".join(linhas_resumo) + (f"\n\nRelatório:\n{caminho}" if caminho else ""))

    def _travar(self, rodando: bool):
        self.b_iniciar.configure(state="disabled" if rodando else "normal")
        self.b_cancelar.configure(state="normal" if rodando else "disabled")

    def _limpar_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _log(self, msg, nivel="info"):
        self.log.configure(state="normal")
        self.log.insert("end", f"{datetime.now():%H:%M:%S}  {msg}\n", nivel if nivel != "info" else ())
        self.log.see("end")
        self.log.configure(state="disabled")

    def _fechar(self):
        if self.thread and self.thread.is_alive():
            if not messagebox.askyesno(APP_NOME, "Há um processamento em andamento. Cancelar e sair?"):
                return
            self.cancelar.set()
        self._salvar()
        self.destroy()


def main():
    try:  # nitidez em telas com escala > 100% no Windows
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
