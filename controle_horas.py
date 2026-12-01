"""
Controle de Horas — cronômetro de trabalho com banco de dados próprio (horas.db).
Se houver uma planilha vinculada (horas.xlsx), as sessões também são copiadas para ela.

Atalhos (funcionam de qualquer lugar, mesmo com a janela minimizada):
  Windows + F9    -> iniciar / parar o expediente
  Windows + F10   -> pausar / retomar (almoço, café...)
  Windows + F11   -> mostrar / esconder a janelinha

Extras:
  - Pausa sozinho se você ficar sem mexer no mouse/teclado (pyautogui + pynput)
    e volta sozinho quando você mexer de novo. Se ficar parado muito tempo,
    encerra a sessão no horário em que você parou de mexer.
  - Se o computador desligar no meio, a sessão continua de onde parou.
  - Tudo fica salvo no banco; a planilha recebe as sessões quando estiver disponível.
  - Botão "Relatório": horas por dia/mês e exportação para Excel.
"""

from __future__ import annotations

import json
import logging
import os
import queue
import sys
import threading
from datetime import date, datetime, timedelta
from pathlib import Path

import planilha
from banco import Banco

# ============================ CONFIGURAÇÕES ============================
NOME_PLANILHA = "horas.xlsx"   # procurada ao lado do programa e na Área de Trabalho

# Use: win, ctrl, alt, shift + uma tecla (f1..f12, letra, número, pause, scroll_lock...)
# Exemplos: "win+f9", "ctrl+shift+h", "pause" (só a tecla Pause/Break)
ATALHO_INICIAR_PARAR = "win+f9"
ATALHO_PAUSA = "win+f10"
ATALHO_JANELA = "win+f11"

MINUTOS_PARA_PAUSA_AUTOMATICA = 10    # 0 = desliga
MINUTOS_PARA_ENCERRAR_AUTOMATICO = 120  # 0 = desliga
# =======================================================================

# Pasta do programa: ao lado do .exe (quando empacotado) ou do .py
if getattr(sys, "frozen", False):
    PASTA = Path(sys.executable).resolve().parent
else:
    PASTA = Path(__file__).resolve().parent
ARQ_CONFIG = PASTA / "config.json"       # guarda onde está a planilha
PLANILHA: Path | None = None
ARQ_ESTADO = PASTA / "estado.json"        # sessão em andamento
ARQ_BANCO = PASTA / "horas.db"            # banco de dados com todas as sessões
ARQ_PENDENTES = PASTA / "pendentes.json"  # (versão antiga — importado para o banco)
ARQ_HISTORICO = PASTA / "historico.csv"   # (versão antiga — importado para o banco)
ARQ_LOG = PASTA / "controle_horas.log"

logging.basicConfig(filename=ARQ_LOG, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s %(levelname)s %(message)s")


def achar_planilha() -> Path | None:
    """Procura a planilha: escolha salva > pasta do programa > Área de Trabalho/OneDrive."""
    config = _ler_json(ARQ_CONFIG, {})
    if "planilha" in config and config["planilha"] is None:
        return None                      # o usuário escolheu ficar só com o banco
    salvo = config.get("planilha")
    if salvo and Path(salvo).exists():
        return Path(salvo)
    casa = Path.home()
    candidatos = [PASTA / NOME_PLANILHA, casa / "Desktop" / NOME_PLANILHA]
    for var in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        if os.environ.get(var):
            base = Path(os.environ[var])
            candidatos += [base / "Desktop" / NOME_PLANILHA,
                           base / "Área de Trabalho" / NOME_PLANILHA]
    candidatos += [casa / "OneDrive" / "Desktop" / NOME_PLANILHA,
                   casa / "OneDrive" / "Área de Trabalho" / NOME_PLANILHA]
    for c in candidatos:
        if c.exists():
            return c
    return None


def fmt(td: timedelta) -> str:
    s = max(0, int(td.total_seconds()))
    return f"{s // 3600:02d}:{s % 3600 // 60:02d}:{s % 60:02d}"


def _ler_json(arq: Path, padrao):
    try:
        return json.loads(arq.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return padrao


def _gravar_json(arq: Path, dados) -> None:
    tmp = arq.with_suffix(".tmp")
    tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(arq)


# ------------------------------------------------------------------ sessão
class Sessao:
    def __init__(self, inicio: datetime, pausas=None, pausa_desde=None, pausa_auto=False,
                 ultimo_sinal=None):
        self.inicio = inicio
        self.ultimo_sinal: datetime = ultimo_sinal or inicio  # último "estou vivo"
        self.pausas: list[list[datetime]] = pausas or []
        self.pausa_desde: datetime | None = pausa_desde
        self.pausa_auto = pausa_auto

    @property
    def pausada(self) -> bool:
        return self.pausa_desde is not None

    def total_pausa(self, agora: datetime) -> timedelta:
        total = sum((f - i for i, f in self.pausas), timedelta())
        if self.pausa_desde:
            total += agora - self.pausa_desde
        return total

    def trabalhado(self, agora: datetime) -> timedelta:
        return agora - self.inicio - self.total_pausa(agora)

    def para_dict(self) -> dict:
        return {
            "inicio": self.inicio.isoformat(),
            "pausas": [[i.isoformat(), f.isoformat()] for i, f in self.pausas],
            "pausa_desde": self.pausa_desde.isoformat() if self.pausa_desde else None,
            "pausa_auto": self.pausa_auto,
            "ultimo_sinal": self.ultimo_sinal.isoformat(),
        }

    @classmethod
    def de_dict(cls, d: dict) -> "Sessao":
        p = datetime.fromisoformat
        return cls(p(d["inicio"]),
                   [[p(i), p(f)] for i, f in d.get("pausas", [])],
                   p(d["pausa_desde"]) if d.get("pausa_desde") else None,
                   d.get("pausa_auto", False),
                   p(d["ultimo_sinal"]) if d.get("ultimo_sinal") else None)


# ------------------------------------------------------------------ lógica
class Controlador:
    def __init__(self):
        dados = _ler_json(ARQ_ESTADO, None)
        self.sessao: Sessao | None = Sessao.de_dict(dados) if dados else None
        self.ultima_atividade = datetime.now()
        self.mensagem = ""
        self.retomado_auto_em = datetime.min
        self._lock = threading.RLock()
        self.banco = Banco(ARQ_BANCO)
        importadas = self.banco.importar_arquivos_antigos(ARQ_HISTORICO, ARQ_PENDENTES)
        if importadas:
            logging.info("Importadas %s sessões antigas para o banco", importadas)
            ARQ_PENDENTES.unlink(missing_ok=True)

    def recuperar_sessao(self):
        """O programa foi fechado/PC desligou com sessão aberta: trata o tempo desligado."""
        s = self.sessao
        if not s:
            return
        desligado = datetime.now() - s.ultimo_sinal
        if (MINUTOS_PARA_ENCERRAR_AUTOMATICO and
                desligado >= timedelta(minutes=MINUTOS_PARA_ENCERRAR_AUTOMATICO)):
            self.parar(fim=s.ultimo_sinal)
            self.mensagem = (f"A sessão de {s.inicio:%d/%m %H:%M} foi encerrada às "
                             f"{s.ultimo_sinal:%H:%M} (PC desligado)")
        elif desligado >= timedelta(minutes=2):
            if not s.pausada:      # o tempo desligado conta como pausa
                s.pausas.append([s.ultimo_sinal, datetime.now().replace(microsecond=0)])
            self.mensagem = f"Sessão de {s.inicio:%H:%M} recuperada (tempo desligado = pausa)"
        else:
            self.mensagem = f"Sessão de {s.inicio:%H:%M} recuperada"
        self.sinal_de_vida()

    def sinal_de_vida(self):
        with self._lock:
            if self.sessao:
                self.sessao.ultimo_sinal = datetime.now().replace(microsecond=0)
                self._salvar_estado()

    # --- persistência
    def _salvar_estado(self):
        if self.sessao:
            _gravar_json(ARQ_ESTADO, self.sessao.para_dict())
        elif ARQ_ESTADO.exists():
            ARQ_ESTADO.unlink()

    # --- ações
    def iniciar(self):
        with self._lock:
            if self.sessao:
                return
            self.sessao = Sessao(datetime.now().replace(microsecond=0))
            self._salvar_estado()
            self.mensagem = f"Expediente iniciado às {self.sessao.inicio:%H:%M}"
            logging.info("Início %s", self.sessao.inicio)

    def parar(self, fim: datetime | None = None):
        with self._lock:
            if not self.sessao:
                return
            s = self.sessao
            fim = (fim or datetime.now()).replace(microsecond=0)
            if s.pausa_desde:
                # Se parou pausado, a sessão termina no começo da pausa
                fim = min(fim, s.pausa_desde)
                s.pausa_desde = None
            pausa = sum((f - i for i, f in s.pausas), timedelta())
            trabalhado = fim - s.inicio - pausa
            self.banco.adicionar(s.inicio, fim, pausa)   # salvo de verdade aqui
            self.sessao = None
            self._salvar_estado()
            logging.info("Fim %s (trabalhado %s)", fim, trabalhado)
            self.mensagem = f"Sessão encerrada: {fmt(trabalhado)} — salva ✔"
        self.enviar_pendentes()

    def alternar(self):
        self.parar() if self.sessao else self.iniciar()

    def pausar_retomar(self, auto=False, quando: datetime | None = None):
        with self._lock:
            s = self.sessao
            if not s:
                self.mensagem = "Nenhum expediente em andamento"
                return
            agora = (quando or datetime.now()).replace(microsecond=0)
            if not auto and datetime.now() - self.retomado_auto_em < timedelta(seconds=3):
                # O próprio atalho já tirou da pausa automática; não pausa de novo
                return
            if s.pausada:
                s.pausas.append([s.pausa_desde, agora])
                s.pausa_desde, s.pausa_auto = None, False
                self.mensagem = "Retomado"
            else:
                s.pausa_desde, s.pausa_auto = agora, auto
                self.mensagem = ("Pausado por inatividade" if auto else "Pausado")
            self._salvar_estado()

    # --- inatividade
    def registrar_atividade(self):
        self.ultima_atividade = datetime.now()
        s = self.sessao
        if s and s.pausada and s.pausa_auto:
            self.pausar_retomar(auto=True)
            self.retomado_auto_em = datetime.now()
            self.mensagem = "Bem-vindo de volta! Retomado automaticamente"

    def checar_inatividade(self):
        s = self.sessao
        if not s:
            return
        parado = datetime.now() - self.ultima_atividade
        if (MINUTOS_PARA_ENCERRAR_AUTOMATICO and
                parado >= timedelta(minutes=MINUTOS_PARA_ENCERRAR_AUTOMATICO)):
            self.parar(fim=self.ultima_atividade)
            self.mensagem = (f"Encerrado por inatividade às "
                             f"{self.ultima_atividade:%H:%M}")
        elif (MINUTOS_PARA_PAUSA_AUTOMATICA and not s.pausada and
              parado >= timedelta(minutes=MINUTOS_PARA_PAUSA_AUTOMATICA)):
            # A pausa começa quando você parou de mexer, não agora
            self.pausar_retomar(auto=True, quando=self.ultima_atividade)

    # --- Excel (opcional)
    def enviar_pendentes(self) -> None:
        """Copia para a planilha as sessões do banco que ainda não estão nela."""
        global PLANILHA
        if PLANILHA is None:
            return
        if not PLANILHA.exists():
            self.mensagem = "Planilha não encontrada — horas salvas só no banco"
            PLANILHA = None
            return
        for s in self.banco.fora_do_excel():
            try:
                info = planilha.registrar_sessao(
                    PLANILHA, datetime.fromisoformat(s["inicio"]),
                    datetime.fromisoformat(s["fim"]), timedelta(seconds=s["pausa_s"]))
                self.banco.marcar_no_excel(s["id"])
                logging.info("Gravado no Excel: %s", info)
            except planilha.PlanilhaAberta:
                self.mensagem = ("Salvo no banco ✔ — feche o Excel para eu copiar "
                                 "para a planilha")
                return
            except Exception as erro:  # noqa: BLE001
                logging.exception("Erro gravando sessão %s no Excel", s["id"])
                self.mensagem = f"Salvo no banco ✔ — erro na planilha: {erro}"
                return
        if self.mensagem.startswith("Salvo no banco"):
            self.mensagem = "Planilha atualizada ✔"

    def total_hoje(self) -> timedelta:
        total = self.banco.total_do_dia(date.today())
        if self.sessao and self.sessao.inicio.date() == date.today():
            total += self.sessao.trabalhado(datetime.now())
        return total


# ------------------------------------------------------------------ janela
def main():
    import tkinter as tk
    from tkinter import messagebox

    import pyautogui
    from pynput import keyboard, mouse

    global PLANILHA
    pyautogui.FAILSAFE = False

    ctl = Controlador()
    fila: queue.Queue = queue.Queue()

    def vincular(caminho: Path | None) -> None:
        """Liga (ou desliga) a planilha do Excel. O banco funciona sem ela."""
        global PLANILHA
        PLANILHA = caminho
        _gravar_json(ARQ_CONFIG, {"planilha": str(caminho) if caminho else None})
        if caminho is None:
            ctl.mensagem = "Sem planilha vinculada — horas salvas no banco ✔"
            return
        try:
            if planilha.corrigir_formulas(caminho):
                ctl.mensagem = "Corrigi a fórmula 'Total do dia' da planilha (backup criado)"
            else:
                ctl.mensagem = f"Planilha vinculada: {caminho.name}"
        except planilha.PlanilhaAberta:
            ctl.mensagem = f"Feche o {caminho.name} no Excel para eu conseguir gravar"
        except Exception as erro:  # noqa: BLE001
            ctl.mensagem = f"Não consegui abrir a planilha: {erro}"
            PLANILHA = None
            return
        ctl.enviar_pendentes()

    vincular(achar_planilha())
    ctl.recuperar_sessao()

    # ---------- interface
    COR_FUNDO, COR_TEXTO = "#1e1f26", "#e8e8e8"
    CORES = {"parado": "#8a8f98", "trabalhando": "#3ecf6e", "pausado": "#f0b429"}

    root = tk.Tk()
    root.title("Controle de Horas")
    root.configure(bg=COR_FUNDO)
    root.attributes("-topmost", True)
    root.resizable(False, False)
    root.geometry("+40+40")

    status = tk.Label(root, font=("Segoe UI", 11, "bold"), bg=COR_FUNDO)
    status.pack(padx=16, pady=(12, 0))
    relogio = tk.Label(root, font=("Consolas", 30, "bold"), bg=COR_FUNDO, fg=COR_TEXTO)
    relogio.pack(padx=16)
    hoje = tk.Label(root, font=("Segoe UI", 10), bg=COR_FUNDO, fg="#b0b4bc")
    hoje.pack()

    botoes = tk.Frame(root, bg=COR_FUNDO)
    botoes.pack(pady=10)
    estilo = dict(font=("Segoe UI", 10, "bold"), width=12, relief="flat",
                  fg="white", activeforeground="white", cursor="hand2")
    b_iniciar = tk.Button(botoes, command=lambda: fila.put("alternar"), **estilo)
    b_iniciar.grid(row=0, column=0, padx=4)
    b_pausa = tk.Button(botoes, command=lambda: fila.put("pausa"),
                        bg="#3a3d4a", activebackground="#4a4e5e", **estilo)
    b_pausa.grid(row=0, column=1, padx=4)
    tk.Button(botoes, text="📊 Relatório", command=lambda: abrir_relatorio(),
              bg="#2f5597", activebackground="#3a67b5", **estilo
              ).grid(row=1, column=0, columnspan=2, pady=(6, 0), sticky="ew", padx=4)

    aviso = tk.Label(root, font=("Segoe UI", 9), bg=COR_FUNDO, fg="#9ecbff",
                     wraplength=300, justify="center")
    aviso.pack(padx=12)
    tk.Label(root, text=(f"{ATALHO_INICIAR_PARAR.upper()} iniciar/parar  •  "
                         f"{ATALHO_PAUSA.upper()} pausa  •  {ATALHO_JANELA.upper()} janela"),
             font=("Segoe UI", 8), bg=COR_FUNDO, fg="#6b7080").pack(pady=(4, 10), padx=10)

    def atualizar_tela():
        agora = datetime.now()
        s = ctl.sessao
        if not s:
            status.config(text="● PARADO", fg=CORES["parado"])
            relogio.config(text="00:00:00")
            b_iniciar.config(text="▶ Iniciar", bg="#2f9e5a", activebackground="#37b868")
            b_pausa.config(text="⏸ Pausar", state="disabled")
        else:
            pausado = s.pausada
            status.config(text="● PAUSADO" if pausado else "● TRABALHANDO",
                          fg=CORES["pausado" if pausado else "trabalhando"])
            relogio.config(text=fmt(s.trabalhado(agora)))
            b_iniciar.config(text="■ Parar", bg="#c0392b", activebackground="#d6453a")
            b_pausa.config(text="▶ Retomar" if pausado else "⏸ Pausar", state="normal")
        hoje.config(text=f"Hoje: {fmt(ctl.total_hoje())}")
        aviso.config(text=ctl.mensagem)
        root.title(f"{fmt(s.trabalhado(agora))} — Controle de Horas" if s
                   else "Controle de Horas")

    # ---------- janela de relatório (lê do banco)
    relatorio = {"janela": None}

    def abrir_relatorio():
        from tkinter import filedialog, ttk

        if relatorio["janela"] and relatorio["janela"].winfo_exists():
            relatorio["janela"].lift()
            return
        hoje_ = date.today()
        mes = {"ano": hoje_.year, "mes": hoje_.month}

        jan = tk.Toplevel(root)
        relatorio["janela"] = jan
        jan.title("Relatório de horas")
        jan.configure(bg=COR_FUNDO)
        jan.attributes("-topmost", True)
        jan.geometry("640x460")

        topo = tk.Frame(jan, bg=COR_FUNDO)
        topo.pack(fill="x", pady=8)
        b = dict(bg="#3a3d4a", fg="white", relief="flat", activebackground="#4a4e5e",
                 activeforeground="white", font=("Segoe UI", 11, "bold"), width=3,
                 cursor="hand2")
        tk.Button(topo, text="◀", command=lambda: mudar(-1), **b).pack(side="left", padx=10)
        titulo = tk.Label(topo, font=("Segoe UI", 13, "bold"), bg=COR_FUNDO, fg=COR_TEXTO)
        titulo.pack(side="left", expand=True)
        tk.Button(topo, text="▶", command=lambda: mudar(1), **b).pack(side="right", padx=10)

        estilo_tabela = ttk.Style(jan)
        estilo_tabela.theme_use("clam")
        estilo_tabela.configure("Treeview", background="#262833", fieldbackground="#262833",
                                foreground=COR_TEXTO, rowheight=24, borderwidth=0)
        estilo_tabela.configure("Treeview.Heading", background="#2f5597", foreground="white",
                                font=("Segoe UI", 9, "bold"), relief="flat")
        colunas = [("data", "Data", 90), ("dia", "Dia", 80), ("entrada", "Entrada", 70),
                   ("saida", "Saída", 70), ("pausa", "Intervalo", 80),
                   ("total", "Trabalhado", 90), ("n", "Sessões", 60)]
        quadro = tk.Frame(jan, bg=COR_FUNDO)
        quadro.pack(fill="both", expand=True, padx=10)
        tabela = ttk.Treeview(quadro, columns=[c[0] for c in colunas], show="headings")
        for chave, nome, largura in colunas:
            tabela.heading(chave, text=nome)
            tabela.column(chave, width=largura, anchor="center")
        barra = ttk.Scrollbar(quadro, orient="vertical", command=tabela.yview)
        tabela.configure(yscrollcommand=barra.set)
        tabela.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")

        total_mes = tk.Label(jan, font=("Segoe UI", 12, "bold"), bg=COR_FUNDO, fg="#3ecf6e")
        total_mes.pack(pady=(8, 2))
        info_planilha = tk.Label(jan, font=("Segoe UI", 9), bg=COR_FUNDO, fg="#9ea3ad")
        info_planilha.pack()

        rodape = tk.Frame(jan, bg=COR_FUNDO)
        rodape.pack(pady=8)
        e = dict(fg="white", relief="flat", activeforeground="white",
                 font=("Segoe UI", 9, "bold"), cursor="hand2", padx=10, pady=4)

        def preencher():
            from banco import DIAS, MESES
            titulo.config(text=f"{MESES[mes['mes'] - 1]} de {mes['ano']}")
            tabela.delete(*tabela.get_children())
            soma = 0
            for d in ctl.banco.resumo_por_dia(mes["ano"], mes["mes"]):
                soma += d["trabalhado_s"]
                tabela.insert("", "end", values=(
                    f"{d['data']:%d/%m/%Y}", DIAS[d["data"].weekday()],
                    f"{d['entrada']:%H:%M}", f"{d['saida']:%H:%M}",
                    fmt(timedelta(seconds=d["pausa_s"]))[:5],
                    fmt(timedelta(seconds=d["trabalhado_s"]))[:5], d["sessoes"]))
            horas = timedelta(seconds=soma)
            total_mes.config(text=f"Total do mês: {fmt(horas)[:-3]}  "
                                  f"({soma / 3600:.1f} h)".replace(".", ","))
            info_planilha.config(text=(f"Planilha vinculada: {PLANILHA}" if PLANILHA
                                       else "Nenhuma planilha vinculada — tudo salvo no banco"))

        def mudar(delta):
            m = mes["mes"] + delta
            mes["ano"] += (m - 1) // 12
            mes["mes"] = (m - 1) % 12 + 1
            preencher()

        def exportar():
            destino = filedialog.asksaveasfilename(
                parent=jan, title="Salvar relatório", defaultextension=".xlsx",
                initialfile=f"relatorio_horas_{date.today():%Y-%m-%d}.xlsx",
                filetypes=[("Planilha Excel", "*.xlsx")])
            if not destino:
                return
            try:
                ctl.banco.exportar_excel(Path(destino))
                messagebox.showinfo("Relatório", f"Relatório salvo em:\n{destino}", parent=jan)
                os.startfile(destino)  # abre no Excel
            except PermissionError:
                messagebox.showerror("Relatório", "Esse arquivo está aberto no Excel. "
                                     "Feche-o ou escolha outro nome.", parent=jan)

        def escolher_planilha():
            escolhido = filedialog.askopenfilename(
                parent=jan, title="Escolha a planilha de horas (ex.: horas.xlsx)",
                filetypes=[("Planilha Excel", "*.xlsx")])
            if escolhido:
                vincular(Path(escolhido))
                preencher()

        def desvincular():
            if messagebox.askyesno("Planilha", "Parar de copiar as horas para a planilha?\n"
                                   "(Elas continuam salvas no banco.)", parent=jan):
                vincular(None)
                preencher()

        tk.Button(rodape, text="📤 Exportar para Excel", command=exportar, bg="#2f9e5a",
                  activebackground="#37b868", **e).pack(side="left", padx=4)
        tk.Button(rodape, text="🔗 Vincular planilha", command=escolher_planilha,
                  bg="#3a3d4a", activebackground="#4a4e5e", **e).pack(side="left", padx=4)
        tk.Button(rodape, text="✖ Desvincular", command=desvincular,
                  bg="#3a3d4a", activebackground="#4a4e5e", **e).pack(side="left", padx=4)
        preencher()

    def alternar_janela():
        if root.state() == "withdrawn":
            root.deiconify()
            root.lift()
        else:
            root.withdraw()

    def avisar_rapido(texto):
        # Notificação curta mesmo com a janela escondida
        janela = tk.Toplevel(root)
        janela.overrideredirect(True)
        janela.attributes("-topmost", True)
        janela.configure(bg="#2b2d38")
        tk.Label(janela, text=texto, font=("Segoe UI", 11, "bold"), bg="#2b2d38",
                 fg="white", padx=18, pady=10).pack()
        janela.update_idletasks()
        largura, altura = pyautogui.size()
        janela.geometry(f"+{largura - janela.winfo_width() - 30}+{altura - 140}")
        janela.after(2500, janela.destroy)

    # ---------- laço principal (roda a cada 0,5 s na thread da janela)
    pos_anterior = [pyautogui.position()]
    contador = [0]

    def tick():
        while not fila.empty():
            acao = fila.get()
            if acao == "alternar":
                ctl.alternar()
                avisar_rapido("▶ Expediente iniciado" if ctl.sessao else "■ Expediente encerrado")
            elif acao == "pausa":
                ctl.pausar_retomar()
                if ctl.sessao:
                    avisar_rapido("⏸ Pausado" if ctl.sessao.pausada else "▶ Retomado")
            elif acao == "janela":
                alternar_janela()
            elif acao == "atividade":
                ctl.registrar_atividade()

        # pyautogui: detecta movimento do mouse
        pos = pyautogui.position()
        if pos != pos_anterior[0]:
            pos_anterior[0] = pos
            ctl.registrar_atividade()
        ctl.checar_inatividade()

        contador[0] += 1
        if contador[0] % 60 == 0:           # a cada ~30 s marca que está vivo
            ctl.sinal_de_vida()
        if contador[0] % 600 == 0:          # a cada ~5 min tenta gravar pendências
            ctl.enviar_pendentes()
        atualizar_tela()
        root.after(500, tick)

    # ---------- atalhos globais e atividade do teclado
    # Lê a tecla física (código virtual), então funciona em teclado ABNT,
    # onde Ctrl+Alt vira AltGr e confunde a detecção por caractere.
    MODIFICADORES = {
        keyboard.Key.cmd: "win", keyboard.Key.cmd_l: "win", keyboard.Key.cmd_r: "win",
        keyboard.Key.ctrl: "ctrl", keyboard.Key.ctrl_l: "ctrl", keyboard.Key.ctrl_r: "ctrl",
        keyboard.Key.alt: "alt", keyboard.Key.alt_l: "alt", keyboard.Key.alt_r: "alt",
        keyboard.Key.alt_gr: "alt",
        keyboard.Key.shift: "shift", keyboard.Key.shift_l: "shift", keyboard.Key.shift_r: "shift",
    }

    def nome_tecla(tecla) -> str | None:
        if isinstance(tecla, keyboard.Key):
            return tecla.name                      # f9, pause, scroll_lock, ...
        vk = getattr(tecla, "vk", None)
        if vk is not None and (0x30 <= vk <= 0x39 or 0x41 <= vk <= 0x5A):
            return chr(vk).lower()                 # letras e números pela tecla física
        return (tecla.char or "").lower() or None

    def ler_atalho(texto: str):
        partes = [p.strip().lower() for p in texto.split("+")]
        return frozenset(partes[:-1]), partes[-1]

    atalhos = {
        ler_atalho(ATALHO_INICIAR_PARAR): "alternar",
        ler_atalho(ATALHO_PAUSA): "pausa",
        ler_atalho(ATALHO_JANELA): "janela",
    }
    segurando: set[str] = set()
    ultimo = [datetime.min]

    def atividade(*_):
        agora = datetime.now()
        if agora - ultimo[0] > timedelta(seconds=2):   # evita encher a fila
            ultimo[0] = agora
            fila.put("atividade")

    def ao_apertar(tecla):
        atividade()
        if tecla in MODIFICADORES:
            segurando.add(MODIFICADORES[tecla])
            return
        acao = atalhos.get((frozenset(segurando), nome_tecla(tecla)))
        if acao:
            fila.put(acao)

    def ao_soltar(tecla):
        if tecla in MODIFICADORES:
            segurando.discard(MODIFICADORES[tecla])

    keyboard.Listener(on_press=ao_apertar, on_release=ao_soltar, daemon=True).start()
    mouse.Listener(on_click=atividade, on_scroll=atividade, daemon=True).start()

    def ao_fechar():
        if ctl.sessao:
            r = messagebox.askyesnocancel(
                "Controle de Horas",
                "Tem um expediente em andamento.\n\n"
                "Sim = encerrar e salvar na planilha\n"
                "Não = só esconder a janela (continua contando)")
            if r is None:
                return
            if r is False:
                root.withdraw()
                return
            ctl.parar()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", ao_fechar)
    tick()
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        logging.exception("Erro fatal")
        raise
