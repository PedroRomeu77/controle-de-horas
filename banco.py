"""
Banco de dados do Controle de Horas (SQLite — um arquivo 'horas.db' ao lado do programa).

O banco é onde as horas ficam guardadas de verdade. A planilha do Excel é opcional:
se houver uma vinculada, as sessões são copiadas para ela; se não, nada se perde.
"""

from __future__ import annotations

import csv
import json
import sqlite3
import threading
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
DIAS = ["segunda", "terça", "quarta", "quinta", "sexta", "sábado", "domingo"]


class Banco:
    def __init__(self, arquivo: Path):
        self.arquivo = arquivo
        self._lock = threading.Lock()
        self.con = sqlite3.connect(arquivo, check_same_thread=False)
        self.con.row_factory = sqlite3.Row
        self.con.execute("PRAGMA journal_mode=WAL")
        self.con.executescript("""
            CREATE TABLE IF NOT EXISTS sessoes (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                inicio        TEXT NOT NULL,      -- 2026-11-12T08:00:00
                fim           TEXT NOT NULL,
                pausa_s       INTEGER NOT NULL DEFAULT 0,
                trabalhado_s  INTEGER NOT NULL,
                no_excel      INTEGER NOT NULL DEFAULT 0,   -- 1 = já está na planilha
                criado_em     TEXT NOT NULL DEFAULT (datetime('now','localtime'))
            );
            CREATE INDEX IF NOT EXISTS idx_sessoes_inicio ON sessoes(inicio);
        """)
        self.con.commit()

    # ------------------------------------------------------------ gravar
    def adicionar(self, inicio: datetime, fim: datetime, pausa: timedelta,
                  no_excel: bool = False) -> int:
        trabalhado = fim - inicio - pausa
        with self._lock:
            cur = self.con.execute(
                "INSERT INTO sessoes (inicio, fim, pausa_s, trabalhado_s, no_excel) "
                "VALUES (?, ?, ?, ?, ?)",
                (inicio.isoformat(timespec="seconds"), fim.isoformat(timespec="seconds"),
                 int(pausa.total_seconds()), int(trabalhado.total_seconds()), int(no_excel)))
            self.con.commit()
            return cur.lastrowid

    def marcar_no_excel(self, id_: int) -> None:
        with self._lock:
            self.con.execute("UPDATE sessoes SET no_excel = 1 WHERE id = ?", (id_,))
            self.con.commit()

    def excluir(self, id_: int) -> None:
        with self._lock:
            self.con.execute("DELETE FROM sessoes WHERE id = ?", (id_,))
            self.con.commit()

    # ------------------------------------------------------------ ler
    def fora_do_excel(self) -> list[sqlite3.Row]:
        with self._lock:
            return self.con.execute(
                "SELECT * FROM sessoes WHERE no_excel = 0 ORDER BY inicio").fetchall()

    def sessoes_do_mes(self, ano: int, mes: int) -> list[sqlite3.Row]:
        prefixo = f"{ano:04d}-{mes:02d}-%"
        with self._lock:
            return self.con.execute(
                "SELECT * FROM sessoes WHERE inicio LIKE ? ORDER BY inicio",
                (prefixo,)).fetchall()

    def todas(self) -> list[sqlite3.Row]:
        with self._lock:
            return self.con.execute("SELECT * FROM sessoes ORDER BY inicio").fetchall()

    def total_do_dia(self, dia: date) -> timedelta:
        with self._lock:
            (seg,) = self.con.execute(
                "SELECT COALESCE(SUM(trabalhado_s), 0) FROM sessoes WHERE inicio LIKE ?",
                (f"{dia.isoformat()}%",)).fetchone()
        return timedelta(seconds=seg)

    def resumo_por_dia(self, ano: int, mes: int) -> list[dict]:
        """Uma linha por dia: primeira entrada, última saída, pausas, total."""
        dias: dict[str, dict] = {}
        for s in self.sessoes_do_mes(ano, mes):
            ini, fim = datetime.fromisoformat(s["inicio"]), datetime.fromisoformat(s["fim"])
            d = dias.setdefault(ini.date().isoformat(), {
                "data": ini.date(), "entrada": ini, "saida": fim,
                "pausa_s": 0, "trabalhado_s": 0, "sessoes": 0})
            d["entrada"] = min(d["entrada"], ini)
            d["saida"] = max(d["saida"], fim)
            d["trabalhado_s"] += s["trabalhado_s"]
            d["sessoes"] += 1
        for d in dias.values():
            # intervalo = tudo entre a 1ª entrada e a última saída que não foi trabalho
            d["pausa_s"] = max(0, int((d["saida"] - d["entrada"]).total_seconds())
                               - d["trabalhado_s"])
        return sorted(dias.values(), key=lambda d: d["data"])

    # ------------------------------------------------------------ migração
    def importar_arquivos_antigos(self, historico_csv: Path, pendentes_json: Path) -> int:
        """Traz para o banco o que a versão anterior guardava em CSV/JSON (uma vez só)."""
        with self._lock:
            (qtd,) = self.con.execute("SELECT COUNT(*) FROM sessoes").fetchone()
        if qtd or not historico_csv.exists():
            return 0
        pendentes = set()
        try:
            for r in json.loads(pendentes_json.read_text(encoding="utf-8")):
                pendentes.add(r["inicio"][:19])
        except (FileNotFoundError, json.JSONDecodeError, KeyError):
            pass
        n = 0
        with historico_csv.open(encoding="utf-8-sig") as f:
            for linha in csv.DictReader(f, delimiter=";"):
                try:
                    dia = datetime.strptime(linha["data"], "%d/%m/%Y").date()
                    ini = datetime.combine(dia, datetime.strptime(linha["inicio"], "%H:%M:%S").time())
                    fim = datetime.combine(dia, datetime.strptime(linha["fim"], "%H:%M:%S").time())
                    if fim < ini:
                        fim += timedelta(days=1)
                    h, m, s = map(int, linha["pausa"].split(":"))
                    pausa = timedelta(hours=h, minutes=m, seconds=s)
                except (KeyError, ValueError):
                    continue
                self.adicionar(ini, fim, pausa,
                               no_excel=ini.isoformat(timespec="seconds") not in pendentes)
                n += 1
        historico_csv.rename(historico_csv.with_suffix(".csv.importado"))
        return n

    # ------------------------------------------------------------ exportar
    def exportar_excel(self, destino: Path) -> Path:
        """Gera um relatório novo: aba 'Resumo por dia' + aba 'Sessões'."""
        wb = openpyxl.Workbook()
        cab_fonte = Font(bold=True, color="FFFFFF")
        cab_fundo = PatternFill("solid", fgColor="2F5597")

        def cabecalho(ws, titulos, larguras):
            ws.append(titulos)
            for i, (t, w) in enumerate(zip(titulos, larguras), start=1):
                c = ws.cell(1, i)
                c.font, c.fill = cab_fonte, cab_fundo
                c.alignment = Alignment(horizontal="center")
                ws.column_dimensions[get_column_letter(i)].width = w
            ws.freeze_panes = "A2"

        sessoes = self.todas()

        # --- resumo por dia
        ws = wb.active
        ws.title = "Resumo por dia"
        cabecalho(ws, ["Data", "Dia", "Entrada", "Saída", "Intervalo", "Trabalhado", "Sessões"],
                  [12, 10, 10, 10, 11, 12, 9])
        meses = sorted({(datetime.fromisoformat(s["inicio"]).year,
                         datetime.fromisoformat(s["inicio"]).month) for s in sessoes})
        for ano, mes in meses:
            primeira = ws.max_row + 1
            for d in self.resumo_por_dia(ano, mes):
                ws.append([d["data"], DIAS[d["data"].weekday()], d["entrada"].time(),
                           d["saida"].time(), d["pausa_s"] / 86400,
                           d["trabalhado_s"] / 86400, d["sessoes"]])
            ultima = ws.max_row
            ws.append([f"Total {MESES[mes - 1]}/{ano}", None, None, None, None,
                       f"=SUM(F{primeira}:F{ultima})", None])
            for c in ws[ws.max_row]:
                c.font = Font(bold=True)
            ws.append([])
        for linha in ws.iter_rows(min_row=2):
            linha[0].number_format = "dd/mm/yyyy"
            linha[2].number_format = linha[3].number_format = "hh:mm"
            linha[4].number_format = linha[5].number_format = "[h]:mm"

        # --- todas as sessões
        ws2 = wb.create_sheet("Sessões")
        cabecalho(ws2, ["Data", "Início", "Fim", "Pausa", "Trabalhado"], [12, 10, 10, 10, 12])
        for s in sessoes:
            ini, fim = datetime.fromisoformat(s["inicio"]), datetime.fromisoformat(s["fim"])
            ws2.append([ini.date(), ini.time(), fim.time(),
                        s["pausa_s"] / 86400, s["trabalhado_s"] / 86400])
        for linha in ws2.iter_rows(min_row=2):
            linha[0].number_format = "dd/mm/yyyy"
            linha[1].number_format = linha[2].number_format = "hh:mm"
            linha[3].number_format = linha[4].number_format = "[h]:mm"

        wb.save(destino)
        return destino
