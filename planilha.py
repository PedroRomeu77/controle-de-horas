"""
Leitura e escrita na planilha de horas (horas.xlsx).

Formato da planilha (uma aba por mês: Janeiro, Fevereiro, ...):
  linha 8 = dia 1, linha 9 = dia 2, ... linha 38 = dia 31
  C = Entrada (hora) | D = Saída (hora) | E = Intervalo (em horas, ex.: 0,5)
  F = Total do dia (fórmula)

Várias sessões no mesmo dia viram UMA linha:
  Entrada = início da primeira sessão
  Saída   = fim da última sessão
  Intervalo = pausas + tempo entre uma sessão e outra
Assim o "Total do dia" fica exatamente igual ao tempo trabalhado.
"""

from __future__ import annotations

import shutil
from datetime import datetime, time, timedelta
from pathlib import Path

import openpyxl

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
PRIMEIRA_LINHA = 8          # linha do dia 1
COL_ENTRADA, COL_SAIDA, COL_INTERVALO, COL_TOTAL = 3, 4, 5, 6


class PlanilhaAberta(Exception):
    """O Excel está com a planilha aberta e o Windows bloqueou a gravação."""


def _para_time(valor) -> time | None:
    if valor is None or valor == "":
        return None
    if isinstance(valor, datetime):
        return valor.time()
    if isinstance(valor, time):
        return valor
    if isinstance(valor, (int, float)):          # fração do dia (ex.: 0,375 = 09:00)
        segundos = round((float(valor) % 1) * 86400)
        return (datetime.min + timedelta(seconds=segundos)).time()
    return None


def _horas(td: timedelta) -> float:
    return td.total_seconds() / 3600


def corrigir_formulas(caminho: Path) -> bool:
    """
    A fórmula original do 'Total do dia' devolvia horas como número (ex.: 8)
    numa célula formatada como [h]:mm, então 8 horas apareciam como 192:00.
    Troca por uma versão que devolve fração de dia, que o formato [h]:mm entende.
    Faz backup antes (planilha_backup_original.xlsx). Retorna True se corrigiu algo.
    """
    wb = openpyxl.load_workbook(caminho)
    mudou = False
    for nome in MESES:
        if nome not in wb.sheetnames:
            continue
        ws = wb[nome]
        for linha in range(PRIMEIRA_LINHA, PRIMEIRA_LINHA + 31):
            cel = ws.cell(linha, COL_TOTAL)
            if isinstance(cel.value, str) and "*24-" in cel.value:
                c, d, e = f"C{linha}", f"D{linha}", f"E{linha}"
                cel.value = (f'=IF(OR({c}="",{d}=""),"",'
                             f'MOD({d}-{c},1)-IF({e}="",0,{e})/24)')
                mudou = True
    if mudou:
        backup = caminho.with_name(caminho.stem + "_backup_original" + caminho.suffix)
        if not backup.exists():
            shutil.copy2(caminho, backup)
        _salvar(wb, caminho)
    return mudou


def _salvar(wb, caminho: Path) -> None:
    try:
        wb.save(caminho)
    except PermissionError as erro:
        raise PlanilhaAberta(str(caminho)) from erro


def registrar_sessao(caminho: Path, inicio: datetime, fim: datetime,
                     pausa: timedelta) -> dict:
    """
    Grava uma sessão na linha do dia em que ela começou.
    Retorna um resumo do que ficou na linha.
    """
    wb = openpyxl.load_workbook(caminho)
    aba = MESES[inicio.month - 1]
    if aba not in wb.sheetnames:
        raise ValueError(f"A planilha não tem a aba '{aba}'.")
    ws = wb[aba]

    ano_planilha = ws["B3"].value
    if isinstance(ano_planilha, (int, float)) and int(ano_planilha) != inicio.year:
        # A planilha calcula as datas a partir do ano em B3; ajusta para o ano atual.
        ws["B3"].value = inicio.year

    linha = PRIMEIRA_LINHA + inicio.day - 1
    c_ent = ws.cell(linha, COL_ENTRADA)
    c_sai = ws.cell(linha, COL_SAIDA)
    c_int = ws.cell(linha, COL_INTERVALO)

    entrada_atual = _para_time(c_ent.value)
    saida_atual = _para_time(c_sai.value)
    intervalo_atual = float(c_int.value or 0)

    pausa_h = _horas(pausa)

    if entrada_atual is None or saida_atual is None:
        # Primeira sessão do dia
        c_ent.value = inicio.time().replace(microsecond=0)
        c_sai.value = fim.time().replace(microsecond=0)
        novo_intervalo = intervalo_atual + pausa_h
    else:
        # Já tem sessão no dia: soma o "buraco" entre a última saída e este início
        ultima_saida = datetime.combine(inicio.date(), saida_atual)
        primeira_entrada = datetime.combine(inicio.date(), entrada_atual)
        if ultima_saida < primeira_entrada:          # a sessão anterior passou da meia-noite
            ultima_saida += timedelta(days=1)
        buraco = max(timedelta(0), inicio - ultima_saida)
        c_sai.value = fim.time().replace(microsecond=0)
        novo_intervalo = intervalo_atual + _horas(buraco) + pausa_h

    c_int.value = round(novo_intervalo, 9) if novo_intervalo > 0 else None
    for cel in (c_ent, c_sai):
        cel.number_format = "hh:mm"
    c_int.number_format = "0.00"

    _salvar(wb, caminho)
    return {
        "aba": aba,
        "linha": linha,
        "entrada": c_ent.value,
        "saida": c_sai.value,
        "intervalo_h": c_int.value or 0,
    }
