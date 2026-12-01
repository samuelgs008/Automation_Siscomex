"""Planilhas: lê e valida as chaves de NF-e do Excel de entrada e grava o Excel de saída."""

from __future__ import annotations

import itertools
import re
import unicodedata
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUNAS_SAIDA = [
    ("Linha na planilha", 10, None),
    ("Número da Nota Fiscal (Chave de acesso)", 48, "@"),
    ("RUC", 40, "@"),
    ("Número da DUE", 18, "@"),
    ("Data de Registro da DUE", 18, "dd/mm/yyyy hh:mm"),
    ("Número do Conhecimento de Embarque", 22, "@"),
    ("Data do Conhecimento de Embarque", 18, "dd/mm/yyyy"),
    ("Data de Averbação da DUE", 18, "dd/mm/yyyy hh:mm"),
    ("Tipo de Conhecimento de Embarque", 18, "@"),
    ("Chave de acesso da DUE", 18, "@"),
    ("Situação da DUE", 30, "@"),
    ("Status", 16, "@"),
    ("Observação", 60, "@"),
]


# ------------------------------------------------------------------ chave NF-e
def normalizar(texto) -> str:
    texto = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", " ", texto.lower()).strip()


def dv_nfe_ok(chave: str) -> bool:
    """Dígito verificador da chave de acesso (módulo 11, pesos 2..9)."""
    soma = sum(int(d) * p for d, p in zip(reversed(chave[:43]), itertools.cycle(range(2, 10))))
    resto = soma % 11
    return (0 if resto < 2 else 11 - resto) == int(chave[43])


def limpar_chave(valor) -> tuple[str | None, str | None]:
    """Converte o conteúdo da célula em chave de 44 dígitos. Retorna (chave, motivo_se_invalida)."""
    if valor is None:
        return None, "Célula vazia"
    if isinstance(valor, float):
        return None, "Chave gravada como número no Excel (perde dígitos); formate a coluna como texto"
    texto = str(valor).strip().strip("'\"").strip().rstrip(".").strip()
    if not texto:
        return None, "Célula vazia"
    if re.fullmatch(r"n\s*/?\s*a", texto, re.IGNORECASE):
        return None, "N/A na planilha"
    digitos = re.sub(r"[\s.\-/]", "", texto)
    if not digitos.isdigit():
        return None, f"Não é uma chave de acesso: {texto[:60]}"
    if len(digitos) != 44:
        return None, f"Chave com {len(digitos)} dígitos (esperado 44)"
    if not dv_nfe_ok(digitos):
        return None, "Dígito verificador da chave não confere"
    return digitos, None


# ------------------------------------------------------------------ planilha
def localizar_coluna_chave(wb, aba: str | None):
    """Acha (planilha, linha_cabecalho, coluna) do 'Número da Nota Fiscal (Chave de acesso)'."""
    planilhas = [wb[aba]] if aba else wb.worksheets
    for ws in planilhas:
        for linha in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20)):
            for cel in linha:
                if cel.value is None:
                    continue
                n = normalizar(cel.value)
                if "chave" in n and ("nota fiscal" in n or "nf" in n.split()):
                    return ws, cel.row, cel.column
    raise SystemExit("Não achei a coluna 'Número da Nota Fiscal (Chave de acesso)' na planilha.")


def ler_chaves(caminho: Path, aba: str | None) -> list[dict]:
    try:
        wb = load_workbook(caminho, read_only=False, data_only=True)
    except PermissionError:
        raise SystemExit(f"Não consegui abrir '{caminho.name}': ele está aberto no Excel. Feche o arquivo e rode de novo.")
    ws, linha_cab, col = localizar_coluna_chave(wb, aba)
    print(f"Planilha '{ws.title}', coluna {get_column_letter(col)} "
          f"('{ws.cell(linha_cab, col).value}'), cabeçalho na linha {linha_cab}")
    registros = []
    for r in range(linha_cab + 1, ws.max_row + 1):
        original = ws.cell(r, col).value
        if original is None and all(c.value is None for c in ws[r]):
            continue  # linha totalmente vazia
        chave, motivo = limpar_chave(original)
        registros.append({"linha": r, "original": original, "chave": chave, "motivo": motivo})
    return registros


# ------------------------------------------------------------------ saída
def gravar_excel(registros: list[dict], por_chave: dict[str, dict], destino: Path, consultou: bool):
    wb = Workbook()
    ws = wb.active
    ws.title = "DU-E por NF"
    nomes = [c[0] for c in COLUNAS_SAIDA]
    ws.append(nomes)

    for reg in registros:
        if reg["chave"] is None:
            linha = {"Status": "N/A" if reg["motivo"] == "N/A na planilha" else "Chave inválida",
                     "Observação": reg["motivo"]}
        elif reg["chave"] in por_chave:
            linha = por_chave[reg["chave"]]
        else:
            linha = {"Status": "Chave OK" if not consultou else "Não consultado",
                     "Observação": None if not consultou else "Fora do --limite desta execução"}
        linha = {**linha, "Linha na planilha": reg["linha"],
                 "Número da Nota Fiscal (Chave de acesso)": reg["chave"] or (str(reg["original"]) if reg["original"] is not None else None)}
        ws.append([linha.get(n) for n in nomes])

    cabecalho = PatternFill("solid", fgColor="1F4E78")
    for i, (nome, largura, formato) in enumerate(COLUNAS_SAIDA, 1):
        cel = ws.cell(1, i)
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = cabecalho
        cel.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = largura
        if formato:
            for (c,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                c.number_format = formato
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions

    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
