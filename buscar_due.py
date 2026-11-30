"""Lê as chaves de NF-e de uma planilha e busca no Siscomex a DU-E vinculada.

Uso:
    python buscar_due.py                     -> abre janela para escolher o Excel
    python buscar_due.py Book1.xlsx
    python buscar_due.py Book1.xlsx --so-validar      (só confere as chaves, sem API)
    python buscar_due.py Book1.xlsx --limite 5        (consulta só as 5 primeiras)

Gera um novo Excel em saida/ com: NF, RUC, nº da DU-E, datas de registro e
averbação, chave de acesso da DU-E, dados do conhecimento de embarque e status.
"""

from __future__ import annotations

import argparse
import itertools
import json
import os
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from siscomex_client import LimiteAtingido, SessaoInvalida, SiscomexClient, SiscomexErro

PASTA_PROJETO = Path(__file__).resolve().parent
PASTA_SAIDA = PASTA_PROJETO / "saida"
# Perfil do navegador e sessão ficam fora do OneDrive (não sincronizar sessão/cookies).
PASTA_LOCAL = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "SiscomexAutomacao"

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


# ------------------------------------------------------------------ DU-E
def _data(valor) -> datetime | None:
    """'2026-10-01T09:57:00.000-0300' -> datetime local (sem fuso), como o portal mostra."""
    if not valor:
        return None
    texto = str(valor)
    for fmt, tam in (("%Y-%m-%dT%H:%M:%S", 19), ("%Y-%m-%d", 10)):
        try:
            return datetime.strptime(texto[:tam], fmt)
        except ValueError:
            pass
    return None


def _conhecimento(due: dict) -> dict:
    """Procura dados de conhecimento de embarque no JSON da DU-E.

    A especificação da API não documenta esse bloco; procura qualquer campo cujo
    nome contenha 'conhecimento'. Ajustar quando o JSON real for conferido.
    """
    achados: list[dict] = []

    def visitar(obj):
        if isinstance(obj, dict):
            for k, v in obj.items():
                if "conhecimento" in k.lower() and v:
                    achados.extend(x for x in (v if isinstance(v, list) else [v]) if isinstance(x, dict))
                visitar(v)
        elif isinstance(obj, list):
            for x in obj:
                visitar(x)

    visitar(due)
    for item in achados:
        campo = lambda termo: next((v for k, v in item.items() if termo in k.lower() and v), None)
        if campo("numero") or campo("data"):
            return {"numero": campo("numero"), "data": _data(campo("data")), "tipo": campo("tipo")}
    return {}


TIPO_CONHECIMENTO_POR_VIA = {"MARITIMA": "BL", "AEREA": "AWB", "RODOVIARIA": "CRT", "FERROVIARIA": "TIF"}


def _data_tela(valor) -> datetime | None:
    """'01/10/2026 - 16:35:22' ou '28/09/2026' (formato das telas do portal)."""
    for fmt in ("%d/%m/%Y - %H:%M:%S", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(valor).strip(), fmt)
        except ValueError:
            pass
    return None


def dados_due_tela(due: dict) -> dict:
    """DU-E vinda da rota interna da tela (obterDueComItensResumidos)."""
    historico = due.get("listaHistorico") or []

    def data_evento(prefixo: str, ultima: bool = False):
        datas = [_data_tela(e.get("dataHoraEvento")) for e in historico
                 if str(e.get("tipoEvento", "")).startswith(prefixo)]
        datas = [d for d in datas if d]
        return (max(datas) if ultima else min(datas)) if datas else None

    transito = due.get("transitoAduaneiro") or {}
    conhecimentos = re.findall(r"numero=([^,\]]+)", str(transito.get("conhecimentoCargaInternacional") or ""))
    via = str(transito.get("viaTransporteInternacional") or "").upper()
    if "DISPON" in via:  # "Informação não disponível": carga ainda não embarcou
        via = ""
    return {
        "RUC": (due.get("ruc") or {}).get("numero"),
        "Número da DUE": due.get("numero"),
        "Data de Registro da DUE": data_evento("REGISTRADA"),
        "Número do Conhecimento de Embarque": " / ".join(c.strip() for c in conhecimentos) or None,
        "Data do Conhecimento de Embarque": None,  # fica no CCT, não vem na DU-E
        "Data de Averbação da DUE": data_evento("AVERBADA", ultima=True),
        "Tipo de Conhecimento de Embarque": TIPO_CONHECIMENTO_POR_VIA.get(via, via or None),
        "Chave de acesso da DUE": due.get("chaveAcesso"),
        "Situação da DUE": due.get("situacaoDue"),
    }


def _data_qualquer(valor) -> datetime | None:
    """Epoch em ms, ISO ('2026-10-09T00:00:00.000-0300') ou dd/mm/aaaa."""
    if valor in (None, ""):
        return None
    if isinstance(valor, (int, float)):
        return datetime.fromtimestamp(valor / 1000)
    return _data(valor) or _data_tela(valor)


def data_conhecimento(cliente, due: dict) -> datetime | None:
    """Data de emissão do conhecimento, consultada no CCT. Falha aqui não derruba a linha."""
    try:
        cct = cliente.conhecimento_cct(due)
    except (LimiteAtingido, SessaoInvalida):
        raise
    except SiscomexErro:
        return None
    conh = (cct or {}).get("conhecimento") or {}
    return _data_qualquer(conh.get("dataEmissaoConhecimento"))


def dados_due(due: dict) -> dict:
    if "listaHistorico" in due:
        return dados_due_tela(due)
    eventos = due.get("eventosDoHistorico") or []
    registro = [
        _data(e.get("dataEHoraDoEvento"))
        for e in eventos
        if normalizar(e.get("evento", "")).startswith("registr") and e.get("dataEHoraDoEvento")
    ]
    conh = _conhecimento(due)
    return {
        "RUC": due.get("ruc"),
        "Número da DUE": due.get("numero"),
        "Data de Registro da DUE": min(registro) if registro else _data(due.get("dataDeRegistro")),
        "Número do Conhecimento de Embarque": conh.get("numero"),
        "Data do Conhecimento de Embarque": conh.get("data"),
        "Data de Averbação da DUE": _data(due.get("dataDaAverbacao")),
        "Tipo de Conhecimento de Embarque": conh.get("tipo"),
        "Chave de acesso da DUE": due.get("chaveDeAcesso"),
        "Situação da DUE": due.get("situacao"),
    }


def escolher_due(dues: dict[str, dict | None]) -> str | None:
    """Com várias DU-Es para a mesma NF, prefere a não cancelada mais recente."""
    validas = {n: d for n, d in dues.items() if d}
    ativas = {n: d for n, d in validas.items()
              if "CANCEL" not in str(d.get("situacao") or d.get("situacaoDue") or "").upper()}
    candidatas = ativas or validas
    if not candidatas:
        return None
    def registro(n):
        d = candidatas[n]
        return (dados_due(d).get("Data de Registro da DUE") if "listaHistorico" in d
                else _data(d.get("dataDeRegistro"))) or datetime.min

    return max(candidatas, key=registro)


def consultar(registros: list[dict], cliente: SiscomexClient, limite: int | None, pasta_json: Path | None):
    chaves = list(dict.fromkeys(r["chave"] for r in registros if r["chave"]))
    if limite:
        chaves = chaves[:limite]
    print(f"{len(chaves)} chave(s) única(s) para consultar.\n")

    por_chave: dict[str, dict] = {}
    cache_due: dict[str, dict | None] = {}
    bloqueado = None

    for i, chave in enumerate(chaves, 1):
        prefixo = f"[{i:>3}/{len(chaves)}] ...{chave[-12:]}"
        if bloqueado:
            por_chave[chave] = {"Status": "Não consultado", "Observação": bloqueado}
            continue
        try:
            numeros = cliente.dues_da_nota_fiscal(chave)
            if not numeros:
                por_chave[chave] = {"Status": "Sem DU-E", "Observação": "Nenhuma DU-E vinculada a esta NF no Siscomex"}
                print(f"{prefixo} -> sem DU-E")
                continue
            for n in numeros:
                if n not in cache_due:
                    cache_due[n] = cliente.due(n)
                    if pasta_json and cache_due[n]:
                        (pasta_json / f"due_{n}.json").write_text(
                            json.dumps(cache_due[n], ensure_ascii=False, indent=2), encoding="utf-8")
            escolhida = escolher_due({n: cache_due[n] for n in numeros})
            if not escolhida:
                por_chave[chave] = {"Status": "Erro", "Observação": f"DU-E(s) {', '.join(numeros)} não retornaram dados"}
                print(f"{prefixo} -> {', '.join(numeros)} sem dados")
                continue
            res = dados_due(cache_due[escolhida])
            if res.get("Data do Conhecimento de Embarque") is None and hasattr(cliente, "conhecimento_cct"):
                res["Data do Conhecimento de Embarque"] = data_conhecimento(cliente, cache_due[escolhida])
            outras = [n for n in numeros if n != escolhida]
            res["Status"] = "OK"
            res["Observação"] = f"Outras DU-Es desta NF: {', '.join(outras)}" if outras else None
            por_chave[chave] = res
            print(f"{prefixo} -> {escolhida} ({res['Situação da DUE']})")
        except LimiteAtingido as e:
            bloqueado = f"Limite de acessos do portal atingido; rode de novo mais tarde. ({e})"
            por_chave[chave] = {"Status": "Não consultado", "Observação": bloqueado}
            print(f"{prefixo} -> LIMITE ATINGIDO, parando as consultas: {e}")
        except SessaoInvalida as e:
            bloqueado = f"Sessão no portal falhou; consultas interrompidas. ({e})"
            por_chave[chave] = {"Status": "Não consultado", "Observação": bloqueado}
            print(f"{prefixo} -> SESSÃO RECUSADA, parando as consultas: {e}")
        except SiscomexErro as e:
            por_chave[chave] = {"Status": "Erro", "Observação": str(e)[:500]}
            print(f"{prefixo} -> erro: {e}")
    return por_chave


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


def criar_cliente() -> SiscomexClient:
    """SISCOMEX_LOGIN=navegador (padrão): login feito por você no Edge.
    SISCOMEX_LOGIN=api: login direto na API (certificado do Windows, .pfx ou chave de acesso)."""
    modo = os.getenv("SISCOMEX_LOGIN", "navegador").strip().lower()
    ambiente = os.getenv("SISCOMEX_AMBIENTE", "producao").strip().lower()
    pausa = float(os.getenv("SISCOMEX_PAUSA", "1.0"))
    if modo == "navegador":
        from navegador import SiscomexNavegador

        return SiscomexNavegador(PASTA_LOCAL / "edge-perfil", ambiente=ambiente, pausa_s=pausa)
    if modo == "api":
        return SiscomexClient.do_env(PASTA_PROJETO, arquivo_sessao=PASTA_LOCAL / "sessao_api.json")
    raise SiscomexErro(f"SISCOMEX_LOGIN inválido: {modo!r} (use navegador ou api)")


def escolher_arquivo() -> Path:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError:
        raise SystemExit("Informe o caminho do Excel: python buscar_due.py planilha.xlsx")
    raiz = tk.Tk()
    raiz.withdraw()
    raiz.attributes("-topmost", True)
    caminho = filedialog.askopenfilename(
        title="Escolha a planilha com as chaves de NF-e",
        filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
    )
    raiz.destroy()
    if not caminho:
        raise SystemExit("Nenhum arquivo escolhido.")
    return Path(caminho)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    load_dotenv(PASTA_PROJETO / ".env")

    ap = argparse.ArgumentParser(description="Busca DU-E no Siscomex a partir das chaves de NF-e de um Excel.")
    ap.add_argument("planilha", nargs="?", help="Excel de entrada (sem isso, abre uma janela para escolher)")
    ap.add_argument("-o", "--saida", help="Excel de saída (padrão: saida/<nome>_DUE_<data>.xlsx)")
    ap.add_argument("--aba", help="Nome da aba (padrão: procura em todas)")
    ap.add_argument("--limite", type=int, help="Consulta só as N primeiras chaves (teste)")
    ap.add_argument("--so-validar", action="store_true", help="Só limpa/valida as chaves, sem chamar o Siscomex")
    ap.add_argument("--debug-json", action="store_true", help="Salva o JSON bruto de cada DU-E em saida/json/")
    args = ap.parse_args()

    entrada = Path(args.planilha) if args.planilha else escolher_arquivo()
    if not entrada.is_file():
        raise SystemExit(f"Arquivo não encontrado: {entrada}")
    destino = Path(args.saida) if args.saida else (
        PASTA_SAIDA / f"{entrada.stem}_DUE_{datetime.now():%Y%m%d_%H%M}.xlsx")

    registros = ler_chaves(entrada, args.aba)
    validas = sum(1 for r in registros if r["chave"])
    print(f"{len(registros)} linha(s): {validas} chave(s) válida(s), {len(registros) - validas} sem chave/ inválida(s)")
    for r in registros:
        if r["chave"] is None and r["motivo"] != "N/A na planilha":
            print(f"  linha {r['linha']}: {r['motivo']} -> {r['original']!r}")

    por_chave: dict[str, dict] = {}
    if not args.so_validar:
        PASTA_LOCAL.mkdir(parents=True, exist_ok=True)
        cliente = None
        try:
            cliente = criar_cliente()
            if cliente.sessao_ativa():
                print("\nReaproveitando a sessão do Portal Único da última execução (sem novo login).")
            else:
                if cliente.modo == "windows" and not os.getenv("SISCOMEX_CERT_THUMBPRINT"):
                    print("\nEscolha seu certificado digital na janela do Windows...")
                cliente.autenticar()
            print(f"Autenticado no Portal Único{f' como {cliente.titular}' if cliente.titular else ''}.\n")
            pasta_json = None
            if args.debug_json:
                pasta_json = PASTA_SAIDA / "json"
                pasta_json.mkdir(parents=True, exist_ok=True)
            por_chave = consultar(registros, cliente, args.limite, pasta_json)
        except SiscomexErro as e:
            print(f"\nERRO: {e}")
            return 1
        finally:
            if cliente is not None and hasattr(cliente, "fechar"):
                cliente.fechar()

    gravar_excel(registros, por_chave, destino, consultou=not args.so_validar)
    print(f"\nExcel gerado: {destino}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
