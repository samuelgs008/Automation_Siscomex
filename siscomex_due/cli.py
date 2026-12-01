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
import os
import sys
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv

from .cliente import SiscomexClient, SiscomexErro
from .due import consultar
from .planilha import gravar_excel, ler_chaves

PASTA_PROJETO = Path(__file__).resolve().parent.parent
PASTA_SAIDA = PASTA_PROJETO / "saida"
# Perfil do navegador e sessão ficam fora do OneDrive (não sincronizar sessão/cookies).
PASTA_LOCAL = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "SiscomexAutomacao"


def criar_cliente() -> SiscomexClient:
    """SISCOMEX_LOGIN=navegador (padrão): login feito por você no Edge.
    SISCOMEX_LOGIN=api: login direto na API (certificado do Windows, .pfx ou chave de acesso)."""
    modo = os.getenv("SISCOMEX_LOGIN", "navegador").strip().lower()
    ambiente = os.getenv("SISCOMEX_AMBIENTE", "producao").strip().lower()
    pausa = float(os.getenv("SISCOMEX_PAUSA", "1.0"))
    if modo == "navegador":
        from .navegador import SiscomexNavegador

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
