"""DU-E: extrai os campos do JSON do portal e faz o loop de consultas por chave de NF-e."""

from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

from .cliente import LimiteAtingido, SessaoInvalida, SiscomexClient, SiscomexErro
from .planilha import normalizar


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
