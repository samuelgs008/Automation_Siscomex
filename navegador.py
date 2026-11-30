"""Consultas usando o login feito no navegador.

Abre o Portal Único num Edge separado (perfil próprio da automação), você entra
com o certificado normalmente e as consultas rodam de dentro dessa página,
com a sessão do navegador (cookie + X-CSRF-Token em localStorage['pcmx-csrf'],
o mesmo esquema que as telas do portal usam). Não passa pelo login da API,
que bloqueia o CPF por 60 s a cada autenticação (PLAT-ER2033).

O Edge fica aberto no fim: rodando de novo enquanto a sessão do portal valer,
não precisa entrar outra vez.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import socket
import subprocess
import time
from pathlib import Path
from urllib.parse import urlencode

from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import sync_playwright

from siscomex_client import SemResposta, SessaoInvalida, SiscomexClient, SiscomexErro

PORTA_DEPURACAO = 9333
ESPERA_LOGIN_S = 15 * 60
URL_TELA_DUE = "{base}/due/x/#/consulta/consulta-filtro"
# A sessão do navegador não vale na API "ext"; usa as rotas internas que a tela
# "Consulta de DU-E" chama (achadas no código do próprio portal).
ROTA_LISTAR_POR_NF = "/due/api/due/listar-due-consulta"          # ?chaveNfe=<44 dígitos>
ROTA_DETALHE_DUE = "/due/api/due/obterDueComItensResumidos"      # ?due=<número>
ROTA_CONHECIMENTO_CCT = "/cct/api/manifestacao/embarque/conhecimento"  # /<ano>/<sequence>
RE_NUMERO_DUE_TELA = re.compile(r"\b(\d{2}BR\d{9})-?(\d)\b")

# GET de dentro da página: manda o CSRF atual e guarda o novo que vier na resposta.
_JS_GET = """async (url) => {
    const headers = {'Accept': 'application/json'};
    const csrf = localStorage.getItem('pcmx-csrf');
    if (csrf) headers['X-CSRF-Token'] = csrf;
    try {
        const r = await fetch(url, {headers, credentials: 'include'});
        const novo = r.headers.get('X-CSRF-Token');
        if (novo) localStorage.setItem('pcmx-csrf', novo);
        return {status: r.status, corpo: await r.text()};
    } catch (e) {
        return {status: 0, corpo: String(e)};
    }
}"""

_JS_USUARIO = """() => {
    if (!localStorage.getItem('pcmx-csrf')) return null;
    try { return JSON.parse(sessionStorage.getItem('pcmx-user') || 'null'); } catch (e) { return null; }
}"""


def _executavel_navegador() -> str:
    candidatos = [
        os.getenv("SISCOMEX_NAVEGADOR"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
        os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
        shutil.which("msedge"),
        os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
    ]
    for c in candidatos:
        if c and os.path.isfile(c):
            return c
    raise SiscomexErro("Não achei o Edge/Chrome. Informe o caminho em SISCOMEX_NAVEGADOR no .env.")


def _porta_aberta(porta: int) -> bool:
    try:
        with socket.create_connection(("127.0.0.1", porta), timeout=0.5):
            return True
    except OSError:
        return False


class SiscomexNavegador(SiscomexClient):
    def __init__(self, pasta_perfil: str | os.PathLike, ambiente: str = "producao", pausa_s: float = 1.0):
        super().__init__(ambiente=ambiente, pausa_s=pausa_s)
        self.modo = "navegador"
        self.pasta_perfil = Path(pasta_perfil)
        self._pw = None
        self._browser = None
        self._logado = False

    # ---------------------------------------------------------------- navegador
    def _abrir(self) -> None:
        if not _porta_aberta(PORTA_DEPURACAO):
            self.pasta_perfil.mkdir(parents=True, exist_ok=True)
            subprocess.Popen([
                _executavel_navegador(),
                f"--remote-debugging-port={PORTA_DEPURACAO}",
                f"--user-data-dir={self.pasta_perfil}",
                "--no-first-run", "--no-default-browser-check", "--new-window",
                f"{self.base}/portal/",
            ])
            limite = time.time() + 30
            while not _porta_aberta(PORTA_DEPURACAO):
                if time.time() > limite:
                    raise SiscomexErro(
                        "O navegador da automação não respondeu. Se uma janela dele já estiver aberta "
                        "de antes, feche-a e rode de novo.")
                time.sleep(0.5)
        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.connect_over_cdp(f"http://127.0.0.1:{PORTA_DEPURACAO}")
        if self._pagina() is None:
            contexto = self._browser.contexts[0] if self._browser.contexts else self._browser.new_context()
            pagina = contexto.new_page()
            pagina.goto(f"{self.base}/portal/")

    def _pagina(self):
        for contexto in self._browser.contexts:
            for pagina in contexto.pages:
                if pagina.url.startswith(self.base):
                    return pagina
        return None

    def _usuario_logado(self) -> dict | None:
        pagina = self._pagina()
        if pagina is None:
            return None
        try:
            return pagina.evaluate(_JS_USUARIO)
        except PlaywrightError:
            return None  # página navegando; tenta de novo

    def fechar(self) -> None:
        """Desconecta (o Edge continua aberto com a sessão)."""
        try:
            if self._browser:
                self._browser.close()
        finally:
            if self._pw:
                self._pw.stop()
            self._browser = self._pw = None

    # ---------------------------------------------------------------- sessão
    def autenticar(self) -> None:
        if self._browser is None:
            self._abrir()
        avisou = False
        limite = time.time() + ESPERA_LOGIN_S
        while time.time() < limite:
            usuario = self._usuario_logado()
            if usuario:
                # abre a tela de consulta de DU-E (ativa a sessão no módulo) e confere
                # se a sessão vale mesmo (CSRF antigo de outra sessão dá 401)
                try:
                    pagina = self._pagina()
                    if "/due/x/" not in pagina.url:
                        pagina.goto(URL_TELA_DUE.format(base=self.base), wait_until="networkidle", timeout=90000)
                    status, _ = self._requisitar("/due/api/tabelas/listar-situacoes-due", None)
                except (SemResposta, PlaywrightError):
                    status = 401
                if status == 200:
                    self.titular = usuario.get("nome") or usuario.get("nomeUsuario") or usuario.get("cpf")
                    self._logado = True
                    return
            if not avisou:
                print("Entre no Portal Único com seu certificado na janela do Edge que abriu "
                      "(o script espera até 15 min)...", flush=True)
                avisou = True
            time.sleep(3)
        raise SessaoInvalida("Tempo esgotado esperando o login no navegador.")

    def sessao_ativa(self) -> bool:
        return self._logado

    def _garantir_token(self) -> None:
        if not self._logado:
            self.autenticar()

    def _pode_relogar(self) -> bool:
        return False

    def _mensagem_sessao_caiu(self, msg: str) -> str:
        return (f"A sessão do portal no navegador caiu (HTTP 401): {msg}. "
                "Entre de novo na janela do Edge e rode outra vez.")

    def _salvar_sessao(self) -> None:
        pass

    def _apagar_sessao(self) -> None:
        self._logado = False

    # ---------------------------------------------------------------- DU-E
    def dues_da_nota_fiscal(self, chave_nfe: str) -> list[str]:
        try:
            resposta = self._get(ROTA_LISTAR_POR_NF, {"chaveNfe": chave_nfe})
        except SiscomexErro as e:
            if "DUEX-AL0001" in str(e):  # "Não foram encontradas DU-E..."
                return []
            raise
        if not resposta:
            return []
        lista = resposta.get("listaDueCover", resposta) if isinstance(resposta, dict) else resposta
        numeros: list[str] = []
        for a, b in RE_NUMERO_DUE_TELA.findall(json.dumps(lista)):
            if a + b not in numeros:
                numeros.append(a + b)
        return numeros

    def due(self, numero: str) -> dict | None:
        return self._get(ROTA_DETALHE_DUE, {"due": numero})

    def conhecimento_cct(self, due: dict) -> dict | None:
        """Dados do conhecimento no CCT (tela 'Consultar conhecimento'), a partir do link que a DU-E traz."""
        link = str((due.get("transitoAduaneiro") or {}).get("conhecimentoCargaInternacional") or "")
        ano, seq = re.search(r"[?&]ano=(\d+)", link), re.search(r"[?&]sequence=(\d+)", link)
        if not (ano and seq):
            return None
        return self._get(f"{ROTA_CONHECIMENTO_CCT}/{ano.group(1)}/{seq.group(1)}")

    # ---------------------------------------------------------------- http
    def _requisitar(self, caminho: str, params: dict | None) -> tuple[int, str]:
        pagina = self._pagina()
        if pagina is None:
            raise SessaoInvalida("A janela do Portal Único da automação foi fechada (deixe o Edge aberto até terminar).")
        url = f"{self.base}{caminho}" + (f"?{urlencode(params)}" if params else "")
        try:
            r = pagina.evaluate(_JS_GET, url)
        except PlaywrightError as e:
            raise SemResposta(str(e)) from e
        if not r or r.get("status", 0) == 0:
            raise SemResposta((r or {}).get("corpo") or "sem resposta")
        return int(r["status"]), r.get("corpo") or ""


if __name__ == "__main__":  # teste rápido: python navegador.py <chave NF-e>
    import sys

    cli = SiscomexNavegador(Path(os.getenv("LOCALAPPDATA", ".")) / "SiscomexAutomacao" / "edge-perfil")
    try:
        cli.autenticar()
        print("Logado:", cli.titular)
        if len(sys.argv) > 1:
            print(json.dumps(cli.dues_da_nota_fiscal(sys.argv[1]), ensure_ascii=False))
    finally:
        cli.fechar()
