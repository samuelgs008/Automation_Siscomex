"""Cliente do Portal Único Siscomex: autenticação e consultas de DU-E.

Documentação oficial: https://docs.portalunico.siscomex.gov.br
  - Autenticação: POST /portal/api/autenticar (mTLS com certificado ICP-Brasil)
                  POST /portal/api/autenticar/chave-acesso (par de chaves do portal)
  - DU-E:         GET  /due/api/ext/due?nota-fiscal={chave NF-e}
                  GET  /due/api/ext/due/numero-da-due/{numero}

Formas de login (a primeira configurada no .env vale):
  1. chave   - SISCOMEX_CLIENT_ID + SISCOMEX_CLIENT_SECRET
  2. pfx     - SISCOMEX_CERT_PATH + SISCOMEX_CERT_SENHA (arquivo do certificado)
  3. windows - nada configurado: abre a janela do Windows para escolher um
               certificado instalado (o mesmo que o navegador usa).
"""

from __future__ import annotations

import base64
import json
import os
import re
import secrets
import ssl
import subprocess
import tempfile
import time

import requests
from cryptography.hazmat.primitives.serialization import (
    BestAvailableEncryption,
    Encoding,
    PrivateFormat,
    pkcs12,
)
from requests.adapters import HTTPAdapter

URLS = {
    "producao": "https://portalunico.siscomex.gov.br",
    "validacao": "https://val.portalunico.siscomex.gov.br",
}

# O token do portal vale 60 min; renova um pouco antes.
VALIDADE_TOKEN_S = 55 * 60
# O portal recusa novo login feito menos de 60 s depois do anterior (PLAT-ER2033).
INTERVALO_MIN_LOGIN_S = 65
ESPERA_LOGIN_S = 75
RE_NUMERO_DUE = re.compile(r"\d{2}BR\d{10}")

# Login com certificado instalado no Windows. Roda no PowerShell porque o TLS
# do Windows (schannel) usa a chave do repositório do Windows direto, inclusive
# chave não exportável e token A3. Parâmetros chegam por variáveis de ambiente;
# a saída é uma linha JSON.
_PS_AUTENTICAR = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
function Saida($o) { $o | ConvertTo-Json -Compress; exit 0 }
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Add-Type -AssemblyName System.Security, System.Windows.Forms
    $store = New-Object Security.Cryptography.X509Certificates.X509Store('My', 'CurrentUser')
    $store.Open('ReadOnly, OpenExistingOnly')
    $agora = Get-Date
    $validos = @($store.Certificates | Where-Object { $_.HasPrivateKey -and $_.NotBefore -le $agora -and $_.NotAfter -gt $agora })
    $icp = @($validos | Where-Object { $_.Issuer -match 'ICP-Brasil' })
    if ($icp.Count -gt 0) { $validos = $icp }

    $cert = $null
    if ($env:SISCOMEX_THUMB) {
        $cert = $validos | Where-Object { $_.Thumbprint -eq $env:SISCOMEX_THUMB } | Select-Object -First 1
    }
    if (-not $cert) {
        if ($validos.Count -eq 0) { Saida @{ erro = 'Nenhum certificado digital valido instalado no Windows (repositorio Pessoal).' } }
        $col = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
        foreach ($c in $validos) { [void]$col.Add($c) }
        # janela invisível "sempre no topo" como dona, para o diálogo não abrir atrás de outras janelas
        $dono = New-Object Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false; Opacity = 0; Width = 1; Height = 1; StartPosition = 'CenterScreen' }
        $dono.Show(); $dono.Activate()
        $sel = [Security.Cryptography.X509Certificates.X509Certificate2UI]::SelectFromCollection(
            $col, 'Portal Único Siscomex', 'Escolha o certificado digital para entrar no Portal Único',
            'SingleSelection', $dono.Handle)
        $dono.Close()
        if ($sel.Count -eq 0) { Saida @{ erro = 'Nenhum certificado escolhido.' } }
        $cert = $sel[0]
    }

    $req = [Net.HttpWebRequest]::Create($env:SISCOMEX_URL)
    $req.Method = $env:SISCOMEX_METODO
    $req.ContentLength = 0
    $req.Timeout = 120000
    $req.Accept = 'application/json'
    $req.Headers.Add('Role-Type', $env:SISCOMEX_ROLE)
    [void]$req.ClientCertificates.Add($cert)
    try { $resp = $req.GetResponse() }
    catch {
        $ex = $_.Exception
        while ($ex -and -not ($ex -is [Net.WebException])) { $ex = $ex.InnerException }
        if (-not $ex -or -not $ex.Response) { throw }
        $resp = $ex.Response
    }
    $corpo = (New-Object IO.StreamReader($resp.GetResponseStream())).ReadToEnd()
    Saida @{
        status = [int]$resp.StatusCode; corpo = $corpo
        token = $resp.Headers['Set-Token']; csrf = $resp.Headers['X-CSRF-Token']
        thumbprint = $cert.Thumbprint; titular = $cert.GetNameInfo('SimpleName', $false)
    }
} catch { Saida @{ erro = $_.Exception.Message } }
"""


class SiscomexErro(Exception):
    pass


class LimiteAtingido(SiscomexErro):
    """Portal bloqueou por excesso de acessos na hora (PUCX-ER1001)."""


class SessaoInvalida(SiscomexErro):
    """Login falhou ou o portal recusou o token: não adianta seguir consultando."""


class SemResposta(SiscomexErro):
    """Falha de rede (vale tentar de novo)."""


class _AdapterCertificado(HTTPAdapter):
    def __init__(self, contexto: ssl.SSLContext, **kwargs):
        self._contexto = contexto
        super().__init__(**kwargs)

    def init_poolmanager(self, *args, **kwargs):
        kwargs["ssl_context"] = self._contexto
        return super().init_poolmanager(*args, **kwargs)

    def proxy_manager_for(self, *args, **kwargs):
        kwargs["ssl_context"] = self._contexto
        return super().proxy_manager_for(*args, **kwargs)


def _contexto_ssl_pfx(caminho_pfx: str, senha: str) -> ssl.SSLContext:
    with open(caminho_pfx, "rb") as f:
        dados = f.read()
    try:
        chave, cert, cadeia = pkcs12.load_key_and_certificates(
            dados, senha.encode() if senha else None
        )
    except ValueError as e:
        raise SiscomexErro(f"Não consegui abrir o certificado (senha errada?): {e}") from e
    if chave is None or cert is None:
        raise SiscomexErro("O arquivo .pfx não tem chave privada + certificado.")

    contexto = ssl.create_default_context()
    contexto.post_handshake_auth = True
    # load_cert_chain só lê de arquivo: grava um PEM temporário com a chave
    # cifrada por uma senha aleatória e apaga logo em seguida.
    senha_tmp = secrets.token_urlsafe(32).encode()
    pem = cert.public_bytes(Encoding.PEM)
    for c in cadeia or []:
        pem += c.public_bytes(Encoding.PEM)
    pem += chave.private_bytes(Encoding.PEM, PrivateFormat.PKCS8, BestAvailableEncryption(senha_tmp))
    fd, caminho_tmp = tempfile.mkstemp(suffix=".pem")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(pem)
        contexto.load_cert_chain(caminho_tmp, password=senha_tmp)
    finally:
        os.remove(caminho_tmp)
    return contexto


def _mensagem_erro(corpo_texto: str) -> str:
    try:
        corpo = json.loads(corpo_texto)
    except ValueError:
        return corpo_texto[:500]
    if isinstance(corpo, dict):
        partes = [str(corpo.get(k)) for k in ("code", "tag", "message") if corpo.get(k)]
        if corpo.get("detail"):
            partes.append(json.dumps(corpo["detail"], ensure_ascii=False))
        return " ".join(partes) or corpo_texto[:500]
    return corpo_texto[:500]


def requisicao_certificado_windows(url: str, metodo: str, role_type: str, thumbprint: str | None) -> dict:
    """Faz uma requisição com certificado do Windows (abre o seletor se thumbprint for None)."""
    if os.name != "nt":
        raise SiscomexErro("Certificado instalado só funciona no Windows; configure SISCOMEX_CERT_PATH.")
    env = {
        **os.environ,
        "SISCOMEX_URL": url,
        "SISCOMEX_METODO": metodo,
        "SISCOMEX_ROLE": role_type,
        "SISCOMEX_THUMB": thumbprint or "",
    }
    comando = [
        "powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
        "-EncodedCommand", base64.b64encode(_PS_AUTENTICAR.encode("utf-16-le")).decode(),
    ]
    proc = subprocess.run(
        comando, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
        timeout=600, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    linhas = [ln for ln in proc.stdout.splitlines() if ln.strip().startswith("{")]
    try:
        dados = json.loads(linhas[-1])
    except (IndexError, ValueError):
        raise SiscomexErro(f"Falha ao usar o certificado do Windows: {(proc.stderr or proc.stdout).strip()[:500]}")
    if dados.get("erro"):
        raise SiscomexErro(dados["erro"])
    return dados


def _expiracao_jwt(token: str) -> float | None:
    """Campo 'exp' (epoch) do JWT, se houver."""
    try:
        payload = token.split()[-1].split(".")[1]
        payload += "=" * (-len(payload) % 4)
        return float(json.loads(base64.urlsafe_b64decode(payload))["exp"])
    except (ValueError, KeyError, IndexError, TypeError):
        return None


class SiscomexClient:
    def __init__(
        self,
        ambiente: str = "producao",
        role_type: str = "IMPEXP",
        cert_path: str | None = None,
        cert_senha: str | None = None,
        client_id: str | None = None,
        client_secret: str | None = None,
        thumbprint: str | None = None,
        arquivo_sessao: str | os.PathLike | None = None,
        tentativas_login: int = 3,
        pausa_s: float = 1.0,
    ):
        if ambiente not in URLS:
            raise SiscomexErro(f"Ambiente inválido: {ambiente!r} (use {', '.join(URLS)})")
        self.base = URLS[ambiente]
        self.role_type = role_type
        self.client_id = client_id
        self.client_secret = client_secret
        self.arquivo_sessao = arquivo_sessao
        self.tentativas_login = max(1, tentativas_login)
        self.pausa_s = pausa_s
        self.titular: str | None = None
        self._thumbprint = (thumbprint or "").replace(" ", "").upper() or None
        self._ultima_chamada = 0.0
        self._expira_em = 0.0  # epoch em que o token deixa de valer
        self._sessao_cache_lida = False
        self._ultimo_login = float("-inf")

        self.sessao = requests.Session()
        self.sessao.headers["Accept"] = "application/json"
        if client_id and client_secret:
            self.modo = "chave"
        elif cert_path:
            self.modo = "pfx"
            if not os.path.isfile(cert_path):
                raise SiscomexErro(f"Certificado não encontrado: {cert_path}")
            self.sessao.mount(self.base, _AdapterCertificado(_contexto_ssl_pfx(cert_path, cert_senha or "")))
        else:
            self.modo = "windows"

    @classmethod
    def do_env(cls, pasta_base: str | os.PathLike = ".", arquivo_sessao=None) -> SiscomexClient:
        """Monta o cliente a partir das variáveis SISCOMEX_* (caminho do certificado relativo a pasta_base)."""
        cert = os.getenv("SISCOMEX_CERT_PATH") or None
        if cert and not os.path.isabs(cert):
            cert = os.path.join(pasta_base, cert)
        return cls(
            ambiente=os.getenv("SISCOMEX_AMBIENTE", "producao").strip().lower(),
            role_type=os.getenv("SISCOMEX_ROLE_TYPE", "IMPEXP").strip(),
            cert_path=cert,
            cert_senha=os.getenv("SISCOMEX_CERT_SENHA") or "",
            client_id=os.getenv("SISCOMEX_CLIENT_ID") or None,
            client_secret=os.getenv("SISCOMEX_CLIENT_SECRET") or None,
            thumbprint=os.getenv("SISCOMEX_CERT_THUMBPRINT") or None,
            arquivo_sessao=arquivo_sessao,
            pausa_s=float(os.getenv("SISCOMEX_PAUSA", "1.0")),
        )

    # ---------------------------------------------------------------- sessão
    # O portal recusa novo login do mesmo CPF dentro de 60 s e pede para
    # reaproveitar o token; por isso a sessão fica salva em arquivo e é
    # reusada por execuções seguintes enquanto o token valer.
    def _salvar_sessao(self) -> None:
        if not self.arquivo_sessao:
            return
        dados = {
            "base": self.base, "role": self.role_type, "titular": self.titular,
            "token": self.sessao.headers.get("Authorization"),
            "csrf": self.sessao.headers.get("X-CSRF-Token"),
            "expira_em": self._expira_em,
        }
        try:
            with open(self.arquivo_sessao, "w", encoding="utf-8") as f:
                json.dump(dados, f)
        except OSError:
            pass

    def _apagar_sessao(self) -> None:
        if self.arquivo_sessao:
            try:
                os.remove(self.arquivo_sessao)
            except OSError:
                pass

    def _carregar_sessao(self) -> bool:
        if self._sessao_cache_lida or not self.arquivo_sessao:
            return False
        self._sessao_cache_lida = True
        try:
            with open(self.arquivo_sessao, encoding="utf-8") as f:
                dados = json.load(f)
        except (OSError, ValueError):
            return False
        if (dados.get("base") != self.base or dados.get("role") != self.role_type
                or not dados.get("token") or not dados.get("csrf")
                or float(dados.get("expira_em") or 0) - 120 < time.time()):
            return False
        self.sessao.headers["Authorization"] = dados["token"]
        self.sessao.headers["X-CSRF-Token"] = dados["csrf"]
        self._expira_em = float(dados["expira_em"])
        self.titular = dados.get("titular")
        return True

    def sessao_ativa(self) -> bool:
        """Retoma a sessão salva (sem login) se ainda valer."""
        return time.time() < self._expira_em - 120 or self._carregar_sessao()

    # ---------------------------------------------------------------- auth
    def _login(self) -> tuple[int, str, str | None, str | None]:
        if self.modo == "windows":
            # Sem thumbprint abre o seletor; depois reusa o mesmo certificado.
            dados = requisicao_certificado_windows(
                f"{self.base}/portal/api/autenticar", "POST", self.role_type, self._thumbprint)
            self._thumbprint, self.titular = dados.get("thumbprint"), dados.get("titular")
            return dados.get("status") or 0, dados.get("corpo") or "", dados.get("token"), dados.get("csrf")
        if self.modo == "chave":
            url = f"{self.base}/portal/api/autenticar/chave-acesso"
            headers = {"Role-Type": self.role_type, "Client-Id": self.client_id,
                       "Client-Secret": self.client_secret}
        else:
            url = f"{self.base}/portal/api/autenticar"
            headers = {"Role-Type": self.role_type}
        try:
            resp = self.sessao.post(url, headers=headers, timeout=60)
        except requests.exceptions.SSLError as e:
            raise SiscomexErro(f"Falha no TLS com o certificado: {e}") from e
        return resp.status_code, resp.text, resp.headers.get("Set-Token"), resp.headers.get("X-CSRF-Token")

    def autenticar(self) -> None:
        for h in ("Authorization", "X-CSRF-Token"):
            self.sessao.headers.pop(h, None)
        for tentativa in range(1, self.tentativas_login + 1):
            status, corpo, token, csrf = self._login()
            self._ultimo_login = time.monotonic()
            if status == 200:
                break
            if "PLAT-ER2033" in corpo and tentativa < self.tentativas_login:
                print(f"  Portal: este CPF fez login há menos de 60 s (em outra execução ou outro sistema). "
                      f"Nova tentativa em {ESPERA_LOGIN_S} s ({tentativa}/{self.tentativas_login - 1})...",
                      flush=True)
                time.sleep(ESPERA_LOGIN_S)
                continue
            raise SessaoInvalida(f"Autenticação recusada (HTTP {status}): {_mensagem_erro(corpo)}")
        if not token or not csrf:
            raise SessaoInvalida("Autenticação sem Set-Token/X-CSRF-Token na resposta.")
        self.sessao.headers["Authorization"] = token
        self.sessao.headers["X-CSRF-Token"] = csrf
        self._expira_em = _expiracao_jwt(token) or time.time() + VALIDADE_TOKEN_S
        self._salvar_sessao()

    def _garantir_token(self) -> None:
        if not self.sessao_ativa():
            self.autenticar()

    def _pode_relogar(self) -> bool:
        return time.monotonic() - self._ultimo_login > INTERVALO_MIN_LOGIN_S

    # ---------------------------------------------------------------- http
    def _requisitar(self, caminho: str, params: dict | None) -> tuple[int, str]:
        """Faz o GET e devolve (status, corpo). Subclasses trocam o transporte."""
        try:
            resp = self.sessao.get(f"{self.base}{caminho}", params=params, timeout=60)
        except (requests.ConnectionError, requests.Timeout) as e:
            raise SemResposta(str(e)) from e
        # O X-CSRF-Token é renovado a cada resposta e o próximo pedido tem que usar o novo.
        if resp.headers.get("X-CSRF-Token"):
            self.sessao.headers["X-CSRF-Token"] = resp.headers["X-CSRF-Token"]
            self._salvar_sessao()
        return resp.status_code, resp.text

    def _mensagem_sessao_caiu(self, msg: str) -> str:
        return (f"Portal recusou o token (HTTP 401): {msg}. Se outra pessoa/sistema logou com o "
                "mesmo certificado depois de nós, o token anterior pode ter sido derrubado.")

    def _get(self, caminho: str, params: dict | None = None):
        """GET autenticado. Retorna o JSON, ou None para 204/404."""
        reautenticou = False
        for tentativa in range(4):
            self._garantir_token()
            espera = self.pausa_s - (time.monotonic() - self._ultima_chamada)
            if espera > 0:
                time.sleep(espera)
            try:
                status, corpo = self._requisitar(caminho, params)
            except SemResposta as e:
                if tentativa == 3:
                    raise SiscomexErro(f"Sem resposta do portal: {e}") from e
                time.sleep(5 * (tentativa + 1))
                continue
            finally:
                self._ultima_chamada = time.monotonic()

            if status == 200:
                return json.loads(corpo) if corpo.strip() else None
            if status in (204, 404):
                return None

            msg = _mensagem_erro(corpo)
            if "PUCX-ER1001" in msg:
                raise LimiteAtingido(msg)
            if status == 401:
                # Token expirado: loga de novo uma vez, respeitando o intervalo mínimo do portal.
                self._expira_em = 0.0
                self._apagar_sessao()
                if reautenticou or not self._pode_relogar():
                    raise SessaoInvalida(self._mensagem_sessao_caiu(msg))
                reautenticou = True
                continue
            if status >= 500 and tentativa < 3:
                time.sleep(5 * (tentativa + 1))
                continue
            raise SiscomexErro(f"HTTP {status}: {msg}")
        raise SiscomexErro("Falha após várias tentativas.")

    # ---------------------------------------------------------------- DU-E
    def dues_da_nota_fiscal(self, chave_nfe: str) -> list[str]:
        """Números das DU-Es vinculadas à NF-e (pode haver mais de uma)."""
        links = self._get("/due/api/ext/due", params={"nota-fiscal": chave_nfe}) or []
        numeros: list[str] = []
        for link in links:
            texto = link.get("href", "") if isinstance(link, dict) else str(link)
            for n in RE_NUMERO_DUE.findall(texto):
                if n not in numeros:
                    numeros.append(n)
        return numeros

    def due(self, numero: str) -> dict | None:
        return self._get(f"/due/api/ext/due/numero-da-due/{numero}")

    def carga_cct(self, numero_due: str) -> dict | None:
        """Consulta DU-E/RUC no CCT Exportação (documentos de transporte)."""
        return self._get("/cct/api/ext/carga/due-ruc", params={"nrDocumento": numero_due})
