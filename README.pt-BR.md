# Automação Siscomex — DU-E por NF-e [![Desenvolvido com Claude](https://img.shields.io/badge/Desenvolvido%20com-Claude-D97757?logo=claude&logoColor=white)](https://claude.ai)

🇺🇸 [English](README.md) | 🇧🇷 **Português**

Lê as chaves de NF-e de um Excel, busca no Portal Único Siscomex a DU-E de cada uma
e gera um novo Excel com:

- RUC
- Número da DU-E
- Data de registro
- Data de averbação
- Chave de acesso da DU-E
- Número, data e tipo do conhecimento de embarque
- Situação da DU-E

## Sobre o projeto

Desenvolvi esta automação para resolver um problema real do dia a dia na área de
despacho aduaneiro (MCS Custom House Brokerage da Maersk): consultar a DU-E de cada
NF-e era feito à mão, uma por uma, no Portal Único Siscomex.

O repositório não contém nada interno da empresa: nenhum dado de cliente, planilha,
credencial ou certificado. A automação usa apenas o Portal Único, que é público
(com login por certificado digital). Ferramenta não oficial, sem vínculo com a
Receita Federal.

## Tecnologias

<p align="left">
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" alt="Python" title="Python" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/playwright/playwright-original.svg" alt="Playwright" title="Playwright" height="48">&nbsp;&nbsp;
  <img src="https://upload.wikimedia.org/wikipedia/commons/9/98/Microsoft_Edge_logo_%282019%29.svg" alt="Microsoft Edge" title="Microsoft Edge" height="48">&nbsp;&nbsp;
  <img src="https://upload.wikimedia.org/wikipedia/commons/7/73/Microsoft_Excel_2013-2019_logo.svg" alt="Excel" title="Excel" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/powershell/powershell-original.svg" alt="PowerShell" title="PowerShell" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/claude/claude-original.svg" alt="Claude" title="Claude" height="48">
</p>

| | Tecnologia | Para que serve |
|:---:|---|---|
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **Python** | Linguagem da automação |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/playwright/playwright-original.svg" width="24"> | **Playwright** | Controla o Edge e faz as consultas usando o login do navegador |
| <img src="https://upload.wikimedia.org/wikipedia/commons/9/98/Microsoft_Edge_logo_%282019%29.svg" width="24"> | **Microsoft Edge** | Onde você entra no Portal Único com o certificado digital |
| <img src="https://upload.wikimedia.org/wikipedia/commons/7/73/Microsoft_Excel_2013-2019_logo.svg" width="24"> | **openpyxl** | Lê a planilha de entrada e gera o Excel de saída |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **requests** e **cryptography** | Login direto pela API do portal (modo opcional) |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **python-dotenv** | Lê configurações opcionais de um arquivo `.env` |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/powershell/powershell-original.svg" width="24"> | **PowerShell** e **.bat** | Atalho de dois cliques e escolha do certificado no Windows |
| 🇧🇷 | **Portal Único Siscomex** | De onde vêm os dados da DU-E e do conhecimento de embarque (CCT) |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/claude/claude-original.svg" width="24"> | **Claude** | IA da Anthropic usada no desenvolvimento |

## Instalação (uma vez só)

Precisa do Python 3.10+ e do Microsoft Edge.

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```

## Como usar

1. Feche a planilha no Excel.
2. Dê dois cliques em **`Buscar DU-E.bat`** e escolha a planilha.
3. Abre uma janela do Edge: entre no Portal Único com o seu certificado digital.
4. Espere terminar, com o Edge aberto. O resultado fica em `saida\<planilha>_DUE_<data>.xlsx`.

A planilha precisa ter a coluna **Número da Nota Fiscal (Chave de acesso)**. A chave
pode vir com `'` no início e `.` no fim, por exemplo `'4226...900.`; o script limpa sozinho.

Também dá pra rodar pelo terminal:

```powershell
.venv\Scripts\python buscar_due.py Book1.xlsx
.venv\Scripts\python buscar_due.py Book1.xlsx --limite 5      # testa com 5 NFs
.venv\Scripts\python buscar_due.py Book1.xlsx --so-validar    # só confere as chaves
```

## Estrutura do projeto

```
Automation_Siscomex/
├── Buscar DU-E.bat        # atalho de dois cliques (Windows)
├── buscar_due.py          # ponto de entrada
├── requirements.txt
└── siscomex_due/
    ├── cli.py             # argumentos de linha de comando e fluxo geral
    ├── planilha.py        # lê/valida as chaves de NF-e e grava o Excel de saída
    ├── due.py             # extrai os campos da DU-E e faz o loop de consultas
    ├── navegador.py       # controla o Edge (Playwright) e chama as rotas do portal
    └── cliente.py         # cliente base e login direto pela API (modo opcional)
```

## Bom saber

- O certificado e a senha **não** ficam no código: o login é feito no próprio Edge.
- Planilhas e a pasta `saida\` estão no `.gitignore` e não vão para o GitHub.
- O portal tem limite de acessos por hora (erro `PUCX-ER1001`). Se bater no limite,
  o script para e grava o que já consultou.

## Licença

[MIT](LICENSE): pode usar, copiar, modificar e distribuir à vontade, desde que mantenha
o aviso de copyright.
