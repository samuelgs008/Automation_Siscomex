# Automação Siscomex — DU-E por NF-e [![Desenvolvido com Claude](https://img.shields.io/badge/Desenvolvido%20com-Claude-D97757?logo=claude&logoColor=white)](https://claude.ai)

Lê as chaves de NF-e de um Excel, busca no Portal Único Siscomex a DU-E de cada uma
e gera um novo Excel com:

- RUC
- Número da DU-E
- Data de registro
- Data de averbação
- Chave de acesso da DU-E
- Número, data e tipo do conhecimento de embarque
- Situação da DU-E

## Tecnologias

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white)
![Playwright](https://img.shields.io/badge/Playwright-2EAD33?logo=playwright&logoColor=white)
![Microsoft Edge](https://img.shields.io/badge/Microsoft%20Edge-0078D7?logo=microsoftedge&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-217346?logo=microsoftexcel&logoColor=white)
![PowerShell](https://img.shields.io/badge/PowerShell-5391FE?logo=powershell&logoColor=white)
![Claude](https://img.shields.io/badge/Claude-D97757?logo=claude&logoColor=white)

| Tecnologia | Para que serve |
|---|---|
| **Python** | Linguagem da automação |
| **Playwright** | Controla o Edge e faz as consultas usando o login do navegador |
| **Microsoft Edge** | Onde você entra no Portal Único com o certificado digital |
| **openpyxl** | Lê a planilha de entrada e gera o Excel de saída |
| **requests** e **cryptography** | Login direto pela API do portal (modo opcional) |
| **python-dotenv** | Lê as configurações do arquivo `.env` |
| **PowerShell** e **.bat** | Atalho de dois cliques e escolha do certificado no Windows |
| **Portal Único Siscomex** | De onde vêm os dados da DU-E e do conhecimento de embarque (CCT) |
| **Claude** | IA da Anthropic usada no desenvolvimento |

## Instalação (uma vez só)

Precisa do Python 3.10+ e do Microsoft Edge.

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
copy .env.example .env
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

## Bom saber

- O certificado e a senha **não** ficam no código: o login é feito no próprio Edge.
- Planilhas, `.env` e a pasta `saida\` estão no `.gitignore` e não vão para o GitHub.
- O portal tem limite de acessos por hora (erro `PUCX-ER1001`). Se bater no limite,
  o script para e grava o que já consultou.
