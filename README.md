# Siscomex Automation — DU-E lookup by NF-e [![Built with Claude](https://img.shields.io/badge/Built%20with-Claude-D97757?logo=claude&logoColor=white)](https://claude.ai)

🇺🇸 **English** | 🇧🇷 [Português](README.pt-BR.md)

Reads NF-e keys (Brazilian electronic invoice access keys) from an Excel file, looks up
the matching DU-E (Brazilian export declaration) for each one on the Portal Único
Siscomex (Brazil's foreign trade portal), and generates a new Excel file with:

- RUC (single cargo reference)
- DU-E number
- Registration date
- Clearance date (averbação)
- DU-E access key
- Bill of lading number, date and type
- DU-E status

## About the project

I built this automation to solve a real, day-to-day problem in customs brokerage
(Maersk's MCS Custom House Brokerage team): looking up the DU-E for each NF-e was done
by hand, one at a time, on the Portal Único Siscomex.

This repository contains nothing internal to the company: no customer data,
spreadsheets, credentials or certificates. The automation only uses the Portal Único,
which is public (login with a digital certificate). This is an unofficial tool, not
affiliated with Brazil's Federal Revenue Service (Receita Federal).

## Tech stack

<p align="left">
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" alt="Python" title="Python" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/playwright/playwright-original.svg" alt="Playwright" title="Playwright" height="48">&nbsp;&nbsp;
  <img src="https://upload.wikimedia.org/wikipedia/commons/9/98/Microsoft_Edge_logo_%282019%29.svg" alt="Microsoft Edge" title="Microsoft Edge" height="48">&nbsp;&nbsp;
  <img src="https://upload.wikimedia.org/wikipedia/commons/7/73/Microsoft_Excel_2013-2019_logo.svg" alt="Excel" title="Excel" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/powershell/powershell-original.svg" alt="PowerShell" title="PowerShell" height="48">&nbsp;&nbsp;
  <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/claude/claude-original.svg" alt="Claude" title="Claude" height="48">
</p>

| | Technology | What it's for |
|:---:|---|---|
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **Python** | The automation's language |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/playwright/playwright-original.svg" width="24"> | **Playwright** | Drives Edge and runs the lookups using the browser's login session |
| <img src="https://upload.wikimedia.org/wikipedia/commons/9/98/Microsoft_Edge_logo_%282019%29.svg" width="24"> | **Microsoft Edge** | Where you log in to the Portal Único with your digital certificate |
| <img src="https://upload.wikimedia.org/wikipedia/commons/7/73/Microsoft_Excel_2013-2019_logo.svg" width="24"> | **openpyxl** | Reads the input spreadsheet and writes the output Excel file |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **requests** and **cryptography** | Direct login through the portal's API (optional mode) |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/python/python-original.svg" width="24"> | **python-dotenv** | Reads optional settings from a `.env` file |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/powershell/powershell-original.svg" width="24"> | **PowerShell** and **.bat** | Double-click launcher and certificate picker on Windows |
| 🇧🇷 | **Portal Único Siscomex** | Source of the DU-E and bill of lading (CCT) data |
| <img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/claude/claude-original.svg" width="24"> | **Claude** | Anthropic's AI, used during development |

## Installation (one time only)

Requires Python 3.10+ and Microsoft Edge.

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```

## Usage

1. Close the spreadsheet in Excel.
2. Double-click **`Buscar DU-E.bat`** and pick the spreadsheet.
3. An Edge window opens: log in to the Portal Único with your digital certificate.
4. Wait for it to finish, keeping Edge open. The result is saved to `saida\<spreadsheet>_DUE_<date>.xlsx`.

The spreadsheet must have a column named **Número da Nota Fiscal (Chave de acesso)**.
The key may come with a leading `'` and a trailing `.`, e.g. `'4226...900.`; the script
cleans it up automatically.

You can also run it from the terminal:

```powershell
.venv\Scripts\python buscar_due.py Book1.xlsx
.venv\Scripts\python buscar_due.py Book1.xlsx --limite 5      # test with 5 NF-es
.venv\Scripts\python buscar_due.py Book1.xlsx --so-validar    # only validate the keys
```

## Project structure

```
Automation_Siscomex/
├── Buscar DU-E.bat        # double-click launcher (Windows)
├── buscar_due.py          # entry point
├── requirements.txt
└── siscomex_due/
    ├── cli.py             # command-line arguments and overall flow
    ├── planilha.py        # reads/validates NF-e keys and writes the output Excel
    ├── due.py             # extracts DU-E fields and runs the lookup loop
    ├── navegador.py       # drives Edge (Playwright) and calls the portal's routes
    └── cliente.py         # base client and direct API login (optional mode)
```

## Good to know

- Your certificate and password are **not** stored in the code: login happens in Edge itself.
- Spreadsheets and the `saida\` folder are in `.gitignore` and never reach GitHub.
- The portal has an hourly request limit (error `PUCX-ER1001`). If you hit it, the
  script stops and saves what it has already looked up.

## License

[MIT](LICENSE): you're free to use, copy, modify and distribute it, as long as you keep
the copyright notice.
