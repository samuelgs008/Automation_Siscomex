"""Ponto de entrada: python buscar_due.py [planilha.xlsx] [--limite N] [--so-validar]

O código fica no pacote siscomex_due/ (veja siscomex_due/cli.py).
"""

import sys

from siscomex_due.cli import main

if __name__ == "__main__":
    sys.exit(main())
