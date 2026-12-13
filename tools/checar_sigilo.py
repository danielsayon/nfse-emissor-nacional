#!/usr/bin/env python3
"""Barra a publicação se o repositório contiver dados sigilosos.

Uso:  python tools/checar_sigilo.py            (varre a pasta atual)
      python tools/checar_sigilo.py <pasta>

Procura:
  1. Padrões genéricos: CPF, CNPJ, e-mails, telefones, caminhos de usuário Windows.
  2. Termos da sua lista local `.sigilo-local.txt` (um por linha: nomes, razão social,
     CNPJ, e-mails, nomes de pessoas). Esse arquivo fica só no seu PC (.gitignore).
  3. Arquivos que nunca deveriam estar no repositório (.xlsx, .pdf, .pfx, .log...).

Sai com código 1 se encontrar algo. Não imprime o dado encontrado por completo.
"""
import re
import sys
import unicodedata
from pathlib import Path

PERMITIDOS = {  # valores fictícios usados nos exemplos
    "00.000.000/0000-00", "00000000000000", "000.000.000-00", "00000000000",
    "voce@exemplo.com", "notas@exemplo.com", "cliente@exemplo.com",
}
PADROES = {
    "CNPJ": re.compile(r"\b\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}\b"),
    "CPF": re.compile(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b"),
    "e-mail": re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+"),
    "telefone": re.compile(r"\(?\b\d{2}\)?\s?9\d{4}-?\d{4}\b"),
    "caminho de usuário": re.compile(r"[A-Za-z]:\\Users\\(?!SEU_USUARIO)[^\\\s\"']+", re.I),
}
EXT_PROIBIDAS = {".xlsx", ".xls", ".xlsm", ".csv", ".ods", ".pdf", ".xml",
                 ".pfx", ".p12", ".pem", ".key", ".cer", ".log"}
IGNORAR_DIRS = {".git", "__pycache__", ".venv", "venv", "node_modules"}
IGNORAR_ARQ = {".sigilo-local.txt", "checar_sigilo.py"}


def norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return s.lower()


def mascarar(s: str) -> str:
    return s[:2] + "…" + s[-2:] if len(s) > 5 else "…"


def main() -> int:
    raiz = Path(sys.argv[1] if len(sys.argv) > 1 else ".").resolve()
    lista = raiz / ".sigilo-local.txt"
    termos = []
    if lista.exists():
        termos = [norm(t.strip()) for t in lista.read_text(encoding="utf-8").splitlines()
                  if t.strip() and not t.startswith("#")]
    else:
        print("AVISO: .sigilo-local.txt não encontrado — só os padrões genéricos serão checados.")

    problemas = 0
    for arq in sorted(raiz.rglob("*")):
        if any(p in IGNORAR_DIRS for p in arq.parts) or not arq.is_file():
            continue
        rel = arq.relative_to(raiz)
        if arq.name in IGNORAR_ARQ:
            continue
        if arq.suffix.lower() in EXT_PROIBIDAS:
            print(f"[ARQUIVO PROIBIDO] {rel}")
            problemas += 1
            continue
        try:
            texto = arq.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        texto_n = norm(texto)
        for n, linha in enumerate(texto.splitlines(), 1):
            for nome, rx in PADROES.items():
                for m in rx.finditer(linha):
                    if m.group(0) not in PERMITIDOS:
                        print(f"[{nome}] {rel}:{n}  ({mascarar(m.group(0))})")
                        problemas += 1
        for t in termos:
            if t and t in texto_n:
                print(f"[TERMO DA LISTA LOCAL] {rel}  ({mascarar(t)})")
                problemas += 1

    if problemas:
        print(f"\n✗ {problemas} ocorrência(s). NÃO publique até corrigir.")
        return 1
    print("✓ Nenhum dado sigiloso encontrado.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
