# -*- coding: utf-8 -*-
"""
o envio por e-mail - envio local da última NFS-e da empresa para o cliente.

- Tudo roda NO SEU COMPUTADOR. A planilha e o PDF são lidos localmente; o único
  destino é o servidor SMTP do config.json (padrão: smtp.gmail.com), saindo do
  remetente configurado em "email".
- Nada é enviado para a Claude/Anthropic. A saída do programa (o que aparece no
  terminal) não tem nome, CPF nem e-mail de cliente: só um código de status.
- A senha de app do Gmail fica no Gerenciador de Credenciais do Windows,
  digitada numa janela local. Ela nunca aparece no chat, em arquivo ou em log.

Uso:
    py enviar_nf.py               -> envia a nota mais recente de Notas_Salvas
    py enviar_nf.py --configurar  -> grava/troca a senha de app do Gmail (janela local)
    py enviar_nf.py --verificar   -> só confere a última nota (nome, sobrenome, CPF no PDF), sem enviar
    py enviar_nf.py --testar      -> testa o login no Gmail sem enviar nada
    py enviar_nf.py --remover-senha -> apaga a senha do Gerenciador de Credenciais

Conferência anti-troca (qualquer dúvida = não envia):
    1. nome + sobrenome do arquivo = primeiro + último nome da planilha;
    2. o CPF desse cliente na planilha aparece DENTRO do PDF (separa homônimos);
    3. todas as palavras do nome completo da planilha aparecem no PDF;
    4. se houver outro cliente com nome igual ou parecido, a janela avisa e a
       confirmação passa a ser obrigatória.

Saída (uma linha): ENVIO_OK | ENVIO_VERIFICADO | ENVIO_CANCELADO | ENVIO_ERRO: <motivo sem dados de cliente>
"""
import datetime as _dt
import glob
import hashlib
import json
import os
import re
import smtplib
import ssl
import sys
from email.message import EmailMessage

from nf_emissor import (PASTA, PASTA_NOTAS, _SEGREDOS, aviso, carregar_config, ler_planilha,
                       log, nome_arquivo_base, norm)

EMAIL_CFG = (carregar_config().get("email") or {})
REMETENTE = EMAIL_CFG.get("remetente", "")
REMETENTE_NOME = EMAIL_CFG.get("remetente_nome", "")
ASSUNTO = EMAIL_CFG.get("assunto", "Nota fiscal de serviço")
FRASES_FIXAS = EMAIL_CFG.get("frases_fixas", "Este é um envio automático, por favor não responda.")
ASSINATURA = EMAIL_CFG.get("assinatura", "Atenciosamente,")
SMTP_HOST = EMAIL_CFG.get("smtp_host", "smtp.gmail.com")
SMTP_PORTA = int(EMAIL_CFG.get("smtp_porta", 465))
CRED_ALVO = "NFSe_Emissor_Email:" + REMETENTE
ENVIADOS_PATH = os.path.join(PASTA, "enviados.json")  # só hashes dos PDFs + data, sem nomes
RE_EMAIL = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")


class Erro(Exception):
    """Erro com mensagem já sem dados de cliente (pode ir para o terminal e o log)."""


# ----------------------------------------------------------------- Gerenciador de Credenciais
def _cred_api():
    import ctypes
    from ctypes import wintypes

    class CREDENTIAL(ctypes.Structure):
        _fields_ = [
            ("Flags", wintypes.DWORD), ("Type", wintypes.DWORD),
            ("TargetName", wintypes.LPWSTR), ("Comment", wintypes.LPWSTR),
            ("LastWritten", wintypes.FILETIME), ("CredentialBlobSize", wintypes.DWORD),
            ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)), ("Persist", wintypes.DWORD),
            ("AttributeCount", wintypes.DWORD), ("Attributes", ctypes.c_void_p),
            ("TargetAlias", wintypes.LPWSTR), ("UserName", wintypes.LPWSTR),
        ]

    adv = ctypes.WinDLL("advapi32", use_last_error=True)
    adv.CredReadW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                              ctypes.POINTER(ctypes.POINTER(CREDENTIAL))]
    adv.CredWriteW.argtypes = [ctypes.POINTER(CREDENTIAL), wintypes.DWORD]
    adv.CredDeleteW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD]
    adv.CredFree.argtypes = [ctypes.c_void_p]
    return ctypes, CREDENTIAL, adv


def senha_gravar(senha):
    ctypes, CREDENTIAL, adv = _cred_api()
    dados = senha.encode("utf-8")
    buf = (ctypes.c_ubyte * len(dados)).from_buffer_copy(dados)
    c = CREDENTIAL()
    c.Type = 1                      # CRED_TYPE_GENERIC
    c.Persist = 2                   # CRED_PERSIST_LOCAL_MACHINE (só este usuário do Windows)
    c.TargetName = CRED_ALVO
    c.UserName = REMETENTE
    c.CredentialBlobSize = len(dados)
    c.CredentialBlob = ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))
    if not adv.CredWriteW(ctypes.byref(c), 0):
        raise Erro(f"não consegui gravar a senha no Gerenciador de Credenciais (código {ctypes.get_last_error()})")


def senha_ler():
    ctypes, CREDENTIAL, adv = _cred_api()
    p = ctypes.POINTER(CREDENTIAL)()
    if not adv.CredReadW(CRED_ALVO, 1, 0, ctypes.byref(p)):
        return None
    try:
        return ctypes.string_at(p.contents.CredentialBlob, p.contents.CredentialBlobSize).decode("utf-8")
    finally:
        adv.CredFree(p)


def senha_remover():
    ctypes, _, adv = _cred_api()
    return bool(adv.CredDeleteW(CRED_ALVO, 1, 0))


# ----------------------------------------------------------------- janelas locais
def _tk():
    import tkinter as tk
    r = tk.Tk()
    r.withdraw()
    r.attributes("-topmost", True)
    return r


def perguntar_senha():
    from tkinter import simpledialog
    r = _tk()
    s = simpledialog.askstring(
        "Envio – senha de app do Gmail",
        f"Cole a SENHA DE APP de {REMETENTE}\n(16 letras geradas em myaccount.google.com/apppasswords).\n\n"
        "Ela fica só no Gerenciador de Credenciais deste Windows.",
        show="*", parent=r)
    r.destroy()
    return re.sub(r"\s+", "", s or "")


def confirmar(titulo, texto):
    from tkinter import messagebox
    r = _tk()
    ok = messagebox.askyesno(titulo, texto, default=messagebox.NO, parent=r)
    r.destroy()
    return ok


# ----------------------------------------------------------------- nota + cliente
def ultima_nota():
    pdfs = [p for p in glob.glob(os.path.join(PASTA_NOTAS, "*.pdf")) if os.path.isfile(p)]
    if not pdfs:
        raise Erro("nenhum PDF em Notas_Salvas")
    caminho = max(pdfs, key=os.path.getmtime)
    with open(caminho, "rb") as f:
        dados = f.read()
    if not dados.startswith(b"%PDF-"):
        raise Erro("o arquivo mais recente não é um PDF válido")
    return caminho, dados


def chave_do_arquivo(caminho):
    """'Joao_Silva_321.pdf' / 'Joao Silva_321_2.pdf' / 'Joao_Silva_SEM_NUMERO_20261126_101500.pdf' -> 'joao silva'."""
    base = os.path.splitext(os.path.basename(caminho))[0]
    base = re.sub(r"_SEM_NUMERO_\d{8}_\d{6}.*$", "", base, flags=re.I)
    base = re.sub(r"(_\d+)+$", "", base)
    return norm(nome_arquivo_base(base.replace("_", " ")).replace("_", " "))


RE_CPF = re.compile(r"(?<!\d)(\d{3})\s?\.?\s?(\d{3})\s?\.?\s?(\d{3})\s?-?\s?(\d{2})(?!\d)")
PALAVRAS_LIGACAO = {"da", "de", "do", "das", "dos", "e"}


def texto_do_pdf(caminho):
    """Texto da DANFSe, lido localmente com pypdf (o mesmo que o nf_emissor.py usa)."""
    try:
        import pypdf
    except ImportError:
        raise Erro("falta o pacote pypdf para conferir o PDF (rode Instalar.bat)")
    try:
        leitor = pypdf.PdfReader(caminho)
        return " ".join((pg.extract_text() or "") for pg in leitor.pages[:3])
    except Exception as e:
        raise Erro(f"não consegui ler o texto do PDF ({type(e).__name__}); nada foi enviado")


def palavras(nome):
    return [p for p in norm(nome).replace("_", " ").split() if p not in PALAVRAS_LIGACAO]


def nome_parecido(a, b):
    """Mesmo nome+sobrenome, ou nome completo muito parecido (ex.: Souza x Sousa, Ana Paula x Ana Paulo)."""
    import difflib
    pa, pb = palavras(a), palavras(b)
    if not pa or not pb:
        return False
    if (pa[0], pa[-1]) == (pb[0], pb[-1]):
        return True
    return difflib.SequenceMatcher(None, " ".join(pa), " ".join(pb)).ratio() >= 0.85


def mascarar_cpf(cpf):
    return f"***.{cpf[3:6]}.{cpf[6:9]}-**" if len(cpf) == 11 else "***"


def conferir_paciente(cfg, caminho):
    """Acha o cliente da nota com 3 conferências; qualquer dúvida = não envia.

    1. Nome + sobrenome do arquivo batem com o primeiro + último nome da planilha.
    2. O CPF desse cliente (da planilha) aparece DENTRO do PDF da nota (tomador).
       É o que separa homônimos e nomes parecidos.
    3. Todas as palavras do nome completo da planilha aparecem no texto do PDF.
    """
    registros, mapa = ler_planilha(cfg)
    if "email" not in mapa:
        raise Erro("a planilha não tem coluna de e-mail (veja 'colunas' > 'email' no config.json)")
    for r in registros:
        _SEGREDOS.extend([r["nome"], r["email"], r["cpf"]])

    chave = chave_do_arquivo(caminho)
    candidatos = [r for r in registros if norm(nome_arquivo_base(r["nome"]).replace("_", " ")) == chave]
    if not candidatos:
        raise Erro("nenhum cliente da planilha tem o mesmo nome e sobrenome do PDF; nada foi enviado")

    texto = texto_do_pdf(caminho)
    texto_norm = " " + re.sub(r"[^a-z0-9]+", " ", norm(texto)) + " "
    cpfs_pdf = {"".join(m.groups()) for m in RE_CPF.finditer(texto)}
    if not texto.strip() or not cpfs_pdf:
        raise Erro("não achei CPF no texto do PDF para conferir o cliente; nada foi enviado")

    confirmados = [r for r in candidatos if r["cpf"] and r["cpf"] in cpfs_pdf]
    if not confirmados:
        raise Erro(f"{len(candidatos)} cliente(s) da planilha têm esse nome e sobrenome, mas nenhum CPF "
                   "deles aparece no PDF; nada foi enviado")
    if len({r["cpf"] for r in confirmados}) > 1:
        raise Erro("mais de um CPF da planilha aparece no PDF; nada foi enviado")
    pac = confirmados[0]

    faltam = [p for p in palavras(pac["nome"]) if f" {p} " not in texto_norm]
    if faltam:
        raise Erro(f"o CPF confere, mas {len(faltam)} palavra(s) do nome completo da planilha não aparecem "
                   "no PDF; confira o nome na planilha; nada foi enviado")

    emails = {r["email"].strip().lower() for r in confirmados if r["email"].strip()}
    if not emails:
        raise Erro("o cliente da planilha está sem e-mail")
    if len(emails) > 1:
        raise Erro("o mesmo CPF aparece na planilha com e-mails diferentes; nada foi enviado")
    email = emails.pop()
    if not RE_EMAIL.match(email):
        raise Erro("o e-mail do cliente na planilha parece inválido")

    parecidos = [r for r in registros if r["cpf"] != pac["cpf"] and nome_parecido(r["nome"], pac["nome"])]
    return pac, email, parecidos, texto


def numero_do_arquivo(caminho):
    """'Joao_Silva_321.pdf' / 'Joao_Silva_321_2.pdf' -> '321'; SEM_NUMERO -> ''."""
    base = os.path.splitext(os.path.basename(caminho))[0]
    if re.search(r"_SEM_NUMERO_", base, re.I):
        return ""
    m = re.match(r"^.*?_(\d+)(?:_\d+)?$", base)
    return (m.group(1).lstrip("0") or "0") if m else ""


def conferir_numero(caminho, texto):
    """O número da NFS-e do nome do arquivo tem que ser o mesmo de dentro do PDF (evita trocar notas).
    Devolve o número conferido, ou '' se não der para conferir (aí o número fica fora do e-mail)."""
    from nf_emissor import achar_numero
    n_arq, n_pdf = numero_do_arquivo(caminho), achar_numero(texto)
    if n_arq and n_pdf and n_arq != n_pdf:
        raise Erro("o número da NFS-e no nome do arquivo é diferente do número dentro do PDF; nada foi enviado")
    return n_arq if (n_arq and n_pdf) else ""


def primeiro_nome(nome):
    """'MARIA JOSÉ da Silva' -> 'Maria' (mantém acentos; 'ANA-CLARA' -> 'Ana-Clara')."""
    p = (str(nome).split() or [""])[0]
    return "-".join(x[:1].upper() + x[1:].lower() for x in p.split("-"))


def montar_corpo(nome, numero, data):
    nota = f"a sua nota fiscal de serviço (NFS-e nº {numero}), emitida em {data}" if numero \
        else f"a sua nota fiscal de serviço, emitida em {data}"
    return f"Olá, {primeiro_nome(nome)},\n\nSegue em anexo {nota}.\n\n{FRASES_FIXAS}\n\n{ASSINATURA}\n"


# ----------------------------------------------------------------- registro de envios (sem dados de cliente)
def enviados_ler():
    try:
        with open(ENVIADOS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {}


def enviados_marcar(hash_pdf):
    d = enviados_ler()
    d.setdefault(hash_pdf, []).append(f"{_dt.datetime.now():%Y-%m-%d %H:%M:%S}")
    with open(ENVIADOS_PATH, "w", encoding="utf-8") as f:
        json.dump(d, f, indent=1)


# ----------------------------------------------------------------- Gmail
def smtp_login(senha):
    s = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORTA, context=ssl.create_default_context(), timeout=30)
    try:
        s.login(REMETENTE, senha)
    except smtplib.SMTPAuthenticationError:
        s.close()
        raise Erro("o Gmail recusou a senha de app (rode Configurar_Email.bat de novo)")
    return s


def senha_ou_erro():
    senha = senha_ler()
    if not senha:
        raise Erro("senha do Gmail não configurada (rode Configurar_Email.bat)")
    return senha


def montar_mensagem(destino, caminho, dados, corpo):
    from email.utils import formataddr, formatdate, make_msgid
    msg = EmailMessage()
    msg["From"] = formataddr((REMETENTE_NOME, REMETENTE))
    msg["To"] = destino
    msg["Subject"] = ASSUNTO
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=(REMETENTE.split("@")[-1] or None))
    msg.set_content(corpo)
    msg.add_attachment(dados, maintype="application", subtype="pdf",
                       filename=os.path.basename(caminho))
    return msg


def enviar(destino, caminho, dados, corpo):
    msg = montar_mensagem(destino, caminho, dados, corpo)
    s = smtp_login(senha_ou_erro())
    try:
        s.send_message(msg)
    finally:
        s.quit()


# ----------------------------------------------------------------- comandos
def cmd_configurar():
    senha = perguntar_senha()
    if not senha:
        return "ENVIO_CANCELADO"
    smtp_login(senha).quit()          # só grava se o Gmail aceitar
    senha_gravar(senha)
    aviso("Envio de NFS-e", "Senha de app conferida no Gmail e guardada no Gerenciador de Credenciais do Windows.")
    return "ENVIO_OK"


def cmd_testar():
    smtp_login(senha_ou_erro()).quit()
    return "ENVIO_OK"


def cmd_enviar(verificar_so=False):
    cfg = carregar_config()
    caminho, dados = ultima_nota()
    hash_pdf = hashlib.sha256(dados).hexdigest()
    pac, email, parecidos, texto = conferir_paciente(cfg, caminho)
    numero = conferir_numero(caminho, texto)
    data = f"{_dt.datetime.fromtimestamp(os.path.getmtime(caminho)):%d/%m/%Y}"
    corpo = montar_corpo(pac["nome"], numero, data)
    if verificar_so:   # sem dados de cliente na saída
        return ("ENVIO_VERIFICADO (nome, sobrenome e CPF conferem; número da nota "
                + ("confere" if numero else "não conferido, fica fora do e-mail") + ")"
                + (f" (atenção: {len(parecidos)} nome(s) parecido(s) na planilha)" if parecidos else ""))
    arquivo = os.path.basename(caminho)
    resumo = (f"Nota: {arquivo}\nPaciente: {pac['nome']}\nCPF: {mascarar_cpf(pac['cpf'])} (confere com o PDF)\n"
              f"Nº da NFS-e: " + (f"{numero} (confere com o PDF)" if numero else "não conferido (fica fora do e-mail)")
              + f"\n\nPara: {email}\nDe: {REMETENTE_NOME} <{REMETENTE}>\nAssunto: {ASSUNTO}\n"
              + "─" * 40 + f"\n{corpo}" + "─" * 40)
    if parecidos:
        resumo += ("\n\n⚠ ATENÇÃO: há outro(s) cliente(s) com nome igual ou parecido na planilha:\n"
                   + "\n".join(f"  • {r['nome']} – CPF {mascarar_cpf(r['cpf'])}" for r in parecidos[:5])
                   + "\nO CPF do PDF confere com o cliente acima. Confira antes de enviar.")

    ja = enviados_ler().get(hash_pdf)
    if ja and not confirmar("Envio – nota já enviada",
                            f"Esta nota já foi enviada em {ja[-1]}.\n\n{resumo}\n\nEnviar DE NOVO?"):
        return "ENVIO_CANCELADO"
    # a confirmação local é SEMPRE obrigatória: é a última trava contra enviar a nota à pessoa errada
    if not ja and not confirmar(
            "Envio – enviar nota fiscal?", f"{resumo}\n\nENVIAR AGORA?"):
        return "ENVIO_CANCELADO"

    enviar(email, caminho, dados, corpo)
    enviados_marcar(hash_pdf)
    log("envio: nota enviada por e-mail")
    aviso("Envio de NFS-e", f"Nota {arquivo} enviada para {email}.")
    return "ENVIO_OK"


def main():
    args = sys.argv[1:]
    if "--configurar" in args:
        return cmd_configurar()
    if "--testar" in args:
        return cmd_testar()
    if "--verificar" in args:
        global aviso
        aviso = lambda t, x: None   # modo silencioso: sem janelas, só a linha de status
        return cmd_enviar(verificar_so=True)
    if "--remover-senha" in args:
        return "ENVIO_OK" if senha_remover() else "ENVIO_ERRO: não havia senha gravada"
    return cmd_enviar()


if __name__ == "__main__":
    try:
        status = main()
    except Erro as e:
        log(f"envio: {e}")
        aviso("Envio – nada foi enviado", str(e))
        status = f"ENVIO_ERRO: {e}"
    except Exception as e:
        log(f"envio: erro inesperado {type(e).__name__}")
        aviso("Envio – nada foi enviado", f"Erro inesperado ({type(e).__name__}). Detalhes técnicos em erros.log")
        status = f"ENVIO_ERRO: erro inesperado {type(e).__name__}"
    print(status)
    sys.exit(0 if status == "ENVIO_OK" or status.startswith("ENVIO_VERIFICADO")
             else (2 if status == "ENVIO_CANCELADO" else 1))
