# -*- coding: utf-8 -*-
"""
Emissor local de NFS-e da empresa (Portal Nacional).

- Tudo roda NO SEU COMPUTADOR. A planilha é lida localmente; os dados do cliente
  só são digitados no site https://www.nfse.gov.br (Emissor Nacional).
- Nada é enviado para a Claude/Anthropic nem para outro serviço.
- O programa PREENCHE as telas Pessoas -> Serviço -> Valores e PARA na tela de
  conferência. Só clica em "Emitir" depois do SEU "Sim" na janela local
  "EMITIR A NOTA AGORA?" e se nada ficou pendente.

Uso:
    py nf_emissor.py              -> abre a janela para digitar o nome do cliente
    py nf_emissor.py --diagnostico -> percorre as telas SEM dados de cliente
                                     (tomador "não informado") e salva a estrutura
                                     das telas em ./diagnostico, para ajustes.
"""
import datetime as _dt
import json
import os
import re
import sys
import traceback
import unicodedata

PASTA = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(PASTA, "config.json")
PERFIL_NAVEGADOR = os.path.join(PASTA, "perfil_navegador")
LOG_PATH = os.path.join(PASTA, "erros.log")
PID_PATH = os.path.join(PASTA, "programa.pid")
DIAG_DIR = os.path.join(PASTA, "diagnostico")
PASTA_NOTAS = os.path.join(PASTA, "Notas_Salvas")

# Trava de segurança: nenhum clique automático pode atingir um botão com estes textos.
PROIBIDO_CLICAR = re.compile(r"emitir|transmitir|assinar|confirmar emiss", re.I)


# ----------------------------------------------------------------- utilidades
def norm(s):
    s = "" if s is None else str(s)
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = re.sub(r"[*?:]", "", s)
    return re.sub(r"\s+", " ", s).strip().lower()


def so_digitos(s):
    return re.sub(r"\D", "", "" if s is None else str(s))


def carregar_config():
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


_SEGREDOS = []  # textos do cliente atual, removidos de qualquer log


def log(msg):
    """Grava só informação técnica. Remove nome/CPF/e-mail do cliente e números longos."""
    texto = str(msg)
    for s in _SEGREDOS:
        if s:
            texto = texto.replace(s, "[removido]")
    texto = re.sub(r"\d[\d.\-/]{5,}\d", "[num]", texto)
    texto = re.sub(r"[\w.+-]+@[\w-]+\.[\w.]+", "[email]", texto)
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(f"{_dt.datetime.now():%Y-%m-%d %H:%M:%S}  {texto}\n")


# ----------------------------------------------------------------- planilha
def formatar_data(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (_dt.datetime, _dt.date)):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", s)
    if m:
        a = m.group(3)
        a = "20" + a if len(a) == 2 else a
        return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{a}"
    m = re.match(r"^(\d{1,2})/(\d{4})$", s)  # mm/aaaa -> 1º dia do mês
    if m:
        return f"01/{int(m.group(1)):02d}/{m.group(2)}"
    return s


def formatar_valor(v):
    """Retorna '1234,56' (sem separador de milhar)."""
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        return f"{float(v):.2f}".replace(".", ",")
    s = str(v).replace("R$", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return f"{float(s):.2f}".replace(".", ",")
    except ValueError:
        return str(v)


def formatar_aliquota(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        f = float(v)
        if f < 1:  # célula em formato % (0,0639)
            f *= 100
        return f"{f:.2f}".replace(".", ",")
    return str(v).replace("%", "").strip().replace(".", ",")


def ler_planilha(cfg):
    import openpyxl

    caminho = os.path.join(PASTA, cfg["planilha"])
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    ws = wb[cfg["aba_planilha"]] if cfg.get("aba_planilha") else wb.worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    wb.close()

    # cabeçalho = primeira linha com pelo menos 3 células preenchidas
    idx_cab = next(i for i, r in enumerate(linhas) if sum(1 for c in r if c not in (None, "")) >= 3)
    cab = [norm(c) for c in linhas[idx_cab]]

    mapa = {}
    for campo, apelidos in cfg["colunas"].items():
        aps = [norm(a) for a in apelidos]
        col = next((i for i, h in enumerate(cab) if h in aps), None)
        if col is None:
            col = next((i for i, h in enumerate(cab) for a in aps if h and h.startswith(a)), None)
        if col is not None and col not in mapa.values():
            mapa[campo] = col

    faltando = [c for c in ("nome", "cpf") if c not in mapa]
    if faltando:
        raise ValueError(
            "Não encontrei na planilha as colunas: " + ", ".join(faltando)
            + ".\nCabeçalhos encontrados: " + " | ".join(str(c) for c in linhas[idx_cab] if c)
            + "\nAjuste a seção 'colunas' do config.json."
        )

    registros = []
    for n, r in enumerate(linhas[idx_cab + 1:], start=idx_cab + 2):
        get = lambda k: r[mapa[k]] if k in mapa and mapa[k] < len(r) else None
        nome = get("nome")
        if not nome:
            continue
        registros.append({
            "linha": n,
            "nome": str(nome).strip(),
            "cpf": so_digitos(get("cpf")).zfill(11) if get("cpf") else "",
            "valor": formatar_valor(get("valor")),
            "data": formatar_data(get("data")),
            "descricao": (str(get("descricao")).strip() if get("descricao") else ""),
            "email": (str(get("email")).strip() if get("email") else ""),
            "aliquota": formatar_aliquota(get("aliquota")),
        })
    return registros, mapa


def buscar(registros, termo):
    t = norm(termo)
    partes = t.split()
    return [r for r in registros if all(p in norm(r["nome"]) for p in partes)]


# ----------------------------------------------------------------- janela local
def janela_selecao(cfg, registros):
    """Janela local (tkinter) para digitar o nome e escolher a linha. Retorna o registro ou None."""
    import tkinter as tk
    from tkinter import messagebox

    escolha = {"reg": None}
    root = tk.Tk()
    root.title("NFS-e – Emitir NFS-e (local)")
    root.geometry("760x480")
    root.attributes("-topmost", True)

    if not cfg.get("CODIGOS_CONFIRMADOS"):
        tk.Label(root, text="ATENÇÃO: códigos de serviço do config.json ainda NÃO confirmados com a contador.",
                 fg="white", bg="#b03a2e", font=("Segoe UI", 10, "bold")).pack(fill="x")

    tk.Label(root, text="Nome do cliente:", font=("Segoe UI", 11)).pack(anchor="w", padx=12, pady=(12, 2))
    entrada = tk.Entry(root, font=("Segoe UI", 12))
    entrada.pack(fill="x", padx=12)
    entrada.focus_set()

    lista = tk.Listbox(root, font=("Consolas", 10), height=14)
    lista.pack(fill="both", expand=True, padx=12, pady=8)
    resultados = []

    def atualizar(*_):
        nonlocal resultados
        lista.delete(0, "end")
        termo = entrada.get().strip()
        resultados = buscar(registros, termo) if len(termo) >= 2 else []
        for r in resultados:
            lista.insert("end", f"{r['nome'][:40]:40}  {r['data'] or '':10}  {('R$ ' + r['valor']) if r['valor'] else '':>12}  {r['descricao'][:22]}")
        if len(resultados) == 1:
            lista.selection_set(0)

    def confirmar(*_):
        sel = lista.curselection()
        if not sel:
            messagebox.showwarning("NFS-e", "Selecione uma linha da lista.", parent=root)
            return
        r = dict(resultados[sel[0]])

        # Formulário de conferência: valor, data e descrição podem ser ajustados aqui
        top = tk.Toplevel(root)
        top.title("Conferir dados da nota")
        top.attributes("-topmost", True)
        top.grab_set()
        f = ("Segoe UI", 11)
        info = f"Cliente: {r['nome']}\nCPF: {r['cpf'] or '(vazio)'}\nE-mail: {r['email'] or '-'}"
        tk.Label(top, text=info, font=f, justify="left").grid(row=0, column=0, columnspan=2, sticky="w", padx=12, pady=(12, 8))
        if len(r["cpf"]) != 11:
            tk.Label(top, text="ATENÇÃO: CPF ausente ou inválido na planilha", fg="#b03a2e", font=f).grid(row=1, column=0, columnspan=2, sticky="w", padx=12)
        campos = {}
        hoje = _dt.date.today().strftime("%d/%m/%Y")
        linhas = [("valor", "Valor (R$):", r["valor"]),
                  ("data", "Data de competência (dd/mm/aaaa):", r["data"] or hoje),
                  ("descricao", "Descrição do serviço:", r["descricao"] or cfg["descricao_padrao"])]
        for i, (k, rot, val) in enumerate(linhas, start=2):
            tk.Label(top, text=rot, font=f).grid(row=i, column=0, sticky="w", padx=12, pady=4)
            e = tk.Entry(top, font=f, width=40)
            e.insert(0, val or "")
            e.grid(row=i, column=1, sticky="we", padx=12, pady=4)
            campos[k] = e
        (campos["valor"] if not r["valor"] else campos["data"]).focus_set()

        def ok(*_):
            v = formatar_valor(campos["valor"].get().strip())
            d = formatar_data(campos["data"].get().strip())
            ds = campos["descricao"].get().strip()
            erros = []
            try:
                if float(v.replace(",", ".")) <= 0:
                    erros.append("valor deve ser maior que zero")
            except ValueError:
                erros.append("valor inválido (ex.: 150,00)")
            if not re.match(r"^\d{2}/\d{2}/\d{4}$", d):
                erros.append("data inválida (use dd/mm/aaaa)")
            if not ds:
                erros.append("descrição vazia")
            if erros:
                messagebox.showwarning("NFS-e", "Corrija:\n- " + "\n- ".join(erros), parent=top)
                return
            r.update(valor=v, data=d, descricao=ds)
            escolha["reg"] = r
            root.destroy()

        tk.Button(top, text="Abrir Emissor Nacional e preencher (Emitir fica com você)", font=("Segoe UI", 10, "bold"),
                  command=ok).grid(row=6, column=0, columnspan=2, pady=12)
        top.bind("<Return>", ok)

    entrada.bind("<KeyRelease>", atualizar)
    entrada.bind("<Return>", confirmar)
    lista.bind("<Double-Button-1>", confirmar)
    tk.Button(root, text="Preencher nota no Emissor Nacional", font=("Segoe UI", 11, "bold"),
              command=confirmar).pack(pady=(0, 12))
    root.mainloop()
    return escolha["reg"]


def aviso(titulo, texto):
    try:
        import tkinter as tk
        from tkinter import messagebox
        r = tk.Tk()
        r.withdraw()
        r.attributes("-topmost", True)
        messagebox.showinfo(titulo, texto, parent=r)
        r.destroy()
    except Exception:
        print(f"\n== {titulo} ==\n{texto}\n")


# ----------------------------------------------------------------- automação do formulário
JS_HELPER = r"""
(() => {
  if (window.__nf) return;
  const norm = s => (s||'').normalize('NFD').replace(/[̀-ͯ]/g,'')
                    .replace(/[*?:]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
  const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const txt = e => norm(e.innerText || e.textContent || '');
  function textEls(root, t, extra) {
    const out = [];
    for (const e of root.querySelectorAll('*')) {
      if (['SCRIPT','STYLE','OPTION','SELECT'].includes(e.tagName) || !vis(e)) continue;
      const n = txt(e);
      if (n.startsWith(t) && n.length <= t.length + extra) out.push(e);
    }
    return out.filter(e => !out.some(o => o !== e && e.contains(o)));
  }
  function scope(section, needle) {
    if (!section) return document.body;
    const hs = textEls(document.body, norm(section), 3);
    for (const h of hs) {
      let e = h;
      while (e && !txt(e).includes(norm(needle))) e = e.parentElement;
      if (e) return e;
    }
    return null;
  }
  let seq = 0;
  const tag = e => { const ex = e.getAttribute('data-nfbot'); if (ex) return ex; const id = 'nfb' + Date.now().toString(36) + (++seq); e.setAttribute('data-nfbot', id); return id; };
  const CTRL = 'input:not([type=radio]):not([type=checkbox]):not([type=hidden]):not([type=button]):not([type=submit]),textarea,select,[role=combobox]';

  window.__nf = {
    // Campo de texto/data/select associado a um rótulo
    field(section, label) {
      const root = scope(section, label);
      if (!root) return {erro: 'secao-nao-encontrada'};
      for (const l of textEls(root, norm(label), 25)) {
        let e = l;
        while (e && e !== root.parentElement && !e.querySelector(CTRL)) e = e.parentElement;
        if (!e || !e.querySelector(CTRL)) continue;
        const ctrls = [...e.querySelectorAll(CTRL)];
        const grande = x => vis(x) && x.offsetWidth > 5 && x.offsetHeight > 5
                            && !x.classList.contains('select2-hidden-accessible')
                            && !x.closest('.chosen-drop,.select2-dropdown,.chosen-search,.select2-search');
        const visivel = ctrls.find(grande);
        const sel = ctrls.find(c => c.tagName === 'SELECT');
        const r = {container: tag(e)};
        if (sel) { r.select = tag(sel); r.selectVisivel = grande(sel); }
        if (visivel) r.ctrl = tag(visivel);
        if (sel && !grande(sel)) {
          // Lista "enfeitada": a parte visível costuma ser um div/botão perto do <select> escondido
          const pistas = '.select2-selection,.chosen-single,[role=combobox],[aria-haspopup],.choices,.choices__inner,.select2-selection,.selectize-input,.chosen-single,.dropdown-toggle,button,[tabindex],[class*=select],[class*=Select],[class*=dropdown]';
          const ok = x => grande(x) && !x.contains(l) && !l.contains(x) && !x.closest('label')
                         && !x.closest('.chosen-drop,.select2-dropdown,.dropdown-wrapper')
                         && !['INPUT','TEXTAREA','SELECT','OPTION'].includes(x.tagName);
          let folha = null;
          for (const sel1 of pistas.split(',')) {
            folha = [...e.querySelectorAll(sel1)].find(ok);
            if (folha) break;
          }
          if (folha) r.ctrl = tag(folha);
        }
        return r;
      }
      return {erro: 'campo-nao-encontrado'};
    },
    // Opção de rádio dentro de uma pergunta
    radio(section, question, option) {
      const root = scope(section, question);
      if (!root) return {erro: 'secao-nao-encontrada'};
      for (const q of textEls(root, norm(question), 220)) {
        let e = q;
        while (e && e !== root.parentElement && !e.querySelector('input[type=radio]')) e = e.parentElement;
        if (!e || !e.querySelector('input[type=radio]')) continue;
        const o = norm(option);
        const cands = [...e.querySelectorAll('label,span,div')].filter(x => vis(x) && txt(x) === o);
        const alvo = cands.find(x => x.tagName === 'LABEL') || cands[0];
        if (alvo) {
          let input = alvo.querySelector('input[type=radio]');
          if (!input && alvo.htmlFor) input = document.getElementById(alvo.htmlFor);
          if (!input) { let p = alvo; while (p && p !== e && !p.querySelector('input[type=radio]')) p = p.parentElement;
                        if (p) input = p.querySelector('input[type=radio]'); }
          return {alvo: tag(alvo), input: input ? tag(input) : null};
        }
        return {erro: 'opcao-nao-encontrada'};
      }
      return {erro: 'pergunta-nao-encontrada'};
    },
    // Opções de um <select>
    options(id) {
      const s = document.querySelector(`[data-nfbot="${id}"]`);
      return s ? [...s.options].map(o => ({v: o.value, t: (o.textContent||'').trim()})) : [];
    },
    // Força um valor em <select> escondido (select2/choices etc.)
    forceSelect(id, value) {
      const s = document.querySelector(`[data-nfbot="${id}"]`);
      if (!s) return false;
      s.value = value;
      s.dispatchEvent(new Event('input', {bubbles: true}));
      s.dispatchEvent(new Event('change', {bubbles: true}));
      if (window.jQuery) { try { const $s = window.jQuery(s); $s.val(value); $s.trigger('change');
                                   $s.trigger('chosen:updated'); } catch (e) {} }
      return true;
    },
    selectedText(id) {
      const s = document.querySelector(`[data-nfbot="${id}"]`);
      if (!s) return '';
      if (s.tagName === 'SELECT') { const o = s.options[s.selectedIndex]; return o ? (o.textContent||'').trim() : ''; }
      return (s.innerText || s.value || s.textContent || '').trim();
    },
    // Opção visível de uma lista aberta (select2/choices/listas próprias)
    option(alvoTxt, alvoDig) {
      const sels = '.select2-results__option,.chosen-results li,[role=option],li,.choices__item,.dropdown-item,.ng-option,.item,.option';
      const bate = t => {
        const m = (t||'').match(/^\s*(\d[\d.\-\/]*)/);
        if (alvoDig && m) return m[1].replace(/\D/g,'') === alvoDig;
        const cp = x => norm(x).replace(/[^a-z0-9]/g, '');
        return cp(t).startsWith(cp(alvoTxt));
      };
      const cands = [...document.querySelectorAll(sels)].filter(e => vis(e) && bate(e.innerText || e.textContent));
      const folhas = cands.filter(e => !cands.some(o => o !== e && e.contains(o)));
      return folhas.length ? tag(folhas[0]) : null;
    },
    shown(cid, sid) {
      const q = id => id ? document.querySelector(`[data-nfbot="${id}"]`) : null;
      const c = q(cid), out = [];
      if (c) c.querySelectorAll('.select2-selection__rendered,.chosen-single span,.choices__item--selectable,.selectize-input .item,.box,.hbox')
               .forEach(e => { if (!e.closest('label')) { out.push(e.getAttribute('title') || ''); out.push(e.innerText || e.textContent || ''); } });
      if (out.join('').trim()) return out;
      const s = q(sid);
      if (s && s.tagName === 'SELECT' && s.selectedIndex >= 0) out.push(s.options[s.selectedIndex].text);
      return out;
    },
    containerText(id) {
      const e = document.querySelector(`[data-nfbot="${id}"]`);
      return e ? txt(e) : '';
    },
    // Botão de navegação (ex.: "Avançar")
    button(text) {
      const t = norm(text);
      const bs = [...document.querySelectorAll('button,a,input[type=submit],input[type=button]')]
        .filter(b => vis(b) && (txt(b) === t || norm(b.value) === t || txt(b).startsWith(t)));
      return bs.length ? tag(bs[bs.length - 1]) : null;
    },
    lupaDocumento(section, label) {
      const f = this.field(section, label);
      if (f.erro) return null;
      const c = document.querySelector(`[data-nfbot="${f.container}"]`);
      const b = [...c.querySelectorAll('button,a,span.input-group-addon,span.input-group-text,.btn')].find(vis);
      return b ? tag(b) : null;
    }
  };
})();
"""


class Preenchedor:
    def __init__(self, page):
        self.page = page
        self.pendencias = []

    def _js(self):
        self.page.evaluate(JS_HELPER)

    def loc(self, id_):
        return self.page.locator(f'[data-nfbot="{id_}"]')

    def _clicar(self, loc):
        texto = (loc.inner_text(timeout=2000) if loc.count() else "") or ""
        valor = loc.get_attribute("value") or ""
        if PROIBIDO_CLICAR.search(texto) or PROIBIDO_CLICAR.search(valor):
            raise RuntimeError("TRAVA DE SEGURANÇA: tentativa de clicar em botão de emissão bloqueada.")
        loc.click()

    def _pendente(self, passo, motivo):
        desc = passo.get("campo") or passo.get("pergunta")
        self.pendencias.append(f"[{passo.get('secao', '')}] {desc}")
        log(f"pendente: tela={passo.get('_tela')} secao={passo.get('secao')} campo={desc} motivo={motivo}")

    # -- tipos de passo
    def radio(self, p):
        r = self._achar("radio", [p.get("secao"), p["pergunta"], p["opcao"]], espera=4 if p.get("opcional") else 12)
        if r.get("erro"):
            return None if p.get("opcional") else self._pendente(p, r["erro"])
        if r.get("input") and self.loc(r["input"]).is_checked():
            return
        self._clicar(self.loc(r["alvo"]))
        self.page.wait_for_timeout(400)

    def _digitar(self, loc, texto, conferir_digitos=True):
        loc.click()
        loc.press("Control+A")
        loc.press("Delete")
        loc.press_sequentially(texto, delay=35)
        atual = loc.input_value()
        if conferir_digitos and so_digitos(atual) != so_digitos(texto):
            loc.press("Control+A")
            loc.press("Delete")
            loc.press_sequentially(so_digitos(texto), delay=35)
            atual = loc.input_value()
        loc.press("Tab")
        return so_digitos(atual) == so_digitos(texto) if conferir_digitos else True

    def texto(self, p, valor):
        if not valor:
            return self._pendente(p, "valor-vazio") if not p.get("opcional") else None
        f = self._achar("field", [p.get("secao"), p["campo"]], espera=4 if p.get("opcional") else 12)
        if f.get("erro") or not f.get("ctrl"):
            return None if p.get("opcional") else self._pendente(p, f.get("erro", "sem-controle"))
        loc = self.loc(f["ctrl"])
        if p["tipo"] in ("data", "numero", "documento"):
            if not self._digitar(loc, valor):
                self._pendente(p, "valor-nao-conferiu")
        else:
            loc.fill(valor)
            loc.press("Tab")
        self.page.wait_for_timeout(300)

    def _salvar_estrutura_campo(self, p, f):
        """Salva o HTML do campo de LISTA que falhou (códigos/regime: só dados da empresa, sem cliente).
        Valores digitados e números longos são removidos por garantia."""
        try:
            html = self.page.evaluate("""([id, rotulo]) => {
                const nz = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\\s+/g,' ').trim().toLowerCase();
                let c = id ? document.querySelector(`[data-nfbot="${id}"]`) : null;
                if (!c && rotulo) {
                  const t = nz(rotulo);
                  const els = [...document.querySelectorAll('body *')].filter(e => nz(e.textContent).includes(t));
                  let folha = els.filter(e => !els.some(o => o !== e && e.contains(o)))[0];
                  for (let i = 0; folha && i < 4 && folha.parentElement; i++) folha = folha.parentElement;
                  c = (folha && !['BODY','HTML','FORM','MAIN'].includes(folha.tagName)
                       && folha.querySelectorAll('*').length < 400) ? folha : null;
                }
                const abertos = [...document.querySelectorAll('[role=listbox],ul,.dropdown-menu,.choices__list--dropdown,.select2-dropdown')]
                    .filter(e => e.offsetWidth || e.offsetHeight).slice(0, 3);
                const limpa = el => { const k = el.cloneNode(true);
                    k.querySelectorAll('input,textarea').forEach(i => { i.removeAttribute('value'); i.value=''; });
                    return k.outerHTML; };
                return (c ? limpa(c) : '(sem container)') + '\\n\\n<!-- listas abertas -->\\n' + abertos.map(limpa).join('\\n');
            }""", [f.get("container"), f.get("rotulo")])
            html = re.sub(r"\d{3}\.?\d{3}\.?\d{3}-?\d{2}(?!\d)", "[cpf]", html)
            for segredo in _SEGREDOS:
                if segredo:
                    html = re.sub(re.escape(segredo), "[removido]", html, flags=re.I)
            html = re.sub(r"[\w.+-]+@[\w-]+\.[\w.]+", "[email]", html)
            os.makedirs(DIAG_DIR, exist_ok=True)
            nome = re.sub(r"[^a-z0-9]+", "_", norm(p.get("campo", "campo")))[:50]
            with open(os.path.join(DIAG_DIR, f"falha_{nome}.html"), "w", encoding="utf-8") as fh:
                fh.write(html[:200000])
            log(f"estrutura do campo salva: falha_{nome}.html")
        except Exception as e:
            log(f"nao salvou estrutura: {type(e).__name__}")

    def _mostra_algo(self, f):
        """True se a caixa visível deixou de mostrar 'Selecione...'."""
        k = f.get("ctrl") or f.get("select")
        if not k:
            return False
        try:
            t = norm(self.page.evaluate("id => window.__nf.selectedText(id)", k))
        except Exception:
            return False
        return bool(t) and not t.startswith("selecione")

    def _achar(self, metodo, args, espera=12):
        """Chama window.__nf.<metodo>(...) repetindo por até `espera` s enquanto o campo não aparece."""
        import time
        fim = time.time() + espera
        while True:
            self._js()
            r = self.page.evaluate(f"(a) => window.__nf.{metodo}(...a)", args)
            if not (isinstance(r, dict) and r.get("erro")) or time.time() > fim:
                return r
            self.page.wait_for_timeout(700)

    def _fechar_listas(self):
        try:
            self.page.keyboard.press("Escape")
            self.page.wait_for_timeout(200)
        except Exception:
            pass

    def select(self, p, valor):
        f = self._achar("field", [p.get("secao"), p["campo"]], espera=4 if p.get("opcional") else 12)
        if f.get("erro"):
            self._salvar_estrutura_campo(p, {"rotulo": p["campo"]})
            return None if p.get("opcional") else self._pendente(p, f["erro"])
        alvo_dig = so_digitos(valor)
        alvo_txt = norm(valor)

        def cp(x):
            return re.sub(r"[^a-z0-9]", "", norm(x))

        def bate(texto):
            m = re.match(r"^\s*([\d][\d.\-/]*)", texto or "")
            if alvo_dig and m:
                return so_digitos(m.group(1)) == alvo_dig
            return bool(cp(texto)) and cp(texto).startswith(cp(valor))

        def atual():
            textos = []
            for k in ("select", "ctrl"):
                if f.get(k):
                    try:
                        textos.append(self.page.evaluate("id => window.__nf.selectedText(id)", f[k]))
                    except Exception:
                        pass
            return textos

        def ok():
            # Vale o que está VISÍVEL no campo (Select2/Chosen/etc.); o <select> escondido só conta se não houver caixa.
            try:
                textos = self.page.evaluate("([c,s]) => window.__nf.shown(c,s)", [f.get("container"), f.get("select")])
            except Exception:
                return False
            for t in textos:
                for linha in (t or "").splitlines():
                    linha = linha.strip().lstrip("×").strip()
                    if linha and bate(linha):
                        return True
            return False

        # 1) Já está com o valor certo? Não mexe.
        if ok():
            return

        # 2) <select> nativo (visível ou escondido). Listas em cascata podem demorar a carregar.
        if f.get("select"):
            op = None
            for _ in range(14 if not p.get("opcional") else 4):
                opcoes = self.page.evaluate("id => window.__nf.options(id)", f["select"])
                op = next((o for o in opcoes if bate(o["t"])), None)
                if op or len(opcoes) > 3 or p.get("busca"):
                    break
                self.page.wait_for_timeout(700)
            if op:
                try:
                    if f.get("selectVisivel"):
                        self.loc(f["select"]).select_option(value=op["v"])
                    else:
                        self.page.evaluate("([id,v]) => window.__nf.forceSelect(id,v)", [f["select"], op["v"]])
                except Exception as e:
                    log(f"select nativo falhou: {type(e).__name__}")
                self.page.wait_for_timeout(1500)
                self._fechar_listas()
                if ok():
                    return

        # 3) Lista própria: abre, (digita na busca se houver), clica na opção, fecha.
        if f.get("ctrl"):
            try:
                self._clicar(self.loc(f["ctrl"]))
                self.page.wait_for_timeout(500)
                foco = self.page.evaluate("() => { const a = document.activeElement; return a && ['INPUT','TEXTAREA'].includes(a.tagName) && !a.readOnly; }")
                if foco:
                    self.page.keyboard.type(p.get("busca") or (valor if not alvo_dig else valor.split()[0]), delay=40)
                    self.page.wait_for_timeout(1500)
                self._js()
                opc = self.page.evaluate("([t,d]) => window.__nf.option(t,d)", [alvo_txt, alvo_dig])
                if opc:
                    self.loc(opc).click()
                elif foco:
                    self.page.keyboard.press("Enter")
                self.page.wait_for_timeout(1500)
            except Exception as e:  # noqa
                log(f"select-lista falhou: {type(e).__name__}")
            finally:
                if not ok():
                    self._fechar_listas()
            if ok():
                return

        # 4) Clique pelo texto visível da opção (independe do tipo de lista)
        if f.get("ctrl") and not alvo_dig:
            try:
                self._fechar_listas()
                self._clicar(self.loc(f["ctrl"]))
                self.page.wait_for_timeout(500)
                padrao = re.compile(r"^\s*" + re.escape(valor.strip()) + r"\s*$", re.I)
                cands = self.page.get_by_text(padrao)
                for i in range(cands.count() - 1, -1, -1):
                    c = cands.nth(i)
                    if c.is_visible():
                        c.click()
                        self.page.wait_for_timeout(1000)
                        if ok():
                            return
                        break
            except Exception as e:
                log(f"select-texto falhou: {type(e).__name__}")
            self._fechar_listas()

        # 5) Teclado: foca o campo e desce com as setas até achar a opção
        if f.get("ctrl"):
            try:
                self._fechar_listas()
                self.loc(f["ctrl"]).focus()
                for _ in range(40):
                    self.page.keyboard.press("ArrowDown")
                    self.page.wait_for_timeout(120)
                    if ok():
                        break
                self.page.keyboard.press("Enter")
                self.page.wait_for_timeout(800)
                if ok():
                    self._fechar_listas()
                    return
            except Exception as e:
                log(f"select-teclado falhou: {type(e).__name__}")

        # 6) Último recurso (campos marcados): primeira opção depois de "Selecione..."
        if p.get("primeira_opcao"):
            try:
                self._fechar_listas()
                if f.get("select"):
                    ops = self.page.evaluate("id => window.__nf.options(id)", f["select"])
                    reais = [o for o in ops if o["v"] and not norm(o["t"]).startswith("selecione")]
                    if reais and f.get("selectVisivel"):
                        self.loc(f["select"]).select_option(value=reais[0]["v"])
                        self.page.wait_for_timeout(800)
                if not ok() and f.get("ctrl"):
                    self._clicar(self.loc(f["ctrl"]))
                    self.page.wait_for_timeout(600)
                    primeira = self.page.evaluate("""() => {
                        const vis = e => !!(e.offsetWidth || e.offsetHeight);
                        const sel = '[role=option],li,.choices__item--selectable,.select2-results__option,.dropdown-item,.option,div';
                        const nz = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().toLowerCase();
                        const c = [...document.querySelectorAll(sel)].filter(e => vis(e) && e.children.length === 0
                                    && e.tagName !== 'LABEL' && !e.closest('label')
                                    && nz(e.textContent).startsWith('regime de apuracao dos tributos')
                                    && !nz(e.textContent).startsWith('regime de apuracao dos tributos no simples')
                                    && !nz(e.textContent).startsWith('selecione'));
                        if (!c.length) return null;
                        const id = 'nfp' + Date.now(); c[0].setAttribute('data-nfbot', id); return id;
                    }""") if "regime" in norm(p["campo"]) else None
                    if primeira:
                        self.loc(primeira).click()
                    else:
                        self.page.keyboard.press("ArrowDown")
                        self.page.keyboard.press("Enter")
                    self.page.wait_for_timeout(1000)
                if ok() or self._mostra_algo(f):
                    self._fechar_listas()
                    return
            except Exception as e:
                log(f"primeira-opcao falhou: {type(e).__name__}")

        self._fechar_listas()
        self._salvar_estrutura_campo(p, f)
        if not p.get("opcional"):
            self._pendente(p, "opcao-nao-selecionada")
        else:
            self.pendencias.append(f"Confira o campo '{p['campo']}'")

    def documento_com_lupa(self, p, valor):
        self.texto(p, valor)
        self._js()
        b = self.page.evaluate("([s,l]) => window.__nf.lupaDocumento(s,l)", [p.get("secao"), p["campo"]])
        if b:
            try:
                self._clicar(self.loc(b))
                self.page.wait_for_timeout(2500)
            except Exception as e:  # noqa
                log(f"lupa falhou: {type(e).__name__}")
        # Confere se o portal achou o CPF (Nome/Razão Social é preenchido automaticamente)
        self._js()
        n = self.page.evaluate("([s,l]) => window.__nf.field(s,l)", [p.get("secao"), "Nome/Razão Social"])
        if n.get("ctrl"):
            try:
                if not self.loc(n["ctrl"]).input_value().strip():
                    self.pendencias.append("Nome/Razão Social do tomador ficou vazio: confira o CPF do cliente e clique na lupa")
                    log("nome do tomador vazio apos lupa")
            except Exception:
                pass

    def avancar(self, texto="Avançar"):
        self._js()
        b = self.page.evaluate("t => window.__nf.button(t)", texto)
        if not b:
            raise RuntimeError(f"Botão '{texto}' não encontrado.")
        url_antes = self.page.url
        self._fechar_listas()
        self._clicar(self.loc(b))
        try:
            self.page.wait_for_url(lambda u: u != url_antes, timeout=15000)
        except Exception:
            raise RuntimeError("nao-avancou")
        try:
            self.page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        self.page.wait_for_timeout(1200)


def bate_container(pre, f, alvo_dig, alvo_txt):
    t = pre.page.evaluate("id => window.__nf.containerText(id)", f["container"])
    if alvo_dig:
        return alvo_dig in so_digitos(t)
    return alvo_txt in t


def montar_telas(cfg, d, diagnostico=False):
    """Passo a passo do PDF do seu contador. d = dados do cliente (ou fictícios no diagnóstico)."""
    tomador = (
        [{"tipo": "radio", "secao": "Tomador/Adquirente do Serviço",
          "pergunta": "Onde está localizado o estabelecimento/domicílio", "opcao": "Tomador/Adquirente não informado"}]
        if diagnostico else
        [{"tipo": "radio", "secao": "Tomador/Adquirente do Serviço",
          "pergunta": "Onde está localizado o estabelecimento/domicílio", "opcao": "Brasil"},
         {"tipo": "documento", "secao": "Tomador/Adquirente do Serviço", "campo": "CPF/CNPJ", "valor": d["cpf"]},
         {"tipo": "texto", "secao": "Tomador/Adquirente do Serviço", "campo": "E-mail", "valor": d["email"], "opcional": True}]
    )
    return [
        ("Pessoas", [
            # O portal mostra a pergunta do IBS/CBS só DEPOIS da data (mudou em dez/2026): data primeiro.
            {"tipo": "data", "secao": "Informações Gerais", "campo": "Data de Competência", "valor": d["data"]},
            {"tipo": "radio", "secao": "Informações Gerais", "pergunta": "Preencher as informações IBS/CBS", "opcao": "Sim"},
            {"tipo": "radio", "secao": "Emitente da NFS-e", "pergunta": "Você irá emitir esta NFS-e como", "opcao": "Prestador/Fornecedor"},
            {"tipo": "select", "secao": None, "campo": "Regime de Apuração dos Tributos no Simples Nacional",
             "valor": cfg.get("regime_apuracao", "Regime de apuração dos tributos federais e municipal pelo Simples Nacional"), "primeira_opcao": True},
            {"tipo": "radio", "secao": "Compras Governamentais", "pergunta": "A operação se trata de uma compra governamental", "opcao": "Não"},
            *tomador,
            {"tipo": "radio", "secao": "Destinatário do Serviço",
             "pergunta": "Para fins de apuração do IBS/CBS, o destinatário é o próprio adquirente", "opcao": "Sim", "opcional": True},
            {"tipo": "radio", "secao": "Intermediário do Serviço",
             "pergunta": "Onde está localizado o estabelecimento/domicílio", "opcao": "Intermediário não informado"},
        ]),
        ("Serviço", [
            {"tipo": "select", "secao": "Local do Fornecimento/Prestação do Serviço", "campo": "País",
             "valor": "Brasil", "opcional": True},
            {"tipo": "select", "secao": "Local do Fornecimento/Prestação do Serviço", "campo": "Município",
             "valor": cfg["municipio_prestacao"], "busca": cfg["municipio_prestacao"].split("/")[0].strip()},
            {"tipo": "select", "secao": None, "campo": "Código de Tributação Nacional", "valor": cfg["codigo_tributacao_nacional"]},
            {"tipo": "select", "secao": None, "campo": "Código Complementar Municipal", "valor": cfg["codigo_complementar_municipal"], "opcional": True},
            {"tipo": "radio", "secao": None, "pergunta": "O serviço/fornecimento prestado é um caso de", "opcao": "Não"},
            {"tipo": "select", "secao": None, "campo": "Item da NBS correspondente ao serviço/fornecimento prestado", "valor": cfg["item_nbs"]},
            # IBS/CBS passou para a tela Serviço (dez/2026). CST primeiro: a lista de classificação depende dele.
            {"tipo": "select", "secao": None, "campo": "Código de Situação Tributária", "valor": cfg["ibs_cbs_cst"]},
            {"tipo": "select", "secao": None, "campo": "Código de Classificação Tributária", "valor": cfg["ibs_cbs_classificacao"]},
            {"tipo": "select", "secao": None, "campo": "Código indicador da operação", "valor": cfg["codigo_indicador_operacao"]},
            {"tipo": "texto", "secao": None, "campo": "Descrição do Serviço/Fornecimento", "valor": d["descricao"]},
        ]),
        ("Valores", [
            {"tipo": "numero", "secao": "Valores do Fornecimento/Serviço Prestado", "campo": "Valor da operação/serviço prestado", "valor": d["valor"]},
            # Busca pela própria pergunta (o título da seção mudou no portal em dez/2026).
            {"tipo": "radio", "secao": None,
             "pergunta": "A exigibilidade do recolhimento do ISSQN devido nesta operação está suspensa", "opcao": "Não", "opcional": True},
            {"tipo": "radio", "secao": None,
             "pergunta": "Há retenção do ISSQN pelo Tomador ou pelo Intermediário", "opcao": "Não"},
            {"tipo": "radio", "secao": None,
             "pergunta": "Este serviço prestado está amparado por algum benefício municipal", "opcao": "Não", "opcional": True},
            # Seção nova (dez/2026) "Ajuste da base de cálculo do ISSQN e/ou IBS/CBS": Não (sem dedução/redução).
            {"tipo": "radio", "secao": None,
             "pergunta": "Será aplicado algum tipo de ajuste à base de cálculo do ISSQN e/ou IBS/CBS", "opcao": "Não", "opcional": True},
            # "Outros Tributos" (PIS/COFINS, retenções, IRRF...): ficam em branco.
            # IBS/CBS ficava aqui antes; hoje está na tela Serviço. Opcionais: se ainda aparecerem, preenche.
            {"tipo": "select", "secao": "IBS/CBS", "campo": "Código de Situação Tributária", "valor": cfg["ibs_cbs_cst"], "opcional": True},
            {"tipo": "select", "secao": "IBS/CBS", "campo": "Código de Classificação Tributária", "valor": cfg["ibs_cbs_classificacao"], "opcional": True},
            # Valor Aproximado dos Tributos: o portal preenche sozinho (percentuais Federal/Estadual/Municipal). Não mexer.
        ]),
    ]


def executar_passo(pre, p):
    t = p["tipo"]
    if t == "radio":
        return pre.radio(p)
    if t in ("texto", "data", "numero"):
        return pre.texto(p, p["valor"])
    if t == "documento":
        return pre.documento_com_lupa(p, p["valor"])
    if t == "select":
        return pre.select(p, p["valor"])
    raise ValueError(t)


def salvar_diagnostico(page, nome_tela):
    """Salva estrutura da tela SEM valores digitados (só rótulos, campos e opções)."""
    os.makedirs(DIAG_DIR, exist_ok=True)
    estrutura = page.evaluate(r"""
    () => {
      const vis = e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
      const out = [];
      for (const e of document.querySelectorAll('h1,h2,h3,h4,h5,legend,label,input,select,textarea,button,a.btn,[role=combobox]')) {
        if (!vis(e) && !(e.tagName==='INPUT' && e.type==='radio') && e.tagName!=='SELECT') continue;
        const o = {tag: e.tagName.toLowerCase(), type: e.type||'', id: e.id||'', name: e.name||'',
                   cls: (e.className && e.className.baseVal===undefined ? e.className : '').toString().slice(0,80),
                   visivel: vis(e)};
        if (['LABEL','H1','H2','H3','H4','H5','LEGEND','BUTTON','A'].includes(e.tagName))
          o.texto = (e.innerText||'').trim().replace(/\s+/g,' ').slice(0,160);
        if (e.tagName==='SELECT') o.opcoes = [...e.options].slice(0,8).map(x=>x.textContent.trim().slice(0,90));
        if (e.type==='radio' || e.type==='checkbox') o.marcado = e.checked;
        out.push(o);
      }
      return {url: location.pathname, itens: out};
    }""")
    texto = json.dumps(estrutura, ensure_ascii=False, indent=1)
    texto = re.sub(r"\d{3}\.?\d{3}\.?\d{3}-?\d{2}(?!\d)", "[cpf]", texto)  # nunca deveria existir; garantia extra
    with open(os.path.join(DIAG_DIR, f"tela_{nome_tela}.json"), "w", encoding="utf-8") as f:
        f.write(texto)


PORTA_DEPURACAO = 9333


def achar_navegador(cfg):
    pf = [os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
          os.environ.get("ProgramFiles", r"C:\Program Files"),
          os.environ.get("LOCALAPPDATA", "")]
    rel = {"msedge": r"Microsoft\Edge\Application\msedge.exe",
           "chrome": r"Google\Chrome\Application\chrome.exe"}
    ordem = [cfg.get("navegador", "msedge")] + [n for n in rel if n != cfg.get("navegador", "msedge")]
    for nome in ordem:
        for base in pf:
            caminho = os.path.join(base, rel.get(nome, ""))
            if base and os.path.isfile(caminho):
                return caminho
    raise RuntimeError("Não encontrei o Microsoft Edge nem o Google Chrome instalados.")


def fechar_edge_antigo_cdp(pw):
    """Migração: fecha um Edge antigo do programa que tenha ficado aberto com a porta 9333,
    para liberar o perfil. Só envia o comando de fechar; nenhum dado é enviado."""
    import time
    try:
        b = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{PORTA_DEPURACAO}", timeout=3000)
    except Exception:
        return False
    try:
        b.new_browser_cdp_session().send("Browser.close")
        log("navegador: Edge antigo (porta 9333) fechado")
    except Exception as e:
        log(f"navegador: nao fechou Edge antigo: {type(e).__name__}")
    time.sleep(2)
    return True


def abrir_navegador_pipe(pw, cfg):
    """Abre o Edge pelo canal interno do Playwright (sem porta de rede)."""
    import time
    fechar_edge_antigo_cdp(pw)
    opcoes = dict(
        channel=cfg.get("navegador", "msedge") or None, headless=False, no_viewport=True,
        accept_downloads=True,
        args=["--start-maximized"],
    )
    ultimo = None
    for tentativa in range(2):
        try:
            ctx = pw.chromium.launch_persistent_context(PERFIL_NAVEGADOR, **opcoes)
            break
        except Exception as e:
            ultimo = e
            log(f"navegador: falha ao abrir (tentativa {tentativa + 1}): {type(e).__name__}")
            time.sleep(3)
    else:
        raise RuntimeError("Não consegui abrir o Edge do programa. Feche todas as janelas do Edge abertas "
                           f"pelo programa e tente de novo. ({type(ultimo).__name__})")
    pg = ctx.pages[0] if ctx.pages else ctx.new_page()
    try:
        pg.goto(cfg["url_emissao"], timeout=30000)
    except Exception as e:
        log(f"navegador: abertura inicial falhou: {type(e).__name__}")
    log("navegador: modo pipe (sem porta de rede)")
    return ctx


def abrir_navegador_normal(pw, cfg):
    import subprocess
    import time
    endereco = f"http://127.0.0.1:{PORTA_DEPURACAO}"
    try:  # já aberto por uma execução anterior?
        return pw.chromium.connect_over_cdp(endereco).contexts[0]
    except Exception:
        pass
    subprocess.Popen([achar_navegador(cfg), f"--remote-debugging-port={PORTA_DEPURACAO}",
                      "--remote-debugging-address=127.0.0.1",
                      f"--user-data-dir={PERFIL_NAVEGADOR}", "--no-first-run",
                      "--no-default-browser-check", "--start-maximized", cfg["url_emissao"]])
    ultimo = None
    for _ in range(60):
        time.sleep(0.5)
        try:
            return pw.chromium.connect_over_cdp(endereco).contexts[0]
        except Exception as e:
            ultimo = e
    raise RuntimeError(f"Não consegui me conectar ao navegador ({type(ultimo).__name__}). "
                       "Feche todas as janelas abertas pelo programa e tente de novo.")


def _url(pg):
    try:
        return pg.url or ""
    except Exception:
        return ""


JS_BOTAO_CERTIFICADO = r"""
() => {
  const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const nz = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
  const cands = [...document.querySelectorAll('a,button,input[type=submit],input[type=button],[role=button]')]
    .filter(b => vis(b) && /certificado/.test(nz(b.innerText || b.value || b.title || b.getAttribute('aria-label'))));
  if (!cands.length) return null;
  const b = cands[0]; const id = 'nfcert' + Date.now(); b.setAttribute('data-nfbot', id); return id;
}
"""


def _pausa(ctx, ms):
    """Espera SEM travar a comunicação com o navegador (time.sleep congelaria o endereço das páginas)."""
    import time
    try:
        abertas = [pg for pg in ctx.pages if not pg.is_closed()]
        if abertas:
            abertas[0].wait_for_timeout(ms)
            return
    except Exception:
        pass
    time.sleep(ms / 1000)


def esperar_login(ctx, cfg):
    """Espera o login manual (gov.br ou certificado) sem janelas bloqueantes e sem quebrar com
    quedas de conexão. Retorna a aba do Emissor Nacional já logada, na tela de emissão."""
    import time
    from urllib.parse import urlparse
    host_alvo = urlparse(cfg["url_emissao"]).netloc.lower().replace("www.", "")
    vistos = set()

    def logada(u):
        pu = urlparse(u)
        caminho = pu.path.lower()
        return (pu.netloc.lower().replace("www.", "") == host_alvo
                and caminho.startswith("/emissornacional")
                and "login" not in caminho and "certificado" not in caminho)

    ultimo_clique_cert = 0.0
    limite = time.time() + 20 * 60
    while time.time() < limite:
        try:
            abas = [pg for pg in ctx.pages if not pg.is_closed()]
        except Exception:
            abas = []
        if not abas:
            try:
                ctx.new_page().goto(cfg["url_emissao"], timeout=30000)
            except Exception:
                pass
            _pausa(ctx, 1500)
            continue
        for pg in abas:  # registra só o caminho (sem parâmetros) para diagnóstico
            pu = urlparse(_url(pg))
            chave = f"{pu.netloc}{pu.path}"
            if chave not in vistos:
                vistos.add(chave)
                log(f"login: pagina {chave}")
        # Tela de login: clica sozinho em "entrar com certificado" (a escolha do certificado é do Windows/Edge)
        if cfg.get("login_automatico_certificado", True) and time.time() - ultimo_clique_cert > 45:
            for pg in abas:
                if "/emissornacional/login" in _url(pg).lower():
                    try:
                        bid = pg.evaluate(JS_BOTAO_CERTIFICADO)
                        if bid:
                            # Clique "solto": não espera a página carregar, porque o carregamento
                            # fica parado até o certificado ser escolhido na janela do Windows/Edge.
                            pg.evaluate("id => setTimeout(() => { const b = document.querySelector(`[data-nfbot=\"${id}\"]`); if (b) b.click(); }, 50)", bid)
                            ultimo_clique_cert = time.time()
                            log("login: clique em entrar com certificado")
                    except Exception as e:
                        log(f"login: clique no certificado falhou: {type(e).__name__}")
                    break
        alvo = next((pg for pg in abas if logada(_url(pg))), None)
        if alvo:
            try:
                alvo.bring_to_front()
            except Exception:
                pass
            # Precisa estar na tela de emissão (/DPS/Pessoas). Outras páginas com /DPS/
            # (ex.: "NFS-e emitidas" = /DPS/NFSe/Index) não servem: abre a emissão de novo.
            if "/dps/pessoas" not in _url(alvo).lower():
                for _ in range(3):
                    try:
                        alvo.goto(cfg["url_emissao"], timeout=30000)
                        break
                    except Exception as e:
                        log(f"goto DPS falhou: {type(e).__name__}")
                        _pausa(ctx, 2000)
            if logada(_url(alvo)) and "/dps/pessoas" in _url(alvo).lower():
                log("login: ok, tela de emissao aberta")
                return alvo
        _pausa(ctx, 1500)
    raise RuntimeError("O login não foi concluído em 20 minutos.")


def rodar_navegador(cfg, d, diagnostico=False):
    from playwright.sync_api import sync_playwright

    with sync_playwright() as pw:
        teste = bool(os.environ.get("NF_TESTE"))
        if teste:
            ctx = pw.chromium.launch_persistent_context(PERFIL_NAVEGADOR, headless=True)
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.goto(cfg["url_emissao"])
        elif cfg.get("modo_navegador", "pipe") == "cdp":
            # MODO RESERVA: Edge normal com porta de depuração 9333 (menos seguro).
            ctx = abrir_navegador_normal(pw, cfg)
            page = esperar_login(ctx, cfg)
        else:
            # PADRÃO: Edge aberto pelo Playwright via canal interno (pipe), SEM porta de rede,
            # e sem a marca "controlado por automação".
            ctx = abrir_navegador_pipe(pw, cfg)
            page = esperar_login(ctx, cfg)
        try:
            page.wait_for_load_state("networkidle", timeout=20000)
        except Exception:
            pass

        pre = Preenchedor(page)
        telas = montar_telas(cfg, d, diagnostico)
        for i, (nome_tela, passos) in enumerate(telas):
            if diagnostico:
                salvar_diagnostico(page, f"{i + 1}_{nome_tela}_antes")
            for p in passos:
                p["_tela"] = nome_tela
                try:
                    executar_passo(pre, p)
                except Exception as e:
                    if "TRAVA DE SEGURANÇA" in str(e):
                        raise
                    pre._pendente(p, f"excecao {type(e).__name__}")
            if diagnostico:
                salvar_diagnostico(page, f"{i + 1}_{nome_tela}_depois")
            try:
                pre.avancar("Avançar")
            except Exception as e:
                log(f"nao avancou da tela {nome_tela}: {type(e).__name__}")
                pre.pendencias.append(f"Não consegui avançar da tela '{nome_tela}' (verifique campos em vermelho)")
                break
        if diagnostico:
            salvar_diagnostico(page, "4_Conferencia")

        msg = ("Formulário preenchido. Você está na tela de CONFERÊNCIA.\n\n"
               "1) Confira todos os dados no navegador.\n"
               "2) Se estiver tudo certo, clique você mesmo em 'Emitir NFS-e'.\n"
               "3) Feche o navegador quando terminar.")
        if pre.pendencias:
            msg = ("Preenchi o que consegui, mas estes itens precisam de você:\n- "
                   + "\n- ".join(pre.pendencias) + "\n\n" + msg)
        if diagnostico:
            msg = ("DIAGNÓSTICO concluído (sem dados de cliente). NÃO emita esta nota.\n"
                   "Arquivos salvos na pasta 'diagnostico'.\n\n"
                   + ("Itens não encontrados:\n- " + "\n- ".join(pre.pendencias) if pre.pendencias else "Todos os itens encontrados."))
        emitido = None
        if not diagnostico and not pre.pendencias and "/dps/" in page.url.lower():
            if confirmar_emissao(d):
                try:
                    caminho, resumo = emitir_e_baixar(page, ctx, d)
                except Exception as e:
                    log(f"emissao/pdf: excecao {type(e).__name__}")
                    caminho, resumo = None, ("Ocorreu um erro depois de clicar em Emitir. Confira no navegador "
                                             "se a nota foi emitida ANTES de tentar de novo.")
                emitido = caminho
                msg = resumo + (f"\n\nPDF salvo em:\n{caminho}" if caminho else "") + \
                    "\n\nVocê pode fechar o navegador quando quiser."
            else:
                msg = ("Emissão cancelada por você. Nada foi emitido.\n\n"
                       "Se quiser, confira e clique em 'Emitir NFS-e' manualmente no navegador.")
        aviso("NFS-e – NFS-e", msg)
        if emitido and not teste:
            chamar_envio(cfg)  # envio por e-mail ao cliente (o envio por e-mail pede confirmação na janela dela)
        if teste:
            globals()["_PDF_TESTE"] = emitido
            globals()["_RESULTADO_TESTE"] = {"url": page.url, "pendencias": list(pre.pendencias),
                                             "tela": page.inner_text("body"),
                                             "emitiu": page.evaluate("sessionStorage.EMITIU || 'nao'")}
            ctx.close()
            return
        if cfg.get("modo_navegador", "pipe") != "cdp":
            # No modo pipe o Edge é "filho" do programa: o programa espera você fechar o navegador.
            while True:
                try:
                    abertas = [pg for pg in ctx.pages if not pg.is_closed()]
                    if not abertas:
                        break
                    abertas[0].wait_for_timeout(1000)
                except Exception:
                    break
            try:
                ctx.close()
            except Exception:
                pass
        # (modo cdp: o Edge continua aberto como processo próprio; o programa só se desconecta)


# ----------------------------------------------------------------- emissão + PDF
def nome_arquivo_base(nome):
    """'João da Silva' -> 'Joao_Silva' (primeiro e último nome, sem acentos nem caracteres especiais)."""
    s = unicodedata.normalize("NFKD", str(nome or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = re.sub(r"[^A-Za-z0-9 ]+", " ", s)
    partes = [x for x in s.split() if x]
    if not partes:
        return "Cliente"
    cap = lambda x: x[:1].upper() + x[1:].lower()
    escolhidas = [partes[0]] + ([partes[-1]] if len(partes) > 1 else [])
    return "_".join(cap(x) for x in escolhidas)


def caminho_pdf(nome, numero):
    """Nunca sobrescreve: se já existir, acrescenta _2, _3..."""
    os.makedirs(PASTA_NOTAS, exist_ok=True)
    base = nome_arquivo_base(nome)
    numero = re.sub(r"\D", "", str(numero or ""))
    raiz = f"{base}_{numero}" if numero else f"{base}_SEM_NUMERO_{_dt.datetime.now():%Y%m%d_%H%M%S}"
    caminho = os.path.join(PASTA_NOTAS, raiz + ".pdf")
    i = 2
    while os.path.exists(caminho):
        caminho = os.path.join(PASTA_NOTAS, f"{raiz}_{i}.pdf")
        i += 1
    return caminho


RE_NUMERO_NFSE = [
    r"n[uú]mero\s+da\s+nfs-?e\s*[:\-–]?\s*(\d{1,15})",
    r"nfs-?e\s*(?:n[º°o.]+|n[uú]mero)\s*[:\-–]?\s*(\d{1,15})",
    r"nfs-?e\s+(\d{1,15})\s+(?:emitida|gerada)",
]


def achar_numero(texto):
    for rx in RE_NUMERO_NFSE:
        m = re.search(rx, texto or "", re.I)
        if m:
            return m.group(1).lstrip("0") or "0"
    return ""


def numero_no_pdf(caminho):
    """Lê o número da NFS-e de dentro do PDF (DANFSe). Usa pypdf; instala sozinho se faltar."""
    try:
        import pypdf  # noqa
    except ImportError:
        try:
            import subprocess
            subprocess.run([sys.executable.replace("pythonw", "python"), "-m", "pip", "install", "-q", "pypdf"],
                           capture_output=True, timeout=180, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            import pypdf  # noqa
        except Exception as e:
            log(f"pypdf indisponivel: {type(e).__name__}")
            return ""
    try:
        leitor = pypdf.PdfReader(caminho)
        texto = " ".join((pg.extract_text() or "") for pg in leitor.pages[:2])
        return achar_numero(texto)
    except Exception as e:
        log(f"leitura do pdf falhou: {type(e).__name__}")
        return ""


def confirmar_emissao(d):
    """Janela local: resumo + 'Emitir agora?'. Nada sai do computador."""
    texto = (f"Cliente: {d.get('nome','')}\nCPF: {d.get('cpf','')}\nValor: R$ {d.get('valor','')}\n"
             f"Competência: {d.get('data','')}\nDescrição: {d.get('descricao','')}\n\n"
             "Confira também a tela de conferência no navegador.\n\n"
             "EMITIR A NOTA AGORA?\n(Sim = o programa clica em Emitir e salva o PDF)")
    try:
        import tkinter as tk
        from tkinter import messagebox
        r = tk.Tk(); r.withdraw(); r.attributes("-topmost", True)
        sim = messagebox.askyesno("NFS-e – Emitir NFS-e", texto, icon="warning", default="no", parent=r)
        r.destroy()
        return bool(sim)
    except Exception:
        return False


JS_BOTAO_EMITIR = r"""
() => {
  const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const nz = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
  const bs = [...document.querySelectorAll('button,input[type=submit],input[type=button],a.btn,a[role=button]')]
    .filter(b => vis(b) && !b.disabled && /^emitir/.test(nz(b.innerText || b.value)));
  if (!bs.length) return null;
  const b = bs[bs.length - 1];
  const id = 'nfemitir' + Date.now(); b.setAttribute('data-nfbot', id); return id;
}
"""

JS_BOTOES_RESULTADO = r"""
() => {
  const vis = e => !!(e && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const nz = s => (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
  const out = [];
  for (const b of document.querySelectorAll('button,a,input[type=button],input[type=submit]')) {
    if (!vis(b)) continue;
    const t = (b.innerText || b.value || b.getAttribute('title') || b.getAttribute('aria-label') || '').trim().replace(/\s+/g,' ');
    if (!t || t.length > 40) continue;
    const id = 'nfres' + out.length + '_' + Date.now(); b.setAttribute('data-nfbot', id);
    out.push({id, t, n: nz(t), href: b.getAttribute('href') || ''});
  }
  return out;
}
"""


def _texto_pagina(page):
    try:
        return page.inner_text("body", timeout=5000)
    except Exception:
        return ""


def emitir_e_baixar(page, ctx, d):
    """Clica em Emitir (já confirmado pelo usuário) e salva o PDF. Retorna (caminho_pdf|None, mensagem)."""
    import time
    if "/dps/" not in page.url.lower():
        return None, "Não estou na tela de conferência do Emissor Nacional; não emiti."
    bid = page.evaluate(JS_BOTAO_EMITIR)
    if not bid:
        return None, "Não encontrei o botão 'Emitir NFS-e'. Emita manualmente."
    texto_antes = _texto_pagina(page)
    url_antes = page.url
    # ÚNICO clique permitido em botão de emissão (fora da trava PROIBIDO_CLICAR), após o Sim do usuário.
    page.locator(f'[data-nfbot="{bid}"]').click()
    log("emissao: clique em Emitir realizado")

    # Espera o resultado: mudança de página/texto de sucesso, ou mensagem de erro.
    antes_n = norm(texto_antes)
    novo = lambda rx, t: len(re.findall(rx, t)) > len(re.findall(rx, antes_n))
    fim = time.time() + 90
    resultado = ""
    while time.time() < fim:
        page.wait_for_timeout(1000)
        t = norm(_texto_pagina(page))
        if novo(r"sucesso", t) or novo(r"\bdanfs|download|baixar", t) or page.url != url_antes:
            resultado = "ok"
            break
        if novo(r"\b(erro|rejeitad|nao foi possivel|falha|invalid)", t):
            resultado = "erro"
            break
    page.wait_for_timeout(1500)
    if resultado == "erro":
        log("emissao: portal mostrou mensagem de erro")
        return None, "O portal mostrou uma mensagem de erro após clicar em Emitir. Veja o navegador."
    if not resultado:
        log("emissao: sem confirmacao em 90s")

    botoes = page.evaluate(JS_BOTOES_RESULTADO) or []
    log("emissao: botoes na tela de resultado: " + " | ".join(b["t"] for b in botoes)[:600])
    numero = achar_numero(_texto_pagina(page))

    # Botão/link do PDF: prefere 'pdf'/'danfse', evita 'xml'
    def pontos(b):
        n = b["n"] + " " + b["href"].lower()
        if "xml" in n:
            return -1
        return (3 if "pdf" in n else 0) + (3 if "danfs" in n else 0) + (1 if ("download" in n or "baixar" in n) else 0) \
            + (1 if "visualizar" in n or "imprimir" in n else 0)
    candidatos = sorted([b for b in botoes if pontos(b) > 0], key=pontos, reverse=True)
    if not candidatos:
        return None, ("Nota emitida" + (f" (nº {numero})" if numero else "") +
                      ", mas não achei o botão do PDF. Baixe pelo navegador.")

    destino_tmp = os.path.join(PASTA_NOTAS, f"_baixando_{os.getpid()}.pdf")
    os.makedirs(PASTA_NOTAS, exist_ok=True)
    salvo = _baixar_pdf(page, ctx, candidatos[0]["id"], destino_tmp)
    if not salvo:
        return None, ("Nota emitida" + (f" (nº {numero})" if numero else "") +
                      ", mas o PDF não foi baixado em 5 minutos. Baixe pelo navegador (Baixar DANFSe).")
    if not numero:
        numero = numero_no_pdf(destino_tmp)
    final = caminho_pdf(d.get("nome"), numero)
    os.replace(destino_tmp, final)
    log("emissao: pdf salvo" + (" com numero" if numero else " SEM numero"))
    return final, ("NFS-e emitida" + (f" – nº {numero}" if numero else " (não achei o número; arquivo marcado SEM_NUMERO)"))


def _e_pdf(caminho):
    try:
        with open(caminho, "rb") as fh:
            return fh.read(5) == b"%PDF-"
    except Exception:
        return False


JS_FAIXA = r"""
(msg) => {
  let f = document.getElementById('nf-emissor-faixa');
  if (!msg) { if (f) f.remove(); return; }
  if (!f) {
    f = document.createElement('div'); f.id = 'nf-emissor-faixa';
    f.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483647;background:#ffd54f;color:#000;' +
      'font:bold 16px Segoe UI,Arial;padding:10px 16px;text-align:center;pointer-events:none;box-shadow:0 2px 6px #0004';
    document.documentElement.appendChild(f);
  }
  f.textContent = msg;
}
"""

MSG_CAPTCHA = ("Emissor local: resolva o captcha e clique para baixar o DANFSe (PDF). "
               "O programa salva o PDF sozinho na pasta Notas_Salvas.")


def _faixa(ctx, msg):
    for pg in list(ctx.pages):
        try:
            if not pg.is_closed():
                pg.evaluate(JS_FAIXA, msg)
        except Exception:
            pass


def _baixar_pdf(page, ctx, bid, destino, espera_total=300):
    """Clica em 'Baixar DANFSe' e captura o PDF. Se o portal pedir captcha, mostra uma faixa no
    navegador e espera (até 5 min) o usuário resolver e baixar; o captcha é SEMPRE resolvido por ele."""
    import time
    import glob
    import shutil
    capturados = []

    def ao_baixar(dl):
        capturados.append(dl)

    def ouvir(pg):
        try:
            pg.on("download", ao_baixar)
        except Exception:
            pass

    for pg in list(ctx.pages):
        ouvir(pg)
    try:
        ctx.on("page", ouvir)
    except Exception:
        pass

    downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    antes = set(glob.glob(os.path.join(downloads, "*.pdf")))
    urls_vistas = set()
    inicio = time.time()
    try:
        page.locator(f'[data-nfbot="{bid}"]').click()
    except Exception as e:
        log(f"pdf: clique no botao falhou: {type(e).__name__}")
    log("pdf: clique em baixar realizado")

    avisou = False
    while time.time() - inicio < espera_total:
        try:
            page.wait_for_timeout(1000)
        except Exception:
            time.sleep(1)

        # 1) download capturado (feito pelo programa ou por o usuário depois do captcha)
        while capturados:
            dl = capturados.pop(0)
            try:
                dl.save_as(destino)
                try:
                    dl.delete()  # apaga a cópia provisória (nome-código, sem extensão) do navegador
                except Exception:
                    pass
                if _e_pdf(destino):
                    log("pdf: via download" + (" apos captcha" if avisou else ""))
                    _faixa(ctx, "")
                    return True
            except Exception as e:
                log(f"pdf: salvar download falhou: {type(e).__name__}")

        # 2) PDF aberto numa aba: baixa a URL com a sessão do navegador
        for pg in list(ctx.pages):
            try:
                u = pg.url
            except Exception:
                continue
            if u in urls_vistas or not u.startswith("http") or ("nfse.gov.br" not in u and "localhost" not in u):
                continue
            urls_vistas.add(u)
            if not re.search(r"pdf|danfs|download", u, re.I):
                continue
            try:
                corpo = ctx.request.get(u, timeout=30000).body()
                if corpo[:5] == b"%PDF-":
                    with open(destino, "wb") as fh:
                        fh.write(corpo)
                    log("pdf: via url")
                    _faixa(ctx, "")
                    return True
            except Exception as e:
                log(f"pdf: url falhou: {type(e).__name__}")

        # 3) o navegador salvou direto em Downloads
        try:
            novos = [f for f in set(glob.glob(os.path.join(downloads, "*.pdf"))) - antes
                     if os.path.getmtime(f) >= inicio - 2]
        except Exception:
            novos = []
        if novos:
            novo = max(novos, key=os.path.getmtime)
            time.sleep(1.5)
            try:
                shutil.move(novo, destino)
                if _e_pdf(destino):
                    log("pdf: via pasta downloads")
                    _faixa(ctx, "")
                    return True
            except Exception as e:
                log(f"pdf: mover de downloads falhou: {type(e).__name__}")

        # sem PDF em alguns segundos: provavelmente captcha -> avisa no navegador (não bloqueia)
        if time.time() - inicio > 6:
            if not avisou:
                avisou = True
                log("pdf: aguardando o usuário resolver o captcha e baixar")
            _faixa(ctx, MSG_CAPTCHA)  # reaplica (a página pode ter mudado)

    _faixa(ctx, "")
    log("pdf: tempo esgotado aguardando download")
    return False


def chamar_envio(cfg):
    """Depois do PDF salvo, entrega para a o envio por e-mail (enviar_nf.py) enviar ao cliente por e-mail.
    A o envio por e-mail mostra a própria janela 'ENVIAR AGORA?'. Retorna só o código de status (sem dados de cliente)."""
    import subprocess
    sc = cfg.get("email", {}) or {}
    if not sc.get("enviar_apos_emitir", True):
        return None
    script = os.path.join(PASTA, "enviar_nf.py")
    if not os.path.isfile(script):
        log("envio: enviar_nf.py nao encontrado")
        return None
    exe = sys.executable
    if exe.lower().endswith("pythonw.exe"):
        exe = exe[:-len("pythonw.exe")] + "python.exe"   # precisa de saída de texto para ler o status
    try:
        r = subprocess.run([exe, script], cwd=PASTA, capture_output=True, text=True, timeout=900,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        linhas = [x.strip() for x in (r.stdout or "").splitlines() if x.strip().startswith("ENVIO_")]
        status = linhas[-1] if linhas else f"ENVIO_ERRO: sem resposta (codigo {r.returncode})"
    except Exception as e:
        status = f"ENVIO_ERRO: {type(e).__name__}"
    log(f"emissao: envio -> {status}")
    return status


_TRAVA = None


def uma_copia_so():
    """Impede duas cópias do programa mexendo no mesmo navegador."""
    import socket
    global _TRAVA
    _TRAVA = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        _TRAVA.bind(("127.0.0.1", 47391))
        with open(PID_PATH, "w") as fh:
            fh.write(str(os.getpid()))
        return True
    except OSError:
        return False


def fechar_copia_anterior():
    """Pergunta e encerra a cópia anterior do programa (pelo número salvo em programa.pid)."""
    import subprocess
    import time
    try:
        import tkinter as tk
        from tkinter import messagebox
        r = tk.Tk(); r.withdraw(); r.attributes("-topmost", True)
        sim = messagebox.askyesno("NFS-e", "O programa já está aberto (talvez escondido, esperando login).\n\n"
                                            "Fechar a cópia anterior e continuar?", parent=r)
        r.destroy()
    except Exception:
        sim = False
    if not sim:
        return False
    try:
        pid = int(open(PID_PATH).read().strip())
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)], capture_output=True)
    except Exception as e:
        log(f"nao fechou copia anterior: {type(e).__name__}")
    for _ in range(20):
        time.sleep(0.5)
        if uma_copia_so():
            return True
    return False


def main():
    if not os.environ.get("NF_TESTE") and not uma_copia_so():
        if not fechar_copia_anterior():
            aviso("NFS-e", "Não consegui fechar a cópia anterior.\n\nAbra o Gerenciador de Tarefas > Detalhes, "
                            "finalize pythonw.exe e python.exe e tente de novo.")
            return
    cfg = carregar_config()
    diagnostico = "--diagnostico" in sys.argv
    if diagnostico:
        hoje = _dt.date.today().strftime("%d/%m/%Y")
        d = {"cpf": "", "email": "", "data": hoje, "valor": "1,00",
             "descricao": "TESTE DIAGNOSTICO - NAO EMITIR"}
        rodar_navegador(cfg, d, diagnostico=True)
        return

    registros, _ = ler_planilha(cfg)
    if not registros:
        aviso("NFS-e", "A planilha não tem linhas com nome de cliente.")
        return
    r = janela_selecao(cfg, registros)
    if not r:
        return
    _SEGREDOS.extend([r["nome"], r["cpf"], r["email"]])
    d = dict(r)
    d["data"] = d["data"] or _dt.date.today().strftime("%d/%m/%Y")
    d["descricao"] = d["descricao"] or cfg["descricao_padrao"]
    rodar_navegador(cfg, d)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        log("ERRO: " + "".join(traceback.format_exception_only(type(e), e)).strip())
        log("".join(traceback.format_tb(e.__traceback__))[-1500:])
        aviso("NFS-e – erro", f"{type(e).__name__}: {e}\n\nDetalhes técnicos (sem dados de cliente) em erros.log")
