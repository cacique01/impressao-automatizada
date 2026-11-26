#!/usr/bin/env python3
"""
Robô de Renomeação Offline  (DaviTech TI)
-----------------------------------------
1. Escolha a pasta com os documentos (ex.: 87 arquivos)
2. Clique em "Ler documentos": o robô procura o NOME DA PESSOA dentro de cada arquivo
   (ao lado de rótulos como "Nome:", "Funcionário:", "Paciente:", "Aluno:" ...)
3. Confira a tabela. Clique num item para ver o PDF ao lado (o nome fica destacado).
   Duplo clique numa linha = corrigir o nome na mão.
4. "Renomear todos (OK)" ou "Renomear selecionados". Tudo fica gravado num log e
   o botão "Desfazer última renomeação" volta os nomes antigos.

Funciona offline.
 - Ler PDF:  pip install pymupdf      (aba "Bibliotecas" instala sozinho)
 - Também lê .docx, .odt, .txt e .rtf sem nenhuma biblioteca extra.
 - PDF escaneado (imagem): só funciona se o Tesseract OCR estiver instalado no PC.
"""

import base64
import importlib.metadata
import importlib.util
import json
import os
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
import unicodedata
import zipfile
from tkinter import filedialog, messagebox, simpledialog, ttk
from xml.etree import ElementTree

try:
    import pymupdf as fitz  # PyMuPDF (nome atual do módulo)
except ImportError:
    try:
        import fitz  # nome antigo
    except ImportError:
        fitz = None

IS_WINDOWS = sys.platform.startswith("win")
FROZEN = getattr(sys, "frozen", False)  # True quando está rodando como .exe
BASE_DIR = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
NOWIN = subprocess.CREATE_NO_WINDOW if IS_WINDOWS else 0

# Se foi aberto com python.exe (que mostra o terminal), reabre sozinho sem terminal.
if IS_WINDOWS and os.path.basename(sys.executable).lower() == "python.exe" and "--sem-terminal" not in sys.argv:
    _pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if os.path.exists(_pyw):
        subprocess.Popen([_pyw, os.path.abspath(__file__), "--sem-terminal"], creationflags=NOWIN)
        sys.exit(0)

APP_NOME = "Robô de Renomeação Offline"
APP_VERSAO = "1.0"
DEV_NOME = "DaviTech TI"
ASSINATURA = f"Desenvolvido por {DEV_NOME}  ·  v{APP_VERSAO}  ·  © 2026"
LOG_NOME = "robo_renomear_log.json"

CASOS = [
    "Nome Próprio (João da Silva)",
    "MAIÚSCULAS (JOÃO DA SILVA)",
    "Como está no documento",
]

BIBLIOTECAS = [
    ("pymupdf", ("pymupdf", "fitz"), "Ler e visualizar PDF", False),
]

EXTENSOES = {".pdf", ".docx", ".odt", ".txt", ".rtf"}

# Rótulos que costumam vir antes do nome da pessoa (o usuário pode acrescentar mais na tela).
ROTULOS_PADRAO = [
    "Nome do funcionário", "Nome do colaborador", "Nome do empregado", "Nome do paciente",
    "Nome do aluno", "Nome do cliente", "Nome do candidato", "Nome do beneficiário",
    "Nome do segurado", "Nome do contratado", "Nome do titular", "Nome completo",
    "Funcionário", "Colaborador", "Empregado", "Paciente", "Aluno", "Cliente",
    "Candidato", "Beneficiário", "Segurado", "Contratado", "Titular", "Requerente",
    "Declarante", "Outorgante", "Nome",
]

# Palavras que NÃO fazem parte de um nome: cortam o texto capturado ou invalidam o candidato.
CORTE = {
    "cpf", "rg", "cnpj", "matricula", "matrícula", "cargo", "funcao", "função", "cbo", "admissao",
    "admissão", "data", "nascimento", "endereco", "endereço", "setor", "codigo", "código", "ctps",
    "pis", "inscricao", "inscrição", "sexo", "idade", "telefone", "fone", "email", "e-mail",
    "estado", "civil", "nacionalidade", "naturalidade", "departamento", "salario", "salário",
    "periodo", "período", "competencia", "competência", "ref", "referencia", "referência",
}
INVALIDAS = {
    "empresa", "social", "fantasia", "pai", "mae", "mãe", "filiacao", "filiação", "documento",
    "arquivo", "pagina", "página", "recibo", "contrato", "declaracao", "declaração", "holerite",
    "folha", "pagamento", "atestado", "relatorio", "relatório", "ltda", "eireli", "universidade",
    "centro", "universitario", "universitário", "gestao", "gestão", "pessoas", "rua", "avenida",
}
PARTICULAS = {"de", "da", "do", "das", "dos", "e", "di", "du", "del", "van", "von", "bin"}


# ---------------------------------------------------------------- utilidades
def normalizar(txt: str) -> str:
    txt = unicodedata.normalize("NFD", txt)
    return "".join(c for c in txt if unicodedata.category(c) != "Mn").lower()


def sem_acento_mesmo_tamanho(txt: str) -> str:
    """Tira acentos e põe em minúsculas SEM mudar o tamanho (para fatiar o texto original)."""
    return "".join(unicodedata.normalize("NFD", c)[0].lower() for c in txt)


def chave_natural(nome: str):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", nome)]


def listar_documentos(pasta: str):
    arquivos = [
        f for f in os.listdir(pasta)
        if os.path.isfile(os.path.join(pasta, f))
        and os.path.splitext(f)[1].lower() in EXTENSOES
        and not f.startswith(".") and not f.startswith("~$")
        and f != LOG_NOME
    ]
    return sorted(arquivos, key=chave_natural)


def status_biblioteca(nome_pip, modulos):
    for m in modulos:
        try:
            if importlib.util.find_spec(m) is not None:
                try:
                    return True, importlib.metadata.version(nome_pip)
                except Exception:
                    return True, ""
        except Exception:
            pass
    return False, ""


# ---------------------------------------------------------------- leitura dos arquivos
def _texto_docx(caminho):
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(caminho) as z:
        raiz = ElementTree.fromstring(z.read("word/document.xml"))
    linhas = []
    for p in raiz.iter(ns + "p"):
        linhas.append("".join(t.text or "" for t in p.iter() if t.tag in (ns + "t", ns + "tab")))
    return "\n".join(linhas)


def _texto_odt(caminho):
    with zipfile.ZipFile(caminho) as z:
        raiz = ElementTree.fromstring(z.read("content.xml"))
    texto = []
    for el in raiz.iter():
        if el.tag.endswith("}p") or el.tag.endswith("}h"):
            texto.append("".join(el.itertext()))
    return "\n".join(texto)


def _texto_rtf(caminho):
    with open(caminho, "r", encoding="latin-1", errors="ignore") as f:
        bruto = f.read()
    bruto = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes.fromhex(m.group(1)).decode("cp1252", "ignore"), bruto)
    bruto = re.sub(r"\\par[d]?", "\n", bruto)
    bruto = re.sub(r"\\[a-zA-Z]+-?\d* ?|[{}]", "", bruto)
    return bruto


def _texto_pdf(caminho, paginas=3):
    if fitz is None:
        raise RuntimeError("PyMuPDF não instalado (aba Bibliotecas).")
    partes = []
    with fitz.open(caminho) as doc:
        for i, pg in enumerate(doc):
            if i >= paginas:
                break
            t = pg.get_text()
            if not t.strip():  # página sem texto: tenta OCR se o Tesseract existir
                try:
                    t = pg.get_textpage_ocr(language="por+eng", full=True).extractText()
                except Exception:
                    t = ""
            partes.append(t)
    return "\n".join(partes)


def extrair_texto(caminho: str) -> str:
    ext = os.path.splitext(caminho)[1].lower()
    if ext == ".pdf":
        return _texto_pdf(caminho)
    if ext == ".docx":
        return _texto_docx(caminho)
    if ext == ".odt":
        return _texto_odt(caminho)
    if ext == ".rtf":
        return _texto_rtf(caminho)
    for enc in ("utf-8", "cp1252", "latin-1"):
        try:
            with open(caminho, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    return ""


# ---------------------------------------------------------------- detecção do nome
def _limpar_candidato(trecho: str):
    """Recebe o que vem depois do rótulo e devolve só o nome (ou None)."""
    trecho = re.split(r"\t|\s{3,}|\||;|—|·", trecho.strip())[0]
    palavras = []
    for p in trecho.split():
        p_limpa = p.strip(".,:;()[]{}\"'")
        if not p_limpa:
            continue
        n = normalizar(p_limpa)
        if n in CORTE or any(c.isdigit() for c in p_limpa):
            break
        palavras.append(p_limpa)
    if not (2 <= len(palavras) <= 8):
        return None
    for p in palavras:
        if normalizar(p) in INVALIDAS:
            return None
        if not re.fullmatch(r"[A-Za-zÀ-ÿ'’\-]+", p):
            return None
    nome = " ".join(palavras)
    if len(nome) > 80 or sum(1 for p in palavras if normalizar(p) not in PARTICULAS and len(p) > 1) < 2:
        return None
    return nome


# Frases fixas em que o nome vem no meio do texto: (antes do nome) NOME (- depois do nome)
# Ex.: "Prezado (a) Colaborador (a) 029344 - ALINE MAGALHAES ROCHA - ASSISTENTE, portador do CPF ..."
PADROES_FRASE = [
    r"prezad[oa]\s*\(a\)\s*colaborador\s*\(a\)\s*[\d.\s]*[-–—]\s*(.+?)\s+[-–—]\s",
    r"prezad[oa]\s*\(a\)\s*colaborador\s*\(a\)\s*[\d.\s]*[-–—]\s*(.+?)\s*,",
]


def detectar_por_frase(texto: str):
    plano = re.sub(r"\s+", " ", texto)  # junta quebras de linha: a frase pode atravessar linhas
    busca = sem_acento_mesmo_tamanho(plano)
    for pad in PADROES_FRASE:
        m = re.search(pad, busca)
        if m:
            nome = _limpar_candidato(plano[m.start(1):m.end(1)])
            if nome:
                return nome
    return None


def detectar_nome(texto: str, rotulos):
    """Retorna (nome, metodo). metodo: 'rotulo' (confiável), 'aprox' (revisar) ou None."""
    nome = detectar_por_frase(texto)
    if nome:
        return nome, "rotulo"
    linhas = [l.strip() for l in texto.replace("\r", "\n").split("\n")]
    linhas = [l for l in linhas if l]
    ordenados = sorted({r.strip() for r in rotulos if r.strip()}, key=len, reverse=True)
    if ordenados:
        alt = "|".join(re.escape(sem_acento_mesmo_tamanho(r)) for r in ordenados)
        padrao = re.compile(r"(?<![a-z])(?:%s)(?![a-z])\s*[:\-–]?\s*(.*)" % alt)
        for i, linha in enumerate(linhas):
            m = padrao.search(sem_acento_mesmo_tamanho(linha))
            if not m:
                continue
            resto = linha[m.start(1):]  # fatia do texto ORIGINAL (com acentos)
            if resto.strip():
                nome = _limpar_candidato(resto)
                if nome:
                    return nome, "rotulo"
            # nome pode estar na linha de baixo (layout em tabela/coluna)
            for prox in linhas[i + 1:i + 3]:
                nome = _limpar_candidato(prox)
                if nome:
                    return nome, "rotulo"
    # aproximação: linha curta só com letras, em maiúsculas, perto do topo
    for linha in linhas[:25]:
        if linha.isupper():
            nome = _limpar_candidato(linha)
            if nome and 2 <= len(nome.split()) <= 5:
                return nome, "aprox"
    return None, None


def formatar_nome(nome: str, caso: str) -> str:
    if caso == CASOS[1]:
        return nome.upper()
    if caso == CASOS[0]:
        partes = []
        for i, p in enumerate(nome.lower().split()):
            if i > 0 and p in PARTICULAS:
                partes.append(p)
            else:
                partes.append("-".join(s.capitalize() for s in p.split("-")))
        return " ".join(partes)
    return nome


def limpar_nome_arquivo(nome: str) -> str:
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", nome)
    return re.sub(r"\s+", " ", nome).strip(" .")


def montar_novo(nome, ext, caso, prefixo, sufixo):
    base = limpar_nome_arquivo(f"{prefixo}{formatar_nome(nome, caso)}{sufixo}")
    return (base + ext) if base else ""


def tornar_unicos(itens, pasta):
    """Evita dois arquivos com o mesmo nome final: acrescenta ' (2)', ' (3)'..."""
    usados = {f.lower() for f in os.listdir(pasta)}
    for it in itens:  # nomes que vão sair da pasta ficam livres para reuso
        if it["novo"]:
            usados.discard(it["arq"].lower())
    finais = {}
    for it in itens:
        if not it["novo"]:
            continue
        base, ext = os.path.splitext(it["novo"])
        candidato, n = it["novo"], 2
        if candidato.lower() == it["arq"].lower():
            finais[candidato.lower()] = True
            continue
        while candidato.lower() in usados or candidato.lower() in finais:
            candidato = f"{base} ({n}){ext}"
            n += 1
        it["final"] = candidato
        finais[candidato.lower()] = True


# ---------------------------------------------------------------- interface
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NOME}  —  {DEV_NOME}")
        self.geometry("1250x720")
        self.minsize(980, 580)

        self.pasta = tk.StringVar()
        self.caso = tk.StringVar(value=CASOS[0])
        self.prefixo = tk.StringVar()
        self.sufixo = tk.StringVar()
        self.rotulos_extra = tk.StringVar()

        self.itens = []          # dicts: arq, nome, metodo, novo, final, status
        self.rodando = False
        self.parar = threading.Event()

        self.doc = None
        self.doc_nome = None
        self.pagina = 0
        self.zoom = 1.2
        self._img = None

        self._montar()
        if fitz is None:
            self.status.config(text="Leitura de PDF desativada: instale com  pip install pymupdf")

    # --- montagem da tela
    def _montar(self):
        ttk.Label(self, text=ASSINATURA, foreground="#666666").pack(side="bottom", pady=4)
        abas = ttk.Notebook(self)
        abas.pack(fill="both", expand=True)
        aba_main = ttk.Frame(abas)
        abas.add(aba_main, text="  Renomear  ")
        if not FROZEN:  # no .exe as bibliotecas já vão embutidas: a aba não é necessária
            aba_libs = ttk.Frame(abas)
            abas.add(aba_libs, text="  Bibliotecas  ")
            self._montar_bibliotecas(aba_libs)

        painel = ttk.PanedWindow(aba_main, orient="horizontal")
        painel.pack(fill="both", expand=True)
        esq = ttk.Frame(painel)
        dir_ = ttk.Frame(painel)
        painel.add(esq, weight=3)
        painel.add(dir_, weight=2)
        pad = {"padx": 8, "pady": 4}

        f1 = ttk.LabelFrame(esq, text="1. Pasta dos documentos")
        f1.pack(fill="x", **pad)
        ttk.Entry(f1, textvariable=self.pasta).pack(side="left", fill="x", expand=True, padx=6, pady=6)
        ttk.Button(f1, text="Escolher…", command=self.escolher_pasta).pack(side="right", padx=6)

        f2 = ttk.LabelFrame(esq, text="2. Como montar o novo nome")
        f2.pack(fill="x", **pad)
        l1 = ttk.Frame(f2)
        l1.pack(fill="x", padx=6, pady=(6, 2))
        ttk.Label(l1, text="Letras:").pack(side="left")
        cb = ttk.Combobox(l1, textvariable=self.caso, values=CASOS, state="readonly", width=28)
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self.recalcular())
        ttk.Label(l1, text="Prefixo:").pack(side="left", padx=(10, 0))
        ttk.Entry(l1, textvariable=self.prefixo, width=10).pack(side="left", padx=4)
        ttk.Label(l1, text="Sufixo:").pack(side="left", padx=(6, 0))
        ttk.Entry(l1, textvariable=self.sufixo, width=10).pack(side="left", padx=4)
        l2 = ttk.Frame(f2)
        l2.pack(fill="x", padx=6, pady=(2, 6))
        ttk.Label(l2, text="Outros rótulos (separe por vírgula):").pack(side="left")
        ttk.Entry(l2, textvariable=self.rotulos_extra).pack(side="left", fill="x", expand=True, padx=6)
        self.prefixo.trace_add("write", lambda *_: self.recalcular())
        self.sufixo.trace_add("write", lambda *_: self.recalcular())

        f3 = ttk.LabelFrame(esq, text="3. Documentos e nomes encontrados  (duplo clique = corrigir o nome)")
        f3.pack(fill="both", expand=True, **pad)
        cols = ("atual", "novo", "status")
        self.tree = ttk.Treeview(f3, columns=cols, show="headings", selectmode="extended")
        self.tree.heading("atual", text="Arquivo atual")
        self.tree.heading("novo", text="Novo nome")
        self.tree.heading("status", text="Situação")
        self.tree.column("atual", width=240, anchor="w")
        self.tree.column("novo", width=280, anchor="w")
        self.tree.column("status", width=150, anchor="w")
        self.tree.tag_configure("ok", foreground="#1a7f37")
        self.tree.tag_configure("rev", foreground="#b26a00")
        self.tree.tag_configure("sem", foreground="#c62828")
        self.tree.tag_configure("feito", foreground="#1565c0")
        sb = ttk.Scrollbar(f3, command=self.tree.yview)
        self.tree.config(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0, 6))
        self.tree.bind("<<TreeviewSelect>>", self._ao_selecionar)
        self.tree.bind("<Double-1>", self.editar_nome)

        self.barra = ttk.Progressbar(esq, mode="determinate")
        self.barra.pack(fill="x", **pad)
        self.status = ttk.Label(esq, text="Escolha a pasta para começar.", wraplength=620)
        self.status.pack(fill="x", padx=8)

        fb = ttk.Frame(esq)
        fb.pack(fill="x", **pad)
        self.btn_ler = ttk.Button(fb, text="Ler documentos", command=self.ler_documentos)
        self.btn_ler.pack(side="left")
        self.btn_tudo = ttk.Button(fb, text="Renomear todos (OK)", command=lambda: self.renomear(todos=True))
        self.btn_tudo.pack(side="left", padx=6)
        self.btn_sel = ttk.Button(fb, text="Renomear selecionados", command=lambda: self.renomear(todos=False))
        self.btn_sel.pack(side="left")
        self.btn_desfazer = ttk.Button(fb, text="Desfazer última renomeação", command=self.desfazer)
        self.btn_desfazer.pack(side="left", padx=6)
        self.btn_parar = ttk.Button(fb, text="Parar", command=self.parar.set, state="disabled")
        self.btn_parar.pack(side="left")

        # --- pré-visualização
        topo = ttk.Frame(dir_)
        topo.pack(fill="x", padx=8, pady=4)
        ttk.Button(topo, text="◀", width=3, command=lambda: self.ir_pagina(self.pagina - 1)).pack(side="left")
        self.lbl_pag = ttk.Label(topo, text="Pré-visualização", width=20, anchor="center")
        self.lbl_pag.pack(side="left", padx=4)
        ttk.Button(topo, text="▶", width=3, command=lambda: self.ir_pagina(self.pagina + 1)).pack(side="left")
        ttk.Button(topo, text="−", width=3, command=lambda: self.mudar_zoom(-0.2)).pack(side="right")
        ttk.Button(topo, text="+", width=3, command=lambda: self.mudar_zoom(0.2)).pack(side="right", padx=2)
        self.lbl_nome = ttk.Label(dir_, text="", anchor="w")
        self.lbl_nome.pack(fill="x", padx=8)
        cont = ttk.Frame(dir_)
        cont.pack(fill="both", expand=True, padx=8, pady=4)
        self.canvas = tk.Canvas(cont, background="#555555", highlightthickness=0)
        vs = ttk.Scrollbar(cont, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(cont, orient="horizontal", command=self.canvas.xview)
        self.canvas.config(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(side="left", fill="both", expand=True)

    # --- aba de bibliotecas
    def _montar_bibliotecas(self, aba):
        ttk.Label(aba, wraplength=700, justify="left",
                  text="Bibliotecas Python usadas pelo robô. Se aparecer “Faltando”, instale e depois "
                       "feche e abra o robô de novo. (.docx, .odt, .txt e .rtf não precisam de nada extra.)",
                  ).pack(fill="x", padx=12, pady=(12, 6))
        self.tree_lib = ttk.Treeview(aba, columns=("lib", "uso", "status"), show="headings", height=3)
        for c, t, w in (("lib", "Biblioteca", 110), ("uso", "Para que serve", 430), ("status", "Situação", 140)):
            self.tree_lib.heading(c, text=t)
            self.tree_lib.column(c, width=w, anchor="w")
        self.tree_lib.tag_configure("ok", foreground="#1a7f37")
        self.tree_lib.tag_configure("falta", foreground="#c62828")
        self.tree_lib.pack(fill="x", padx=12, pady=6)
        ttk.Label(aba, wraplength=700, justify="left", foreground="#555555",
                  text="PDF escaneado (foto de papel): para o robô ler, instale também o programa Tesseract OCR "
                       "(com o idioma Português). Sem ele, esses arquivos aparecem como “Sem texto”.",
                  ).pack(fill="x", padx=12)
        fb = ttk.Frame(aba)
        fb.pack(fill="x", padx=12, pady=6)
        ttk.Button(fb, text="Verificar novamente", command=self.atualizar_bibliotecas).pack(side="left")
        self.btn_instalar = ttk.Button(fb, text="Instalar as que faltam", command=self.instalar_bibliotecas)
        self.btn_instalar.pack(side="left", padx=6)
        self.lbl_cmd = ttk.Label(aba, text="", foreground="#555555")
        self.lbl_cmd.pack(fill="x", padx=12)
        quadro = ttk.LabelFrame(aba, text="Resultado da instalação")
        quadro.pack(fill="both", expand=True, padx=12, pady=8)
        self.log = tk.Text(quadro, height=10, state="disabled", wrap="word")
        self.log.pack(fill="both", expand=True, padx=6, pady=6)
        self.atualizar_bibliotecas()

    def atualizar_bibliotecas(self):
        self.tree_lib.delete(*self.tree_lib.get_children())
        self.faltando = []
        for nome, modulos, uso, _ in BIBLIOTECAS:
            ok, versao = status_biblioteca(nome, modulos)
            if not ok:
                self.faltando.append(nome)
            self.tree_lib.insert("", "end", values=(nome, uso, f"Instalada {versao}".strip() if ok else "Faltando"),
                                 tags=("ok" if ok else "falta",))
        self.lbl_cmd.config(text=("Comando manual:  pip install " + " ".join(self.faltando)) if self.faltando
                            else "Tudo certo: todas as bibliotecas estão instaladas.")
        self.btn_instalar.config(state="normal" if self.faltando else "disabled")

    def _log(self, texto):
        self.log.config(state="normal")
        self.log.insert("end", texto)
        self.log.see("end")
        self.log.config(state="disabled")

    def instalar_bibliotecas(self):
        if not self.faltando:
            return
        self.btn_instalar.config(state="disabled")
        pacotes = list(self.faltando)
        self._log(f"Instalando: {', '.join(pacotes)} …\n")

        def tarefa():
            cmd = [sys.executable, "-m", "pip", "install", *pacotes]
            if not IS_WINDOWS:
                cmd.append("--break-system-packages")
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, creationflags=NOWIN, timeout=900)
                saida, ok = (r.stdout or "") + (r.stderr or ""), r.returncode == 0
            except Exception as e:
                saida, ok = str(e), False
            self.after(0, lambda: self._fim_instalacao(saida, ok))

        threading.Thread(target=tarefa, daemon=True).start()

    def _fim_instalacao(self, saida, ok):
        self._log(saida[-3000:] + "\n")
        self.atualizar_bibliotecas()
        if ok:
            messagebox.showinfo("Instalação concluída", "Feche e abra o robô novamente para ativar as bibliotecas.")
        else:
            self._log("A instalação falhou. Confira a internet e tente de novo.\n")

    # --- pasta
    def escolher_pasta(self):
        p = filedialog.askdirectory(title="Escolha a pasta com os documentos")
        if not p:
            return
        self.pasta.set(p)
        try:
            arquivos = listar_documentos(p)
        except OSError as e:
            messagebox.showerror("Erro", str(e))
            return
        self.fechar_doc()
        self.itens = [{"arq": a, "nome": "", "metodo": None, "novo": "", "final": "", "status": "Não lido"}
                      for a in arquivos]
        self.atualizar_tabela()
        self.status.config(text=f"{len(arquivos)} documento(s) encontrado(s). Clique em “Ler documentos”.")

    # --- leitura / detecção
    def _rotulos(self):
        extras = [r.strip() for r in self.rotulos_extra.get().split(",") if r.strip()]
        return extras + ROTULOS_PADRAO  # os seus rótulos têm prioridade

    def ler_documentos(self):
        if self.rodando or not self.itens:
            if not self.itens:
                messagebox.showwarning("Atenção", "Escolha uma pasta com documentos primeiro.")
            return
        self.rodando = True
        self.parar.clear()
        for b in (self.btn_ler, self.btn_tudo, self.btn_sel, self.btn_desfazer):
            b.config(state="disabled")
        self.btn_parar.config(state="normal")
        pasta, rotulos = self.pasta.get(), self._rotulos()
        total = len(self.itens)
        self.barra.config(maximum=total, value=0)

        def tarefa():
            for i, it in enumerate(self.itens, 1):
                if self.parar.is_set():
                    break
                try:
                    texto = extrair_texto(os.path.join(pasta, it["arq"]))
                    if not texto.strip():
                        it.update(nome="", metodo=None, status="Sem texto (escaneado?)")
                    else:
                        nome, metodo = detectar_nome(texto, rotulos)
                        it.update(nome=nome or "", metodo=metodo,
                                  status="OK" if metodo == "rotulo" else ("Revisar" if metodo else "Nome não achado"))
                except Exception as e:
                    it.update(nome="", metodo=None, status=f"Erro: {e}"[:60])
                self.after(0, lambda i=i, a=it["arq"]: (self.barra.config(value=i),
                                                        self.status.config(text=f"Lendo {i}/{total}: {a}")))
            self.after(0, self._fim_leitura)

        threading.Thread(target=tarefa, daemon=True).start()

    def _fim_leitura(self):
        self.rodando = False
        for b in (self.btn_ler, self.btn_tudo, self.btn_sel, self.btn_desfazer):
            b.config(state="normal")
        self.btn_parar.config(state="disabled")
        self.recalcular()
        ok = sum(1 for i in self.itens if i["status"] == "OK")
        rev = sum(1 for i in self.itens if i["status"] == "Revisar")
        falt = len(self.itens) - ok - rev
        self.status.config(text=f"Pronto: {ok} OK · {rev} para revisar · {falt} sem nome. "
                                f"Corrija com duplo clique e depois renomeie.")

    def recalcular(self):
        """Refaz o 'novo nome' de cada item (letras, prefixo, sufixo, duplicados)."""
        if not self.itens:
            return
        for it in self.itens:
            if it["status"] == "Renomeado":
                continue
            ext = os.path.splitext(it["arq"])[1].lower()
            it["novo"] = montar_novo(it["nome"], ext, self.caso.get(), self.prefixo.get(), self.sufixo.get()) \
                if it["nome"] else ""
            it["final"] = it["novo"]
        tornar_unicos([i for i in self.itens if i["status"] != "Renomeado"], self.pasta.get())
        self.atualizar_tabela()

    def atualizar_tabela(self):
        sel = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        for n, it in enumerate(self.itens):
            tag = {"OK": "ok", "Revisar": "rev", "Renomeado": "feito"}.get(it["status"], "sem")
            self.tree.insert("", "end", iid=str(n), tags=(tag,),
                             values=(it["arq"], it.get("final") or it["novo"] or "—", it["status"]))
        for s in sel:
            if self.tree.exists(s):
                self.tree.selection_add(s)

    def editar_nome(self, evento):
        iid = self.tree.identify_row(evento.y)
        if not iid:
            return
        it = self.itens[int(iid)]
        novo = simpledialog.askstring("Corrigir nome", f"Nome da pessoa em “{it['arq']}”:",
                                      initialvalue=it["nome"], parent=self)
        if novo is None:
            return
        it["nome"] = re.sub(r"\s+", " ", novo).strip()
        it["status"] = "OK" if it["nome"] else "Nome não achado"
        it["metodo"] = "rotulo" if it["nome"] else None
        self.recalcular()

    # --- pré-visualização
    def _ao_selecionar(self, _e=None):
        sel = self.tree.selection()
        if sel:
            self.mostrar(self.itens[int(sel[0])])

    def fechar_doc(self):
        if self.doc is not None:
            self.doc.close()
        self.doc, self.doc_nome = None, None
        self.canvas.delete("all")
        self.lbl_pag.config(text="Pré-visualização")
        self.lbl_nome.config(text="")

    def mostrar(self, it):
        nome = it["arq"]
        self.lbl_nome.config(text=nome)
        if not nome.lower().endswith(".pdf"):
            self.fechar_doc()
            self.lbl_nome.config(text=f"{nome}  (pré-visualização só para PDF)")
            return
        if fitz is None:
            self.lbl_nome.config(text="Instale o PyMuPDF:  pip install pymupdf")
            return
        if self.doc_nome != nome:
            if self.doc is not None:
                self.doc.close()
            try:
                self.doc = fitz.open(os.path.join(self.pasta.get(), nome))
            except Exception as e:
                self.doc = None
                self.lbl_nome.config(text=f"{nome}  (erro ao abrir: {e})")
                return
            self.doc_nome = nome
            self.pagina = 0
            if it["nome"]:  # vai direto à página em que o nome aparece
                for i, pg in enumerate(self.doc):
                    if pg.search_for(it["nome"]):
                        self.pagina = i
                        break
        self._nome_destacar = it["nome"]
        self.desenhar()

    def ir_pagina(self, n):
        if self.doc is not None and 0 <= n < len(self.doc):
            self.pagina = n
            self.desenhar()

    def mudar_zoom(self, delta):
        self.zoom = min(4.0, max(0.4, self.zoom + delta))
        if self.doc is not None:
            self.desenhar()

    def desenhar(self):
        pg = self.doc[self.pagina]
        if getattr(self, "_nome_destacar", ""):  # destaque só na tela, o arquivo não muda
            for r in pg.search_for(self._nome_destacar):
                pg.add_highlight_annot(r)
        pix = pg.get_pixmap(matrix=fitz.Matrix(self.zoom, self.zoom))
        self._img = tk.PhotoImage(data=base64.b64encode(pix.tobytes("png")))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor="nw", image=self._img)
        self.canvas.config(scrollregion=(0, 0, pix.width, pix.height))
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.lbl_pag.config(text=f"Página {self.pagina + 1} / {len(self.doc)}")

    # --- renomear / desfazer
    def renomear(self, todos: bool):
        if self.rodando:
            return
        pasta = self.pasta.get()
        if todos:
            alvo = [i for i, it in enumerate(self.itens) if it["status"] == "OK" and it["final"]]
        else:
            alvo = [int(s) for s in self.tree.selection()
                    if self.itens[int(s)]["final"] and self.itens[int(s)]["status"] != "Renomeado"]
        alvo = [i for i in alvo if self.itens[i]["final"].lower() != self.itens[i]["arq"].lower()
                or self.itens[i]["final"] != self.itens[i]["arq"]]
        if not alvo:
            messagebox.showwarning("Atenção", "Nenhum documento com novo nome para renomear.")
            return
        if not messagebox.askyesno("Confirmar",
                                   f"Renomear {len(alvo)} arquivo(s) na pasta?\n\n"
                                   f"Dá para desfazer depois com “Desfazer última renomeação”."):
            return
        feitos, erros = [], []
        for i in alvo:
            it = self.itens[i]
            origem, destino = os.path.join(pasta, it["arq"]), os.path.join(pasta, it["final"])
            try:
                if os.path.exists(destino) and it["final"].lower() != it["arq"].lower():
                    raise FileExistsError("já existe um arquivo com esse nome")
                os.rename(origem, destino)
                feitos.append({"antigo": it["arq"], "novo": it["final"]})
                it["arq"], it["status"] = it["final"], "Renomeado"
            except Exception as e:
                erros.append((it["arq"], str(e)))
        if feitos:
            self._gravar_log(pasta, feitos)
        self.fechar_doc()
        self.recalcular()
        self.status.config(text=f"{len(feitos)} arquivo(s) renomeado(s)." + (f" {len(erros)} erro(s)." if erros else ""))
        if erros:
            messagebox.showwarning("Alguns arquivos falharam",
                                   "\n".join(f"• {n}: {e}" for n, e in erros[:15]))
        else:
            messagebox.showinfo("Pronto", f"{len(feitos)} arquivo(s) renomeado(s).")

    def _gravar_log(self, pasta, feitos):
        caminho = os.path.join(pasta, LOG_NOME)
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                historico = json.load(f)
        except Exception:
            historico = []
        historico.append({"quando": time.strftime("%Y-%m-%d %H:%M:%S"), "itens": feitos})
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(historico, f, ensure_ascii=False, indent=2)

    def desfazer(self):
        pasta = self.pasta.get()
        caminho = os.path.join(pasta, LOG_NOME)
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                historico = json.load(f)
        except Exception:
            messagebox.showinfo("Desfazer", "Não há nenhuma renomeação registrada nesta pasta.")
            return
        if not historico:
            messagebox.showinfo("Desfazer", "Não há nenhuma renomeação registrada nesta pasta.")
            return
        ultimo = historico[-1]
        if not messagebox.askyesno("Desfazer", f"Voltar os nomes antigos de {len(ultimo['itens'])} arquivo(s) "
                                               f"(feitos em {ultimo['quando']})?"):
            return
        erros = 0
        for par in reversed(ultimo["itens"]):
            try:
                os.rename(os.path.join(pasta, par["novo"]), os.path.join(pasta, par["antigo"]))
            except Exception:
                erros += 1
        historico.pop()
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(historico, f, ensure_ascii=False, indent=2)
        self.fechar_doc()
        self.itens = [{"arq": a, "nome": "", "metodo": None, "novo": "", "final": "", "status": "Não lido"}
                      for a in listar_documentos(pasta)]
        self.atualizar_tabela()
        self.status.config(text="Nomes antigos restaurados." + (f" {erros} falha(s)." if erros else "")
                                + " Clique em “Ler documentos” para ler de novo.")


if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception:
        import traceback
        log = os.path.join(BASE_DIR, "robo_erro.log")
        with open(log, "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        try:
            messagebox.showerror("Erro", f"O robô encontrou um erro. Detalhes salvos em:\n{log}")
        except Exception:
            pass
