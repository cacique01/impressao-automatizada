#!/usr/bin/env python3
"""
Robô de Impressão Offline  (v2: pré-visualização + busca)
---------------------------------------------------------
1. Escolha a pasta com os documentos
2. Escolha a impressora
3. (Opcional) Pesquise pelo NOME do arquivo ou pelo TEXTO dentro dos PDFs
   (basta digitar o primeiro nome). Clique num item para ver o PDF ao lado.
4. "Imprimir tudo" imprime a pasta inteira em ordem de nome (natural: doc2 < doc10).
   "Imprimir selecionados" imprime só o que você marcou na lista.
5. Em "Impressão" escolha: um lado só (todos) OU frente e verso só nos documentos
   com mais de 1 página (documentos de 1 página saem sempre em um lado só).

Funciona offline.
 - Pré-visualização/busca em PDF: precisa do PyMuPDF  ->  pip install pymupdf
 - Linux: imprime via CUPS (lp). .docx/.xlsx etc. precisam do LibreOffice.
 - Windows: usa o comando "printto" do sistema.
"""

import base64
import importlib.metadata
import importlib.util
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import unicodedata
from tkinter import filedialog, messagebox, ttk

try:
    import pymupdf as fitz  # PyMuPDF (nome atual do módulo)
except ImportError:
    try:
        import fitz  # nome antigo
    except ImportError:
        fitz = None

IS_WINDOWS = sys.platform.startswith("win")
NOWIN = subprocess.CREATE_NO_WINDOW if IS_WINDOWS else 0  # evita janelas pretas piscando

# Se foi aberto com python.exe (que mostra o terminal), reabre sozinho sem terminal.
if IS_WINDOWS and os.path.basename(sys.executable).lower() == "python.exe" and "--sem-terminal" not in sys.argv:
    _pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if os.path.exists(_pyw):
        subprocess.Popen([_pyw, os.path.abspath(__file__), "--sem-terminal"], creationflags=NOWIN)
        sys.exit(0)

APP_NOME = "Robô de Impressão Offline"
APP_VERSAO = "1.0"
DEV_NOME = "DaviTech TI"
ASSINATURA = f"Desenvolvido por {DEV_NOME}  ·  v{APP_VERSAO}  ·  © 2026"

ORDENS = [
    "Nome (A→Z)",
    "Nome (Z→A)",
    "Data de modificação (mais antigo primeiro)",
    "Data de modificação (mais recente primeiro)",
    "Tamanho (menor primeiro)",
    "Tamanho (maior primeiro)",
    "Manual (use ▲ ▼)",
]

# Bibliotecas que o robô usa: (nome no pip, módulos para testar, para que serve, só Windows?)
BIBLIOTECAS = [
    ("pymupdf", ("pymupdf", "fitz"), "Visualizar PDF, pesquisar texto e imprimir PDF", False),
    ("pywin32", ("win32ui",), "Enviar a impressão direto para a impressora (Windows)", True),
    ("pillow", ("PIL",), "Preparar páginas e imagens para impressão (Windows)", True),
]


def status_biblioteca(nome_pip, modulos):
    """Retorna (instalada?, versão)."""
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

EXTENSOES = {
    ".pdf", ".txt", ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff",
    ".doc", ".docx", ".odt", ".rtf", ".xls", ".xlsx", ".ods", ".ppt", ".pptx", ".odp",
}
DIRETO_CUPS = {".pdf", ".txt", ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}

LADOS = [
    "Um lado só (todos os documentos)",
    "Frente e verso (só documentos com mais de 1 página)",
]

# Constantes da API do Windows para frente e verso (iguais às do win32con)
DM_DUPLEX = 0x00001000
DM_IN_BUFFER = 8
DM_OUT_BUFFER = 2
DC_DUPLEX = 7


# ---------------------------------------------------------------- utilidades
def normalizar(txt: str) -> str:
    """minúsculas e sem acento: 'João' -> 'joao'."""
    txt = unicodedata.normalize("NFD", txt)
    return "".join(c for c in txt if unicodedata.category(c) != "Mn").lower()


def chave_natural(nome: str):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", nome)]


def listar_documentos(pasta: str):
    arquivos = [
        f for f in os.listdir(pasta)
        if os.path.isfile(os.path.join(pasta, f))
        and os.path.splitext(f)[1].lower() in EXTENSOES
        and not f.startswith(".")
        and not f.startswith("~$")
    ]
    return sorted(arquivos, key=chave_natural)


def listar_impressoras():
    try:
        if IS_WINDOWS:
            saida = subprocess.run(
                ["powershell", "-NoProfile", "-Command", "Get-Printer | Select-Object -ExpandProperty Name"],
                capture_output=True, text=True, timeout=20, creationflags=NOWIN,
            ).stdout
            return [l.strip() for l in saida.splitlines() if l.strip()]
        saida = subprocess.run(["lpstat", "-e"], capture_output=True, text=True, timeout=20).stdout
        return [l.strip() for l in saida.splitlines() if l.strip()]
    except Exception:
        return []


def converter_para_pdf(caminho: str, pasta_tmp: str) -> str:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice não encontrado (necessário para este tipo de arquivo).")
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", pasta_tmp, caminho],
        check=True, capture_output=True, timeout=180,
    )
    pdf = os.path.join(pasta_tmp, os.path.splitext(os.path.basename(caminho))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise RuntimeError("Falha na conversão para PDF.")
    return pdf


def contar_paginas(caminho: str) -> int:
    """Número de páginas do PDF. Imagens (e o que não der para ler) contam como 1."""
    if caminho.lower().endswith(".pdf") and fitz is not None:
        try:
            with fitz.open(caminho) as doc:
                return len(doc)
        except Exception:
            return 1
    return 1


def criar_dc_impressora(impressora: str, frente_verso: bool):
    """Windows: cria o contexto da impressora já com 'um lado' (1) ou 'frente e verso' (2)."""
    import win32gui
    import win32print
    import win32ui
    try:
        h = win32print.OpenPrinter(impressora)
        try:
            props = win32print.GetPrinter(h, 2)
            devmode = props["pDevMode"]
            if frente_verso and not win32print.DeviceCapabilities(impressora, props["pPortName"], DC_DUPLEX):
                raise RuntimeError("a impressora não informa suporte a frente e verso")
            devmode.Duplex = 2 if frente_verso else 1  # 1 = um lado · 2 = frente e verso (borda longa)
            devmode.Fields |= DM_DUPLEX
            win32print.DocumentProperties(0, h, impressora, devmode, devmode, DM_IN_BUFFER | DM_OUT_BUFFER)
            hdc = win32gui.CreateDC("WINSPOOL", impressora, devmode)
        finally:
            win32print.ClosePrinter(h)
        return win32ui.CreateDCFromHandle(hdc)
    except Exception as e:
        if frente_verso:  # não imprime errado em silêncio: o arquivo vai para a lista de falhas
            raise RuntimeError(f"Não foi possível ativar frente e verso: {e}")
        dc = win32ui.CreateDC()  # um lado: usa a configuração padrão da impressora
        dc.CreatePrinterDC(impressora)
        return dc


def imprimir_windows_direto(caminho: str, impressora: str, copias: int, frente_verso: bool = False):
    """Windows: renderiza cada página (PDF) ou a imagem e envia direto à impressora.
    Precisa de:  pip install pywin32 pillow  (e pymupdf para PDFs)."""
    try:
        import win32con
        import win32ui  # noqa: F401  (usado em criar_dc_impressora)
        from PIL import Image, ImageWin
    except ImportError:
        raise RuntimeError("Faltam bibliotecas. No PowerShell rode:  pip install pywin32 pillow")

    ext = os.path.splitext(caminho)[1].lower()

    def paginas():
        if ext == ".pdf":
            if fitz is None:
                raise RuntimeError("PyMuPDF não instalado (pip install pymupdf).")
            with fitz.open(caminho) as doc:
                for pg in doc:
                    pix = pg.get_pixmap(matrix=fitz.Matrix(300 / 72, 300 / 72), alpha=False)
                    yield Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        else:
            with Image.open(caminho) as im:
                yield im.convert("RGB")

    n_pag = contar_paginas(caminho)
    dc = criar_dc_impressora(impressora, frente_verso)
    larg = dc.GetDeviceCaps(win32con.HORZRES)
    alt = dc.GetDeviceCaps(win32con.VERTRES)
    iniciou = False
    try:
        dc.StartDoc(os.path.basename(caminho))
        iniciou = True
        for c in range(copias):
            for img in paginas():
                # gira se a página e a folha tiverem orientações diferentes
                if (img.width > img.height) != (larg > alt):
                    img = img.rotate(90, expand=True)
                esc = min(larg / img.width, alt / img.height)
                w, h = int(img.width * esc), int(img.height * esc)
                x, y = (larg - w) // 2, (alt - h) // 2
                dc.StartPage()
                ImageWin.Dib(img).draw(dc.GetHandleOutput(), (x, y, x + w, y + h))
                dc.EndPage()
            # frente e verso: se a cópia acabou numa página ímpar, uma folha em branco
            # impede que a 1ª página da próxima cópia saia no verso da última folha
            if frente_verso and n_pag % 2 == 1 and c < copias - 1:
                dc.StartPage()
                dc.EndPage()
        dc.EndDoc()
    except Exception:
        if iniciou:
            try:
                dc.AbortDoc()
            except Exception:
                pass
        raise
    finally:
        dc.DeleteDC()


def imprimir_arquivo(caminho: str, impressora: str, copias: int, frente_verso: bool = False):
    """frente_verso=True: só os documentos com mais de 1 página saem em frente e verso."""
    ext = os.path.splitext(caminho)[1].lower()
    if IS_WINDOWS and ext in (".pdf", ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"):
        # Não depende de nenhum programa associado: desenha direto na impressora escolhida.
        duplex = frente_verso and contar_paginas(caminho) > 1
        imprimir_windows_direto(caminho, impressora, copias, duplex)
        return
    if IS_WINDOWS:
        # Word/Excel/etc.: o Windows usa a configuração da própria impressora (sem controle de lados).
        import ctypes
        for _ in range(copias):
            r = ctypes.windll.shell32.ShellExecuteW(None, "printto", caminho, f'"{impressora}"', None, 0)
            if r <= 32:
                raise RuntimeError(f"Windows não conseguiu imprimir (código {r}).")
        return
    alvo, tmp = caminho, None
    if ext not in DIRETO_CUPS:
        tmp = tempfile.mkdtemp(prefix="robo_")
        alvo = converter_para_pdf(caminho, tmp)
    try:
        duplex = frente_verso and contar_paginas(alvo) > 1
        lados = "two-sided-long-edge" if duplex else "one-sided"
        subprocess.run(["lp", "-d", impressora, "-n", str(copias), "-o", f"sides={lados}", alvo],
                       check=True, capture_output=True, text=True, timeout=60)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(e.stderr.strip() or "Erro no comando lp")
    finally:
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------- interface
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NOME}  —  {DEV_NOME}")
        self.geometry("1150x700")
        self.minsize(900, 560)

        self.pasta = tk.StringVar()
        self.impressora = tk.StringVar()
        self.busca = tk.StringVar()
        self.copias = tk.IntVar(value=1)
        self.intervalo = tk.DoubleVar(value=2.0)
        self.ordem = tk.StringVar(value=ORDENS[0])
        self.lados = tk.StringVar(value=LADOS[0])

        self.arquivos = []        # todos os arquivos da pasta (ordem de nome)
        self.visiveis = []        # o que está na lista agora (após filtro)
        self.indice = {}          # nome -> lista de textos normalizados por página (PDFs)
        self.indexando_id = 0
        self.parar = threading.Event()
        self.rodando = False

        self.doc = None           # PDF aberto na pré-visualização
        self.doc_nome = None
        self.pagina = 0
        self.zoom = 1.2
        self._img = None
        self._after_busca = None

        self._montar()
        self.atualizar_impressoras()
        if fitz is None:
            self.status.config(text="Pré-visualização desativada: instale com  pip install pymupdf")

    # --- montagem da tela
    def _montar(self):
        ttk.Label(self, text=ASSINATURA, foreground="#666666").pack(side="bottom", pady=4)

        abas = ttk.Notebook(self)
        abas.pack(fill="both", expand=True)
        aba_main = ttk.Frame(abas)
        aba_libs = ttk.Frame(abas)
        abas.add(aba_main, text="  Impressão  ")
        abas.add(aba_libs, text="  Bibliotecas  ")
        self._montar_bibliotecas(aba_libs)

        painel = ttk.PanedWindow(aba_main, orient="horizontal")
        painel.pack(fill="both", expand=True)
        esq = ttk.Frame(painel)
        dir_ = ttk.Frame(painel)
        painel.add(esq, weight=1)
        painel.add(dir_, weight=2)

        pad = {"padx": 8, "pady": 4}

        f1 = ttk.LabelFrame(esq, text="1. Pasta dos documentos")
        f1.pack(fill="x", **pad)
        ttk.Entry(f1, textvariable=self.pasta).pack(side="left", fill="x", expand=True, padx=6, pady=6)
        ttk.Button(f1, text="Escolher…", command=self.escolher_pasta).pack(side="right", padx=6)

        f2 = ttk.LabelFrame(esq, text="2. Impressora")
        f2.pack(fill="x", **pad)
        self.combo = ttk.Combobox(f2, textvariable=self.impressora, state="readonly")
        self.combo.pack(side="left", fill="x", expand=True, padx=6, pady=6)
        ttk.Button(f2, text="Atualizar", command=self.atualizar_impressoras).pack(side="right", padx=6)

        f3 = ttk.Frame(esq)
        f3.pack(fill="x", **pad)
        ttk.Label(f3, text="Cópias:").pack(side="left")
        ttk.Spinbox(f3, from_=1, to=20, width=4, textvariable=self.copias).pack(side="left", padx=(2, 10))
        ttk.Label(f3, text="Pausa (s):").pack(side="left")
        ttk.Spinbox(f3, from_=0, to=60, increment=0.5, width=5, textvariable=self.intervalo).pack(side="left", padx=2)

        f3b = ttk.Frame(esq)
        f3b.pack(fill="x", **pad)
        ttk.Label(f3b, text="Ordem de impressão:").pack(side="left")
        cb = ttk.Combobox(f3b, textvariable=self.ordem, values=ORDENS, state="readonly", width=34)
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self.reordenar())

        f3c = ttk.Frame(esq)
        f3c.pack(fill="x", **pad)
        ttk.Label(f3c, text="Impressão:").pack(side="left")
        ttk.Combobox(f3c, textvariable=self.lados, values=LADOS, state="readonly", width=48).pack(side="left", padx=6)

        f4 = ttk.LabelFrame(esq, text="Pesquisar (nome do arquivo ou texto do PDF)")
        f4.pack(fill="x", **pad)
        e = ttk.Entry(f4, textvariable=self.busca)
        e.pack(side="left", fill="x", expand=True, padx=6, pady=6)
        ttk.Button(f4, text="Limpar", command=lambda: self.busca.set("")).pack(side="right", padx=6)
        self.busca.trace_add("write", self._busca_agendar)

        f5 = ttk.LabelFrame(esq, text="Documentos (na ordem em que serão impressos)")
        f5.pack(fill="both", expand=True, **pad)
        self.lista = tk.Listbox(f5, activestyle="none", selectmode="extended", exportselection=False)
        sb = ttk.Scrollbar(f5, command=self.lista.yview)
        self.lista.config(yscrollcommand=sb.set)
        self.lista.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0, 6))
        self.lista.bind("<<ListboxSelect>>", self._ao_selecionar)

        fo = ttk.Frame(esq)
        fo.pack(fill="x", padx=8)
        ttk.Button(fo, text="▲ Subir", command=lambda: self.mover(-1)).pack(side="left")
        ttk.Button(fo, text="▼ Descer", command=lambda: self.mover(1)).pack(side="left", padx=6)

        self.barra = ttk.Progressbar(esq, mode="determinate")
        self.barra.pack(fill="x", **pad)
        self.status = ttk.Label(esq, text="Escolha a pasta para começar.", wraplength=380)
        self.status.pack(fill="x", padx=8)

        fb = ttk.Frame(esq)
        fb.pack(fill="x", **pad)
        self.btn_tudo = ttk.Button(fb, text="Imprimir tudo", command=lambda: self.iniciar(todos=True))
        self.btn_tudo.pack(side="left")
        self.btn_sel = ttk.Button(fb, text="Imprimir selecionados", command=lambda: self.iniciar(todos=False))
        self.btn_sel.pack(side="left", padx=6)
        self.btn_parar = ttk.Button(fb, text="Parar", command=self.parar.set, state="disabled")
        self.btn_parar.pack(side="left")

        # --- pré-visualização
        topo = ttk.Frame(dir_)
        topo.pack(fill="x", padx=8, pady=4)
        ttk.Button(topo, text="◀", width=3, command=lambda: self.ir_pagina(self.pagina - 1)).pack(side="left")
        self.lbl_pag = ttk.Label(topo, text="Pré-visualização", width=22, anchor="center")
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
        ttk.Label(
            aba, wraplength=700, justify="left",
            text="Estas são as bibliotecas Python que o robô usa. As marcadas como "
                 "“Faltando” precisam ser instaladas. Depois de instalar, feche e abra o robô de novo.",
        ).pack(fill="x", padx=12, pady=(12, 6))

        self.tree = ttk.Treeview(aba, columns=("lib", "uso", "status"), show="headings", height=5)
        self.tree.heading("lib", text="Biblioteca")
        self.tree.heading("uso", text="Para que serve")
        self.tree.heading("status", text="Situação")
        self.tree.column("lib", width=110, anchor="w")
        self.tree.column("uso", width=430, anchor="w")
        self.tree.column("status", width=140, anchor="w")
        self.tree.tag_configure("ok", foreground="#1a7f37")
        self.tree.tag_configure("falta", foreground="#c62828")
        self.tree.pack(fill="x", padx=12, pady=6)

        if not IS_WINDOWS:
            ttk.Label(aba, wraplength=700, justify="left",
                      text="Linux: para imprimir Word/Excel/PowerPoint, instale também o LibreOffice "
                           "(programa, não é biblioteca Python).").pack(fill="x", padx=12)

        fb = ttk.Frame(aba)
        fb.pack(fill="x", padx=12, pady=6)
        ttk.Button(fb, text="Verificar novamente", command=self.atualizar_bibliotecas).pack(side="left")
        self.btn_instalar = ttk.Button(fb, text="Instalar as que faltam", command=self.instalar_bibliotecas)
        self.btn_instalar.pack(side="left", padx=6)
        ttk.Button(fb, text="Copiar comando", command=self.copiar_comando).pack(side="left")

        self.lbl_cmd = ttk.Label(aba, text="", foreground="#555555")
        self.lbl_cmd.pack(fill="x", padx=12)

        quadro = ttk.LabelFrame(aba, text="Resultado da instalação")
        quadro.pack(fill="both", expand=True, padx=12, pady=8)
        self.log = tk.Text(quadro, height=10, state="disabled", wrap="word")
        self.log.pack(fill="both", expand=True, padx=6, pady=6)

        self.atualizar_bibliotecas()

    def _relevantes(self):
        return [b for b in BIBLIOTECAS if IS_WINDOWS or not b[3]]

    def atualizar_bibliotecas(self):
        self.tree.delete(*self.tree.get_children())
        self.faltando = []
        for nome, modulos, uso, _ in self._relevantes():
            ok, versao = status_biblioteca(nome, modulos)
            if not ok:
                self.faltando.append(nome)
            self.tree.insert("", "end", values=(nome, uso, f"Instalada {versao}".strip() if ok else "Faltando"),
                             tags=("ok" if ok else "falta",))
        if self.faltando:
            self.lbl_cmd.config(text="Comando manual:  pip install " + " ".join(self.faltando))
        else:
            self.lbl_cmd.config(text="Tudo certo: todas as bibliotecas estão instaladas.")
        self.btn_instalar.config(state="normal" if self.faltando else "disabled")

    def copiar_comando(self):
        nomes = self.faltando or [b[0] for b in self._relevantes()]
        self.clipboard_clear()
        self.clipboard_append("pip install " + " ".join(nomes))
        self.status.config(text="Comando copiado. Cole no terminal (PowerShell).")

    def _log(self, texto):
        self.log.config(state="normal")
        self.log.insert("end", texto)
        self.log.see("end")
        self.log.config(state="disabled")

    def instalar_bibliotecas(self):
        if not self.faltando:
            return
        self.btn_instalar.config(state="disabled")
        self._log(f"Instalando: {', '.join(self.faltando)} …\n")
        pacotes = list(self.faltando)

        def tarefa():
            cmd = [sys.executable, "-m", "pip", "install", *pacotes]
            if not IS_WINDOWS:
                cmd.append("--break-system-packages")
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, creationflags=NOWIN, timeout=900)
                saida = (r.stdout or "") + (r.stderr or "")
                ok = r.returncode == 0
            except Exception as e:
                saida, ok = str(e), False
            self.after(0, lambda: self._fim_instalacao(saida, ok))

        threading.Thread(target=tarefa, daemon=True).start()

    def _fim_instalacao(self, saida, ok):
        self._log(saida[-3000:] + "\n")
        self.atualizar_bibliotecas()
        if ok:
            self._log("Pronto! Feche e abra o robô novamente para usar as novas bibliotecas.\n")
            messagebox.showinfo("Instalação concluída", "Feche e abra o robô novamente para ativar as bibliotecas.")
        else:
            self._log("A instalação falhou. Confira a conexão com a internet e tente de novo.\n")

    # --- pasta / impressoras
    def escolher_pasta(self):
        p = filedialog.askdirectory(title="Escolha a pasta com os documentos")
        if not p:
            return
        self.pasta.set(p)
        try:
            self.arquivos = listar_documentos(p)
        except OSError as e:
            messagebox.showerror("Erro", str(e))
            return
        self.fechar_doc()
        self.busca.set("")
        self.reordenar(refiltrar=False)
        self.aplicar_filtro()
        self.status.config(text=f"{len(self.arquivos)} documento(s) encontrado(s).")
        self.indexar_pdfs()

    def atualizar_impressoras(self):
        imps = listar_impressoras()
        self.combo["values"] = imps
        if imps and self.impressora.get() not in imps:
            self.impressora.set(imps[0])
        if not imps:
            self.status.config(text="Nenhuma impressora encontrada (CUPS/Windows ativo?).")

    # --- indexação do texto dos PDFs (para busca por conteúdo)
    def indexar_pdfs(self):
        self.indice = {}
        if fitz is None:
            return
        self.indexando_id += 1
        meu_id = self.indexando_id
        pasta, arquivos = self.pasta.get(), list(self.arquivos)

        def tarefa():
            pdfs = [a for a in arquivos if a.lower().endswith(".pdf")]
            for i, nome in enumerate(pdfs, 1):
                if meu_id != self.indexando_id:
                    return
                try:
                    with fitz.open(os.path.join(pasta, nome)) as d:
                        paginas = [normalizar(p.get_text()) for p in d]
                except Exception:
                    paginas = []
                self.indice[nome] = paginas
                self.after(0, lambda i=i, t=len(pdfs): self.status.config(
                    text=f"Lendo PDFs para a busca… {i}/{t}"))
            self.after(0, lambda: (
                self.status.config(text=f"{len(arquivos)} documento(s). Busca por conteúdo pronta."),
                self.aplicar_filtro() if self.busca.get().strip() else None))

        threading.Thread(target=tarefa, daemon=True).start()

    # --- ordem dos arquivos
    def reordenar(self, refiltrar=True):
        modo = self.ordem.get()
        pasta = self.pasta.get()

        def data(n):
            try:
                return os.path.getmtime(os.path.join(pasta, n))
            except OSError:
                return 0

        def tamanho(n):
            try:
                return os.path.getsize(os.path.join(pasta, n))
            except OSError:
                return 0

        if modo == ORDENS[0]:
            self.arquivos.sort(key=chave_natural)
        elif modo == ORDENS[1]:
            self.arquivos.sort(key=chave_natural, reverse=True)
        elif modo == ORDENS[2]:
            self.arquivos.sort(key=data)
        elif modo == ORDENS[3]:
            self.arquivos.sort(key=data, reverse=True)
        elif modo == ORDENS[4]:
            self.arquivos.sort(key=tamanho)
        elif modo == ORDENS[5]:
            self.arquivos.sort(key=tamanho, reverse=True)
        # "Manual": mantém como está
        if refiltrar:
            self.aplicar_filtro()

    def mover(self, delta):
        if self.busca.get().strip():
            self.status.config(text="Limpe a pesquisa para mudar a ordem manualmente.")
            return
        idxs = list(self.lista.curselection())
        if not idxs:
            self.status.config(text="Clique num arquivo da lista para movê-lo.")
            return
        if (delta < 0 and idxs[0] == 0) or (delta > 0 and idxs[-1] == len(self.arquivos) - 1):
            return
        for i in (idxs if delta < 0 else reversed(idxs)):
            j = i + delta
            self.arquivos[i], self.arquivos[j] = self.arquivos[j], self.arquivos[i]
        self.ordem.set(ORDENS[6])
        self.aplicar_filtro()
        for i in idxs:
            self.lista.selection_set(i + delta)
        self.lista.see(idxs[0] + delta)

    # --- busca
    def _busca_agendar(self, *_):
        if self._after_busca:
            self.after_cancel(self._after_busca)
        self._after_busca = self.after(250, self.aplicar_filtro)

    def aplicar_filtro(self):
        termo = normalizar(self.busca.get().strip())
        self.lista.delete(0, "end")
        self.visiveis = []
        if not termo:
            alvo = [(n, "") for n in self.arquivos]
        else:
            por_nome, por_texto = [], []
            for n in self.arquivos:
                if termo in normalizar(os.path.splitext(n)[0]):
                    por_nome.append((n, "nome"))
                elif any(termo in pg for pg in self.indice.get(n, [])):
                    por_texto.append((n, "texto"))
            alvo = por_nome + por_texto  # nome do arquivo primeiro
        for n, onde in alvo:
            self.visiveis.append(n)
            marca = f"   [{onde}]" if onde else ""
            self.lista.insert("end", f"{len(self.visiveis):>3}.  {n}{marca}")
        if termo:
            self.status.config(text=f"{len(self.visiveis)} resultado(s) para “{self.busca.get().strip()}”.")
            if self.visiveis:  # abre direto o primeiro resultado
                self.lista.selection_clear(0, "end")
                self.lista.selection_set(0)
                self.mostrar(self.visiveis[0])

    # --- pré-visualização
    def _ao_selecionar(self, _e=None):
        sel = self.lista.curselection()
        if sel:
            self.mostrar(self.visiveis[sel[0]])

    def fechar_doc(self):
        if self.doc is not None:
            self.doc.close()
        self.doc, self.doc_nome = None, None
        self.canvas.delete("all")
        self.lbl_pag.config(text="Pré-visualização")
        self.lbl_nome.config(text="")

    def mostrar(self, nome):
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
            self.pagina = self._primeira_pagina_com_termo(nome)
        self.desenhar()

    def _primeira_pagina_com_termo(self, nome):
        termo = normalizar(self.busca.get().strip())
        if termo:
            for i, pg in enumerate(self.indice.get(nome, [])):
                if termo in pg:
                    return i
        return 0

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
        termo = self.busca.get().strip()
        if termo:  # destaca em amarelo (só na tela, não altera o arquivo)
            for r in pg.search_for(termo):
                pg.add_highlight_annot(r)
        pix = pg.get_pixmap(matrix=fitz.Matrix(self.zoom, self.zoom))
        self._img = tk.PhotoImage(data=base64.b64encode(pix.tobytes("png")))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor="nw", image=self._img)
        self.canvas.config(scrollregion=(0, 0, pix.width, pix.height))
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.lbl_pag.config(text=f"Página {self.pagina + 1} / {len(self.doc)}")

    # --- impressão
    def iniciar(self, todos: bool):
        if self.rodando:
            return
        if todos:
            fila = list(self.arquivos)
        else:
            fila = [self.visiveis[i] for i in self.lista.curselection()]
        if not fila:
            messagebox.showwarning("Atenção", "Nenhum documento para imprimir.")
            return
        if not self.impressora.get():
            messagebox.showwarning("Atenção", "Escolha a impressora.")
            return
        frente_verso = self.lados.get() == LADOS[1]
        aviso = f"\n\nImpressão: {self.lados.get()}."
        if frente_verso and IS_WINDOWS:
            aviso += ("\nNo Windows, frente e verso vale para PDF e imagens; "
                      "Word/Excel seguem a configuração da própria impressora.")
        if not messagebox.askyesno(
            "Confirmar",
            f"Imprimir {len(fila)} documento(s) em '{self.impressora.get()}' "
            f"({self.copias.get()} cópia(s) cada)?{aviso}",
        ):
            return
        self.parar.clear()
        self.rodando = True
        for b in (self.btn_tudo, self.btn_sel):
            b.config(state="disabled")
        self.btn_parar.config(state="normal")
        threading.Thread(target=self.trabalho, args=(fila, frente_verso), daemon=True).start()

    def trabalho(self, fila, frente_verso=False):
        total = len(fila)
        erros = []
        self.after(0, lambda: self.barra.config(maximum=total, value=0))
        for i, nome in enumerate(fila, 1):
            if self.parar.is_set():
                break
            self.after(0, lambda i=i, n=nome: self.status.config(text=f"Imprimindo {i}/{total}: {n}"))
            try:
                imprimir_arquivo(os.path.join(self.pasta.get(), nome),
                                 self.impressora.get(), max(1, self.copias.get()), frente_verso)
            except Exception as e:
                erros.append((nome, str(e)))
            self.after(0, lambda i=i: self.barra.config(value=i))
            time.sleep(max(0.0, self.intervalo.get()))
        self.after(0, lambda: self.finalizar(erros, self.parar.is_set()))

    def finalizar(self, erros, interrompido):
        self.rodando = False
        for b in (self.btn_tudo, self.btn_sel):
            b.config(state="normal")
        self.btn_parar.config(state="disabled")
        self.status.config(text="Interrompido." if interrompido else "Concluído.")
        if erros:
            msg = "\n".join(f"• {n}: {e}" for n, e in erros[:15])
            messagebox.showwarning("Alguns arquivos falharam", msg)
        elif not interrompido:
            messagebox.showinfo("Pronto", "Todos os documentos foram enviados para a impressora.")


if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception:
        # Sem terminal, um erro seria invisível: grava em arquivo e avisa na tela.
        import traceback
        log = os.path.join(os.path.dirname(os.path.abspath(__file__)), "robo_erro.log")
        with open(log, "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        try:
            messagebox.showerror("Erro", f"O robô encontrou um erro. Detalhes salvos em:\n{log}")
        except Exception:
            pass
