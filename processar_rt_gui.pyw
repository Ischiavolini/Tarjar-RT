"""
processar_rt_gui.pyw — Interface gráfica para tarjamento de CPFs em PDFs RT SEG/SER
Execute com Python no Windows (duplo clique ou python processar_rt_gui.pyw)

Dependências (instalar uma vez):
    pip install pdfplumber pypdf reportlab pandas openpyxl
"""

import io
import re
import sys
import threading
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# ── Tamanho da tarja (fixo) ───────────────────────────────────────────────────
_PAD_TOP    =   1.55
_PAD_BOTTOM =   1.55
_PAD_LEFT   = 283.92
_PAD_RIGHT  = 406.64
# ─────────────────────────────────────────────────────────────────────────────

CPF_RE    = re.compile(r'^\d{3}\.\d{3}\.\d{3}-\d{2}$')
CNPJ_RE   = re.compile(r'\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}')
DIGITS_RE = re.compile(r'\D')
HEADER_CPF = {"16413842806"}
HEADER_Y   = 90


def digits(s): return DIGITS_RE.sub("", str(s))


# ── Lógica de processamento ───────────────────────────────────────────────────
def load_excel(path, log=None):
    import pandas as pd
    import unicodedata

    def _norm(s):
        s = str(s).strip().upper()
        s = "".join(c for c in unicodedata.normalize("NFKD", s)
                    if not unicodedata.combining(c))
        return s

    df = pd.read_excel(path, dtype=str)
    df.columns = [_norm(c) for c in df.columns]

    if log:
        log(f"  Colunas encontradas no Excel: {list(df.columns)}")

    # Tenta achar a coluna de tomador (aceita variações comuns)
    col_tomador = None
    for cand in ("TOMADOR", "TOMADORES", "POSTO", "POSTOS"):
        if cand in df.columns:
            col_tomador = cand
            break

    col_cnpj = None
    for cand in ("CNPJ", "CNPJ TOMADOR", "CNPJ DO TOMADOR"):
        if cand in df.columns:
            col_cnpj = cand
            break

    if col_tomador is None or col_cnpj is None:
        raise ValueError(
            f"Não encontrei as colunas TOMADOR e/ou CNPJ no Excel.\n"
            f"Colunas disponíveis: {list(df.columns)}\n"
            f"Renomeie as colunas do Excel para 'TOMADOR' e 'CNPJ', "
            f"ou adicione a variação ao código."
        )

    mapa = {}
    for _, row in df.iterrows():
        tomador = str(row[col_tomador]).strip()
        cnpj    = digits(str(row[col_cnpj]).strip())
        if tomador and tomador.lower() != "nan" and cnpj:
            mapa[tomador] = cnpj
    return mapa


def load_mapa_paginas(path):
    mapa = {}
    with open(path, encoding="utf-8") as f:
        for line in f:
            parts = line.strip().split("\t")
            if len(parts) < 3:
                continue
            d = digits(parts[0].strip())
            try:
                pagina = int(parts[2].strip())
            except ValueError:
                continue
            if len(d) == 11:
                mapa.setdefault(pagina, set()).add(d)
    return mapa


def get_tomadores_na_pagina(words):
    """
    Encontra TODAS as ocorrências de CNPJ de tomador na página — cabeçalho
    ('Tomador: CNPJ' / 'Tomador: Sem Tomador') e rodapé ('Total do Tomador CNPJ').
    Retorna lista de dicts {top, cnpj, value_words} ordenada por top.
    """
    achados = []
    n = len(words)
    for i, w in enumerate(words):
        txt = w["text"]

        # Cabeçalho — token único
        if "Tomador" in txt and ":" in txt and txt != "Tomador:" and "Total" not in txt:
            m = CNPJ_RE.search(txt)
            if m:
                achados.append({"top": w["top"], "cnpj": digits(m.group()),
                                "value_words": [w]})
                continue

        eh_total_do = (i >= 2 and words[i-2]["text"] == "Total"
                       and words[i-1]["text"] == "do")
        if txt.rstrip(":") == "Tomador" and not eh_total_do and (
                txt.endswith(":") or (i + 1 < n and words[i + 1]["text"] == ":")):
            j = i + 1
            if j < n and words[j]["text"] == ":":
                j += 1
            if j >= n:
                continue
            m = CNPJ_RE.search(words[j]["text"])
            if m:
                achados.append({"top": w["top"], "cnpj": digits(m.group()),
                                "value_words": [words[j]]})
                continue
            value_words = []
            k = j
            while k < n and abs(words[k]["top"] - w["top"]) < 2:
                if words[k]["text"] in ("Comp.",):
                    break
                value_words.append(words[k])
                k += 1
                if len(value_words) >= 3:
                    break
            if value_words:
                achados.append({"top": w["top"], "cnpj": None,
                                "value_words": value_words})
            continue

        # Rodapé: 'Total' 'do' 'Tomador' CNPJ
        if txt == "Total" and i + 3 < n:
            if words[i + 1]["text"] == "do" and words[i + 2]["text"].rstrip(":") == "Tomador":
                m = CNPJ_RE.search(words[i + 2]["text"])
                if not m:
                    m = CNPJ_RE.search(words[i + 3]["text"])
                    value_token = words[i + 3]
                else:
                    value_token = words[i + 2]
                if m:
                    achados.append({"top": w["top"], "cnpj": digits(m.group()),
                                    "value_words": [value_token]})

    vistos = set()
    unicos = []
    for item in achados:
        texto_valor = " ".join(vw["text"] for vw in item["value_words"])
        chave = (round(item["top"], 1), item["cnpj"], texto_valor)
        if chave not in vistos:
            vistos.add(chave)
            unicos.append(item)
    unicos.sort(key=lambda x: x["top"])
    return unicos


def cnpj_para_linha(tomadores_pagina, top_cpf):
    """Retorna o CNPJ do tomador vigente até a posição vertical do CPF."""
    cnpj_atual = None
    for item in tomadores_pagina:
        if item["top"] <= top_cpf:
            cnpj_atual = item["cnpj"]
        else:
            break
    return cnpj_atual


def visual_to_pdf_rect(x0v, topv, x1v, botv, pw_pdf, ph_pdf, rotation):
    if rotation == 0:
        return x0v, ph_pdf - botv, x1v, ph_pdf - topv
    elif rotation == 90:
        return topv, x0v, botv, x1v
    elif rotation == 180:
        return pw_pdf - x1v, topv, pw_pdf - x0v, botv
    elif rotation == 270:
        return ph_pdf - botv, pw_pdf - x1v, ph_pdf - topv, pw_pdf - x0v
    return x0v, ph_pdf - botv, x1v, ph_pdf - topv


def make_overlay(pw, ph, rects):
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.colors import black
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=(pw, ph))
    c.setFillColor(black)
    c.setStrokeColor(black)
    for x0, y0, x1, y1 in rects:
        c.rect(x0, y0, x1 - x0, y1 - y0, fill=1, stroke=0)
    c.save()
    buf.seek(0)
    return buf.read()


def find_files(pasta_posto):
    pares = []
    pdf_seg = [f for f in pasta_posto.glob("*.pdf")
               if re.search(r'\bRT\b', f.name, re.IGNORECASE)
               and re.search(r'\bSEG\b', f.name, re.IGNORECASE)
               and 'MAPA DE PAGINAS' not in f.name.upper()]
    pdf_ser = [f for f in pasta_posto.glob("*.pdf")
               if re.search(r'\bRT\b', f.name, re.IGNORECASE)
               and re.search(r'\bSER\b', f.name, re.IGNORECASE)
               and 'MAPA DE PAGINAS' not in f.name.upper()]
    txt_seg = [f for f in pasta_posto.glob("*.txt")
               if re.search(r'\bRT\b', f.name, re.IGNORECASE)
               and re.search(r'\bSEG\b', f.name, re.IGNORECASE)
               and 'MAPA DE PAGINAS' in f.name.upper()]
    txt_ser = [f for f in pasta_posto.glob("*.txt")
               if re.search(r'\bRT\b', f.name, re.IGNORECASE)
               and re.search(r'\bSER\b', f.name, re.IGNORECASE)
               and 'MAPA DE PAGINAS' in f.name.upper()]
    for pdf in pdf_seg:
        pares.append((pdf, txt_seg[0] if txt_seg else None, "SEG"))
    for pdf in pdf_ser:
        pares.append((pdf, txt_ser[0] if txt_ser else None, "SER"))
    return pares


def process_pdf(pdf_path, cnpj_posto, mapa_paginas, output_path, log):
    from pypdf import PdfReader, PdfWriter
    import pdfplumber

    reader = PdfReader(str(pdf_path))
    writer = PdfWriter()

    with pdfplumber.open(str(pdf_path)) as pdf:
        for idx, (pp, qp) in enumerate(zip(pdf.pages, reader.pages)):
            page_num = idx + 1
            rotation = qp.rotation
            mb       = qp.mediabox
            pw_pdf   = float(mb.width)
            ph_pdf   = float(mb.height)

            words = pp.extract_words(x_tolerance=1, y_tolerance=1,
                                     keep_blank_chars=False)
            tomadores_pagina = get_tomadores_na_pagina(words)
            cpfs_mapa        = mapa_paginas.get(page_num, set())

            rects_pdf = []
            n_mark = n_keep = 0

            for w in words:
                if not CPF_RE.match(w["text"]):
                    continue
                d = digits(w["text"])
                if d in HEADER_CPF or w["top"] < HEADER_Y:
                    continue
                if d in cpfs_mapa:
                    n_keep += 1
                    continue
                n_mark += 1
                vx0  = w["x0"] - _PAD_LEFT
                vx1  = w["x1"] + _PAD_RIGHT
                vtop = w["top"]    - _PAD_TOP
                vbot = w["bottom"] + _PAD_BOTTOM
                rx0, ry0, rx1, ry1 = visual_to_pdf_rect(
                    vx0, vtop, vx1, vbot, pw_pdf, ph_pdf, rotation)
                rects_pdf.append((rx0, ry0, rx1, ry1))

            # Tarja o próprio CNPJ/texto do tomador quando não bater
            n_tom_mark = n_tom_keep = 0
            for item in tomadores_pagina:
                bate = (item["cnpj"] == cnpj_posto) if item["cnpj"] else False
                if bate:
                    n_tom_keep += 1
                    continue
                n_tom_mark += 1
                for vw in item["value_words"]:
                    vx0  = vw["x0"]
                    vx1  = vw["x1"]
                    vtop = vw["top"]    - _PAD_TOP
                    vbot = vw["bottom"] + _PAD_BOTTOM
                    rx0, ry0, rx1, ry1 = visual_to_pdf_rect(
                        vx0, vtop, vx1, vbot, pw_pdf, ph_pdf, rotation)
                    rects_pdf.append((rx0, ry0, rx1, ry1))

            if rects_pdf:
                overlay = make_overlay(pw_pdf, ph_pdf, rects_pdf)
                from pypdf import PdfReader as PR
                ov_page = PR(io.BytesIO(overlay)).pages[0]
                qp.merge_page(ov_page)

            writer.add_page(qp)
            tomadores_str = ", ".join(
                (c["cnpj"] or "SEM_TOMADOR") for c in tomadores_pagina
            ) or "NENHUM"
            log(f"    pág {page_num}: tomadores=[{tomadores_str}] | "
                f"{n_mark} CPFs tarjados, {n_keep} livres | "
                f"{n_tom_mark} CNPJs tomador tarjados, {n_tom_keep} mantidos")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = output_path.with_suffix(".tmp.pdf")
    with open(tmp_path, "wb") as f:
        writer.write(f)

    log(f"    → Convertendo para PDF-imagem (texto incopiável)...")
    _pdf_to_image_pdf(tmp_path, output_path, log)
    tmp_path.unlink()
    log(f"    → Salvo: {output_path.name}")


def _pdf_to_image_pdf(input_path, output_path, log=None, dpi=200):
    """Converte cada página em imagem e remonta como PDF sem texto selecionável."""
    from pdf2image import convert_from_path
    from pypdf import PdfWriter as PW, PdfReader as PR
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.utils import ImageReader
    import io

    imgs = convert_from_path(str(input_path), dpi=dpi)
    writer = PW()

    for i, img in enumerate(imgs):
        img_w_px, img_h_px = img.size
        pg_w_pt = img_w_px * 72.0 / dpi
        pg_h_pt = img_h_px * 72.0 / dpi

        img_buf = io.BytesIO()
        img.save(img_buf, format="JPEG", quality=95)
        img_buf.seek(0)

        buf = io.BytesIO()
        c = rl_canvas.Canvas(buf, pagesize=(pg_w_pt, pg_h_pt))
        c.drawImage(ImageReader(img_buf), 0, 0, width=pg_w_pt, height=pg_h_pt)
        c.showPage()
        c.save()
        buf.seek(0)
        writer.add_page(PR(buf).pages[0])

    with open(output_path, "wb") as f:
        writer.write(f)


def run_processing(pasta_raiz, excel_path, log, on_done):
    try:
        log("Carregando Excel...")
        mapa_excel = load_excel(excel_path, log)
        log(f"  {len(mapa_excel)} postos carregados\n")

        subpastas = sorted([p for p in Path(pasta_raiz).iterdir() if p.is_dir()])
        total_pdfs = total_erros = 0

        for pasta_posto in subpastas:
            nome_posto = pasta_posto.name
            log(f"{'='*50}")
            log(f"Posto: {nome_posto}")

            if nome_posto not in mapa_excel:
                log(f"  ⚠ Não encontrado no Excel — pulando\n")
                continue

            cnpj_posto = mapa_excel[nome_posto]
            log(f"  CNPJ esperado: {cnpj_posto}")

            pares = find_files(pasta_posto)
            if not pares:
                log(f"  ⚠ Nenhum PDF RT SEG/SER encontrado — pulando\n")
                continue

            for pdf_path, mapa_path, tipo in pares:
                log(f"\n  [{tipo}] {pdf_path.name}")
                if mapa_path:
                    mapa_paginas = load_mapa_paginas(mapa_path)
                    n = sum(len(v) for v in mapa_paginas.values())
                    log(f"  Mapa: {mapa_path.name} ({n} CPFs)")
                else:
                    log(f"  ⚠ Mapa não encontrado")
                    mapa_paginas = {}

                output_path = pasta_posto / "resultado" / (pdf_path.stem + "_redacted.pdf")
                try:
                    process_pdf(pdf_path, cnpj_posto, mapa_paginas, output_path, log)
                    total_pdfs += 1
                except Exception as e:
                    log(f"  ERRO: {e}")
                    total_erros += 1

            log("")

        log(f"{'='*50}")
        log(f"✓ Concluído: {total_pdfs} PDFs processados, {total_erros} erros")
        on_done(total_erros == 0)

    except Exception as e:
        log(f"\nERRO GERAL: {e}")
        on_done(False)


# ── Interface Gráfica ─────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Tarjamento de CPFs — RT SEG/SER")
        self.geometry("700x580")
        self.resizable(False, False)
        self.configure(bg="#f0f0f0")
        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 16, "pady": 6}

        # ── Título ──
        tk.Label(self, text="Tarjamento de CPFs — RT SEG / SER",
                 font=("Segoe UI", 14, "bold"), bg="#f0f0f0",
                 fg="#1a1a2e").pack(pady=(18, 4))
        tk.Label(self, text="Selecione a pasta dos postos e o Excel com tomadores",
                 font=("Segoe UI", 9), bg="#f0f0f0", fg="#555").pack(pady=(0, 12))

        # ── Input 1: Pasta dos postos ──
        frame1 = tk.LabelFrame(self, text=" Pasta dos Postos (Input 1) ",
                                font=("Segoe UI", 9, "bold"),
                                bg="#f0f0f0", fg="#333", padx=10, pady=8)
        frame1.pack(fill="x", **pad)

        self.pasta_var = tk.StringVar()
        tk.Entry(frame1, textvariable=self.pasta_var, width=60,
                 font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))
        tk.Button(frame1, text="Procurar...", command=self._escolher_pasta,
                  font=("Segoe UI", 9), bg="#4a90d9", fg="white",
                  relief="flat", padx=10, cursor="hand2").pack(side="left")

        # ── Input 2: Excel ──
        frame2 = tk.LabelFrame(self, text=" Excel de Tomadores (Input 2) ",
                                font=("Segoe UI", 9, "bold"),
                                bg="#f0f0f0", fg="#333", padx=10, pady=8)
        frame2.pack(fill="x", **pad)

        self.excel_var = tk.StringVar()
        tk.Entry(frame2, textvariable=self.excel_var, width=60,
                 font=("Segoe UI", 9)).pack(side="left", padx=(0, 8))
        tk.Button(frame2, text="Procurar...", command=self._escolher_excel,
                  font=("Segoe UI", 9), bg="#4a90d9", fg="white",
                  relief="flat", padx=10, cursor="hand2").pack(side="left")

        # ── Botão processar ──
        self.btn_processar = tk.Button(
            self, text="▶  PROCESSAR", command=self._iniciar,
            font=("Segoe UI", 11, "bold"), bg="#27ae60", fg="white",
            relief="flat", padx=20, pady=8, cursor="hand2")
        self.btn_processar.pack(pady=(8, 4))

        # ── Barra de progresso ──
        self.progress = ttk.Progressbar(self, mode="indeterminate", length=500)
        self.progress.pack(pady=(0, 6))

        # ── Log ──
        log_frame = tk.LabelFrame(self, text=" Log de execução ",
                                   font=("Segoe UI", 9, "bold"),
                                   bg="#f0f0f0", fg="#333", padx=6, pady=6)
        log_frame.pack(fill="both", expand=True, padx=16, pady=(0, 16))

        self.log_text = tk.Text(log_frame, height=14, font=("Consolas", 8),
                                bg="#1e1e1e", fg="#d4d4d4",
                                relief="flat", state="disabled",
                                wrap="none")
        scrollbar = tk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(fill="both", expand=True)

    def _escolher_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta raiz dos postos")
        if pasta:
            self.pasta_var.set(pasta)

    def _escolher_excel(self):
        excel = filedialog.askopenfilename(
            title="Selecione o Excel de tomadores",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if excel:
            self.excel_var.set(excel)

    def _log(self, msg):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _iniciar(self):
        pasta = self.pasta_var.get().strip()
        excel = self.excel_var.get().strip()

        if not pasta:
            messagebox.showwarning("Atenção", "Selecione a pasta dos postos.")
            return
        if not excel:
            messagebox.showwarning("Atenção", "Selecione o arquivo Excel.")
            return
        if not Path(pasta).exists():
            messagebox.showerror("Erro", f"Pasta não encontrada:\n{pasta}")
            return
        if not Path(excel).exists():
            messagebox.showerror("Erro", f"Excel não encontrado:\n{excel}")
            return

        # Limpa log e desabilita botão
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.btn_processar.configure(state="disabled", text="Processando...")
        self.progress.start(10)

        def on_done(sucesso):
            self.progress.stop()
            self.btn_processar.configure(state="normal", text="▶  PROCESSAR")
            if sucesso:
                messagebox.showinfo("Concluído",
                    "Processamento finalizado com sucesso!\n"
                    "Os PDFs redacted estão na pasta 'resultado' de cada posto.")
            else:
                messagebox.showwarning("Concluído com avisos",
                    "Processamento finalizado com erros.\nVerifique o log.")

        threading.Thread(
            target=run_processing,
            args=(pasta, excel, self._log, on_done),
            daemon=True
        ).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
