"""
Utilitários para consolidação, nomeação e pareamento de documentos originais (PDF)
com suas respectivas traduções (.docx) na pasta da família.
"""

from __future__ import annotations

import re
import shutil
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

import fitz

from nomear_certidoes_ocr import fatiar_pdf_unico

PASTAS_ORIGINAIS = {"originais", "traducao_analise_processual"}
MAX_ARQUIVOS_POR_LOTE = 15


def _normalizar_chave(texto: str) -> str:
    """Remove acentos, colapsa espaços e converte para maiúsculas."""
    decomp = unicodedata.normalize("NFKD", texto)
    sem_acentos = "".join(c for c in decomp if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", sem_acentos).strip().upper()


def _extrair_prefixo(stem_norm: str) -> str:
    m = re.match(r"^(CNN|CN|CC|CO|PR)\b", stem_norm)
    return m.group(1) if m else ""


def localizar_subpastas_originais(pasta_familia: Path) -> list[Path]:
    """Retorna subpastas de originais ('originais' ou 'TRADUCAO_ANALISE_processual')."""
    if not pasta_familia.exists():
        return []
    return [
        p
        for p in sorted(pasta_familia.iterdir())
        if p.is_dir() and p.name.lower() in PASTAS_ORIGINAIS
    ]


def consolidar_e_nomear_originais(pasta_familia: Path) -> list[Path]:
    """
    Junta os PDFs das subpastas de originais em um único PDF temporário,
    executa o fatiamento/nomeação via nomear_certidoes_ocr.fatiar_pdf_unico
    salvando os PDFs nomeados diretamente em `pasta_familia`.
    """
    subpastas = localizar_subpastas_originais(pasta_familia)
    if not subpastas:
        return []

    pdfs_originais: list[Path] = []
    for sub in subpastas:
        for f in sorted(sub.rglob("*.pdf"), key=lambda x: x.name.lower()):
            if f.is_file() and not f.name.startswith("~$") and not f.name.startswith("."):
                pdfs_originais.append(f)

    if not pdfs_originais:
        return []

    pdfs_validos: list[Path] = []

    for pdf in pdfs_originais:
        try:
            with fitz.open(pdf) as src:
                if src.is_encrypted and not src.authenticate(""):
                    print(f"  [AVISO] PDF protegido por senha ignorado: {pdf.name}")
                    continue
                if len(src) == 0:
                    print(f"  [AVISO] PDF vazio ignorado: {pdf.name}")
                    continue
        except Exception as exc:
            print(f"  [AVISO] PDF inválido/corrompido ignorado ({pdf.name}): {exc}")
            continue

        pdfs_validos.append(pdf)

    if not pdfs_validos:
        return []

    lotes_pdfs = [
        pdfs_validos[i : i + MAX_ARQUIVOS_POR_LOTE]
        for i in range(0, len(pdfs_validos), MAX_ARQUIVOS_POR_LOTE)
    ]

    pdfs_antes = {p.resolve() for p in pasta_familia.glob("*.pdf")}

    for idx_lote, lote in enumerate(lotes_pdfs, start=1):
        tmp_pdf = pasta_familia / f"_originais_consolidado_tmp_{idx_lote}.pdf"
        doc_consolidado = fitz.open()
        try:
            for pdf in lote:
                with fitz.open(pdf) as src:
                    doc_consolidado.insert_pdf(src)
            doc_consolidado.save(tmp_pdf)
        finally:
            doc_consolidado.close()

        try:
            if len(lotes_pdfs) > 1:
                print(
                    f"  [+] Processando lote {idx_lote}/{len(lotes_pdfs)} de originais ({len(lote)} arquivo(s))..."
                )
            fatiar_pdf_unico(tmp_pdf, destino_dir=pasta_familia)
        finally:
            if tmp_pdf.exists():
                tmp_pdf.unlink()

    # Remove as subpastas originais após fatiamento bem-sucedido
    for sub in subpastas:
        if sub.exists():
            shutil.rmtree(sub)

    pdfs_depois = {p.resolve() for p in pasta_familia.glob("*.pdf")}
    novos_pdfs = sorted(pdfs_depois - pdfs_antes, key=lambda p: p.name.lower())
    return novos_pdfs


def parear_originais_e_traducoes(
    pasta_familia: Path,
    threshold_similaridade: float = 0.85,
) -> tuple[list[tuple[Path, Path | None]], list[Path]]:
    """
    Pareia arquivos .docx da pasta da família com seus respectivos .pdf originais.
    Retorna:
      - lista de (docx_path, pdf_path | None)
      - lista de pdfs que não tiveram par correspondente
    """
    docx_files = sorted(
        [
            f
            for f in pasta_familia.glob("*.docx")
            if f.is_file() and not f.name.startswith("~$")
        ],
        key=lambda p: p.name.lower(),
    )
    pdf_files = sorted(
        [
            f
            for f in pasta_familia.glob("*.pdf")
            if f.is_file()
            and not f.name.startswith("~$")
            and not f.name.upper().startswith("ORIGINAIS ")
            and f.name != "_originais_consolidado_tmp.pdf"
        ],
        key=lambda p: p.name.lower(),
    )

    pdfs_disponiveis = list(pdf_files)
    mapa_exato = {_normalizar_chave(p.stem): p for p in pdfs_disponiveis}

    pares: list[tuple[Path, Path | None]] = []

    for docx in docx_files:
        chave_docx = _normalizar_chave(docx.stem)
        pdf_match = mapa_exato.pop(chave_docx, None)

        if pdf_match is not None:
            pdfs_disponiveis.remove(pdf_match)
            pares.append((docx, pdf_match))
            continue

        # Fallback por similaridade exigindo mesmo prefixo
        pref_docx = _extrair_prefixo(chave_docx)
        melhor_pdf = None
        melhor_score = 0.0

        for cand in pdfs_disponiveis:
            chave_pdf = _normalizar_chave(cand.stem)
            if pref_docx and _extrair_prefixo(chave_pdf) != pref_docx:
                continue
            score = SequenceMatcher(None, chave_docx, chave_pdf).ratio()
            if score > melhor_score:
                melhor_score = score
                melhor_pdf = cand

        if melhor_pdf is not None and melhor_score >= threshold_similaridade:
            pdfs_disponiveis.remove(melhor_pdf)
            mapa_exato.pop(_normalizar_chave(melhor_pdf.stem), None)
            pares.append((docx, melhor_pdf))
        else:
            pares.append((docx, None))

    return pares, pdfs_disponiveis
