"""
Formata arquivos CNN (*.docx) em ./divididos (ou pasta informada),
aplicando negrito ao nome (e eventuais variações) de quem está sendo pesquisado,
conforme o nome do documento.
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import pythoncom

from formatacao_aplicador import _formatar_ocorrencias
from formatacao_config import ENTRADA_DIR
from formatacao_leitor_word import (
    abrir_documento,
    abrir_word,
    iter_docx_files,
    localizar_faixa_corpo,
)


def extrair_nomes_cnn(nome_arquivo: str) -> list[str]:
    """
    Extrai o(s) nome(s) pesquisado(s) a partir do nome do arquivo CNN.
    Suporta variações separadas por vírgula, ponto e vírgula, barra ou ' e ' / ' o '.
    Ex.: 'CNN JOAO DA SILVA.docx' -> ['JOAO DA SILVA']
    """
    stem = Path(nome_arquivo).stem.strip()
    corpo = re.sub(r"^CNN[\s_\-\.]*", "", stem, flags=re.IGNORECASE).strip()
    if not corpo:
        return []

    partes = re.split(r"\s*[,;/]\s*|\s+(?:e|ou|o)\s+", corpo, flags=re.IGNORECASE)
    nomes = [p.strip() for p in partes if p and p.strip()]
    return nomes


def formatar_arquivo_cnn(word, arquivo: Path) -> bool:
    """
    Abre um arquivo CNN .docx via Word COM e aplica negrito em todas as
    ocorrências do(s) nome(s) pesquisado(s) no corpo do documento.
    """
    nomes = extrair_nomes_cnn(arquivo.name)
    if not nomes:
        print(f"  [!] Não foi possível extrair nome de: {arquivo.name}")
        return False

    doc = None
    try:
        doc = abrir_documento(word, arquivo, read_only=False)
        faixa = localizar_faixa_corpo(doc)
        corpo_range = doc.Range(faixa["start_char"], faixa["end_char"])

        total_aplicado = 0
        for nome in nomes:
            # Preserva o texto original encontrado no documento, aplicando apenas negrito
            rng = corpo_range.Duplicate
            find = rng.Find
            search_end = rng.End
            find.ClearFormatting()
            find.Text = nome
            find.MatchCase = False
            find.MatchWholeWord = False
            find.Forward = True
            find.Wrap = 0

            while find.Execute():
                if rng.Start >= search_end:
                    break
                rng.Font.Bold = True
                total_aplicado += 1
                rng.Collapse(0)
                rng.End = search_end

        doc.Save()
        print(f"  [V] {arquivo.name}: negrito aplicado em {total_aplicado} ocorrência(s) ({', '.join(nomes)})")
        return True
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Aplica negrito ao nome pesquisado em arquivos CNN .docx."
    )
    parser.add_argument(
        "--entrada",
        type=str,
        default=str(ENTRADA_DIR),
        help="Pasta raiz com os lotes em .docx (padrão: ./divididos).",
    )
    parser.add_argument(
        "--lote",
        type=str,
        default=None,
        help="Subpasta específica dentro da pasta de entrada.",
    )
    args = parser.parse_args()

    base = Path(args.entrada).resolve()
    alvo = (base / args.lote).resolve() if args.lote else base

    if not alvo.exists():
        raise FileNotFoundError(f"Pasta não encontrada: {alvo}")

    cnns = [
        f
        for f in iter_docx_files(alvo)
        if re.match(r"^CNN\b", f.stem.strip(), flags=re.IGNORECASE)
    ]

    if not cnns:
        print(f"Nenhum arquivo CNN encontrado em: {alvo}")
        return

    print(f"Formatando {len(cnns)} arquivo(s) CNN em: {alvo}")

    pythoncom.CoInitialize()
    word = None
    erros = 0
    try:
        word = abrir_word()
        for cnn in cnns:
            try:
                formatar_arquivo_cnn(word, cnn)
            except Exception as exc:
                erros += 1
                print(f"  [ERRO] {cnn.name}: {exc}")
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    raise SystemExit(1 if erros else 0)


if __name__ == "__main__":
    main()
