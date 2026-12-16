import argparse
import json
import shutil
import subprocess
import re
import fitz
import pythoncom
from pathlib import Path

from originais_utils import (
    consolidar_e_nomear_originais,
    parear_originais_e_traducoes,
)

from formatacao_config import ENTRADA_DIR, SAIDA_DIR, DEBUG_DIR
from formatacao_ia import (
    analisar_documento,
    revisar_formatacao_decision,
    corrigir_pontual_thinking,
)
from formatacao_leitor_word import (
    abrir_word,
    abrir_documento,
    extrair_paragrafos_corpo,
    extrair_estado_formatacao_corpo,
    localizar_faixa_corpo,
    iter_docx_files,
)
from formatacao_aplicador import (
    resetar_formatacao_range,
    aplicar_segmentos,
    aplicar_formatacoes_gerais,
    aplicar_destaque_amarelo,
    replace_final_date,
)
from conferencia_dados_ia import conferir_dados_original_vs_traducao

MAX_CICLOS_REVISAO = 2


def deve_ignorar_formatacao(nome_arquivo: str) -> bool:
    stem = Path(nome_arquivo).stem.upper().strip()
    return bool(
        re.match(r"^(PR|CNN)([\s_\-\.\d]|\b|$)", stem, flags=re.IGNORECASE)
        or stem.startswith("CNN")
    )


def identificar_tipo_pelo_nome(nome_arquivo: str) -> str:
    stem = Path(nome_arquivo).stem.upper().strip()

    if re.match(r"^CN\b", stem):
        return "nascimento"

    if re.match(r"^CC\b", stem):
        return "casamento"

    if re.match(r"^CO\b", stem):
        return "obito"

    return "desconhecido"


def extrair_nomes_arquivo(nome_arquivo: str):
    tipo = identificar_tipo_pelo_nome(nome_arquivo)
    stem = Path(nome_arquivo).stem.strip()

    if tipo == "nascimento":
        return [re.sub(r"^CN\s+", "", stem, flags=re.IGNORECASE).strip()]

    if tipo == "casamento":
        nomes = re.sub(r"^CC\s+", "", stem, flags=re.IGNORECASE)

        return [
            nome.strip() for nome in re.split(r"\s+e\s+", nomes, flags=re.IGNORECASE)
        ]

    if tipo == "obito":
        return [re.sub(r"^CO\s+", "", stem, flags=re.IGNORECASE).strip()]

    return []


def criar_pastas(base_saida: Path, base_debug: Path) -> None:
    base_saida.mkdir(parents=True, exist_ok=True)
    base_debug.mkdir(parents=True, exist_ok=True)


def limpar_arquivos_processados(entrada_base: Path) -> None:
    """
    Remove todo o conteúdo de ENTRADA_DIR, preservando apenas .gitkeep.
    """
    if not entrada_base.exists():
        return

    for item in entrada_base.iterdir():
        if item.name == ".gitkeep":
            continue

        if item.is_dir():
            shutil.rmtree(item)
        else:
            item.unlink()


def caminho_saida(
    arquivo_entrada: Path,
    entrada_base: Path,
    saida_base: Path,
) -> Path:
    rel = arquivo_entrada.relative_to(entrada_base)
    destino_dir = saida_base / rel.parent
    destino_dir.mkdir(parents=True, exist_ok=True)
    return destino_dir / f"{arquivo_entrada.stem}.docx"


def caminho_saida_sem_formatacao(
    arquivo_entrada: Path,
    entrada_base: Path,
    saida_base: Path,
) -> Path:
    rel = arquivo_entrada.relative_to(entrada_base)
    destino_dir = saida_base / rel.parent
    destino_dir.mkdir(parents=True, exist_ok=True)
    return destino_dir / f"{arquivo_entrada.stem} _sem_formatacao.docx"


def caminho_saida_revisar(
    arquivo_entrada: Path,
    entrada_base: Path,
    saida_base: Path,
) -> Path:
    rel = arquivo_entrada.relative_to(entrada_base)
    destino_dir = saida_base / rel.parent
    destino_dir.mkdir(parents=True, exist_ok=True)
    return destino_dir / f"{arquivo_entrada.stem} _revisar.docx"


def caminho_saida_concluidos(
    arquivo_entrada: Path,
    entrada_base: Path,
    saida_base: Path,
) -> Path:
    rel = arquivo_entrada.relative_to(entrada_base)
    destino_dir = saida_base / rel.parent / "concluidos"
    destino_dir.mkdir(parents=True, exist_ok=True)
    return destino_dir / f"{arquivo_entrada.stem}.docx"


def caminho_debug(
    arquivo_entrada: Path,
    entrada_base: Path,
    debug_base: Path,
) -> Path:
    rel = arquivo_entrada.relative_to(entrada_base)
    destino_dir = debug_base / rel.parent
    destino_dir.mkdir(parents=True, exist_ok=True)
    return destino_dir / f"{arquivo_entrada.stem}.json"


def salvar_saida_nao_formatada(
    arquivo_origem: Path,
    out_fallback: Path,
) -> None:
    if out_fallback.exists():
        out_fallback.unlink()
    shutil.copy2(arquivo_origem, out_fallback)

    base_dir = Path(__file__).resolve().parent
    for nome_bat in (
        "00 retraduzir_erros_de_formatacao.bat",
        "00 finalizar_fluxo_completo.bat",
    ):
        bat_path = base_dir / nome_bat
        if bat_path.exists():
            subprocess.run(["attrib", "-h", str(bat_path)], check=False)


def processar_arquivo(
    word,
    arquivo: Path,
    entrada_base: Path,
    saida_base: Path,
    debug_base: Path,
    pdf_original: Path | None = None,
) -> dict:
    """
    Processa um arquivo .docx e retorna metadados de resultado:
    {"status": "aprovado" | "revisar" | "concluido", "pdf_original": Path | None}
    """
    out_path = caminho_saida(arquivo, entrada_base, saida_base)
    out_revisar = caminho_saida_revisar(arquivo, entrada_base, saida_base)
    out_fallback = caminho_saida_sem_formatacao(arquivo, entrada_base, saida_base)
    debug_path = caminho_debug(arquivo, entrada_base, debug_base)

    for p in (out_path, out_revisar, out_fallback):
        if p.exists():
            p.unlink()

    if deve_ignorar_formatacao(arquivo.name):
        print(f"\n========== {arquivo.name} ==========")
        if pdf_original is None:
            print(f"Prefixo PR/CNN sem original pareado: copiando para {out_path.name}")
            shutil.copy2(arquivo, out_path)
            return {"status": "aprovado", "pdf_original": None}

        doc = None
        try:
            doc = abrir_documento(word, arquivo, read_only=False)
            faixa = localizar_faixa_corpo(doc)
            corpo_range = doc.Range(faixa["start_char"], faixa["end_char"])
            paragrafos = extrair_paragrafos_corpo(doc)

            print("Conferindo dados (Original PDF vs Tradução)...")
            conf = conferir_dados_original_vs_traducao(pdf_original, paragrafos)
            if conf["aprovado"]:
                out_concluido = caminho_saida_concluidos(arquivo, entrada_base, saida_base)
                doc.SaveAs2(str(out_concluido), FileFormat=16)
                print(f"OK (concluido): {out_concluido.name}")
                return {"status": "concluido", "pdf_original": pdf_original}
            else:
                trechos = [d["trecho_traducao"] for d in conf["divergencias"] if d.get("trecho_traducao")]
                aplicar_destaque_amarelo(doc, trechos, corpo_range=corpo_range)
                doc.SaveAs2(str(out_revisar), FileFormat=16)
                print(f"REVISAR DADOS (amarelo aplicado): {out_revisar.name}")
                return {"status": "revisar", "pdf_original": pdf_original}
        except Exception:
            salvar_saida_nao_formatada(arquivo, out_fallback)
            print(f"FALHA em PR/CNN: {arquivo.name} -> salvo sem formatação em {out_fallback.name}")
            raise
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass

    doc = None

    try:
        doc = abrir_documento(word, arquivo, read_only=False)
        tipo_certidao = identificar_tipo_pelo_nome(arquivo.name)

        faixa = localizar_faixa_corpo(doc)
        corpo_range = doc.Range(faixa["start_char"], faixa["end_char"])

        resetar_formatacao_range(corpo_range)

        paragrafos = extrair_paragrafos_corpo(doc)

        texto_extraido = "\n\n".join(f"[{p['id']}]\n{p['text']}" for p in paragrafos)
        (debug_base / f"{arquivo.stem}_extraido.txt").write_text(
            texto_extraido,
            encoding="utf-8",
        )

        print(f"\n========== {arquivo.name} ==========")

        tem_divergencia_dados = False
        if pdf_original is not None:
            print("Conferindo dados (Original PDF vs Tradução)...")
            conf = conferir_dados_original_vs_traducao(pdf_original, paragrafos)
            if not conf["aprovado"]:
                tem_divergencia_dados = True
                trechos = [d["trecho_traducao"] for d in conf["divergencias"] if d.get("trecho_traducao")]
                aplicar_destaque_amarelo(doc, trechos, corpo_range=corpo_range)
                print(f"  [!] {len(trechos)} divergência(s) destacada(s) em amarelo.")

        analise = analisar_documento(
            paragrafos,
            debug_base=debug_base,
            nome_documento=arquivo.stem,
            tipo_certidao=tipo_certidao,
        )

        # debug
        debug_path.write_text(
            json.dumps(analise, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

        nomes_registrado = extrair_nomes_arquivo(arquivo.name)

        aplicar_formatacoes_gerais(
            doc,
            nomes_registrado=nomes_registrado,
            corpo_range=corpo_range,
        )

        aplicar_segmentos(doc, analise["segments"])

        precisa_revisar_formatacao = False
        sugestoes_anteriores = set()

        for ciclo in range(1, MAX_CICLOS_REVISAO + 1):
            estado = extrair_estado_formatacao_corpo(doc)
            revisao = revisar_formatacao_decision(estado, tipo_certidao)
            decisao = revisao.get("decisao", "SINALIZAR_REVISAO")
            print(f"  [Decision ciclo {ciclo}] {decisao}: {revisao.get('motivo', '')}")

            if decisao == "APROVAR":
                break

            if decisao == "SINALIZAR_REVISAO" or ciclo == MAX_CICLOS_REVISAO:
                precisa_revisar_formatacao = True
                break

            # REFAZER_PONTUAL -> aciona Thinking apenas nos parágrafos problemáticos
            ids_prob = {p["paragrafo_id"] for p in revisao.get("problemas", [])}
            paragrafos_prob = [p for p in paragrafos if p["id"] in ids_prob] or paragrafos
            correcao = corrigir_pontual_thinking(
                paragrafos_prob, revisao.get("problemas", []), tipo_certidao
            )
            novas_chaves = {
                (s["paragraph"], s["start"], s["end"], s["role"])
                for s in correcao.get("segments", [])
            }
            if not novas_chaves or novas_chaves.issubset(sugestoes_anteriores):
                precisa_revisar_formatacao = True
                break

            sugestoes_anteriores.update(novas_chaves)
            aplicar_segmentos(doc, correcao["segments"])

        replace_final_date(doc)

        destino_final = (
            out_revisar
            if (tem_divergencia_dados or precisa_revisar_formatacao)
            else out_path
        )
        doc.SaveAs2(str(destino_final), FileFormat=16)

        if out_fallback.exists():
            out_fallback.unlink()

        status = "revisar" if (tem_divergencia_dados or precisa_revisar_formatacao) else "aprovado"
        print(f"OK ({status}): {destino_final.name}")
        return {"status": status, "pdf_original": pdf_original}

    except Exception:
        salvar_saida_nao_formatada(arquivo, out_fallback)
        print(f"FALHA: {arquivo.name} -> salvo sem formatação em {out_fallback.name}")
        raise

    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass


def resolver_pastas(entrada_raiz: Path, lote: str | None) -> tuple[Path, Path]:
    """
    entrada_raiz: ./divididos
    lote: nome da subpasta dentro de ./divididos, por exemplo "lote_001"
    """
    entrada_raiz = entrada_raiz.resolve()

    if lote:
        entrada_trabalho = (entrada_raiz / lote).resolve()
        try:
            entrada_trabalho.relative_to(entrada_raiz)
        except ValueError as exc:
            raise ValueError(
                f"O lote '{lote}' precisa estar dentro de: {entrada_raiz}"
            ) from exc

        if not entrada_trabalho.exists():
            raise FileNotFoundError(f"Pasta do lote não encontrada: {entrada_trabalho}")

        return entrada_raiz, entrada_trabalho

    if not entrada_raiz.exists():
        raise FileNotFoundError(f"Pasta de entrada não encontrada: {entrada_raiz}")

    return entrada_raiz, entrada_raiz


def nome_pasta_processando(entrada_trabalho: Path, arquivos: list[Path]) -> str:
    if not arquivos:
        return entrada_trabalho.name

    pastas_relativas = {
        arquivo.parent.relative_to(entrada_trabalho)
        for arquivo in arquivos
        if arquivo.parent != entrada_trabalho
    }

    if not pastas_relativas:
        return entrada_trabalho.name

    if len(pastas_relativas) == 1:
        rel = next(iter(pastas_relativas))
        return str(rel)

    nomes_topo = sorted(
        {
            rel.parts[0] if rel.parts else entrada_trabalho.name
            for rel in pastas_relativas
        }
    )

    return ", ".join(nomes_topo)


def main():
    parser = argparse.ArgumentParser(
        description="Formata certidões .docx com apoio de IA e salva em outra pasta."
    )

    parser.add_argument(
        "--entrada",
        type=str,
        default=str(ENTRADA_DIR),
        help="Pasta raiz com os lotes em .docx.",
    )

    parser.add_argument(
        "--lote",
        type=str,
        default=None,
        help="Nome da subpasta dentro da pasta de entrada.",
    )

    parser.add_argument(
        "--saida",
        type=str,
        default=str(SAIDA_DIR),
        help="Pasta de saída dos documentos formatados.",
    )

    parser.add_argument(
        "--debug",
        type=str,
        default=str(DEBUG_DIR),
        help="Pasta para salvar o JSON bruto da IA.",
    )

    parser.add_argument(
        "--arquivo",
        type=str,
        default=None,
        help="Processa apenas um arquivo específico.",
    )

    parser.add_argument(
        "--limpar-lote",
        action="store_true",
        help="Remove a pasta do lote ao final, se tudo terminar sem erro.",
    )

    args = parser.parse_args()

    entrada_raiz, entrada_trabalho = resolver_pastas(Path(args.entrada), args.lote)
    saida_base = Path(args.saida).resolve()
    debug_base = Path(args.debug).resolve()

    criar_pastas(saida_base, debug_base)

    pythoncom.CoInitialize()
    word = None
    erros = 0

    total_processadas = 0
    total_arquivos = 0

    try:
        word = abrir_word()

        if args.arquivo:
            arquivo = Path(args.arquivo).resolve()

            if not arquivo.exists():
                raise FileNotFoundError(f"Arquivo não encontrado: {arquivo}")

            try:
                arquivo.relative_to(entrada_trabalho)
            except ValueError as exc:
                raise ValueError(
                    f"O arquivo '{arquivo}' precisa estar dentro de: {entrada_trabalho}"
                ) from exc

            print(f"Processando: {arquivo.parent.name}")
            print()

            processar_arquivo(
                word,
                arquivo,
                entrada_raiz,
                saida_base,
                debug_base,
            )

            total_processadas = 1
            total_arquivos = 1

        else:
            arquivos = list(iter_docx_files(entrada_trabalho))
            total_arquivos = len(arquivos)

            nome_processamento = nome_pasta_processando(entrada_trabalho, arquivos)
            print(f"Processando: {nome_processamento}")
            print()

            if not arquivos:
                print(f"Nenhum .docx encontrado em: {entrada_trabalho}")
            else:
                pastas_familias = sorted(
                    {a.parent for a in arquivos},
                    key=lambda p: p.name.lower(),
                )
                for pasta_familia in pastas_familias:
                    consolidar_e_nomear_originais(pasta_familia)
                    pares, pdfs_sem_par = parear_originais_e_traducoes(pasta_familia)

                    for pdf_extra in pdfs_sem_par:
                        print(
                            f"  [AVISO] Original sem tradução correspondente: {pdf_extra.name}"
                        )

                    pdfs_para_consolidar: list[Path] = list(pdfs_sem_par)

                    for arquivo, pdf_orig in pares:
                        if pdf_orig is None:
                            print(
                                f"  [AVISO] Tradução sem original correspondente: {arquivo.name}"
                            )
                        try:
                            res = processar_arquivo(
                                word,
                                arquivo.resolve(),
                                entrada_raiz,
                                saida_base,
                                debug_base,
                                pdf_original=pdf_orig,
                            )
                            if (
                                pdf_orig is not None
                                and res.get("status") != "concluido"
                            ):
                                pdfs_para_consolidar.append(pdf_orig)

                            total_processadas += 1
                            print()
                        except Exception as e:
                            erros += 1
                            print(f"ERRO em {arquivo.name}: {e}")
                            print()

                    # Gera PDF único de originais na saída (sem PR/CNN concluídos)
                    if pdfs_para_consolidar:
                        rel_familia = pasta_familia.relative_to(entrada_raiz)
                        nome_familia = pasta_familia.name
                        destino_pdf = (
                            saida_base
                            / rel_familia
                            / f"ORIGINAIS {nome_familia}.pdf"
                        )
                        destino_pdf.parent.mkdir(parents=True, exist_ok=True)
                        doc_out = fitz.open()
                        try:
                            for p_pdf in pdfs_para_consolidar:
                                with fitz.open(p_pdf) as src:
                                    doc_out.insert_pdf(src)
                            doc_out.save(destino_pdf)
                            print(
                                f"  [V] Originais consolidados em: {destino_pdf.name}"
                            )
                        finally:
                            doc_out.close()

        if args.limpar_lote:
            if not args.lote:
                raise ValueError(
                    "--limpar-lote só pode ser usado quando você informar --lote."
                )

            if erros == 0:
                shutil.rmtree(entrada_trabalho)
                print(f"Pasta removida: {entrada_trabalho}")
            else:
                print(
                    "O lote não foi removido porque houve erro em pelo menos um arquivo."
                )

        print(f"Total de certidões encontradas: {total_arquivos}")
        print(f"Total de certidões processadas com sucesso: {total_processadas}")
        print(f"Total de erros: {erros}")

    finally:
        if word is not None:
            word.Quit()

        pythoncom.CoUninitialize()

        limpar_arquivos_processados(entrada_raiz)

    raise SystemExit(1 if erros else 0)


if __name__ == "__main__":
    main()
