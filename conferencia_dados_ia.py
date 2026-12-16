"""
Conferência de dados entre o documento original (PDF) e a tradução (.docx)
utilizando Gemini Decision com Structured Outputs.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List

import fitz
from dotenv import load_dotenv
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

from formatacao_config import (
    GEMINI_3_FLASH_MODEL,
    GEMINI_FLASH_MODEL,
    GEMINI_TEMPERATURE,
)
from formatacao_leitor_word import normalizar_texto_para_analise

load_dotenv()


class DivergenciaDadoSchema(BaseModel):
    paragrafo_id: int = Field(..., description="ID do parágrafo da tradução onde está a divergência.")
    trecho_traducao: str = Field(
        ...,
        description="Trecho literal exato na tradução que diverge do original (para marca-texto amarelo).",
    )
    dado_original: str = Field(..., description="Valor correspondente encontrado no documento original.")
    motivo: str = Field(..., description="Explicação objetiva da divergência (ex.: CPF trocado, nome grafado diferente, data divergente, dado omitido/inventado).")


class ConferenciaDadosSchema(BaseModel):
    aprovado: bool = Field(
        ...,
        description="True se todos os dados (nomes, CPFs, RGs, datas, locais, matrículas) estiverem consistentes; False se houver qualquer divergência.",
    )
    divergencias: List[DivergenciaDadoSchema] = Field(
        default_factory=list,
        description="Lista de divergências encontradas. Vazia se aprovado=True.",
    )


SYSTEM_PROMPT_CONFERENCIA = """
Você é um auditor rigoroso de traduções juramentadas (Português -> Italiano).
Sua tarefa é comparar o DOCUMENTO ORIGINAL (PDF) com a TRADUÇÃO (.docx) dividida em parágrafos numerados.

Verifique exclusivamente consistência factual de dados:
1. Números de documentos (CPF, RG, matrículas, livros, folhas, termos, selos).
2. Grafia exata de nomes próprios (registrado, genitores, avós, cônjuges, requerentes, testemunhas).
3. Datas e locais (nascimento, casamento, óbito, emissão).
4. Dados omitidos ou inventados na tradução que não existem no original.

NÃO aponte diferenças normais de tradução de idioma (ex.: nomes de meses em italiano, termos cartorários traduzidos).
Se tudo estiver consistente, retorne aprovado=true e divergencias=[].
Se houver divergência, retorne aprovado=false e preencha divergencias com o trecho literal exato da tradução em "trecho_traducao".
""".strip()


def _extrair_conteudo_pdf(pdf_path: Path) -> List[Any]:
    """Extrai texto nativo ou renderiza páginas em PNG para PDFs escaneados."""
    contents: List[Any] = []
    with fitz.open(pdf_path) as doc:
        for i, page in enumerate(doc):
            texto = page.get_text("text").strip()
            contents.append(f"--- ORIGINAL PÁGINA {i + 1} ---")
            if len(texto) > 50:
                contents.append(texto)
            else:
                pix = page.get_pixmap(dpi=150)
                contents.append(
                    types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png")
                )
    return contents


def conferir_dados_original_vs_traducao(
    pdf_original: Path,
    paragrafos_docx: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Compara o PDF original com os parágrafos do .docx traduzido.
    Retorna dict no formato {"aprovado": bool, "divergencias": [...]}.
    """
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise EnvironmentError("Defina a variável de ambiente GEMINI_API_KEY.")

    client = genai.Client(api_key=api_key)

    paragrafos_limpos = [
        {"id": int(p["id"]), "text": normalizar_texto_para_analise(p["text"])}
        for p in paragrafos_docx
    ]

    contents = _extrair_conteudo_pdf(pdf_original)
    contents.append(
        "--- TRADUÇÃO (.docx) ---\n"
        + json.dumps({"paragraphs": paragrafos_limpos}, ensure_ascii=False, indent=2)
    )

    modelos = [GEMINI_FLASH_MODEL, GEMINI_3_FLASH_MODEL]
    ultimo_erro = None

    for modelo in modelos:
        try:
            response = client.models.generate_content(
                model=modelo,
                contents=contents,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT_CONFERENCIA,
                    temperature=GEMINI_TEMPERATURE,
                    response_mime_type="application/json",
                    response_schema=ConferenciaDadosSchema,
                ),
            )
            dados = json.loads((response.text or "").strip())
            return {
                "aprovado": bool(dados.get("aprovado", False)),
                "divergencias": dados.get("divergencias", []),
            }
        except Exception as exc:
            ultimo_erro = exc
            continue

    raise RuntimeError(f"Falha na conferência de dados ({pdf_original.name}): {ultimo_erro}")
