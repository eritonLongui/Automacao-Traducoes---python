from typing import Dict, Any, List
import re
from datetime import datetime

from formatacao_config import ROLE_STYLES
from formatacao_leitor_word import sanitize_word_text


WD_FIND_STOP = 0
WD_COLLAPSE_END = 0

DATE_PATTERN = re.compile(
    r"(Poich[eé] non risulta nient[’\x27]altro nel documento da me tradotto, ho redatto il presente Strumento Pubblico di Traduzione nella citt[aà] di Porto Alegre, il\s+)"
    r"(\d{2}/\d{2}/\d{4})"
    r"(\.)",
    flags=re.IGNORECASE,
)


def replace_final_date(doc, new_date: str = None) -> bool:
    """
    Procura a frase final de encerramento da tradução e atualiza apenas a data para a data informada (ou data atual).
    Preserva a formatação do restante do documento.
    """
    if new_date is None:
        new_date = datetime.now().strftime("%d/%m/%Y")

    for p in doc.Paragraphs:
        txt = p.Range.Text
        m = DATE_PATTERN.search(txt)
        if m:
            para_start = p.Range.Start
            date_start = para_start + m.start(2)
            date_end = para_start + m.end(2)

            date_range = doc.Range(date_start, date_end)
            date_range.Text = new_date
            return True
    return False


def capitalizar_primeira(texto: str) -> str:
    """Ex.: 'certifica' -> 'Certifica'"""
    texto = texto or ""
    return texto[:1].upper() + texto[1:].lower() if texto else texto


def capitalizar_cada_palavra(texto: str) -> str:
    """Ex.: 'rogerio da silva' -> 'Rogerio Da Silva'"""
    texto = (texto or "").strip()
    if not texto:
        return texto
    return " ".join(p[:1].upper() + p[1:].lower() if p else p for p in texto.split())


def _formatar_ocorrencias(
    doc,
    busca: str,
    texto_saida: str,
    *,
    bold=None,
    match_case=False,
    whole_word=False,
    corpo_range=None,
) -> int:
    """
    Localiza ocorrências de `busca` aceitando qualquer capitalização
    e força o texto de saída exatamente como informado.

    Retorna a quantidade de ocorrências alteradas.
    """
    if not busca:
        return 0

    total = 0
    rng = corpo_range.Duplicate if corpo_range else doc.Content.Duplicate
    find = rng.Find

    search_end = rng.End

    find.ClearFormatting()
    find.Text = busca
    find.MatchCase = match_case
    find.MatchWholeWord = whole_word
    find.Forward = True
    find.Wrap = WD_FIND_STOP

    while find.Execute():
        if rng.Start >= search_end:
            break

        rng.Text = texto_saida

        if bold is not None:
            rng.Font.Bold = bool(bold)

        total += 1

        # Continua a busca depois do texto recém-substituído
        rng.Collapse(WD_COLLAPSE_END)
        rng.End = search_end

    return total


def _coletar_ocorrencias(
    doc, busca: str, match_case=False, whole_word=False, corpo_range=None
):
    """
    Coleta posições (Start, End) de todas as ocorrências encontradas.
    Usado apenas para a regra especial de Anottazione/Anottazioni.
    """
    ocorrencias = []

    if not busca:
        return ocorrencias

    rng = corpo_range.Duplicate if corpo_range else doc.Content.Duplicate
    find = rng.Find

    search_end = rng.End

    find.ClearFormatting()
    find.Text = busca
    find.MatchCase = match_case
    find.MatchWholeWord = whole_word
    find.Forward = True
    find.Wrap = WD_FIND_STOP

    while find.Execute():
        if rng.Start >= search_end:
            break
        ocorrencias.append((rng.Start, rng.End))
        rng.Start = rng.End
        rng.End = search_end

    return ocorrencias


def _aplicar_anottazione(doc, corpo_range=None):
    """
    - 'Anottazione' e 'Anottazioni' sempre em minúsculo e negrito
    - Se ocorrerem muito próximas (<= 30 caracteres), apenas a última fica em negrito
    """
    ocorrencias = []

    for termo in ("Anottazione", "Anottazioni"):
        ocorrencias.extend(
            _coletar_ocorrencias(
                doc, termo, match_case=False, whole_word=True, corpo_range=corpo_range
            )
        )

    if not ocorrencias:
        return

    ocorrencias.sort(key=lambda r: (r[0], r[1]))

    grupos = []
    grupo_atual = [ocorrencias[0]]

    for atual in ocorrencias[1:]:
        anterior = grupo_atual[-1]
        distancia = atual[0] - anterior[1]

        if distancia <= 30:
            grupo_atual.append(atual)
        else:
            grupos.append(grupo_atual)
            grupo_atual = [atual]

    grupos.append(grupo_atual)

    # Processa de trás para frente para não bagunçar as posições originais
    for grupo in reversed(grupos):
        for idx, (inicio, fim) in enumerate(reversed(grupo)):
            rng = doc.Range(inicio, fim)
            rng.Text = rng.Text.lower()
            rng.Font.Bold = idx == 0  # somente a última do grupo fica em negrito


def _normalizar_lista_nomes(nomes_registrado):
    if not nomes_registrado:
        return []

    if isinstance(nomes_registrado, str):
        lista = [nomes_registrado]
    else:
        lista = nomes_registrado

    return [str(n).strip() for n in lista if n and str(n).strip()]


def _aplicar_nome_registrado(doc, nomes_registrado, corpo_range=None):
    """
    Recebe:
    - string com 1 nome
    - lista/tupla com 1 ou 2 nomes

    Converte o(s) nome(s) encontrado(s) para MAIÚSCULO e negrito.
    """
    for nome in _normalizar_lista_nomes(nomes_registrado):
        _formatar_ocorrencias(
            doc,
            nome,
            nome.upper(),
            bold=True,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )


def _corrigir_maiusculas(doc, corpo_range=None):
    paragraphs = corpo_range.Paragraphs if corpo_range else doc.Paragraphs
    for paragrafo in paragraphs:
        rng = paragrafo.Range

        texto = rng.Text
        if not texto:
            continue

        # Primeira letra do parágrafo
        for i, ch in enumerate(texto):
            if ch.isalpha():
                letra = rng.Characters(i + 1)
                letra.Case = 2
                break

        # Letras após . ! ?
        for i in range(len(texto) - 2):
            if texto[i] in ".!?":
                j = i + 1

                while j < len(texto) and texto[j].isspace():
                    j += 1

                if j < len(texto) and texto[j].isalpha():
                    letra = rng.Characters(j + 1)
                    letra.Case = 2


def aplicar_formatacoes_gerais(doc, nomes_registrado=None, corpo_range=None) -> None:
    """
    Aplica formatações estáticas fixas.
    Se corpo_range for informado, restringe as modificações a esse trecho.
    """
    try:
        # Casos específicos: ajuste de caixa dentro da frase
        _formatar_ocorrencias(
            doc,
            "dell'ufficio dello stato civile",
            "dell'Ufficio dello Stato Civile",
            bold=False,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )
        _formatar_ocorrencias(
            doc,
            "all'ufficio di stato civile",
            "all'Ufficio di Stato Civile",
            bold=False,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )
        _formatar_ocorrencias(
            doc,
            "annotazione del cpf",
            "Annotazione del CPF",
            bold=False,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )
        _formatar_ocorrencias(
            doc,
            "[a tergo riprende]",
            "[A tergo riprende]",
            bold=True,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )
        _formatar_ocorrencias(
            doc,
            "codice civile",
            "Codice civile",
            bold=False,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )

        # Frases que deve ficar sempre minúscula
        for termo in (
            "ufficiale dello stato civile",
            "dell'atto di stato civile",
            "e ne do fede",
            "ufficiale",
            "nulla più",
            "nulla di più",
            "nulla più da certificare",
            "nulla di più mi competeva certificare",
            "era da certificare",
            "certificato a trascrizione integrale",
            "comunione dei beni",
            "aerogramma",
            "null'altro",
            "nato a",
            "nata a",
            "dello",
            "funzionario incaricato",
            "rettifica",
            "consta nella colonna centrale",
            "consta nella colonna di sinistra",
            "consta nella colonna di destra",
            "stesso nome",
            "registro di ",
            "comunione parziale dei beni",
            "comunione universale dei beni",
            "separazione totale dei beni",
            "data della registrazione",
            "lui",
            "lei",
            "della registrata",
            "il dichiarante",
            "carimbo",
            "timbro",
            "registro delle nascite",
            "nient'altro",
            "repubblica federale del brasile",
            "alla",
            "divorzio",
            "atti di",
            "suplente",
            "descrizione integrale",
            "stato di",
            "trascrizione integrale",
            "nulla consta",
            "conversione di unione stabile in matrimonio",
            "è deceduto",
            "è deceduta",
            "a margine",
            "in virtù del matrimonio",
            "funzionario autorizzato",
            "atto esente",
            "dell'atto consta quanto segue",
            "annotazione di",
        ):
            _formatar_ocorrencias(
                doc,
                termo,
                termo,
                bold=False,
                match_case=False,
                whole_word=False,
                corpo_range=corpo_range,
            )

        # Palavras que devem ficar com inicial maiúscula e sem negrito
        for termo in (
            "certifica",
            "certifico",
            "ufficio",
            "nascita",
            "nascite",
            "matrimonio",
            "osservazioni",
            "lo sposo",
            "la sposa",
            "comunicazione",
            "stato civile",
            "nihil",
            "da certificare",
            "atto di",
            "detran",
            "libro",
            "pagina",
            "padre",
            "madre",
            "nonni",
            "deceduto",
            "averbazione",
            "anotazioni",
            "brasiliano",
            "brasiliana",
            "il contraente",
            "la contraente",
            "matricola",  # confirmar como vai ficar
        ):
            _formatar_ocorrencias(
                doc,
                termo,
                capitalizar_primeira(termo),
                bold=False,
                match_case=False,
                whole_word=True,
                corpo_range=corpo_range,
            )

        # corrigindo casos específicos alterados pela regra acima
        for termo in (
            "dello sposo",
            "della sposa",
            "della contraente",
            "fatto",
            "rettificare",
        ):
            _formatar_ocorrencias(
                doc,
                termo,
                termo,
                bold=False,
                match_case=False,
                whole_word=False,
                corpo_range=corpo_range,
            )

        # # Palavras que devem ficar com inicial maiúscula e em negrito
        # for termo in ("",):
        #     _formatar_ocorrencias(
        #         doc,
        #         termo,
        #         capitalizar_primeira(termo),
        #         bold=True,
        #         match_case=False,
        #         whole_word=True,
        #         corpo_range=corpo_range,
        #     )

        # Palavras que devem ficar minúsculas e em negrito
        for termo in (
            "annotazioni",
            "annotazione",
            "osservazioni",
            "si è sposata",
            "si è sposato",
            "atti di retifica",
        ):
            _formatar_ocorrencias(
                doc,
                termo,
                termo,
                bold=True,
                match_case=False,
                whole_word=True,
                corpo_range=corpo_range,
            )

        _aplicar_anottazione(doc, corpo_range)
        _aplicar_nome_registrado(doc, nomes_registrado, corpo_range)
        _corrigir_maiusculas(doc, corpo_range)

        _formatar_ocorrencias(
            doc,
            "il contenuto del certificato è veritiero. do fede.",
            "Il contenuto del Certificato è veritiero. Do fede.",
            bold=False,
            match_case=False,
            whole_word=False,
            corpo_range=corpo_range,
        )

    except Exception as e:
        print(f"Erro ao aplicar formatações gerais: {e}")
        raise


def clamped(value: int, minimum: int, maximum: int) -> int:
    return max(minimum, min(value, maximum))


def resetar_formatacao_range(word_range) -> None:
    """
    Zera apenas atributos de fonte do trecho inteiro.
    Evita mexer em espaçamento/alinhamento de parágrafo,
    para preservar a estrutura do documento.
    """
    try:
        font = word_range.Font
        font.Bold = False
        font.Italic = False
        font.Underline = 0
        font.StrikeThrough = False
        font.DoubleStrikeThrough = False
        font.AllCaps = False
        font.SmallCaps = False
        font.Hidden = False
        font.Shadow = False
        font.Outline = False
        font.Emboss = False
        font.Engrave = False
        font.Subscript = False
        font.Superscript = False
        font.ColorIndex = 0
    except Exception:
        pass

    try:
        word_range.HighlightColorIndex = 0
    except Exception:
        pass


def colocar_minusculo_texto(texto: str) -> str:
    if texto is None:
        return ""
    return texto.lower()


def capitalizar_frases_texto(texto: str) -> str:
    """
    Capitaliza a primeira letra do texto e a primeira letra após
    pontuação final de frase.
    """
    resultado = []
    precisa_maiuscula = True

    for ch in texto:
        if ch.isalpha():
            if precisa_maiuscula:
                resultado.append(ch.upper())
                precisa_maiuscula = False
            else:
                resultado.append(ch.lower())
        else:
            resultado.append(ch)
            if ch in ".!?":
                precisa_maiuscula = True
            elif ch == "\n":
                precisa_maiuscula = True

    return "".join(resultado)


def colocar_minusculo_paragrafos(doc, paragraph_ids: List[int]) -> None:
    """
    Aplica minúsculas parágrafo por parágrafo.
    """
    for paragraph_id in paragraph_ids:
        try:
            para = doc.Paragraphs(paragraph_id)
            texto = sanitize_word_text(para.Range.Text)
            if not texto:
                continue

            para.Range.Text = colocar_minusculo_texto(texto) + "\r"
        except Exception:
            continue


def capitalizar_paragrafos_e_frases(doc, paragraph_ids: List[int]) -> None:
    """
    Aplica capitalização de início de parágrafo e após pontos finais.
    """
    for paragraph_id in paragraph_ids:
        try:
            para = doc.Paragraphs(paragraph_id)
            texto = sanitize_word_text(para.Range.Text)
            if not texto:
                continue

            texto = colocar_minusculo_texto(texto)
            texto = capitalizar_frases_texto(texto)

            para.Range.Text = texto + "\r"
        except Exception:
            continue


def normalizar_caixa_paragrafos(doc, paragraph_ids: List[int]) -> None:
    """
    Minúsculas + capitalização de início de frase/parágrafo.
    """
    colocar_minusculo_paragrafos(doc, paragraph_ids)
    capitalizar_paragrafos_e_frases(doc, paragraph_ids)


def uppercase_range(word_range) -> None:
    """
    Converte o conteúdo do range para maiúsculas preservando a estrutura e os limites do trecho.
    Usa o comando nativo do Word COM (wdUpperCase = 1).
    """
    try:
        word_range.Case = 1  # 1 = wdUpperCase
    except Exception:
        pass


def aplicar_segmento(doc, segmento: Dict[str, Any]) -> None:
    role = segmento["role"]
    style = ROLE_STYLES.get(role)

    if not style:  # regras fora do ROLE_STYLES
        return

    paragraph_id = int(segmento["paragraph"])
    start = int(segmento["start"])
    end = int(segmento["end"])

    if end <= start:
        return

    para = doc.Paragraphs(paragraph_id)
    texto_paragrafo = sanitize_word_text(para.Range.Text)
    tamanho = len(texto_paragrafo)

    start = clamped(start, 0, tamanho)
    end = clamped(end, 0, tamanho)

    if end <= start:
        return

    base_start = para.Range.Start
    trecho = doc.Range(base_start + start, base_start + end)

    if style.get("capitalize_each_word"):
        texto_atual = trecho.Text
        texto_novo = capitalizar_cada_palavra(texto_atual)
        if texto_novo != texto_atual:
            trecho.Text = texto_novo
            trecho = doc.Range(base_start + start, base_start + start + len(texto_novo))

    if style.get("uppercase"):
        uppercase_range(trecho)

    if style.get("bold"):
        trecho.Font.Bold = True


def aplicar_segmentos(doc, segmentos: List[Dict[str, Any]]) -> None:
    """
    Aplica os segmentos em ordem estável.
    """
    segmentos_ordenados = sorted(
        segmentos,
        key=lambda s: (int(s["paragraph"]), int(s["start"]), int(s["end"])),
    )

    for seg in segmentos_ordenados:
        try:
            aplicar_segmento(doc, seg)
        except Exception:
            continue


WD_YELLOW = 7


def aplicar_destaque_amarelo(
    doc,
    trechos: List[str],
    corpo_range=None,
) -> int:
    """
    Aplica marca-texto amarelo (wdYellow = 7) nos trechos informados,
    sem alterar o texto ou formatação de fonte existente.
    """
    total = 0
    for busca in trechos:
        busca = (busca or "").strip()
        if not busca:
            continue

        rng = corpo_range.Duplicate if corpo_range else doc.Content.Duplicate
        find = rng.Find
        search_end = rng.End

        find.ClearFormatting()
        find.Text = busca
        find.MatchCase = False
        find.MatchWholeWord = False
        find.Forward = True
        find.Wrap = WD_FIND_STOP

        while find.Execute():
            if rng.Start >= search_end:
                break
            rng.HighlightColorIndex = WD_YELLOW
            total += 1
            rng.Collapse(WD_COLLAPSE_END)
            rng.End = search_end

    return total
