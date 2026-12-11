import re
import shutil
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
SAIDA_DIR = BASE_DIR / "saida"
DIVIDIDOS_DIR = BASE_DIR / "divididos"


def remover_sufixo_sem_formatacao(stem: str) -> str:
    """Remove o sufixo '_sem_formatacao' (com ou sem espaço antes) do nome do arquivo."""
    return re.sub(r"\s*_sem_formatacao$", "", stem, flags=re.IGNORECASE).strip()


def possui_sufixo_sem_formatacao(arquivo: Path) -> bool:
    """Verifica se o arquivo possui o sufixo '_sem_formatacao' e não é temporário do Word."""
    if not arquivo.is_file() or arquivo.name.startswith("~$"):
        return False
    return bool(re.search(r"_sem_formatacao$", arquivo.stem, flags=re.IGNORECASE))


def retraduzir_erros_de_formatacao() -> None:
    print("=" * 60)
    print("        FLUXO: RETRADUZIR ERROS DE FORMATAÇÃO")
    print("=" * 60)

    if not SAIDA_DIR.exists():
        print(f"\n[AVISO] A pasta '{SAIDA_DIR.name}' não existe.")
        return

    pastas_familias = [p for p in SAIDA_DIR.iterdir() if p.is_dir()]
    if not pastas_familias:
        print(f"\nNenhuma pasta de família encontrada em '{SAIDA_DIR.name}'.")
        return

    total_familias = 0
    total_arquivos = 0

    for pasta_familia in pastas_familias:
        arquivos_erro = [
            item
            for item in pasta_familia.iterdir()
            if possui_sufixo_sem_formatacao(item)
        ]

        if not arquivos_erro:
            continue

        destino_familia = DIVIDIDOS_DIR / pasta_familia.name
        destino_familia.mkdir(parents=True, exist_ok=True)
        total_familias += 1

        print(f"\n[FAMÍLIA] {pasta_familia.name}")

        for arquivo in arquivos_erro:
            novo_stem = remover_sufixo_sem_formatacao(arquivo.stem)
            novo_nome = f"{novo_stem}{arquivo.suffix}"
            destino_arquivo = destino_familia / novo_nome

            if destino_arquivo.exists():
                destino_arquivo.unlink()

            shutil.move(str(arquivo), str(destino_arquivo))
            total_arquivos += 1
            print(
                f"  -> Movido: '{arquivo.name}' -> 'divididos/{pasta_familia.name}/{novo_nome}'"
            )

    print("\n" + "=" * 60)
    if total_arquivos == 0:
        print("Nenhum arquivo com sufixo '_sem_formatacao' encontrado em 'saida'.")
    else:
        print(
            f"Concluído! {total_arquivos} arquivo(s) de {total_familias} família(s) movido(s) para 'divididos'."
        )
    print("=" * 60)


if __name__ == "__main__":
    retraduzir_erros_de_formatacao()
