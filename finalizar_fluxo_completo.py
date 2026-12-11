from pathlib import Path

from retraduzir_erros_de_formatacao import (
    possui_sufixo_sem_formatacao,
    remover_sufixo_sem_formatacao,
)

BASE_DIR = Path(__file__).resolve().parent
SAIDA_DIR = BASE_DIR / "saida"


def finalizar_fluxo_completo() -> None:
    print("=" * 60)
    print("           FLUXO: FINALIZAR FLUXO COMPLETO")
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

        total_familias += 1
        print(f"\n[FAMÍLIA] {pasta_familia.name}")

        for arquivo in arquivos_erro:
            novo_stem = remover_sufixo_sem_formatacao(arquivo.stem)
            novo_nome = f"{novo_stem}{arquivo.suffix}"
            destino_arquivo = pasta_familia / novo_nome

            if destino_arquivo.exists() and destino_arquivo != arquivo:
                destino_arquivo.unlink()

            arquivo.rename(destino_arquivo)
            total_arquivos += 1
            print(f"  -> Renomeado: '{arquivo.name}' -> '{novo_nome}'")

    print("\n" + "=" * 60)
    if total_arquivos == 0:
        print("Nenhum arquivo com sufixo '_sem_formatacao' encontrado em 'saida'.")
    else:
        print(
            f"Concluído! {total_arquivos} arquivo(s) de {total_familias} família(s) renomeado(s) em 'saida'."
        )
    print("=" * 60)


if __name__ == "__main__":
    finalizar_fluxo_completo()
