"""Gera as saídas de exemplo (nuvem, gráfico, rede e PPTX) sem Whisper e sem Gemini.

Usa as transcrições e a análise fictícias da pasta exemplo/. Serve para ver o
formato do resultado sem precisar de áudios nem de chave de API.

Uso (a partir da raiz do repositório):
    python scripts/gerar_exemplo.py
"""
import json
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))

import pipeline  # noqa: E402

ENTRADA = RAIZ / "exemplo"
SAIDA = ENTRADA / "saida"


def main() -> None:
    SAIDA.mkdir(exist_ok=True)
    transcricoes = json.loads((ENTRADA / "transcricoes_ficticias.json").read_text(encoding="utf-8"))
    analise = json.loads((ENTRADA / "analise_exemplo.json").read_text(encoding="utf-8"))

    nuvem = pipeline.gerar_nuvem(analise, SAIDA, transcricoes)
    grafico = pipeline.gerar_grafico_topicos(analise, SAIDA)
    rede = pipeline.gerar_rede_palavras(analise, SAIDA, transcricoes)
    pipeline.gerar_pptx(transcricoes, analise, nuvem, grafico, rede, SAIDA)


if __name__ == "__main__":
    main()
