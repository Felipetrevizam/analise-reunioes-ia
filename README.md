# Análise de reuniões com transcrição e IA

Pipeline em Python que transcreve áudios de reuniões ou apresentações, analisa o conteúdo com o Gemini e gera gráficos e uma apresentação em PowerPoint. Também tem um aplicativo desktop para quem prefere clicar a usar o terminal.

Os áudios e transcrições originais não estão neste repositório. Tudo o que aparece nas imagens abaixo vem de textos fictícios que escrevi para demonstrar o formato do resultado.

![Nuvem de palavras](exemplo/saida/nuvem_palavras.png)

![Rede de palavras](exemplo/saida/rede_palavras.png)

![Tópicos mais discutidos](exemplo/saida/grafico_topicos.png)

## O que o pipeline faz

1. Transcreve cada áudio com o faster-whisper, usando a GPU quando há CUDA disponível e a CPU quando não há. Se faltar a biblioteca CUDA, ele troca para CPU sozinho.
2. Envia as transcrições ao Gemini e recebe um JSON com resumo, tópicos, frases marcantes, pontos de convergência e divergência, próximos passos e sugestões de eventos.
3. Gera uma nuvem de palavras, um gráfico de barras dos tópicos e uma rede de co-ocorrência, em que os grupos de palavras que aparecem juntas são detectados por modularidade (networkx).
4. Monta uma apresentação .pptx de 11 slides com tudo isso.

Os arquivos de saída vão para a pasta `saida/`: `transcricoes.json`, `transcricao.txt`, `analise.json`, as três imagens e o PPTX.

## Ver o resultado sem áudios nem chave de API

A pasta `exemplo/` tem três transcrições fictícias e uma análise escrita à mão no mesmo formato que o Gemini devolve. O script abaixo gera as imagens e a apresentação a partir delas, sem rodar Whisper nem Gemini:

```bash
pip install -r requirements.txt
python scripts/gerar_exemplo.py
```

Uma apresentação de exemplo já gerada está em `exemplo/saida/apresentacao_exemplo.pptx`.

## Rodar com os seus áudios

Precisa de Python 3.10 ou mais novo e de uma chave do Gemini, que se cria de graça no [Google AI Studio](https://aistudio.google.com/app/apikey).

```bash
python -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate
pip install -r requirements.txt

export GEMINI_API_KEY="sua_chave"   # Windows (PowerShell): $env:GEMINI_API_KEY = "sua_chave"
```

Coloque os áudios em uma pasta `audios/` na raiz do projeto (mp3, wav, m4a, mp4, ogg ou webm) e rode:

```bash
python pipeline.py      # linha de comando
python app_native.py    # interface gráfica
```

Na primeira execução o faster-whisper baixa o modelo escolhido.

## Configuração

| Ajuste | Onde | Padrão |
|--------|------|--------|
| Modelo do Whisper (tiny, base, small, medium) | `WHISPER_MODEL` em `pipeline.py` ou menu do app | `tiny` |
| Transcrições em paralelo na CPU | `MAX_WORKERS` em `pipeline.py` ou menu do app | `1` |
| Modelo do Gemini | variável de ambiente `GEMINI_MODEL` | `gemini-3.5-flash`, com dois modelos de reserva |
| Assunto das apresentações, usado no prompt e na capa | variável de ambiente `TEMA_EVENTO` | `inovação aberta` |

Os modelos maiores do Whisper transcrevem melhor e demoram mais. Em computador com pouca memória, deixe `MAX_WORKERS` em 1.

## Instalador para Windows

`build_exe.py` empacota o aplicativo com o PyInstaller, incluindo as bibliotecas CUDA para rodar na GPU sem instalar nada à parte (a pasta de saída fica com cerca de 1,5 GB). `installer.iss` é o script do Inno Setup que transforma essa pasta em um instalador.

## Limitações conhecidas

- Os nomes de modelos do Gemini mudam com frequência. Se aparecer erro de modelo não encontrado, defina `GEMINI_MODEL` com um nome válido da [lista de modelos e descontinuações](https://ai.google.dev/gemini-api/docs/deprecations). Os modelos de reserva do código são `gemini-flash-latest` e `gemini-3.1-flash-lite`.
- A chamada ao Gemini foi migrada para o `google-genai` e testada com um cliente simulado (limite de requisições, modelo inexistente, resposta em bloco de código). Ainda não foi testada com uma chave real.
- As transcrições são enviadas à API do Gemini. Antes de usar com gravações confidenciais, vale conferir os termos de uso da sua conta.
- Com poucas transcrições curtas, como no exemplo, quase todas as palavras aparecem perto umas das outras e a rede fica densa. Com mais conteúdo os grupos se separam melhor.

## Tecnologias

Python, faster-whisper (CTranslate2), Gemini, wordcloud, matplotlib, networkx, python-pptx, customtkinter, PyInstaller e Inno Setup.
