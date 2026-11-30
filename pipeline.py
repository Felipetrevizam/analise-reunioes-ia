"""
Pipeline · Análise de reuniões com IA
==========================
Transcreve áudios → analisa com Gemini → gera apresentação .pptx
Execute: python pipeline.py

Estrutura esperada:
  audios/
    convidado_01.mp3  (ou .wav, .m4a, .mp4, .ogg)
    convidado_02.mp3
    ...
    convidado_10.mp3
"""

import os
import sys
import time
import json
import glob
import textwrap
import concurrent.futures
from pathlib import Path
from datetime import datetime

# ── dependências ──────────────────────────────────────────────────────────────

# Adiciona DLLs CUDA ao path (Windows)
if sys.platform == "win32":
    # 1) DLLs do pip (nvidia-cublas-cu12, nvidia-cudnn-cu12)
    try:
        import importlib.util
        for _pkg in ("nvidia.cublas", "nvidia.cudnn"):
            _spec = importlib.util.find_spec(_pkg)
            if _spec and _spec.submodule_search_locations:
                for _loc in _spec.submodule_search_locations:
                    _dll_dir = os.path.join(_loc, "bin")
                    if os.path.isdir(_dll_dir):
                        os.add_dll_directory(_dll_dir)
                        os.environ["PATH"] = _dll_dir + ";" + os.environ.get("PATH", "")
    except (ImportError, ModuleNotFoundError):
        pass  # nvidia packages não disponíveis (ex: PyInstaller bundle)

    # 2) DLLs do CUDA Toolkit instalado no sistema
    _cuda_base = os.path.join(os.environ.get("ProgramFiles", "C:\\Program Files"),
                              "NVIDIA GPU Computing Toolkit", "CUDA")
    if os.path.isdir(_cuda_base):
        for _ver_dir in sorted(os.listdir(_cuda_base), reverse=True):  # pega versão mais nova
            for _sub in (os.path.join(_cuda_base, _ver_dir, "bin", "x64"),
                         os.path.join(_cuda_base, _ver_dir, "bin")):
                if os.path.isdir(_sub):
                    try:
                        os.add_dll_directory(_sub)
                    except OSError:
                        pass
                    os.environ["PATH"] = _sub + ";" + os.environ.get("PATH", "")

try:
    from faster_whisper import WhisperModel
except ImportError:
    sys.exit("❌  Instale: pip install faster-whisper")

try:
    import ctranslate2
    CUDA_DISPONIVEL = bool(ctranslate2.get_cuda_device_count())
except ImportError:
    CUDA_DISPONIVEL = False

try:
    from google import genai
    from google.genai import types as genai_types
except ImportError:
    sys.exit("❌  Instale: pip install google-genai")

try:
    from wordcloud import WordCloud
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import networkx as nx
    from networkx.algorithms.community import greedy_modularity_communities
    import itertools
    import re
    from collections import Counter
except ImportError:
    sys.exit("❌  Instale: pip install wordcloud matplotlib networkx")

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
except ImportError:
    sys.exit("❌  Instale: pip install python-pptx")

# ── configuração ──────────────────────────────────────────────────────────────
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")  # defina a variável de ambiente ou informe a chave na interface
GEMINI_MODEL  = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash")
TEMA_EVENTO = os.environ.get("TEMA_EVENTO", "inovação aberta")  # assunto das apresentações, usado no prompt e na capa
BASE_DIR      = Path(__file__).resolve().parent
AUDIO_DIR     = BASE_DIR / "audios"
if not AUDIO_DIR.exists():
    AUDIO_DIR = BASE_DIR.parent / "audios"
OUTPUT_DIR    = BASE_DIR / "saida"
WHISPER_MODEL = "tiny"   # opções: tiny | base | small | medium  (base = bom custo-benefício)
MAX_WORKERS   = 1         # transcrições paralelas
WHISPER_DEVICE = "cuda" if CUDA_DISPONIVEL else "cpu"  # dispositivo de inferência

# Palavras a ignorar na nuvem (stopwords em pt-BR)
STOPWORDS_PT = {
    "de","a","o","que","e","do","da","em","um","para","é","com","uma","os","no",
    "se","na","por","mais","as","dos","como","mas","foi","ao","ele","das","tem",
    "à","seu","sua","ou","ser","quando","muito","há","nos","já","eu","também",
    "só","pelo","pela","até","isso","ela","entre","era","depois","sem","mesmo",
    "aos","ter","seus","suas","numa","num","nem","esse","essa","esses","essas",
    "este","esta","estes","estas","nós","você","vocês","eles","elas","meu","minha",
    "meus","minhas","teu","tua","nosso","nossa","aqui","então","assim","ainda",
    "vai","vão","bem","sobre","todo","toda","todos","todas","isso","aquilo","isto",
    "me","te","lhe","nos","vos","lhes","the","and","of","to","in","is","that",
}

# ── cores da apresentação ─────────────────────────────────────────────────────
COR_FUNDO    = RGBColor(255, 255, 255)  # #FFFFFF (Branco - Fundo)
COR_DESTAQUE = RGBColor(255, 100, 0)    # #FF6400 (Laranja - Destaque)
COR_BRANCO   = RGBColor(25, 50, 120)    # #193278 (Azul Escuro - Texto principal)
COR_CINZA    = RGBColor(85, 85, 85)     # #555555 (Cinza Escuro - Texto Secundário)


# ═══════════════════════════════════════════════════════════════════════════════
# 1. TRANSCRIÇÃO
# ═══════════════════════════════════════════════════════════════════════════════

def transcrever_audio(caminho: Path, modelo, device: str = "cpu") -> dict:
    """Transcreve um arquivo de áudio com faster-whisper e retorna dict com resultado."""
    nome = caminho.stem
    print(f"  🎙  transcrevendo {nome}...")
    inicio = time.time()

    # beam_size=2 é muito mais rápido que 5 e mantém boa qualidade para reuniões
    # vad_filter=True ignora silêncios e partes sem fala, acelerando muito áudios de reunião
    opcoes = dict(
        language="pt",
        beam_size=2,
        vad_filter=True,
        vad_parameters=dict(min_silence_duration_ms=500),
    )

    segments, info = modelo.transcribe(str(caminho), **opcoes)
    texto = " ".join([segment.text for segment in segments])

    duracao = time.time() - inicio
    print(f"  ✅  {nome} concluído em {duracao:.0f}s")
    return {
        "arquivo": nome,
        "texto": texto.strip(),
        "duracao_transcricao": round(duracao, 1),
    }


def transcrever_todos(
    pasta: Path,
    whisper_model: str | None = None,
    max_workers: int | None = None,
    device: str | None = None,
) -> list[dict]:
    whisper_model = whisper_model or WHISPER_MODEL
    if max_workers is None:
        max_workers = MAX_WORKERS
    if device is None:
        device = WHISPER_DEVICE
    extensoes = ["*.mp3", "*.wav", "*.m4a", "*.mp4", "*.ogg", "*.webm"]
    arquivos = []
    for ext in extensoes:
        arquivos.extend(sorted(pasta.glob(ext)))

    if not arquivos:
        raise ValueError(f"Nenhum arquivo de áudio encontrado em '{pasta}/'. Formatos suportados: mp3, wav, m4a, mp4, ogg, webm")

    # Guarda o valor original para usar no fallback CPU (se necessário)
    max_workers_cpu = max_workers

    # ── Verificação antecipada do CUDA Runtime ──────────────────────────────────
    # A placa de vídeo pode ser detectada mesmo sem o CUDA Toolkit instalado.
    # Tentamos carregar a DLL principal antes de iniciar — sem ela, usamos CPU.
    if device == "cuda":
        import ctypes
        _cuda_ok = False
        for _dll in ("cublas64_13.dll", "cublas64_12.dll", "cublas64_11.dll", "cudnn64_10.dll", "cudnn64_9.dll", "cudnn64_8.dll"):
            try:
                ctypes.CDLL(_dll)
                _cuda_ok = True
                break
            except OSError:
                continue
        if not _cuda_ok:
            print("ℹ️  Placa de vídeo detectada, mas o CUDA Toolkit não está instalado neste computador.")
            print(f"   Usando CPU com {max_workers_cpu} workers paralelos automaticamente.")
            print("   (Nenhuma instalação necessária — tudo já está incluído no aplicativo)\n")
            device = "cpu"
            max_workers = max_workers_cpu

    if device == "cuda" and max_workers > 1:
        print("⚠️ No modo GPU, forçando 1 arquivo por vez para evitar travamento.")
        max_workers = 1

    print(f"\n🔊 Carregando modelo Whisper '{whisper_model}' no dispositivo '{device}'...")
    compute_type = "float16" if device == "cuda" else "int8"
    if device == "cpu":
        threads_cpu = max(1, os.cpu_count() // max_workers)
    else:
        threads_cpu = 4
        
    try:
        modelo = WhisperModel(whisper_model, device=device, compute_type=compute_type, cpu_threads=threads_cpu)
    except Exception as e:
        if device == "cuda" and "compute type" in str(e).lower():
            print("⚠️ Placa de vídeo antiga detectada (não suporta float16). Tentando 'int8_float16'...")
            modelo = WhisperModel(whisper_model, device=device, compute_type="int8_float16", cpu_threads=threads_cpu)
        else:
            raise

    print(f"\n🎙  Transcrevendo {len(arquivos)} arquivo(s)...")

    def _rodar_na_cpu(arquivos_restantes, wmodel, wmax_workers):
        """Recarrega o modelo na CPU e transcreve todos os arquivos."""
        print("⚠️ Biblioteca CUDA não encontrada (ex: cublas64_12.dll).")
        print("   O notebook tem GPU, mas faltam os drivers do CUDA Toolkit 12.")
        print(f"   ↩️  Mudando automaticamente para CPU com {wmax_workers} workers paralelos...")
        threads_fb = max(1, os.cpu_count() // wmax_workers)
        modelo_cpu = WhisperModel(wmodel, device="cpu", compute_type="int8", cpu_threads=threads_fb)
        with concurrent.futures.ThreadPoolExecutor(max_workers=wmax_workers) as ex:
            futuros = {ex.submit(transcrever_audio, a, modelo_cpu, "cpu"): a for a in arquivos_restantes}
            res = []
            for f in concurrent.futures.as_completed(futuros):
                res.append(f.result())
        return res

    if device == "cuda":
        # Na GPU, o contexto CUDA não pode ser compartilhado entre threads.
        # Rodamos sequencialmente na thread principal para evitar travamento.
        resultados = []
        try:
            for a in arquivos:
                resultados.append(transcrever_audio(a, modelo, device))
        except RuntimeError as e:
            if "is not found or cannot be loaded" in str(e) or "cublas" in str(e).lower() or "cudnn" in str(e).lower():
                # Faltam DLLs do CUDA Toolkit — recarrega na CPU com os workers originais
                ja_feitos = len(resultados)
                restantes = arquivos[ja_feitos:]
                resultados += _rodar_na_cpu(restantes, whisper_model, max_workers_cpu)
            else:
                raise
    else:
        # Na CPU, usamos threads paralelas para aproveitar múltiplos núcleos.
        print(f"  (usando {max_workers} workers paralelos)")
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as ex:
            futuros = {ex.submit(transcrever_audio, a, modelo, device): a for a in arquivos}
            resultados = []
            for f in concurrent.futures.as_completed(futuros):
                resultados.append(f.result())

    # ordena pelo nome do arquivo para manter sequência
    resultados.sort(key=lambda x: x["arquivo"])
    return resultados


# ═══════════════════════════════════════════════════════════════════════════════
# 2. ANÁLISE COM GEMINI
# ═══════════════════════════════════════════════════════════════════════════════

PROMPT_ANALISE = """
Você é um analista especializado em {tema}.
Abaixo estão as transcrições de {n} apresentações de um evento sobre {tema}.
Cada apresentação foi feita por um convidado diferente e durou cerca de 10 minutos.

TRANSCRIÇÕES:
{transcricoes}

Analise o conteúdo e retorne SOMENTE um JSON válido (sem markdown, sem explicações) com esta estrutura exata:

{{
  "resumo_executivo": "parágrafo único de 3-4 frases resumindo o consenso geral",
  "topicos_principais": [
    {{"topico": "nome do tópico", "descricao": "1-2 frases", "mencoes": 0}},
    {{"topico": "nome do tópico", "descricao": "1-2 frases", "mencoes": 0}},
    {{"topico": "nome do tópico", "descricao": "1-2 frases", "mencoes": 0}},
    {{"topico": "nome do tópico", "descricao": "1-2 frases", "mencoes": 0}},
    {{"topico": "nome do tópico", "descricao": "1-2 frases", "mencoes": 0}}
  ],
    "palavras_nuvem": [
        {{"palavra": "termo relevante", "peso": 0}},
        {{"palavra": "termo relevante", "peso": 0}},
        {{"palavra": "termo relevante", "peso": 0}},
        {{"palavra": "termo relevante", "peso": 0}},
        {{"palavra": "termo relevante", "peso": 0}}
    ],
  "frases_chave": [
    "frase marcante do evento 1",
    "frase marcante do evento 2",
    "frase marcante do evento 3",
    "frase marcante do evento 4"
  ],
  "pontos_convergencia": [
    "ponto onde a maioria concordou 1",
    "ponto onde a maioria concordou 2",
    "ponto onde a maioria concordou 3"
  ],
  "pontos_divergencia": [
    "perspectiva distinta ou debate levantado 1",
    "perspectiva distinta ou debate levantado 2"
  ],
  "proximos_passos": [
    {{"acao": "ação concreta", "responsavel": "quem deve liderar (genérico)", "prazo": "curto/médio/longo prazo"}},
    {{"acao": "ação concreta", "responsavel": "quem deve liderar (genérico)", "prazo": "curto/médio/longo prazo"}},
    {{"acao": "ação concreta", "responsavel": "quem deve liderar (genérico)", "prazo": "curto/médio/longo prazo"}},
    {{"acao": "ação concreta", "responsavel": "quem deve liderar (genérico)", "prazo": "curto/médio/longo prazo"}}
  ],
  "eventos_anuais": {{
    "desafio": "tema ou sugestão para o desafio de empreendedorismo com base nas discussões",
    "hackaton": "tema para o hackaton com base nas conversas",
    "workshop": "workshop mais pertinente com base nos problemas levantados",
    "podcast": {{
      "tema": "tema para o próximo podcast",
      "convidados": ["nome 1", "nome 2"]
    }}
  }},
  "recomendacao_proximo_evento": "sugestão de tema ou formato para o próximo evento baseada nas discussões"
}}

Regras adicionais:
- "palavras_nuvem": retorne 30-50 termos curtos (1-3 palavras), sem stopwords, sem nomes de arquivo, sem números.
- "palavras_nuvem.peso": use escala 1-100 conforme relevância.
- "topicos_principais.mencoes": use escala 1-10 conforme recorrência.
"""

def analisar_com_gemini(
    transcricoes: list[dict],
    gemini_api_key: str | None = None,
    gemini_model: str | None = None,
) -> dict:
    api_key = gemini_api_key or GEMINI_API_KEY
    if not api_key:
        sys.exit(
            "❌  Configure sua chave Gemini na interface do aplicativo ou defina a variável de ambiente GEMINI_API_KEY.\n"
            "    Obtenha uma chave grátis em: https://aistudio.google.com/app/apikey"
        )

    cliente = genai.Client(api_key=api_key)

    # Lista de modelos gratuitos para tentar caso ocorram erros
    modelos_fallback = [
        gemini_model or GEMINI_MODEL,
        "gemini-flash-latest",
        "gemini-3.1-flash-lite",
    ]
    # Remover duplicatas preservando a ordem
    modelos_fallback = list(dict.fromkeys(modelos_fallback))

    bloco_transcricoes = "\n\n".join(
        f"--- CONVIDADO {i+1} ({t['arquivo']}) ---\n{t['texto']}"
        for i, t in enumerate(transcricoes)
    )

    prompt = PROMPT_ANALISE.format(
        n=len(transcricoes),
        tema=TEMA_EVENTO,
        transcricoes=bloco_transcricoes,
    )

    max_tentativas = 3
    resposta = None
    modelo_nome_usado = None

    for modelo_nome in modelos_fallback:
        print(f"\n🤖 Tentando conectar ao Gemini ({modelo_nome})...")

        sucesso_neste_modelo = False
        for tentativa in range(1, max_tentativas + 1):
            try:
                resposta = cliente.models.generate_content(
                    model=modelo_nome,
                    contents=prompt,
                    config=genai_types.GenerateContentConfig(response_mime_type="application/json"),
                )
                sucesso_neste_modelo = True
                modelo_nome_usado = modelo_nome
                break
            except Exception as e:
                erro_str = str(e).lower()
                # Rate limit, cota ou servidor sobrecarregado (vale esperar e tentar de novo)
                if any(t in erro_str for t in ("429", "quota", "resource_exhausted", "503", "unavailable", "overloaded")):
                    espera = 20 * tentativa
                    if tentativa < max_tentativas:
                        print(f"⏳  Rate limit atingido. Aguardando {espera}s antes de tentar novamente ({tentativa}/{max_tentativas})...")
                        time.sleep(espera)
                    else:
                        print(f"⚠️  Rate limit excedido para o modelo {modelo_nome}.")
                # Se o modelo não existir ou não estiver disponível
                elif "not found" in erro_str or "invalid" in erro_str or "404" in erro_str:
                    print(f"⚠️  O modelo {modelo_nome} não está disponível ou não foi encontrado.")
                    break # Sai do loop de tentativas e tenta o próximo modelo
                else:
                    print(f"⚠️  Erro inesperado com {modelo_nome}: {e}")
                    break
        
        if sucesso_neste_modelo and resposta:
            break
            
    if not resposta:
        sys.exit("❌  Nenhum modelo Gemini da lista funcionou. Verifique sua conexão e sua chave API.")

    texto = (resposta.text or "").strip()

    # remove possíveis delimitadores markdown
    if texto.startswith("```"):
        linhas = texto.split("\n")
        texto = "\n".join(linhas[1:-1] if linhas[-1].strip() == "```" else linhas[1:])

    try:
        dados = json.loads(texto)
        print("✅  Análise recebida e processada")
        return dados
    except json.JSONDecodeError as e:
        print(f"⚠️  Erro ao parsear JSON: {e}")
        print("Resposta bruta:", texto[:500])
        sys.exit("❌  Gemini retornou formato inválido. Tente novamente.")


# ═══════════════════════════════════════════════════════════════════════════════
# 3. NUVEM DE PALAVRAS
# ═══════════════════════════════════════════════════════════════════════════════

def gerar_nuvem(analise: dict, caminho_saida: Path, transcricoes: list[dict] | None = None) -> Path:
    palavras = analise.get("palavras_nuvem") or analise.get("nuvem_palavras") or []
    frequencias = {}
    for item in palavras:
        palavra = item.get("palavra") or item.get("termo") or item.get("keyword")
        peso = item.get("peso") if "peso" in item else item.get("mencoes")
        if not palavra:
            continue
        try:
            valor = float(peso)
        except (TypeError, ValueError):
            continue
        if valor > 0:
            frequencias[str(palavra)] = valor

    if frequencias:
        wc = WordCloud(
            width=1600,
            height=900,
            background_color=None,
            mode="RGBA",
            colormap=matplotlib.colors.ListedColormap(["#1450C8", "#AAC8E6", "#BE0000", "#FF6400", "#D2D2D2"]),
            max_words=80,
            min_font_size=14,
            collocations=False,
            prefer_horizontal=0.8,
        ).generate_from_frequencies(frequencias)
    elif transcricoes:
        print("⚠️  Gemini não retornou palavras para a nuvem. Usando fallback local.")
        texto_total = " ".join(t["texto"] for t in transcricoes)
        wc = WordCloud(
            width=1600,
            height=900,
            background_color="white",
            mode="RGBA",
            colormap=matplotlib.colors.ListedColormap(["#1450C8", "#AAC8E6", "#BE0000", "#FF6400", "#D2D2D2"]),
            stopwords=STOPWORDS_PT,
            max_words=80,
            min_font_size=14,
            collocations=False,
            prefer_horizontal=0.8,
        ).generate(texto_total)
    else:
        sys.exit("❌  Gemini não retornou palavras para a nuvem.")

    caminho = caminho_saida / "nuvem_palavras.png"
    fig, ax = plt.subplots(figsize=(16, 9), facecolor="white")
    ax.imshow(wc, interpolation="bilinear")
    ax.axis("off")
    plt.tight_layout(pad=0)
    plt.savefig(caminho, dpi=150, bbox_inches="tight", transparent=True,
                facecolor="white")
    plt.close()
    print(f"☁️   Nuvem de palavras salva em {caminho}")
    return caminho


def gerar_grafico_topicos(analise: dict, caminho_saida: Path) -> Path:
    topicos = analise.get("topicos_grafico") or analise.get("topicos_principais", [])
    nomes = []
    valores = []
    for i, t in enumerate(topicos):
        nome = t.get("topico") or t.get("nome") or t.get("tema")
        if not nome:
            continue
        valor = t.get("mencoes")
        if valor is None:
            valor = t.get("valor")
        if valor is None:
            valor = t.get("peso")
        try:
            valor = float(valor)
        except (TypeError, ValueError):
            valor = max(1, 5 - i)
        nomes.append(str(nome)[:30])
        valores.append(valor)

    if not nomes:
        sys.exit("❌  Gemini não retornou tópicos para o gráfico.")

    fig, ax = plt.subplots(figsize=(10, 5), facecolor="white")
    
    # Adicionando espaço extra na esquerda e no topo para não tampar os rótulos
    plt.subplots_adjust(left=0.4, right=0.9)
    max_val = max(valores) if valores else 1
    ax.set_xlim(0, max_val * 1.2)

    barras = ax.barh(nomes[::-1], valores[::-1], color="#1450C8", height=0.55)
    ax.set_facecolor("white")
    ax.tick_params(colors="#193278", labelsize=11)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["bottom"].set_color("#555555")
    ax.spines["left"].set_visible(False)
    ax.xaxis.label.set_color("#193278")
    ax.set_xlabel("menções estimadas", color="#555555", fontsize=10)

    for barra, val in zip(barras, valores[::-1]):
        ax.text(barra.get_width() + (max_val * 0.02), barra.get_y() + barra.get_height() / 2,
                str(val), va="center", color="#193278", fontsize=10, fontweight="bold")

    plt.tight_layout()
    caminho = caminho_saida / "grafico_topicos.png"
    plt.savefig(caminho, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close()
    print(f"📊  Gráfico de tópicos salvo em {caminho}")
    return caminho


def gerar_rede_palavras(analise: dict, caminho_saida: Path, transcricoes: list[dict]) -> Path:
    palavras = analise.get("palavras_nuvem") or analise.get("nuvem_palavras") or []
    words_of_interest = [item.get("palavra", "").lower() for item in palavras if item.get("palavra")]
    gemini_weights = {item.get("palavra", "").lower(): float(item.get("peso", 10)) for item in palavras}
    
    if not words_of_interest or not transcricoes:
        print("⚠️ Dados insuficientes para gerar a rede bibliométrica.")
        return caminho_saida / "nuvem_palavras.png"

    texto_total = " ".join([t.get("texto", "").lower() for t in transcricoes])

    # Encontra a posição (índice) de cada ocorrência da palavra/frase no texto inteiro
    occurrences = {w: [] for w in words_of_interest}
    for w in words_of_interest:
        pattern = r'\b' + re.escape(w) + r'\b'
        for match in re.finditer(pattern, texto_total):
            occurrences[w].append(match.start())

    edges = Counter()
    DISTANCE_THRESHOLD = 300 # Distância máxima em caracteres (aprox. 30 a 50 palavras)

    # Conta co-ocorrência baseada na distância física no texto
    for w1, w2 in itertools.combinations(words_of_interest, 2):
        count = 0
        for p1 in occurrences[w1]:
            for p2 in occurrences[w2]:
                if abs(p1 - p2) <= DISTANCE_THRESHOLD:
                    count += 1
        if count > 0:
            pair = tuple(sorted([w1, w2]))
            edges[pair] += count

    G = nx.Graph()
    for w in words_of_interest:
        G.add_node(w)

    for (w1, w2), weight in edges.items():
        if weight > 0:
            G.add_edge(w1, w2, weight=weight)

    if len(G.nodes()) > 0:
        components = list(nx.connected_components(G))
        largest_comp = max(components, key=len)
        
        # Conecta componentes isolados ao componente principal
        if len(components) > 1:
            central_node = max(G.subgraph(largest_comp).degree, key=lambda x: x[1])[0]
            for comp in components:
                if comp != largest_comp:
                    comp_central = max(G.subgraph(comp).degree, key=lambda x: x[1])[0]
                    G.add_edge(central_node, comp_central, weight=1)

    if len(G.nodes()) == 0:
        return caminho_saida / "nuvem_palavras.png"

    # Detecta comunidades (clusters bibliométricos)
    communities = list(greedy_modularity_communities(G, weight='weight'))

    # Paleta de cores para os clusters
    palette = ["#1450C8", "#FF6400", "#BE0000", "#AAC8E6", "#555555", "#193278"]
    node_colors_map = {}
    for i, comm in enumerate(communities):
        color = palette[i % len(palette)]
        for node in comm:
            node_colors_map[node] = color

    node_colors = [node_colors_map.get(node, "#555555") for node in G.nodes()]
    node_sizes = [(gemini_weights.get(node, 10) ** 1.5) * 15 for node in G.nodes()]

    fig, ax = plt.subplots(figsize=(16, 9), facecolor="white")
    pos = nx.spring_layout(G, k=0.8, iterations=50)

    edge_weights = [G[u][v]['weight'] for u, v in G.edges()]
    max_weight = max(edge_weights) if edge_weights else 1
    edge_widths = [0.5 + 6.0 * (w / max_weight) for w in edge_weights]

    nx.draw_networkx_edges(G, pos, ax=ax, alpha=0.25, width=edge_widths, edge_color="#555555")
    nx.draw_networkx_nodes(G, pos, ax=ax, node_size=node_sizes, node_color=node_colors, alpha=0.85, edgecolors="white")
    nx.draw_networkx_labels(G, pos, ax=ax, font_size=11, font_color="#193278", font_weight="bold",
                            bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.8))

    ax.axis("off")
    plt.tight_layout(pad=0)
    caminho = caminho_saida / "rede_palavras.png"
    plt.savefig(caminho, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close()
    print(f"🕸️   Mapa de conexões salvo em {caminho}")
    return caminho


# ═══════════════════════════════════════════════════════════════════════════════
# 4. GERAÇÃO DO PPTX
# ═══════════════════════════════════════════════════════════════════════════════

def _fundo_escuro(slide, prs):
    """Preenche o slide com a cor de fundo escura."""
    from pptx.util import Emu
    fundo = slide.shapes.add_shape(
        1,   # MSO_SHAPE_TYPE.RECTANGLE
        Emu(0), Emu(0),
        prs.slide_width, prs.slide_height,
    )
    fundo.fill.solid()
    fundo.fill.fore_color.rgb = COR_FUNDO
    fundo.line.fill.background()
    fundo.zorder = 0


def _caixa_texto(slide, texto, esquerda, topo, largura, altura,
                 tamanho=18, negrito=False, cor=None, alinhamento=PP_ALIGN.LEFT,
                 quebrar=True):
    cor = cor or COR_BRANCO
    caixa = slide.shapes.add_textbox(esquerda, topo, largura, altura)
    caixa.word_wrap = quebrar
    tf = caixa.text_frame
    tf.word_wrap = quebrar
    p = tf.paragraphs[0]
    p.alignment = alinhamento
    run = p.add_run()
    run.text = texto
    run.font.size = Pt(tamanho)
    run.font.bold = negrito
    run.font.color.rgb = cor
    return caixa


def _linha_decorativa(slide, prs):
    """Linha teal horizontal sob o título."""
    from pptx.util import Emu
    linha = slide.shapes.add_shape(
        1, Inches(0.5), Inches(1.65), Inches(9), Emu(40_000)
    )
    linha.fill.solid()
    linha.fill.fore_color.rgb = COR_DESTAQUE
    linha.line.fill.background()


def slide_capa(prs, transcricoes):
    layout = prs.slide_layouts[6]  # em branco
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)

    # título
    _caixa_texto(slide, TEMA_EVENTO.title(), Inches(1), Inches(2.2),
                 Inches(8), Inches(1.2), tamanho=48, negrito=True,
                 cor=COR_BRANCO, alinhamento=PP_ALIGN.CENTER)
    # subtítulo
    data = datetime.now().strftime("%d/%m/%Y")
    sub  = f"Compilação de {len(transcricoes)} apresentações · {data}"
    _caixa_texto(slide, sub, Inches(1), Inches(3.6),
                 Inches(8), Inches(0.6), tamanho=18,
                 cor=COR_DESTAQUE, alinhamento=PP_ALIGN.CENTER)


def slide_participantes(prs, transcricoes):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Participantes", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    nomes = [t["arquivo"].replace("_", " ").replace("-", " ").title()
             for t in transcricoes]
    cols, linhas_por_col = 2, 5
    col_w = Inches(4.5)
    for i, nome in enumerate(nomes):
        col = i % cols
        linha = i // cols
        x = Inches(0.5) + col * col_w
        y = Inches(1.9) + linha * Inches(0.6)
        _caixa_texto(slide, f"• {nome}", x, y, col_w, Inches(0.5), tamanho=16)


def slide_nuvem(prs, caminho_nuvem: Path):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Nuvem de Palavras", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)
    slide.shapes.add_picture(str(caminho_nuvem),
                             Inches(0.5), Inches(1.5), Inches(9), Inches(5))


def slide_rede(prs, caminho_rede: Path):
    if not caminho_rede.exists() or caminho_rede.name == "nuvem_palavras.png":
        return
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Mapa de Conexões (Análise Bibliométrica)", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)
    slide.shapes.add_picture(str(caminho_rede),
                             Inches(0.5), Inches(1.5), Inches(9), Inches(5))


def slide_topicos(prs, analise: dict, caminho_grafico: Path):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Tópicos Mais Discutidos", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)
    slide.shapes.add_picture(str(caminho_grafico),
                             Inches(0.3), Inches(1.5), Inches(9.4), Inches(5))


def slide_frases(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Frases que Marcaram", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    frases = analise.get("frases_chave", [])
    for i, frase in enumerate(frases[:4]):
        y = Inches(1.8) + i * Inches(1.3)
        # aspas decorativas
        _caixa_texto(slide, "\u201c", Inches(0.5), y, Inches(0.5), Inches(0.8),
                     tamanho=36, cor=COR_DESTAQUE)
        _caixa_texto(slide, frase, Inches(1.0), y + Inches(0.1),
                     Inches(8.5), Inches(0.9), tamanho=15, cor=COR_BRANCO)


def slide_resumo(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Resumo Executivo", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    resumo = analise.get("resumo_executivo", "")
    _caixa_texto(slide, resumo, Inches(0.7), Inches(1.8),
                 Inches(8.6), Inches(2.5), tamanho=18, cor=COR_BRANCO)

    # convergências
    _caixa_texto(slide, "Pontos de convergência:", Inches(0.7), Inches(4.0),
                 Inches(8.6), Inches(0.5), tamanho=15, negrito=True, cor=COR_DESTAQUE)
    conv = analise.get("pontos_convergencia", [])
    texto_conv = "\n".join(f"• {c}" for c in conv[:3])
    _caixa_texto(slide, texto_conv, Inches(0.7), Inches(4.5),
                 Inches(8.6), Inches(2.0), tamanho=14, cor=COR_CINZA)


def slide_insights(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Insights & Divergências", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    topicos = analise.get("topicos_principais", [])
    for i, t in enumerate(topicos[:5]):
        y = Inches(1.8) + i * Inches(1.0)
        _caixa_texto(slide, t["topico"], Inches(0.7), y,
                     Inches(8.6), Inches(0.4), tamanho=15, negrito=True, cor=COR_DESTAQUE)
        _caixa_texto(slide, t.get("descricao", ""), Inches(0.7), y + Inches(0.38),
                     Inches(8.6), Inches(0.5), tamanho=13, cor=COR_CINZA)


def slide_proximos_passos(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Próximos Passos", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    passos = analise.get("proximos_passos", [])
    for i, passo in enumerate(passos[:4]):
        y = Inches(1.8) + i * Inches(1.2)
        num = f"{i+1:02d}"
        # número
        _caixa_texto(slide, num, Inches(0.5), y, Inches(0.5), Inches(0.6),
                     tamanho=22, negrito=True, cor=COR_DESTAQUE)
        # ação
        _caixa_texto(slide, passo.get("acao", ""), Inches(1.1), y,
                     Inches(7.5), Inches(0.5), tamanho=16, negrito=True)
        # detalhe
        detalhe = f"{passo.get('responsavel','')} · {passo.get('prazo','')}"
        _caixa_texto(slide, detalhe, Inches(1.1), y + Inches(0.5),
                     Inches(7.5), Inches(0.45), tamanho=13, cor=COR_CINZA)


def slide_eventos_anuais(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)
    _caixa_texto(slide, "Temas para Eventos Anuais", Inches(0.5), Inches(0.3),
                 Inches(9), Inches(0.7), tamanho=28, negrito=True, cor=COR_DESTAQUE)
    _linha_decorativa(slide, prs)

    eventos = analise.get("eventos_anuais", {})
    if not eventos:
        _caixa_texto(slide, "Nenhum dado de eventos anuais gerado nesta análise. Rode o pipeline novamente.",
                     Inches(1), Inches(3), Inches(8), Inches(1), cor=COR_CINZA, alinhamento=PP_ALIGN.CENTER)
        return

    itens = [
        ("🏆 Desafio de empreendedorismo", eventos.get("desafio", "")),
        ("💻 Hackaton", eventos.get("hackaton", "")),
        ("🛠️ Workshop", eventos.get("workshop", ""))
    ]
    
    # Podcast
    pod = eventos.get("podcast", {})
    if isinstance(pod, dict):
        tema_pod = pod.get("tema", "")
        conv_pod = ", ".join(pod.get("convidados", []))
        texto_pod = f"{tema_pod} (Convidados: {conv_pod})" if conv_pod else tema_pod
    else:
        texto_pod = str(pod)
    itens.append(("🎙️ Podcast", texto_pod))

    y_base = Inches(1.5)
    for i, (nome, desc) in enumerate(itens):
        y = y_base + i * Inches(1.3)
        # Título do evento
        _caixa_texto(slide, nome, Inches(0.8), y, Inches(8.4), Inches(0.4), 
                     tamanho=20, negrito=True, cor=COR_DESTAQUE)
        # Descrição/Tema
        _caixa_texto(slide, desc, Inches(0.8), y + Inches(0.4), Inches(8.4), Inches(0.8), 
                     tamanho=14, cor=COR_BRANCO)


def slide_encerramento(prs, analise: dict):
    layout = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(layout)
    _fundo_escuro(slide, prs)

    _caixa_texto(slide, "Obrigado!", Inches(0.5), Inches(1.8),
                 Inches(9), Inches(1.2), tamanho=48, negrito=True,
                 cor=COR_BRANCO, alinhamento=PP_ALIGN.CENTER)

    rec = analise.get("recomendacao_proximo_evento", "")
    if rec:
        _caixa_texto(slide, f"Próximo evento: {rec}",
                     Inches(1), Inches(3.5), Inches(8), Inches(1.0),
                     tamanho=18, cor=COR_DESTAQUE, alinhamento=PP_ALIGN.CENTER)


def gerar_pptx(transcricoes, analise, caminho_nuvem, caminho_grafico, caminho_rede, pasta_saida):
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)

    slide_capa(prs, transcricoes)
    slide_participantes(prs, transcricoes)
    slide_nuvem(prs, caminho_nuvem)
    slide_rede(prs, caminho_rede)
    slide_topicos(prs, analise, caminho_grafico)
    slide_frases(prs, analise)
    slide_resumo(prs, analise)
    slide_insights(prs, analise)
    slide_proximos_passos(prs, analise)
    slide_eventos_anuais(prs, analise)
    slide_encerramento(prs, analise)

    data = datetime.now().strftime("%Y%m%d_%H%M")
    caminho = pasta_saida / f"apresentacao_{data}.pptx"
    prs.save(str(caminho))
    print(f"\n🎉  Apresentação salva em: {caminho}")
    return caminho


def run_pipeline(
    audio_dir: Path,
    output_dir: Path,
    whisper_model: str | None = None,
    max_workers: int | None = None,
    gemini_api_key: str | None = None,
    gemini_model: str | None = None,
    device: str | None = None,
) -> dict:
    inicio_total = time.time()
    output_dir.mkdir(exist_ok=True)

    # 1. Transcrição
    t0 = time.time()
    transcricoes = transcrever_todos(audio_dir, whisper_model, max_workers, device=device)
    duracao_transcricao = time.time() - t0
    print(f"⏱  Transcrição: {duracao_transcricao:.0f}s")

    # salva transcrições como backup
    with open(output_dir / "transcricoes.json", "w", encoding="utf-8") as f:
        json.dump(transcricoes, f, ensure_ascii=False, indent=2)

    # salva transcrição legível em texto
    with open(output_dir / "transcricao.txt", "w", encoding="utf-8") as f:
        for t in transcricoes:
            f.write(f"=== {t['arquivo']} ===\n")
            f.write(t["texto"] + "\n\n")
    print(f"📝  Transcrição em texto salva em {output_dir / 'transcricao.txt'}")

    # 2. Análise Gemini
    t1 = time.time()
    analise = analisar_com_gemini(transcricoes, gemini_api_key, gemini_model)
    duracao_analise = time.time() - t1
    print(f"⏱  Análise Gemini: {duracao_analise:.0f}s")

    with open(output_dir / "analise.json", "w", encoding="utf-8") as f:
        json.dump(analise, f, ensure_ascii=False, indent=2)

    # 3. Visuais
    t2 = time.time()
    print("\n🎨 Gerando visuais...")
    caminho_nuvem = gerar_nuvem(analise, output_dir, transcricoes)
    caminho_grafico = gerar_grafico_topicos(analise, output_dir)
    caminho_rede = gerar_rede_palavras(analise, output_dir, transcricoes)
    duracao_visuais = time.time() - t2
    print(f"⏱  Visuais: {duracao_visuais:.0f}s")

    # 4. Apresentação
    t3 = time.time()
    print("\n📊 Gerando apresentação...")
    caminho_pptx = gerar_pptx(transcricoes, analise, caminho_nuvem, caminho_grafico, caminho_rede, output_dir)
    duracao_pptx = time.time() - t3
    print(f"⏱  PPTX: {duracao_pptx:.0f}s")

    total = time.time() - inicio_total
    print(f"\n✅  Total: {total:.0f}s")
    return {
        "transcricoes": transcricoes,
        "analise": analise,
        "caminho_nuvem": caminho_nuvem,
        "caminho_grafico": caminho_grafico,
        "caminho_pptx": caminho_pptx,
        "duracoes": {
            "transcricao": duracao_transcricao,
            "analise": duracao_analise,
            "visuais": duracao_visuais,
            "pptx": duracao_pptx,
            "total": total,
        },
        "saida": output_dir,
    }


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    print("═" * 60)
    print("  Pipeline · Análise de reuniões com IA")
    print("═" * 60)
    resultado = run_pipeline(
        AUDIO_DIR,
        OUTPUT_DIR,
        WHISPER_MODEL,
        MAX_WORKERS,
        GEMINI_API_KEY,
        GEMINI_MODEL,
        device=WHISPER_DEVICE,
    )
    print("═" * 60)
    print(f"  Arquivos em: {resultado['saida'].resolve()}")
    print("═" * 60)


if __name__ == "__main__":
    main()
