import importlib.util
import io
import json
import os
import random
import shutil
import ssl
import subprocess
import sys
import sysconfig
import urllib.parse
import urllib.request
from collections import Counter
from datetime import date, datetime
from pathlib import Path
from typing import Optional, List, Tuple

# ==========================
# Dependências (precisa vir antes de importar o pandas)
# ==========================

# nome usado no import -> nome usado no pip
DEPENDENCIAS = {"pandas": "pandas", "openpyxl": "openpyxl"}
if sys.version_info >= (3, 10):
    # Valida o certificado dos sites pelo próprio sistema, como o navegador faz
    DEPENDENCIAS["truststore"] = "truststore"
PASTA_VENV = Path(__file__).resolve().parent / ".venv"
PYTHON_VENV = PASTA_VENV / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def dependencias_faltando() -> List[str]:
    return [pip for modulo, pip in DEPENDENCIAS.items()
            if importlib.util.find_spec(modulo) is None]


def reabrir_app(python):
    """Abre o app de novo, para o Python enxergar o que foi instalado."""
    ambiente = dict(os.environ, MEGA_REABERTO="1")
    sys.exit(subprocess.call([str(python), str(Path(__file__).resolve())], env=ambiente))


def pip_bloqueado() -> bool:
    """Linux recente (Mint, Ubuntu...) não deixa o pip mexer no Python do sistema."""
    marca = Path(sysconfig.get_path("stdlib")) / "EXTERNALLY-MANAGED"
    return sys.prefix == sys.base_prefix and marca.exists()


def verificar_dependencias():
    """Se faltar alguma biblioteca, pergunta se pode instalar."""
    faltando = dependencias_faltando()
    if not faltando:
        return

    nomes = " ".join(faltando)
    if os.environ.get("MEGA_REABERTO"):
        sys.exit(f"⚠ Ainda falta: {nomes}. Instale na mão: {sys.executable} -m pip install {nomes}")

    usar_venv = pip_bloqueado()
    if usar_venv and PYTHON_VENV.exists():
        # já foi instalado antes na pasta .venv do app
        teste = "import " + ", ".join(DEPENDENCIAS)
        if subprocess.call([str(PYTHON_VENV), "-c", teste], stderr=subprocess.DEVNULL) == 0:
            reabrir_app(PYTHON_VENV)

    print(f"Para funcionar, o app precisa instalar: {', '.join(faltando)}")
    if usar_venv:
        print(f"A instalação fica só na pasta do app ({PASTA_VENV.name}), sem mexer no sistema.")
    try:
        resposta = input("Posso instalar agora? Precisa de internet. (s/n): ")
    except EOFError:
        resposta = "n"
    if not resposta.strip().lower().startswith("s"):
        sys.exit("Sem essas bibliotecas o app não abre.")

    python = Path(sys.executable)
    try:
        if usar_venv:
            subprocess.check_call([sys.executable, "-m", "venv", "--clear", str(PASTA_VENV)])
            python, faltando = PYTHON_VENV, list(DEPENDENCIAS.values())
        subprocess.check_call([str(python), "-m", "pip", "install", *faltando])
    except (subprocess.CalledProcessError, OSError):
        print("\n⚠ A instalação falhou. Veja a mensagem acima.")
        if usar_venv:
            print("Se o problema for o venv, rode: sudo apt install python3-venv")
        else:
            print(f"Para tentar na mão: {sys.executable} -m pip install {nomes}")
        sys.exit(1)

    print("\nInstalado. Abrindo o app...\n")
    reabrir_app(python)


if __name__ == "__main__":
    verificar_dependencias()

import pandas as pd  # noqa: E402  (só depois de verificar)

# 📄 Arquivo da sua planilha (mesma pasta do .py)
CAMINHO_PLANILHA = Path(__file__).resolve().parent / "Mega-Sena.xlsx"

# 🌐 Planilha oficial da Caixa (a mesma do botão "Resultados da Mega-Sena
# por ordem crescente" em loterias.caixa.gov.br)
ATUALIZAR_AO_ABRIR = True
# O site da Caixa guarda o endereço do servidor neste arquivo. Lemos dele porque
# o servidor muda de tempos em tempos (já foi servicebus2, hoje é servicebus3).
URL_PARAMETROS = "https://loterias.caixa.gov.br/Style%20Library/json/params.txt"
SERVIDOR_RESERVA = "https://servicebus3.caixa.gov.br/portaldeloterias"
TEMPO_LIMITE = 30  # segundos

# 📝 Seus jogos ficam em arquivo separado, porque o download substitui a
# planilha de resultados inteira
CAMINHO_JOGOS = CAMINHO_PLANILHA.with_name("Meus-Jogos.xlsx")
ABA_JOGOS = "Página1"  # aba onde os jogos ficavam na planilha antiga
COLS_JOGO = ["1º", "2º", "3º", "4º", "5º", "6º"]

# ⏰ Avisa se o último concurso for mais antigo que isto (dias)
DIAS_ALERTA = 18

# 🧱 Nomes das colunas da sua planilha
COL_CONCURSO = "Concurso"
COL_DATA = "Data do Sorteio"
COL_NUMEROS = ["Bola1", "Bola2", "Bola3", "Bola4", "Bola5", "Bola6"]
COL_G6 = "Ganhadores 6 acertos"
COL_G5 = "Ganhadores 5 acertos"

# 🔧 Limites de filtros principais
MAX_POR_DEZENA = 3          # máximo de números na mesma dezena (1–10, 11–20, ...)
MAX_REP_ULTIMO = 2          # máximo de números em comum com o último sorteio
MAX_MULT_3 = 3              # máximo de múltiplos de 3
MAX_MULT_5 = 2              # máximo de múltiplos de 5
MAX_FINAIS_IGUAIS = 2       # máximo de números com o mesmo final (dígito)
MIN_FINAIS_DIFERENTES = 3   # mínimo de finais diferentes

# 🔥 Filtro de números mais sorteados (“quentes”)
TOP_PERCENT = 0.30          # percentual dos números mais sorteados (0.30 = 30% dos 60 → 18)
MIN_TOP_HITS = 2            # mínimo de números quentes no jogo
MAX_TOP_HITS = 4            # máximo de números quentes no jogo

# ⚙️ Limite de tentativas para cobertura máxima antes de cair no modo normal
MAX_TENTATIVAS_COBERTURA = 5000


# ==========================
# Leitura e histórico
# ==========================

def carregar_historico(caminho: str) -> pd.DataFrame:
    """Lê a planilha de histórico da Mega-Sena."""
    path = Path(caminho)
    if not path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {path.resolve()}")
    df = pd.read_excel(path)
    return df


def validar_planilha(df: pd.DataFrame) -> int:
    """Confere se é o formato padrão da Caixa e devolve o último concurso."""
    faltando = [c for c in [COL_CONCURSO, COL_DATA] + COL_NUMEROS if c not in df.columns]
    if faltando:
        raise ValueError(f"faltam as colunas {faltando}")
    concursos = sorted(int(c) for c in df[COL_CONCURSO])
    if not concursos or concursos != list(range(1, len(concursos) + 1)):
        raise ValueError("há concursos faltando ou repetidos")
    nums = df[COL_NUMEROS]
    if not nums.isin(range(1, 61)).all().all() or (nums.nunique(axis=1) != 6).any():
        raise ValueError("há números inválidos")
    return concursos[-1]


def separar_meus_jogos():
    """Salva a aba de jogos em Meus-Jogos.xlsx antes de trocar a planilha."""
    if CAMINHO_JOGOS.exists() or not CAMINHO_PLANILHA.exists():
        return
    abas = pd.read_excel(CAMINHO_PLANILHA, sheet_name=None)
    if ABA_JOGOS in abas:
        abas[ABA_JOGOS].to_excel(CAMINHO_JOGOS, sheet_name=ABA_JOGOS, index=False)
        print(f"Seus jogos foram copiados para {CAMINHO_JOGOS.name}.")


def criar_contexto_ssl() -> ssl.SSLContext:
    """
    O Python só conhece os certificados já gravados no Windows. O truststore
    pede a validação ao sistema, que busca os que faltam. A checagem de
    segurança continua ligada nos dois casos.
    """
    try:
        import truststore
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    except ImportError:  # Python anterior ao 3.10
        return ssl.create_default_context()


def baixar(url: str) -> bytes:
    pedido = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(
        pedido, timeout=TEMPO_LIMITE, context=criar_contexto_ssl()
    ) as resposta:
        return resposta.read()


def descobrir_servidor() -> str:
    """Lê do site da Caixa o endereço atual; se não der, usa o de reserva."""
    try:
        servidor = json.loads(baixar(URL_PARAMETROS).decode("utf-8-sig"))["urlapiloterias"]
        partes = urllib.parse.urlparse(servidor)
        if partes.scheme == "https" and (partes.hostname or "").endswith(".caixa.gov.br"):
            return servidor.rstrip("/")
    except Exception:
        pass
    return SERVIDOR_RESERVA


def ultimo_concurso_local() -> int:
    """Último concurso da planilha da pasta, ou 0 se ela não existe ou não serve."""
    if not CAMINHO_PLANILHA.exists():
        print(f"{CAMINHO_PLANILHA.name} não está na pasta.")
        return 0
    try:
        ultimo = validar_planilha(pd.read_excel(CAMINHO_PLANILHA))
    except PermissionError:
        raise
    except Exception as erro:
        print(f"⚠ A {CAMINHO_PLANILHA.name} da pasta tem problema: {erro}")
        return 0
    print(f"{CAMINHO_PLANILHA.name} encontrada na pasta, até o concurso {ultimo}.")
    return ultimo


def atualizar_planilha():
    """
    1. Vê se a planilha já está na pasta e até qual concurso ela vai.
    2. Pergunta à Caixa qual é o último concurso (consulta pequena).
    3. Só baixa a planilha se ela não existir ou estiver atrasada.
    Se algo falhar, a planilha da pasta não é alterada.
    """
    temporario = CAMINHO_PLANILHA.with_name("Mega-Sena.baixando")
    try:
        atual = ultimo_concurso_local()
        servidor = descobrir_servidor()
        if atual:
            oficial = int(json.loads(baixar(f"{servidor}/api/megasena"))["numero"])
            if atual >= oficial:
                print("Já está em dia, não precisei baixar.\n")
                return
            print(f"A Caixa já está no concurso {oficial}.")

        print("Baixando a planilha da Caixa...")
        conteudo = baixar(f"{servidor}/api/resultados/download?modalidade=Mega-Sena")
        novo = validar_planilha(pd.read_excel(io.BytesIO(conteudo)))
        if atual and novo <= atual:
            print(f"A planilha da Caixa ainda não tem o concurso {oficial}. Mantive a sua.\n")
            return

        if CAMINHO_PLANILHA.exists():
            if atual:
                separar_meus_jogos()
            shutil.copy2(CAMINHO_PLANILHA, CAMINHO_PLANILHA.with_name("Mega-Sena-anterior.xlsx"))
        temporario.write_bytes(conteudo)
        temporario.replace(CAMINHO_PLANILHA)
        print(f"Planilha atualizada até o concurso {novo}.\n")
    except PermissionError:
        temporario.unlink(missing_ok=True)
        print("⚠ Sem acesso ao arquivo. Feche a planilha no Excel e abra o app de novo.\n")
    except Exception as erro:
        temporario.unlink(missing_ok=True)
        print(f"⚠ Não consegui atualizar: {erro}")
        if "CERTIFICATE_VERIFY_FAILED" in str(erro):
            print("  O sistema não reconheceu o certificado do site. Abra loterias.caixa.gov.br")
            print("  no Edge ou no Chrome uma vez e tente de novo. Em rede de empresa ou com")
            print("  antivírus que filtra a internet, teste em outra rede.")
        print("  Para atualizar na mão, baixe em loterias.caixa.gov.br (Mega-Sena)")
        print("  e salve nesta pasta como Mega-Sena.xlsx.\n")


def obter_combinacoes_sorteadas(df: pd.DataFrame):
    """Retorna um set com TODAS as combinações já sorteadas (tuplas ordenadas)."""
    combinacoes = set()
    for _, row in df[COL_NUMEROS].iterrows():
        nums = tuple(sorted(int(row[col]) for col in COL_NUMEROS))
        combinacoes.add(nums)
    return combinacoes


def obter_ultimo_concurso_numeros(df: pd.DataFrame) -> List[int]:
    """Retorna os 6 números do último concurso (ordenados)."""
    df_sorted = df.sort_values(COL_CONCURSO)
    last = df_sorted.tail(1).iloc[0]
    nums = sorted(int(last[col]) for col in COL_NUMEROS)
    return nums


def contar_frequencias(df: pd.DataFrame) -> dict:
    """Conta quantas vezes cada número (1–60) apareceu na história."""
    freq = {n: 0 for n in range(1, 61)}
    for col in COL_NUMEROS:
        for val in df[col]:
            n = int(val)
            if 1 <= n <= 60:
                freq[n] += 1
    return freq


def gerar_jogo_aleatorio_simples():
    """Gera 6 números aleatórios distintos entre 1 e 60, ordenados."""
    return sorted(random.sample(range(1, 61), 6))


# ==========================
# Filtro 1 — consecutivos
# ==========================

def tamanho_maximo_sequencia(jogo):
    """Retorna o tamanho da maior sequência de números consecutivos no jogo."""
    maior = 1
    atual = 1
    for i in range(1, len(jogo)):
        if jogo[i] == jogo[i - 1] + 1:
            atual += 1
            if atual > maior:
                maior = atual
        else:
            atual = 1
    return maior


def tem_sequencia_improvavel(jogo):
    """Descarta se tiver 4 ou mais números consecutivos."""
    return tamanho_maximo_sequencia(jogo) >= 4


# ==========================
# Filtro 2 — pares x ímpares
# ==========================

def quantidade_pares(jogo):
    return sum(1 for n in jogo if n % 2 == 0)


def tem_pares_improvaveis(jogo):
    """Aceita só se tiver entre 2 e 4 pares."""
    q_pares = quantidade_pares(jogo)
    return not (2 <= q_pares <= 4)


# ==========================
# Filtro 3 — dezenas
# ==========================

def contagem_dezenas(jogo):
    """
    Retorna uma lista com a contagem de números em cada dezena:
    índice 0 -> 1–10
    índice 1 -> 11–20
    ...
    índice 5 -> 51–60
    """
    dezenas = [0] * 6
    for n in jogo:
        idx = (n - 1) // 10
        dezenas[idx] += 1
    return dezenas


def tem_dezenas_improvaveis(jogo):
    """Descarta se tiver mais que MAX_POR_DEZENA números na mesma dezena."""
    dezenas = contagem_dezenas(jogo)
    return max(dezenas) > MAX_POR_DEZENA


# ==========================
# Filtro 4 — dezena inicial padrão (como estava antes)
# ==========================

def obter_dezenas_iniciais_ultimos_concursos(
    df: pd.DataFrame, n: int = 5
) -> Tuple[List[int], List[int]]:
    """
    Para cada um dos últimos N concursos:
      - pega o menor número
      - calcula a dezena dele (0 a 5)
    """
    df_sorted = df.sort_values(COL_CONCURSO)
    ultimos = df_sorted.tail(n)
    dezenas = []
    menores = []

    for _, row in ultimos[COL_NUMEROS].iterrows():
        nums = sorted(int(row[col]) for col in COL_NUMEROS)
        menor = nums[0]
        dez_idx = (menor - 1) // 10
        menores.append(menor)
        dezenas.append(dez_idx)

    return dezenas, menores


def detectar_dezena_padrao(dezenas: List[int], k_min: int = 4) -> Optional[int]:
    """
    Se nos últimos k_min (ou mais) concursos a dezena inicial for a mesma,
    retorna o índice dessa dezena (0 a 5). Caso contrário, retorna None.
    """
    if len(dezenas) < k_min:
        return None

    # tenta padrão de 5, depois de 4
    for k in (5, 4):
        if len(dezenas) >= k:
            ultimos_k = dezenas[-k:]
            if len(set(ultimos_k)) == 1:
                return ultimos_k[0]

    return None


# ==========================
# Filtro 5 — repetição com o último sorteio
# ==========================

def tem_muitos_repetidos_com_ultimo(jogo, ultimo_jogo, max_repetidos=MAX_REP_ULTIMO):
    """
    Descarta se tiver mais que 'max_repetidos' números em comum
    com o último sorteio.
    """
    set_jogo = set(jogo)
    set_ultimo = set(ultimo_jogo)
    repetidos = len(set_jogo & set_ultimo)
    return repetidos > max_repetidos


# ==========================
# Filtro 6 — finais (dígitos)
# ==========================

def tem_finais_improvaveis(jogo):
    """
    Descarta se:
      - algum final aparece mais que MAX_FINAIS_IGUAIS vezes
      - ou se houver menos que MIN_FINAIS_DIFERENTES finais distintos
    """
    finais = [n % 10 for n in jogo]
    contagem = {}
    for f in finais:
        contagem[f] = contagem.get(f, 0) + 1

    if max(contagem.values()) > MAX_FINAIS_IGUAIS:
        return True

    if len(contagem.keys()) < MIN_FINAIS_DIFERENTES:
        return True

    return False


# ==========================
# Filtro 7 — múltiplos de 3 e 5
# ==========================

def tem_multiplos_improvaveis(jogo):
    """
    Descarta se:
      - tiver mais que MAX_MULT_3 múltiplos de 3
      - ou mais que MAX_MULT_5 múltiplos de 5
    """
    mult3 = sum(1 for n in jogo if n % 3 == 0)
    mult5 = sum(1 for n in jogo if n % 5 == 0)
    if mult3 > MAX_MULT_3:
        return True
    if mult5 > MAX_MULT_5:
        return True
    return False


# ==========================
# Filtro 8 — números quentes (mais sorteados)
# ==========================

def construir_conjunto_quentes(freq: dict) -> List[int]:
    """
    A partir do dicionário de frequências, retorna a lista de números
    considerados 'quentes' (mais sorteados), com base em TOP_PERCENT.
    """
    total_nums = len(freq)
    qtd_top = int(round(total_nums * TOP_PERCENT))
    if qtd_top < 1:
        qtd_top = 1

    # ordena do mais frequente pro menos
    ordenados = sorted(freq.items(), key=lambda x: x[1], reverse=True)
    top_numeros = [n for n, _ in ordenados[:qtd_top]]
    return top_numeros


def tem_quentes_improvaveis(jogo, quentes_set):
    """
    Descarta se o número de 'quentes' no jogo NÃO estiver entre
    MIN_TOP_HITS e MAX_TOP_HITS.
    """
    if not quentes_set:
        return False

    count_quentes = sum(1 for n in jogo if n in quentes_set)
    return not (MIN_TOP_HITS <= count_quentes <= MAX_TOP_HITS)


# ==========================
# Funções de geração
# ==========================

def passa_todos_filtros(
    jogo,
    combinacoes_sorteadas,
    ultimo_jogo,
    quentes_set,
    dezena_inicial_para_evitar: Optional[int] = None,
) -> bool:
    """Aplica todos os filtros definidos ao jogo."""
    if tuple(jogo) in combinacoes_sorteadas:
        return False

    if tem_sequencia_improvavel(jogo):
        return False

    if tem_pares_improvaveis(jogo):
        return False

    if tem_dezenas_improvaveis(jogo):
        return False

    if dezena_inicial_para_evitar is not None:
        dez_jogo = (jogo[0] - 1) // 10
        if dez_jogo == dezena_inicial_para_evitar:
            return False

    if tem_muitos_repetidos_com_ultimo(jogo, ultimo_jogo):
        return False

    if tem_finais_improvaveis(jogo):
        return False

    if tem_multiplos_improvaveis(jogo):
        return False

    if tem_quentes_improvaveis(jogo, quentes_set):
        return False

    return True


def gerar_jogo_novo_normal(
    combinacoes_sorteadas,
    ultimo_jogo,
    quentes_set,
    dezena_inicial_para_evitar: Optional[int] = None,
):
    """Gera jogo usando apenas random.sample + filtros (modo normal)."""
    while True:
        jogo = gerar_jogo_aleatorio_simples()

        if passa_todos_filtros(
            jogo,
            combinacoes_sorteadas,
            ultimo_jogo,
            quentes_set,
            dezena_inicial_para_evitar,
        ):
            return jogo


def gerar_jogo_novo_cobertura(
    combinacoes_sorteadas,
    ultimo_jogo,
    quentes_set,
    contagem_global: dict,
    dezena_inicial_para_evitar: Optional[int] = None,
):
    """
    Gera jogo priorizando números menos usados na contagem_global,
    mas com relaxamento progressivo e fallback para o modo normal.
    """
    numeros = list(range(1, 61))
    tentativas = 0

    while True:
        tentativas += 1

        # nível de "relaxamento" conforme o número de tentativas
        if tentativas < 1000:
            delta = 0      # só números com uso mínimo
        elif tentativas < 3000:
            delta = 1      # permite usar números com min ou min+1
        else:
            delta = 2      # min, min+1, min+2

        min_count = min(contagem_global.values())
        limite = min_count + delta

        pool = [n for n in numeros if contagem_global.get(n, 0) <= limite]

        # se por algum motivo o pool ficou pequeno demais, usa todos
        if len(pool) < 6:
            pool = numeros

        candidato = sorted(random.sample(pool, 6))

        if passa_todos_filtros(
            candidato,
            combinacoes_sorteadas,
            ultimo_jogo,
            quentes_set,
            dezena_inicial_para_evitar,
        ):
            return candidato

        # se não achar nada depois de muitas tentativas, cai pro modo normal
        if tentativas >= MAX_TENTATIVAS_COBERTURA:
            return gerar_jogo_novo_normal(
                combinacoes_sorteadas,
                ultimo_jogo,
                quentes_set,
                dezena_inicial_para_evitar=dezena_inicial_para_evitar,
            )


def gerar_bloco_cobertura(proibidos, ultimo_jogo):
    """Divide os 60 números em 10 jogos sem repetir nenhum.

    Parte de uma divisão aleatória e troca números entre os jogos até todos
    passarem nos filtros; se emperrar, recomeça com outra divisão.
    Só funciona sem o filtro de quentes e sem evitar dezena inicial.
    """
    def ruim(jogo):
        return not passa_todos_filtros(jogo, proibidos, ultimo_jogo, set())

    while True:
        numeros = random.sample(range(1, 61), 60)
        bloco = [tuple(sorted(numeros[i:i + 6])) for i in range(0, 60, 6)]
        ruins = sum(map(ruim, bloco))
        for _ in range(5000):
            if ruins == 0:
                return bloco
            a, b = random.sample(range(10), 2)
            x, y = random.choice(bloco[a]), random.choice(bloco[b])
            novo_a = tuple(sorted(set(bloco[a]) - {x} | {y}))
            novo_b = tuple(sorted(set(bloco[b]) - {y} | {x}))
            novos = (ruins - ruim(bloco[a]) - ruim(bloco[b])
                     + ruim(novo_a) + ruim(novo_b))
            if novos <= ruins:
                bloco[a], bloco[b], ruins = novo_a, novo_b, novos


def formatar_jogo(jogo):
    return "  ".join(f"{n:02d}" for n in jogo)


# ==========================
# Data do último concurso e conferência
# ==========================

def converter_data(valor):
    """Aceita data do Excel ou texto dd/mm/aaaa (a planilha tem os dois)."""
    if isinstance(valor, str):
        return datetime.strptime(valor.strip(), "%d/%m/%Y")
    return pd.Timestamp(valor).to_pydatetime()


def mostrar_data_ultimo(df):
    ultimo = df.sort_values(COL_CONCURSO).iloc[-1]
    data = converter_data(ultimo[COL_DATA])
    dias = (date.today() - data.date()).days
    print(f"Último concurso       : {ultimo[COL_CONCURSO]} de {data:%d/%m/%Y} (há {dias} dias)")
    if dias > DIAS_ALERTA:
        print("⚠ A planilha parece desatualizada.")


def conferir_jogos(df):
    """Compara os jogos de Meus-Jogos.xlsx com um concurso da planilha."""
    separar_meus_jogos()
    if not CAMINHO_JOGOS.exists():
        print(f"Não encontrei {CAMINHO_JOGOS.name} na pasta do app.")
        return
    meus_jogos = pd.read_excel(CAMINHO_JOGOS)
    ultimo = int(df[COL_CONCURSO].max())
    texto = input(f"Conferir com qual concurso? (Enter = {ultimo}) ").strip()
    linha = df[df[COL_CONCURSO].astype(str) == (texto or str(ultimo))]
    if linha.empty:
        print("Esse concurso não está na planilha.")
        return
    sorteio = sorted(int(linha.iloc[0][c]) for c in COL_NUMEROS)
    print(f"\nNúmeros sorteados: {formatar_jogo(sorteio)}")

    resultado = []
    for _, row in meus_jogos.iterrows():
        jogo = sorted(int(row[c]) for c in COLS_JOGO)
        resultado.append((row["JOGO"], jogo, sorted(set(jogo) & set(sorteio))))
    resultado.sort(key=lambda r: -len(r[2]))
    totais = Counter(len(r[2]) for r in resultado)
    for k in sorted(totais, reverse=True):
        print(f"  {k} acerto(s): {totais[k]} jogo(s)")
    for num, jogo, acertos in resultado:
        if len(acertos) >= 3:
            print(f"Jogo {num:02d}: {formatar_jogo(jogo)} -> acertou {formatar_jogo(acertos)}")


# ==========================
# Telas
# ==========================

def ler_opcao(pergunta: str, validas) -> str:
    """Repete a pergunta até vir uma das opções válidas."""
    while True:
        resposta = input(pergunta).strip()
        if resposta in validas:
            return resposta
        print(f"Opção inválida. Digite {', '.join(validas)}.")


def titulo(texto: str):
    print(f"\n--- {texto} ---")


def nome_faixa(dezena_idx: int) -> str:
    return f"{dezena_idx * 10 + 1} a {dezena_idx * 10 + 10}"


def sim_nao(valor: bool) -> str:
    return "SIM" if valor else "NÃO"


class App:
    def __init__(self, df: pd.DataFrame):
        self.df = df
        # começa com os sorteados e vai recebendo os jogos gerados
        self.combinacoes_usadas = obter_combinacoes_sorteadas(df)
        self.total_distintas = len(self.combinacoes_usadas)
        self.ultimo_jogo = obter_ultimo_concurso_numeros(df)
        self.freq = contar_frequencias(df)
        self.quentes = sorted(construir_conjunto_quentes(self.freq))
        self.dezenas_ultimos, self.menores_ultimos = (
            obter_dezenas_iniciais_ultimos_concursos(df, n=5)
        )
        self.dezena_padrao = detectar_dezena_padrao(self.dezenas_ultimos, k_min=4)

        # Opções que o usuário pode mudar
        self.cobertura = False
        self.usar_quentes = True
        self.evitar_dezena = False
        self.reiniciar_cobertura()

    def reiniciar_cobertura(self):
        self.contagem_global = {n: 0 for n in range(1, 61)}
        self.fila = []

    # ---------- Geração ----------

    def cobertura_total(self) -> bool:
        # 60 números a cada 10 jogos só é possível sem quentes e sem evitar
        # dezena: 10 jogos com 2+ quentes pedem 20, e o TOP 30% só tem 18.
        return self.cobertura and not self.usar_quentes and not self.evitar_dezena

    def novo_jogo(self) -> List[int]:
        if self.cobertura_total():
            if not self.fila:
                self.fila = gerar_bloco_cobertura(self.combinacoes_usadas, self.ultimo_jogo)
            jogo = list(self.fila.pop())
        else:
            quentes_set = set(self.quentes) if self.usar_quentes else set()
            evitar = self.dezena_padrao if self.evitar_dezena else None
            if self.cobertura:
                jogo = gerar_jogo_novo_cobertura(
                    self.combinacoes_usadas, self.ultimo_jogo, quentes_set,
                    self.contagem_global, dezena_inicial_para_evitar=evitar,
                )
                for n in jogo:
                    self.contagem_global[n] += 1
            else:
                jogo = gerar_jogo_novo_normal(
                    self.combinacoes_usadas, self.ultimo_jogo, quentes_set,
                    dezena_inicial_para_evitar=evitar,
                )
        self.combinacoes_usadas.add(tuple(jogo))  # não repete jogo já gerado
        return jogo

    def tela_gerar(self):
        titulo("GERAR JOGOS")
        self.mostrar_opcoes()
        while True:
            texto = input("\nQuantos jogos? (Enter = voltar ao menu) ").strip()
            if texto in ("", "0"):
                return
            if not texto.isdigit():
                print("Digite um número inteiro, por exemplo 10.")
                continue
            print()
            for i in range(1, int(texto) + 1):
                print(f"Jogo {i:02d}: {formatar_jogo(self.novo_jogo())}")

    # ---------- Opções ----------

    def mostrar_opcoes(self):
        print(f"  Forma de gerar  : {'Espalhar os números' if self.cobertura else 'Normal'}")
        print(f"  Números quentes : {sim_nao(self.usar_quentes)}")
        if self.dezena_padrao is not None:
            print(f"  Evitar começar com {nome_faixa(self.dezena_padrao)}: "
                  f"{sim_nao(self.evitar_dezena)}")

    def tela_opcoes(self):
        while True:
            titulo("OPÇÕES (digite o número para trocar)")
            print(f"1 - Forma de gerar: {'ESPALHAR OS NÚMEROS' if self.cobertura else 'NORMAL'}")
            print("      Normal: cada jogo é sorteado sem olhar os outros")
            print("      Espalhar: evita repetir números entre os jogos (cobertura máxima)")
            print(f"2 - Usar números quentes: {sim_nao(self.usar_quentes)}")
            print(f"      Cada jogo leva de {MIN_TOP_HITS} a {MAX_TOP_HITS} dos "
                  f"{len(self.quentes)} números mais sorteados")
            validas = ["1", "2"]
            if self.dezena_padrao is not None:
                faixa = nome_faixa(self.dezena_padrao)
                print(f"3 - Evitar começar com {faixa}: {sim_nao(self.evitar_dezena)}")
                print(f"      Nos últimos concursos, o menor número saiu sempre de {faixa}")
                validas.append("3")
            if self.cobertura_total():
                print("\nCom estas opções, cada 10 jogos usam os 60 números, uma vez cada.")
            elif self.cobertura:
                print("\nPara cada 10 jogos usarem os 60 números, deixe só a opção 1 ligada.")

            opcao = input("\nTrocar qual? (Enter = voltar ao menu) ").strip()
            if opcao in ("", "0"):
                return
            if opcao not in validas:
                print("Opção inválida.")
                continue
            if opcao == "1":
                self.cobertura = not self.cobertura
            elif opcao == "2":
                self.usar_quentes = not self.usar_quentes
            else:
                self.evitar_dezena = not self.evitar_dezena
            self.reiniciar_cobertura()

    # ---------- Estatísticas e regras ----------

    def tela_estatisticas(self):
        titulo("ESTATÍSTICAS")
        print(f"Concursos na planilha : {len(self.df)}")
        print(f"Combinações distintas : {self.total_distintas}")
        print(f"Menor número dos últimos 5 concursos: {self.menores_ultimos}")
        print("Faixa desses números: "
              + ", ".join(nome_faixa(d) for d in self.dezenas_ultimos))
        if self.dezena_padrao is None:
            print("Nenhum padrão forte de mesma faixa inicial nos últimos 4 ou 5 concursos.")
        else:
            print(f"⚠ Padrão: o menor número saiu sempre de {nome_faixa(self.dezena_padrao)}.")

        print("\nTop 10 números mais sorteados:")
        top10 = sorted(self.freq.items(), key=lambda x: x[1], reverse=True)[:10]
        for n, f in top10:
            print(f"  Número {n:02d} -> {f} vezes")
        print(f"\nNúmeros quentes (TOP {int(TOP_PERCENT * 100)}% mais sorteados):")
        print(f"  {formatar_jogo(self.quentes)}")

        titulo("REGRAS DOS JOGOS")
        print(" - Não repetir combinação já sorteada")
        print(" - Máx 3 números consecutivos")
        print(" - Entre 2 e 4 números pares")
        print(f" - No máx {MAX_POR_DEZENA} números na mesma dezena")
        print(f" - No máx {MAX_REP_ULTIMO} números em comum com o último sorteio")
        print(f" - No máx {MAX_FINAIS_IGUAIS} números com o mesmo final,")
        print(f"   e pelo menos {MIN_FINAIS_DIFERENTES} finais diferentes")
        print(f" - No máx {MAX_MULT_3} múltiplos de 3 e {MAX_MULT_5} múltiplos de 5")
        if self.usar_quentes:
            print(f" - Entre {MIN_TOP_HITS} e {MAX_TOP_HITS} números quentes")
        if self.evitar_dezena:
            print(f" - Não começar com número de {nome_faixa(self.dezena_padrao)}")
        input("\nEnter para voltar ao menu ")

    # ---------- Menu ----------

    def menu(self):
        while True:
            titulo("MENU")
            print("1 - Gerar jogos")
            print("2 - Conferir meus jogos")
            print("3 - Ver estatísticas e regras")
            print("4 - Mudar opções de geração")
            print("0 - Sair")
            opcao = ler_opcao("\nO que você quer fazer? ", ("1", "2", "3", "4", "0"))
            if opcao == "1":
                self.tela_gerar()
            elif opcao == "2":
                titulo("CONFERIR MEUS JOGOS")
                conferir_jogos(self.df)
                input("\nEnter para voltar ao menu ")
            elif opcao == "3":
                self.tela_estatisticas()
            elif opcao == "4":
                self.tela_opcoes()
            else:
                print("Até mais!")
                return


# ==========================
# main()
# ==========================

def main():
    print("=== MEGA-SENA ===\n")
    if ATUALIZAR_AO_ABRIR:
        atualizar_planilha()
    if not CAMINHO_PLANILHA.exists():
        print("Sem a planilha não dá para continuar.")
        return

    df = carregar_historico(CAMINHO_PLANILHA)
    app = App(df)
    mostrar_data_ultimo(df)
    print(f"Números sorteados     : {formatar_jogo(app.ultimo_jogo)}")
    app.menu()


if __name__ == "__main__":
    main()
