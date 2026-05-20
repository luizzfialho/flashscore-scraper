"""
EXTRATOR MASTER FLASHSCORE - VERSÃO FINAL (WINDOWS)
----------------------------------------------------
Ferramenta de automação para extração de dados de jogos de futebol do site Flashscore.
Coleta partidas de Hoje ou Amanhã, incluindo horários, nomes dos times e cotações (Odds 1x2).
Formata dados para fácil colagem em planilhas (Excel/Google Sheets).

Dependências:
    pip install playwright pandas pyperclip
    playwright install chromium
"""

from playwright.sync_api import sync_playwright
import pandas as pd
import time
import re
import unicodedata
from datetime import datetime

# ==============================================================================
# CONFIGURAÇÕES DE FILTRAGEM
# ==============================================================================

LIGAS_ALVO = [
    # Europa — Ligas Principais
    "PREMIER LEAGUE",   "CHAMPIONSHIP",     "LALIGA",          "LALIGA2",
    "BUNDESLIGA",       "SERIE A",          "SERIE B",         "LIGUE 1",
    "LIGUE 2",          "EREDIVISIE",       "EERSTE DIVISIE",  "PREMIERSHIP",
    "LIGA PORTUGAL",    "SUPER LIG",        "SUPERLIGA",       "LIGA DO CHIPRE",

    # Competições Europeias (UEFA)
    "CHAMPIONS LEAGUE", "LIGA DOS CAMPEÕES",
    "LIGA EUROPA",      "LIGA CONFERENCIA",

    # Copas Nacionais — Europa
    "COPA DA INGLATERRA",   "COPA DA LIGA",        "COPA DA ALEMANHA",
    "COPA DO REI",          "COPA DA FRANCA",      "COPA DA ITALIA",
    "TACA DE PORTUGAL",     "COPA DA SUÍÇA",       "COPA DA GRECIA",
    "COPA DOS PAISES BAIXOS",

    # América do Sul
    "BRASILEIRÃO",          "BRASILEIRÃO BETANO",  "COPA BETANO DO BRASIL",
    "COPA DO BRASIL",       "PAULISTA",            "CARIOCA",
    "MINEIRO",              "GAUCHÃO",             "LIGA DE PRIMERA",
    "CATARINENSE",          "LIGA PROFESIONAL",    "COPA ARGENTINA",
    "COPA DE LA LIGA",

    # Competições Continentais — América
    "LIBERTADORES",         "SUL-AMERICANA",

    # América do Norte
    "LIGA MX",              "MLS",

    # Ásia e Oceania
    "LIGA J1",              "A-LEAGUE",
    "LIGA DOS CAMPEÕES DA AFC",

    # Internacional / Global
    "COPA INTERNACIONAL",   "COPA INTERCONTINENTAL FIFA",
    "COPA DAS NACOES AFRICANAS",
]

BLOQUEIO_PAISES_TERMOS = [
    # Países não monitorados
    "AZERBAIJAO", "AZERBAIJAN", "JAMAICA", "EGITO", "EGYPT", "RUSSIA",
    "CHINA", "INDIA", "ARABIA", "SAUDI", "KUWAIT", "KENYA", "QUENIA",
    "GUINE", "GUINEA", "SERRA LEOA", "SIERRA LEONE", "RUANDA", "RWANDA", "MOLDAVIA",
    "GANA", "GHANA", "UGANDA", "TANZANIA", "SUDAO", "ETIOPIA", "MALI", "UCRANIA",
    "ARGELIA", "ALGERIA", "IRA", "IRAN", "IRAQUE", "UZBEQUISTAO", "UZBEKISTAN",
    "LIBIA", "MALAWI", "MALASIA", "NIGER", "SERVIA",
    "ZAMBIA", "BENIN", "TRINIDAD", "TOBAGO", "FINLANDIA", "ARMENIA",
    "BURKINA", "FASO", "MALTA", "OMAN", "SEYCHELLES", "SIRIA", "CHIPRE",
    "ALBANIA", "BAHREIN", "ESWATINI", "ILHAS MAURICIO", "IRLANDA", "ILHAS FAROE",
    "ROMENIA", "ANTIGUA", "BARBUDA", "CONGO", "KOSOVO", "LESOTO", "COSTA DO MARFIM",
    "NICARAGUA", "SENEGAL", "TAIWAN", "NORTE DA IRLANDA", "NORTHERN IRELAND",
    "PAIS DE GALES", "WALES", "GALES", "SAN MARINO", "INDONESIA", "BERMUDA",
    "SINGAPURA", "TUNISIA", "HONG KONG", "BARBADOS", "BOTSUANA", "ISLANDIA",
    "AFRICA DO SUL", "JORDANIA", "TAILANDIA", "PARAGUAI", "NORUEGA", "CATAR",
    "CAZAQUISTAO", "CANADA", "ILHAS FIJI", "MONGOLIA", "BUTAO",

    # Divisões específicas bloqueadas
    "LIGA PORTUGAL 2", "EQUADOR SERIE B", "LIGA DOS CAMPEOES DA AFC 2",
    "COPA DE LA LIGA AUF", "USL CHAMPIONSHIP", "COPA DA ITALIA - SERIE C",
    "COPA DA ITALIA - SERIE D", "PAULISTA A3", "LIGA DOS CAMPEOES DA CAF",
    "LIGA PREMIER SERIE A", "LIGA PREMIER SERIE B", "LIGA DOS CAMPEOES DA OFC",
    "MLS NEXT PRO", "PAULISTA A2", "PAULISTA A4", "PREMIER LEAGUE DA CRIMEIA",
    "PREMIER LEAGUE NACIONAL", "SUPERLIGA 2", "PREMIER LEAGUE DE QUEENSLAND",
    "PREMIER LEAGUE DE VICTORIA", "VICTORIA PREMIER LEAGUE 2", "PAULISTA B",
    "SEGUNDA LIGA", "CARIOCA C", "CARIOCA 2", "CATARINENSE 2",

    # Jogos virtuais e categorias de base
    "SRL", "SIMULATED", "E-SOCCER", "VIRTUAL",
    "SUB-23", "REVELACAO", "RESERVA", "YOUTH", "JUVENIL",

    # Futebol feminino
    "WOMEN", "FEMININ", "FEMININO", "FEMININA", "FEM",
    "DAMAS", "WOMENS", "LADIES", "FRAUEN",
    " W ", " W.", " W-", " F ", " F.", " F-", "-W-", "-F-",
]

TERMOS_PROIBIDOS_TIME = [
    "U23", "U21", "U20", "U19", "U18", "U17",
    "SUB-21", "SUB-20", "SUB-18", "YOUTH",
    "SRL", "SIMULATED", "E-SOCCER",
    "WOMEN", "FEMININ", "FEMININO", "FEMININA", "FEM",
    " W ", " W.", " W-", " F ", " F.", " F-",
]

SIGLAS_OBRIGATORIAS = {
    "FC", "FK", "AEK", "AS", "AFC", "SC", "SV", "RB", "PSG", "OSC",
    "PSV", "AC", "CD", "RJ", "SP", "RS", "MG", "US", "GO", "CSKA"
}

PAISES_PARA_REMOVER_NOME = [
    "INGLATERRA", "ESPANHA", "ITALIA", "ALEMANHA", "FRANCA",
    "HOLANDA", "TURQUIA", "ARGENTINA", "MEXICO", "CHILE", "ESCOCIA",
    "EUA", "BRASIL", "MUNDO", "EUROPA", "CHIPRE", "BULGARIA", "GRECIA",
    "BOLIVIA", "EQUADOR", "ECUADOR", "SCOTLAND",
    "SWITZERLAND", "COLOMBIA", "SUICA", "JAPAO",
]

# ==============================================================================
# FUNÇÕES DE PROCESSAMENTO DE TEXTO
# ==============================================================================

def normalizar_para_comparar(texto):
    """Padroniza strings para comparação: maiúsculas, sem acentos, sem pontuação."""
    sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFD', str(texto))
        if unicodedata.category(c) != 'Mn'
    )
    t = sem_acentos.upper().replace(":", "").replace("-", "").replace(".", "")
    return " ".join(t.split())


def verificar_bloqueio_por_palavra_completa(texto_normalizado, bloqueio_set):
    """
    Verifica se algum termo do bloqueio aparece como palavra completa no texto.
    Previne que 'IRA' bloqueie 'BRASILEIRAO'.
    """
    palavras = set(re.findall(r'\b[\wÀ-ÿ]+\b', texto_normalizado))
    if palavras & bloqueio_set:
        return True

    # Termos compostos (com espaço) exigem busca por padrão
    for termo in bloqueio_set:
        if ' ' in termo and re.search(r'\b' + re.escape(termo) + r'\b', texto_normalizado):
            return True

    padroes_femininos = [
        r'\sF\s', r'\sF\.', r'\sF\-',
        r'\sW\s', r'\sW\.', r'\sW\-',
        r'\-F\-', r'\-W\-',
        r'^F\s', r'^W\s',
    ]
    return any(re.search(p, texto_normalizado) for p in padroes_femininos)


def formatar_time(nome):
    """Aplica Title Case preservando siglas obrigatórias e caracteres especiais."""
    resultado = []
    for p in nome.strip().title().split():
        p_limpo = p.replace(".", "").upper()
        if p_limpo in SIGLAS_OBRIGATORIAS:
            resultado.append(p.upper())
        elif "'" in p:
            resultado.append("'".join(parte.title() for parte in p.split("'")))
        elif "-" in p:
            resultado.append("-".join(parte.title() for parte in p.split("-")))
        else:
            resultado.append(p)
    return " ".join(resultado)


def limpar_liga(nome_completo_raw):
    """
    Processa o nome da liga: aplica renomeações canônicas e remove termos desnecessários.
    Preserva acentos no nome final.
    """
    sem_ac = ''.join(
        c for c in unicodedata.normalize('NFD', nome_completo_raw)
        if unicodedata.category(c) != 'Mn'
    ).upper()
    sem_ac = " ".join(sem_ac.split()).replace(":", " ")
    sem_ac = re.sub(r'\b1\s*X\s*2\b', '', sem_ac).strip()

    # Supercopa — caso especial com sub-mapeamento por país
    if any(t in sem_ac for t in ("SUPERCOPA", "SUPER CUP", "SUPERCUP")):
        for chave, nome in [
            ("ITALIA",   "Supercopa da Itália"),
            ("ESPANHA",  "Supercopa da Espanha"),
            ("GRECIA",   "Supercopa da Grécia"),
            ("CHILE",    "Supercopa do Chile"),
            ("BULGARIA", "Supercopa da Bulgária"),
        ]:
            if chave in sem_ac:
                return nome
        return "Supercopa"

    # Mapeamento canônico: (condição, nome_final)
    # A ordem importa — condições mais específicas antes das genéricas.
    MAPA_CANONICO = [
        (lambda n: "BRASILEIRAO" in n and "SERIE B" in n,          "Brasileirão Série B"),
        (lambda n: "BRASILEIRAO" in n,                              "Brasileirão"),
        (lambda n: "LIGA DOS CAMPEOES" in n and "EUROPA" in n,     "Champions League"),
        (lambda n: "LIGA EUROPA" in n,                              "Europa League"),
        (lambda n: "LIGA CONFERENCIA" in n,                         "Conference League"),
        (lambda n: "COPA DA LIGA" in n and "INGLATERRA" in n,      "EFL Cup"),
        (lambda n: "COPA DA ALEMANHA" in n,                         "DFB Pokal"),
        (lambda n: "COPA DA INGLATERRA" in n,                       "FA Cup"),
        (lambda n: "COPA DA FRANCA" in n,                           "Copa da França"),
        (lambda n: "COPA DA SUICA" in n,                            "Copa da Suíça"),
        (lambda n: "COPA DA ITALIA" in n,                           "Copa da Itália"),
        (lambda n: "COPA DA GRECIA" in n,                           "Copa da Grécia"),
        (lambda n: "COPA DO REI" in n,                              "Copa do Rei"),
        (lambda n: "COPA BETANO DO BRASIL" in n or "COPA DO BRASIL" in n, "Copa do Brasil"),
        (lambda n: "COPA ARGENTINA" in n,                           "Copa Argentina"),
        (lambda n: "COPA DA COLOMBIA" in n,                         "Copa da Colômbia"),
        (lambda n: "COPA DOS PAISES BAIXOS" in n,                   "Copa dos Países Baixos"),
        (lambda n: "TACA DE PORTUGAL" in n,                         "Taça de Portugal"),
        (lambda n: "COPA INTERCONTINENTAL FIFA" in n,               "Copa Intercontinental"),
        (lambda n: "COPA DAS NACOES AFRICANAS" in n,                "Copa das Nações Africanas"),
        (lambda n: "CHAMPIONSHIP" in n and "ESCOCIA" in n,         "Championship"),
        (lambda n: "LALIGA2" in n,                                  "LaLiga 2"),
        (lambda n: "LALIGA" in n and "2" not in n,                 "LaLiga"),
        (lambda n: "2 BUNDESLIGA" in n or ("BUNDESLIGA" in n and "2" in n), "Bundesliga 2"),
        (lambda n: "BUNDESLIGA" in n,                               "Bundesliga"),
        (lambda n: "SUPER LIG" in n,                                "SuperLig"),
        (lambda n: "SERIE A" in n and "BRASIL" not in n,           "Série A"),
        (lambda n: "SERIE B" in n and "BRASIL" not in n,           "Série B"),
        (lambda n: "EERSTE DIVISIE" in n,                           "Eerste Divisie"),
        (lambda n: "EREDIVISIE" in n,                               "Eredivisie"),
        (lambda n: "LIGA PORTUGAL" in n,                            "Primeira Liga"),
        (lambda n: "LIGA DO CHIPRE" in n,                           "Liga do Chipre"),
        (lambda n: "SUPERLIGA" in n and "GRECIA" in n,             "Superliga da Grécia"),
        (lambda n: "SUPERLIGA" in n and "SUICA" in n,              "Swiss SuperLeague"),
        (lambda n: "SUPERLIGA" in n and "DINAMARCA" in n,          "Superliga Dinamarquesa"),
        (lambda n: "DIVISION PROFESIONAL" in n,                     "División Profesional"),
        (lambda n: "LIGA PROFESIONAL" in n and "ARGENTINA" in n,   "Liga Profesional"),
        (lambda n: "LIGA PRO" in n,                                 "LigaPro Série A"),
        (lambda n: "PRIMEIRA A" in n or "PRIMERA A" in n,          "Primeira A"),
        (lambda n: "PREMIERSHIP" in n,                              "Premiership"),
        (lambda n: "A LEAGUE" in n,                                 "A-League"),
        (lambda n: "LIGA DOS CAMPEOES DA AFC" in n,                 "Champions League Asiática"),
        (lambda n: "MLS" in n,                                      "MLS"),
        (lambda n: "LIGA MX" in n,                                  "Liga MX"),
        (lambda n: "LIGA J1" in n,                                  "Liga J1"),
    ]

    for condicao, nome_canonico in MAPA_CANONICO:
        if condicao(sem_ac):
            return nome_canonico

    # Limpeza padrão para ligas sem mapeamento canônico
    for pais in PAISES_PARA_REMOVER_NOME:
        sem_ac = sem_ac.replace(pais, "")
    for lixo in ["FUTEBOL", "TABELA", "CLASSIFICACAO", "EA SPORTS", "EXIBIR JOGOS", "AO VIVO", "1X2", "1 X 2"]:
        sem_ac = sem_ac.replace(lixo, "")

    nome_limpo = " ".join(sem_ac.split())
    if " - " in nome_limpo:
        nome_limpo = nome_limpo.split(" - ")[0].strip()
    if "(" in nome_limpo:
        nome_limpo = nome_limpo.split("(")[0].strip()

    nome_formatado = nome_limpo.title()
    for prep in (" Do ", " De ", " Da "):
        nome_formatado = nome_formatado.replace(prep, prep.lower())

    return nome_formatado.strip()


def extrair_times_inteligente(partes_texto):
    """Analisa linhas de texto para identificar os dois times, filtrando ruídos."""
    LIXO = {"Encerrado", "Adiado", "Intervalo", "Pênaltis", "Ao Vivo", "Fim", "Após", "Agregado", "Tempo"}
    candidatos = []

    for parte in partes_texto:
        p = re.sub(r'^\d{1,2}:\d{2}', '', parte.strip()).strip()
        if not p or p.isdigit() or len(p) < 2:
            continue
        if any(x in p for x in LIXO):
            continue
        if p.endswith((" F", " W", " F.", " W.")):
            continue
        if re.match(r'^\d+[.,]\d+$', p) and "'" not in p:
            continue
        if (":" in p or "+" in p) and "'" not in p:
            continue
        candidatos.append(p)

    if len(candidatos) > 2:
        print(f"   DEBUG: Múltiplos candidatos encontrados: {candidatos}")

    return (candidatos[0], candidatos[1]) if len(candidatos) >= 2 else (None, None)


def extrair_times_por_elemento(elemento_jogo):
    """Extrai os times via seletores CSS específicos (método preferencial)."""
    try:
        casa = elemento_jogo.query_selector(".event__participant--home")
        fora = elemento_jogo.query_selector(".event__participant--away")
        if casa and fora:
            tc = re.sub(r'^\d{1,2}:\d{2}\s*', '', casa.inner_text().strip())
            tf = re.sub(r'^\d{1,2}:\d{2}\s*', '', fora.inner_text().strip())
            if tc and tf:
                return tc, tf
    except Exception:
        pass
    return None, None


def extrair_odds(elemento_jogo):
    """Captura as odds (1, X, 2) e converte ponto para vírgula (padrão BR)."""
    try:
        odds_elements = (
            elemento_jogo.query_selector_all("[class*='odds__odd']")
            or elemento_jogo.query_selector_all(".odds__odd")
        )
        odds_validas = []
        for odd in odds_elements:
            texto = odd.inner_text().replace("\n", "").strip()
            if texto and texto != "-" and re.match(r'^\d+[.,]\d+$', texto):
                odds_validas.append(texto.replace(".", ","))
            if len(odds_validas) == 3:
                break
    except Exception as e:
        print(f"   DEBUG: Erro ao extrair odds: {e}")
        odds_validas = []

    while len(odds_validas) < 3:
        odds_validas.append("-")
    return odds_validas[0], odds_validas[1], odds_validas[2]


# ==============================================================================
# AUTOMAÇÃO DE NAVEGAÇÃO
# ==============================================================================

def aceitar_cookies(page):
    """Fecha o banner de cookies para não bloquear a rolagem."""
    print("   -> Verificando banner de cookies...")
    seletores = [
        "#onetrust-accept-btn-handler",
        "button#onetrust-accept-btn-handler",
        "button:has-text('Aceitar')",
        "button:has-text('I Accept')",
        ".ot-sdk-container button:first-child",
    ]
    try:
        for seletor in seletores:
            botao = page.locator(seletor).first
            if botao.is_visible(timeout=2000):
                botao.click(force=True)
                time.sleep(1)
                print("   -> Cookies aceitos.")
                return True
    except Exception:
        pass
    print("   -> Nenhum banner de cookies encontrado.")
    return False


def clicar_aba_odds(page):
    """Ativa a aba de Odds aguardando o elemento aparecer."""
    print("   -> Procurando aba 'Odds'...")
    try:
        aba = page.locator(".filters__tab:has-text('Odds'), .filters__tab:has-text('Cotações')").first
        aba.wait_for(state="visible", timeout=10000)
        aba.click()
        page.wait_for_selector(".event__match", timeout=10000)
        print("   -> Aba 'Odds' ativada.")
        return True
    except Exception:
        print("   -> Aba 'Odds' não encontrada ou já ativa.")
        return False


def rolar_pagina_completa(page):
    """
    Faz scroll completo para forçar o carregamento de todas as ligas (lazy loading).
    Mantido intacto — os sleeps aqui são necessários para que o site renderize o conteúdo.
    """
    print("   -> Rolando página para carregar todas as ligas...")
    for _ in range(3):
        page.mouse.wheel(0, 5000)
        time.sleep(1)
    page.mouse.wheel(0, -15000)
    time.sleep(1)


def expandir_ligas_aprovadas(page, ligas_alvo_norm, bloqueio_set):
    """
    Lê os cabeçalhos de todas as ligas visíveis, aplica os filtros de uma vez,
    e expande apenas as aprovadas que ainda estão minimizadas (aria-expanded="false").

    Substituiu o antigo expandir_ligas_minimizadas, que expandia todas as ligas
    indiscriminadamente com sleep fixo entre cada clique.
    """
    print("   -> Identificando e expandindo ligas aprovadas...")

    headers = page.query_selector_all("[data-testid='wcl-headerLeague']")
    expandidas = 0
    ja_abertas = 0

    for header in headers:
        titulo_elem    = header.query_selector(".headerLeague__titleWrapper")
        if not titulo_elem:
            continue

        titulo_raw     = titulo_elem.inner_text().strip()
        categoria_elem = header.query_selector(".headerLeague__category-text")
        categoria_raw  = categoria_elem.inner_text().strip() if categoria_elem else ""

        # Concatena país + liga para comparação: "EQUADOR SERIE B", "BRASIL BRASILEIRAO", etc.
        # Sem isso, "SERIE B" passaria pelo bloqueio de "EQUADOR SERIE B" sem o país presente.
        texto_norm = normalizar_para_comparar(f"{categoria_raw} {titulo_raw}")

        if verificar_bloqueio_por_palavra_completa(texto_norm, bloqueio_set):
            continue
        if not any(alvo in texto_norm for alvo in ligas_alvo_norm):
            continue

        # Liga aprovada — expande se necessário
        botao = header.query_selector("[data-testid='wcl-accordionButton']")
        if not botao:
            continue

        if botao.get_attribute("aria-expanded") == "false":
            botao.click()
            try:
                # Aguarda a confirmação do DOM em vez de usar sleep fixo
                page.wait_for_function(
                    "el => el.getAttribute('aria-expanded') === 'true'",
                    arg=botao,
                    timeout=3000,
                )
            except Exception:
                pass  # Segue mesmo se o timeout for atingido
            expandidas += 1
            print(f"   ✓ Expandida: {limpar_liga(titulo_raw.upper())}")
        else:
            ja_abertas += 1

    print(f"   -> {expandidas} expandidas, {ja_abertas} já estavam abertas.")


# ==============================================================================
# MENU E EXECUÇÃO PRINCIPAL
# ==============================================================================

def menu_inicial():
    print("\n" + "=" * 40)
    print("   EXTRATOR MASTER FLASHSCORE")
    print("=" * 40)
    print("1 - Extrair Jogos de HOJE")
    print("2 - Extrair Jogos de AMANHÃ")
    print("=" * 40)
    return input("Digite o número (1 ou 2): ").strip()


def run():
    """Função principal de execução do extrator."""
    modo = menu_inicial()
    if modo not in ["1", "2"]:
        return pd.DataFrame()

    # Pré-computa as listas normalizadas uma única vez
    LIGAS_ALVO_NORM = [normalizar_para_comparar(l) for l in LIGAS_ALVO]
    BLOQUEIO_SET    = {normalizar_para_comparar(t) for t in BLOQUEIO_PAISES_TERMOS}

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
            args=["--disable-blink-features=AutomationControlled"]
        )
        context = browser.new_context(viewport={'width': 1920, 'height': 1080})
        page    = context.new_page()

        print("\nAcessando Flashscore...")
        page.goto("https://www.flashscore.com.br/", wait_until="domcontentloaded", timeout=40000)

        print("   -> Aguardando carregamento inicial...")
        try:
            page.wait_for_selector(".event__match", timeout=15000)
        except Exception:
            pass

        aceitar_cookies(page)

        # Navegação de data
        if modo == "2":
            print("\n--- NAVEGANDO PARA AMANHÃ ---")
            texto_hoje = datetime.now().strftime("%d/%m")
            try:
                elem = page.locator(f"text={texto_hoje}").first
                if elem.is_visible():
                    container = elem.locator("..")
                    botoes    = container.locator("button").all()
                    if botoes:
                        botoes[-1].click()
                    else:
                        page.locator(".calendar__navigation--btn").last.click()
                else:
                    page.locator("button[title='Próximo dia']").click()
                try:
                    page.wait_for_selector(".event__match", timeout=10000)
                except Exception:
                    time.sleep(3)
            except Exception:
                print("Aviso: Erro na navegação de data. Mantendo dia atual.")
        else:
            print("\n--- JOGOS DE HOJE ---")

        clicar_aba_odds(page)
        aceitar_cookies(page)

        # Carrega todas as ligas via scroll, depois expande só as aprovadas
        rolar_pagina_completa(page)
        expandir_ligas_aprovadas(page, LIGAS_ALVO_NORM, BLOQUEIO_SET)

        # Extração de dados
        print("\nLendo dados dos jogos...")
        try:
            page.wait_for_selector(".event__match", timeout=15000)
        except Exception:
            print("Erro: Nenhum jogo carregou.")
            browser.close()
            return pd.DataFrame()

        jogos_extraidos = []
        elementos = page.query_selector_all(".sportName.soccer > div")
        print(f"Analisando {len(elementos)} linhas...")

        liga_atual = "DESCONHECIDA"
        capturar   = False

        for el in elementos:
            classe      = el.get_attribute("class") or ""
            texto_bruto = el.inner_text()

            if "event__match" not in classe:
                # Lê país e nome da liga separadamente para montar "EQUADOR SERIE B"
                # e não "SERIE B EQUADOR" (ordem do inner_text pode variar no DOM).
                titulo_elem    = el.query_selector(".headerLeague__titleWrapper")
                categoria_elem = el.query_selector(".headerLeague__category-text")

                if titulo_elem:
                    titulo_raw    = titulo_elem.inner_text().strip()
                    categoria_raw = categoria_elem.inner_text().strip() if categoria_elem else ""
                    nome_norm     = normalizar_para_comparar(f"{categoria_raw} {titulo_raw}")
                else:
                    # Fallback para elementos sem a estrutura esperada
                    nome_norm = normalizar_para_comparar(texto_bruto)

                bloqueado = verificar_bloqueio_por_palavra_completa(nome_norm, BLOQUEIO_SET)

                if not bloqueado and any(alvo in nome_norm for alvo in LIGAS_ALVO_NORM):
                    liga_atual = limpar_liga(texto_bruto.upper())
                    capturar   = True
                    print(f"   -> Capturando: {liga_atual}")
                else:
                    capturar = False
                continue

            if not capturar:
                continue

            # Jogo de uma liga aprovada
            try:
                time_casa, time_fora = extrair_times_por_elemento(el)
                if not time_casa or not time_fora:
                    time_casa, time_fora = extrair_times_inteligente(texto_bruto.split('\n'))
                if not time_casa or not time_fora:
                    continue

                tc_up = time_casa.upper()
                tf_up = time_fora.upper()

                if tc_up.endswith((" F", " W")) or tf_up.endswith((" F", " W")):
                    continue
                if any(t in tc_up or t in tf_up for t in TERMOS_PROIBIDOS_TIME):
                    continue

                odd_1, odd_x, odd_2 = extrair_odds(el)
                confronto = f"{formatar_time(time_casa)} X {formatar_time(time_fora)}"
                print(f"   ✓ {confronto} | {odd_1}/{odd_x}/{odd_2}")

                jogos_extraidos.append({
                    "Jogos/Mercados": confronto,
                    "Liga":           liga_atual,
                    "Odd Casa":       odd_1,
                    "Odd Empate":     odd_x,
                    "Odd Fora":       odd_2,
                })

            except Exception as e:
                print(f"   DEBUG: Erro ao processar jogo: {e}")
                continue

        browser.close()
        return pd.DataFrame(jogos_extraidos)


if __name__ == "__main__":
    df = run()

    if not df.empty:
        print("\n" + "=" * 40)
        print("RELATÓRIO FINAL".center(40))
        print("=" * 40)
        print(df.to_string(index=False))

        try:
            import pyperclip
            pyperclip.copy(df.to_csv(sep='\t', index=False, header=False))
            print("\n📋 Dados copiados para a área de transferência.")
            print("   Basta colar (Ctrl+V) no Google Sheets ou Excel.")
        except Exception as e:
            print(f"\n⚠️  Erro ao copiar para clipboard: {e}")
    else:
        print("\nNenhum jogo encontrado para os critérios selecionados.")
