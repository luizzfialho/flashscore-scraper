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
import subprocess
import unicodedata
from datetime import datetime

# ==============================================================================
# CONFIGURAÇÕES DE FILTRAGEM
# ==============================================================================

# LIGAS ALVO: Apenas jogos destas competições serão extraídos
LIGAS_ALVO = [
    # 🇪🇺 Europa — Ligas Principais
    "PREMIER LEAGUE",   "CHAMPIONSHIP",     "LALIGA",          "LALIGA2",
    "BUNDESLIGA",       "SERIE A",          "SERIE B",         "LIGUE 1",
    "LIGUE 2",          "EREDIVISIE",       "EERSTE DIVISIE",  "PREMIERSHIP",
    "LIGA PORTUGAL",    "SUPER LIG",        "SUPERLIGA",       "LIGA DO CHIPRE",

    # 🌍 Competições Europeias (UEFA)
    "CHAMPIONS LEAGUE", "LIGA DOS CAMPEÕES",
    "LIGA EUROPA",      "LIGA CONFERENCIA",

    # 🏆 Copas Nacionais — Europa
    "COPA DA INGLATERRA",   "COPA DA LIGA",        "COPA DA ALEMANHA",
    "COPA DO REI",          "COPA DA FRANCA",      "COPA DA ITALIA",
    "TACA DE PORTUGAL",     "COPA DA SUÍÇA",       "COPA DA GRECIA",
    "COPA DOS PAISES BAIXOS",

    # 🌎 América do Sul — Brasil + Argentina
    "BRASILEIRÃO",          "BRASILEIRÃO BETANO",  "COPA BETANO DO BRASIL",
    "COPA DO BRASIL",       "PAULISTA",            "CARIOCA",
    "MINEIRO",              "GAUCHÃO",             "LIGA DE PRIMERA",
    "CATARINENSE",          "LIGA PROFESIONAL",    "COPA ARGENTINA",
    "COPA DE LA LIGA",      

    # 🌎 Competições Continentais — América
    "LIBERTADORES",         "SUL-AMERICANA",

    # 🇺🇸 América do Norte
    "LIGA MX",              "MLS",

    # 🌏 Ásia e Oceania
    "LIGA J1",              "A-LEAGUE",
    "LIGA DOS CAMPEÕES DA AFC",

    # 🌍 Internacional / Global
    "COPA INTERNACIONAL",   "COPA INTERCONTINENTAL FIFA", 
    "COPA DAS NACOES AFRICANAS",
]


# LISTA NEGRA (LIGAS): Termos ou países que cancelam a extração da liga
BLOQUEIO_PAISES_TERMOS = [
    # Países não monitorados (sem acentos)
    "AZERBAIJAO", "AZERBAIJAN", "JAMAICA", "EGITO", "EGYPT", "RUSSIA", "RUSSIA", 
    "CHINA", "INDIA", "INDIA", "ARABIA", "SAUDI", "KUWAIT", "KENYA", "QUENIA",
    "GUINE", "GUINEA", "SERRA LEOA", "SIERRA LEONE", "RUANDA", "RWANDA", "MOLDAVIA",
    "GANA", "GHANA", "UGANDA", "TANZANIA", "SUDAO", "ETIOPIA", "MALI", "UCRANIA",
    "ARGELIA", "ALGERIA", "IRA", "IRAN", "IRAQUE", "UZBEQUISTAO", "UZBEKISTAN",
    "LIBIA", "LIBIA", "MALAWI", "MALASIA", "MALASIA", "NIGER", "NIGER", "SERVIA",
    "SERVIA", "ZAMBIA", "BENIN", "TRINIDAD", "TOBAGO", "FINLANDIA", "ARMENIA",
    "BURKINA", "FASO", "MALTA", "OMAN", "OMAN", "SEYCHELLES", "SIRIA", "CHIPRE",
    "ALBANIA", "BAHREIN", "ESWATINI", "ILHAS MAURICIO", "IRLANDA", "ILHAS FAROE",
    "ROMENIA", "ANTIGUA", "BARBUDA", "CONGO", "KOSOVO", "LESOTO", "COSTA DO MARFIM",
    "NICARAGUA", "SENEGAL", "TAIWAN", "NORTE DA IRLANDA", "NORTHERN IRELAND",
    "PAIS DE GALES", "WALES", "GALES", "SAN MARINO", "INDONESIA", "BERMUDA",
    "SINGAPURA", "TUNISIA", "HONG KONG", "BARBADOS", "BOTSUANA", "ISLANDIA",
    "AFRICA DO SUL", "JORDANIA", "TAILANDIA", "PARAGUAI", "NORUEGA", "CATAR",
    "CAZAQUISTAO", "CANADA", "ILHAS FIJI", "MONGOLIA", "BUTAO",
    
    # Bloqueios de Divisões Específicas
    "LIGA PORTUGAL 2", "EQUADOR SERIE B", "LIGA DOS CAMPEOES DA AFC 2",
    "COPA DE LA LIGA AUF", "USL CHAMPIONSHIP", "COPA DA ITALIA - SERIE C",
    "COPA DA ITALIA - SERIE D", "PAULISTA A3", "LIGA DOS CAMPEOES DA CAF",
    "LIGA PREMIER SERIE A", "LIGA PREMIER SERIE B", "LIGA DOS CAMPEOES DA OFC",
    "MLS NEXT PRO", "PAULISTA A2", "PAULISTA A4", "PREMIER LEAGUE DA CRIMEIA",
    "PREMIER LEAGUE NACIONAL", "SUPERLIGA 2", "PREMIER LEAGUE DE QUEENSLAND",
    "PREMIER LEAGUE DE VICTORIA", "VICTORIA PREMIER LEAGUE 2", "PAULISTA B",
    "SEGUNDA LIGA", "CARIOCA C",

    # Jogos Virtuais e Categorias de Base
    "SRL", "SIMULATED", "E-SOCCER", "VIRTUAL",
    "SUB-23", "REVELACAO", "RESERVA", "YOUTH", "JUVENIL",
    
    # Jogos Femininos
    "WOMEN", "FEMININ", "FEMININO", "FEMININA", "FEM", 
    "DAMAS", "WOMENS", "LADIES", "FRAUEN", "FEMININ",
    " W ", " W.", " W-", " F ", " F.", " F-", "-W-", "-F-",
]

# LISTA NEGRA (TIMES): Termos que, se presentes no nome do time, ignoram o jogo
TERMOS_PROIBIDOS_TIME = [
    "U23", "U21", "U20", "U19", "U18", "U17", 
    "SUB-21", "SUB-20", "SUB-18", "YOUTH",
    "SRL", "SIMULATED", "E-SOCCER",
    "WOMEN", "FEMININ", "FEMININO", "FEMININA", "FEM",
    " W ", " W.", " W-", " F ", " F.", " F-",
]

# SIGLAS: Termos que devem ser mantidos em caixa alta na formatação
SIGLAS_OBRIGATORIAS = [
    "FC", "FK", "AEK", "AS", "AFC", "SC", "SV", "RB", "PSG", "OSC", 
    "PSV", "AC", "CD", "RJ", "SP", "RS", "MG", "US", "GO", "CSKA"
]

# LIMPEZA ESTÉTICA: Nomes removidos do título da liga (sem acentos)
PAISES_PARA_REMOVER_NOME = [
    "INGLATERRA", "ESPANHA", "ITALIA", "ITALIA", "ALEMANHA", "FRANÇA", "FRANCA",
    "HOLANDA", "TURQUIA", "ARGENTINA", "MEXICO", "MEXICO", "CHILE", "ESCOCIA",
    "EUA", "BRASIL", "MUNDO", "EUROPA", "CHIPRE", "BULGARIA", "GRECIA",
    "BOLIVIA", "BOLIVIA", "EQUADOR", "ECUADOR", "ESCOCIA", "SCOTLAND",
    "SUIÇA", "SWITZERLAND", "COLOMBIA", "COLOMBIA", "SUICA", "SUIÇA", "JAPAO"
]

# ==============================================================================
# FUNÇÕES DE PROCESSAMENTO DE TEXTO
# ==============================================================================

def normalizar_para_comparar(texto):
    """
    Padroniza strings para comparação (maiúsculas, sem pontuação, sem acentos).
    """
    texto_sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFD', str(texto))
        if unicodedata.category(c) != 'Mn'
    )
    
    t = texto_sem_acentos.upper()
    t = t.replace(":", "").replace("-", "").replace(".", "")
    return " ".join(t.split())

def verificar_bloqueio_por_palavra_completa(texto_normalizado, lista_bloqueio_normalizada):
    """
    Verifica se algum termo da lista de bloqueio aparece como palavra completa no texto.
    Evita que 'IRÃ' bloqueie 'BRASILEIRÃO' (que contém 'IRÃ' como substring).
    """
    palavras = re.findall(r'\b[\wÀ-ÿ]+\b', texto_normalizado)
    
    for palavra in palavras:
        if palavra in lista_bloqueio_normalizada:
            return True
    
    for termo in lista_bloqueio_normalizada:
        if ' ' in termo:
            if re.search(r'\b' + re.escape(termo) + r'\b', texto_normalizado):
                return True
    
    padroes_femininos = [
        r'\sF\s', r'\sF\.', r'\sF\-',
        r'\sW\s', r'\sW\.', r'\sW\-',
        r'\-F\-', r'\-W\-',
        r'^F\s', r'^W\s',
    ]
    
    for padrao in padroes_femininos:
        if re.search(padrao, texto_normalizado):
            return True
    
    return False

def formatar_time(nome):
    """
    Aplica formatação Title Case aos times, preservando siglas obrigatórias.
    """
    # Preserva apóstrofos e caracteres especiais
    nome_title = nome.strip().title()
    palavras = nome_title.split()
    palavras_finais = []
    
    for p in palavras:
        p_limpo = p.replace(".", "").upper()
        if p_limpo in SIGLAS_OBRIGATORIAS:
            palavras_finais.append(p.upper())
        else:
            # Preserva apóstrofos e hífens dentro das palavras
            if "'" in p or "-" in p:
                # Mantém a capitalização apropriada para nomes com apóstrofos
                if "'" in p:
                    partes = p.split("'")
                    if len(partes) == 2:
                        palavras_finais.append(f"{partes[0].title()}'{partes[1].title()}")
                    else:
                        palavras_finais.append(p.title())
                elif "-" in p:
                    partes = p.split("-")
                    palavras_finais.append("-".join([part.title() for part in partes]))
            else:
                palavras_finais.append(p.title())
            
    return " ".join(palavras_finais)

def limpar_liga(nome_completo_raw):
    """
    Processa o nome da liga: remove cabeçalhos, aplica renomeações e limpa termos.
    PRESERVA ACENTOS NO NOME FINAL!
    """
    # Mantém a string original para o resultado final
    nome_original = nome_completo_raw
    
    # Cria versão sem acentos apenas para comparações
    nome_sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFD', nome_original)
        if unicodedata.category(c) != 'Mn'
    ).upper()
    
    nome_sem_acentos = " ".join(nome_sem_acentos.split())
    nome_sem_acentos = nome_sem_acentos.replace(":", " ")
    nome_sem_acentos = re.sub(r'\b1\s*X\s*2\b', '', nome_sem_acentos)

    # Renomeações especiais - SEMPRE COM ACENTOS
    if ("SUPERCOPA" in nome_sem_acentos or "SUPER CUP" in nome_sem_acentos or "SUPERCUP" in nome_sem_acentos):
        if "ITALIA" in nome_sem_acentos: return "Supercopa da Itália"
        if "ESPANHA" in nome_sem_acentos: return "Supercopa da Espanha"
        if "GRECIA" in nome_sem_acentos: return "Supercopa da Grécia"
        if "CHILE" in nome_sem_acentos: return "Supercopa do Chile"
        if "BULGARIA" in nome_sem_acentos: return "Supercopa da Bulgária"
        return "Supercopa"

    if "BRASILEIRÃO" in nome_sem_acentos or "BRASILEIRAO" in nome_sem_acentos:
        if "SERIE B" in nome_sem_acentos: return "Brasileirão Série B"
        else: return "Brasileirão"
    
    if "LIGA DOS CAMPEOES" in nome_sem_acentos and "EUROPA" in nome_sem_acentos: 
        return "Champions League"
    
    if "LIGA EUROPA" in nome_sem_acentos: 
        return "Europa League"
    
    if "COPA DA LIGA" in nome_sem_acentos and "INGLATERRA" in nome_sem_acentos: 
        return "EFL Cup"
    
    if "COPA DA ALEMANHA" in nome_sem_acentos: 
        return "DFB Pokal"
    
    if "COPA DA INGLATERRA" in nome_sem_acentos: 
        return "FA Cup"
    
    if "CHAMPIONSHIP" in nome_sem_acentos and "ESCOCIA" in nome_sem_acentos: 
        return "Championship"
    
    if "COPA DA FRANCA" in nome_sem_acentos: 
        return "Copa da França"
    
    if "COPA DA SUICA" in nome_sem_acentos: 
        return "Copa da Suíça"
    
    if "COPA DA ITALIA" in nome_sem_acentos: 
        return "Copa da Itália"
    
    if "COPA BETANO DO BRASIL" in nome_sem_acentos or "COPA DO BRASIL" in nome_sem_acentos: 
        return "Copa do Brasil"
    
    if "LIGA CONFERENCIA" in nome_sem_acentos: 
        return "Conference League"
    
    if "COPA ARGENTINA" in nome_sem_acentos: 
        return "Copa Argentina"
    
    if "COPA DA COLOMBIA" in nome_sem_acentos: 
        return "Copa da Colômbia"
    
    if "COPA DOS PAISES BAIXOS" in nome_sem_acentos: 
        return "Copa dos Países Baixos"
    
    if "COPA DO REI" in nome_sem_acentos: 
        return "Copa do Rei"
    
    if "COPA DA GRECIA" in nome_sem_acentos: 
        return "Copa da Grécia"
    
    if "TACA DE PORTUGAL" in nome_sem_acentos: 
        return "Taça de Portugal"
    
    if "LALIGA" in nome_sem_acentos and "2" not in nome_sem_acentos: 
        return "LaLiga"
    
    if "LALIGA2" in nome_sem_acentos: 
        return "LaLiga 2"
    
    if "2. BUNDESLIGA" in nome_sem_acentos or ("BUNDESLIGA" in nome_sem_acentos and "2" in nome_sem_acentos): 
        return "Bundesliga 2"
    
    if "SUPER LIG" in nome_sem_acentos: 
        return "SuperLig"
    
    if "SERIE A" in nome_sem_acentos and "BRASIL" not in nome_sem_acentos: 
        return "Série A"
    
    if "SERIE B" in nome_sem_acentos and "BRASIL" not in nome_sem_acentos: 
        return "Série B"
    
    if "LIGA PORTUGAL" in nome_sem_acentos: 
        return "Primeira Liga"
    
    if "LIGA DO CHIPRE" in nome_sem_acentos: 
        return "Liga do Chipre"
    
    if "COPA DA BULGARIA" in nome_sem_acentos: 
        return "Copa da Bulgária"
    
    if "COPA DOS PAISES BAIXOS" in nome_sem_acentos: 
        return "Copa da Holanda"
    
    if ("SUPERLIGA" in nome_sem_acentos):
        if "GRECIA" in nome_sem_acentos: 
            return "Superliga da Grécia"
        if "SUICA" in nome_sem_acentos: 
            return "Swiss SuperLeague"
        if "DINAMARCA" in nome_sem_acentos: 
            return "Superliga Dinamarquesa"
    
    if "EREDIVISIE" in nome_sem_acentos: 
        return "Eredivisie"
    
    if "EERSTE DIVISIE" in nome_sem_acentos: 
        return "Eerste Divisie"
    
    if "DIVISION PROFESIONAL" in nome_sem_acentos: 
        return "División Profesional"
    
    if "LIGA PROFESIONAL" in nome_sem_acentos and "ARGENTINA" in nome_sem_acentos: 
        return "Liga Profesional"
    
    if "LIGA PRO" in nome_sem_acentos: 
        return "LigaPro Série A"
    
    if "PRIMEIRA A" in nome_sem_acentos or "PRIMERA A" in nome_sem_acentos: 
        return "Primeira A"
    
    if "PREMIERSHIP" in nome_sem_acentos: 
        return "Premiership"
    
    if "A-LEAGUE" in nome_sem_acentos: 
        return "A-League"
    
    if "COPA INTERCONTINENTAL FIFA" in nome_sem_acentos: 
        return "Copa Intercontinental"
    
    if "COPA DAS NACOES AFRICANAS" in nome_sem_acentos: 
        return "Copa das Nações Africanas"
    
    if "LIGA DOS CAMPEOES DA AFC" in nome_sem_acentos: 
        return "Champions League Asiática"

    # Limpeza padrão - remove países da versão sem acentos
    for pais in PAISES_PARA_REMOVER_NOME:
        nome_sem_acentos = nome_sem_acentos.replace(pais, "")
    
    # Remove termos técnicos do site
    termos_lixo = ["FUTEBOL", "TABELA", "CLASSIFICACAO", "EA SPORTS", 
                   "EXIBIR JOGOS", "AO VIVO", "1X2", "1 X 2"]
    for item in termos_lixo:
        nome_sem_acentos = nome_sem_acentos.replace(item, "")
    
    nome_limpo = " ".join(nome_sem_acentos.split())
    if " - " in nome_limpo: 
        nome_limpo = nome_limpo.split(" - ")[0].strip()
    if "(" in nome_limpo:
        nome_limpo = nome_limpo.split("(")[0].strip()

    # Formatação final - preserva acentos da string original quando possível
    # Usa Title Case mantendo os acentos que já existiam
    nome_formatado = nome_limpo.title()
    
    # Corrige artigos e preposições (sem acentos pois nome_limpo já não tem)
    for prep in [" Do ", " De ", " Da "]:
        nome_formatado = nome_formatado.replace(prep, prep.lower())
    
    # Agora vamos tentar restaurar acentos comuns baseado no nome_formatado
    # (Esta é uma abordagem simplificada)
    mapeamento_acentos = {
        "Eredivisie": "Eredivisie",
        "Eerste Divisie": "Eerste Divisie",
        "Premier League": "Premier League",
        "Bundesliga": "Bundesliga",
        "LaLiga": "LaLiga",
        "Serie A": "Série A",
        "Serie B": "Série B",
        "Ligue 1": "Ligue 1",
        "Ligue 2": "Ligue 2",
        "Championship": "Championship",
        "Super Lig": "Super Lig",
        "Paulista": "Paulista",
        "Carioca": "Carioca",
        "Mineiro": "Mineiro",
        "Paranaense": "Paranaense",
        "Gauchao": "Gaúchão",
        "Catarinense": "Catarinense",
        "Mls": "MLS",
        "A-League": "A-League",
    }
    
    # Verifica se temos um mapeamento específico
    if nome_formatado in mapeamento_acentos:
        return mapeamento_acentos[nome_formatado]
    
    return nome_formatado.strip()

def extrair_times_inteligente(partes_texto):
    """
    Analisa as linhas de texto para identificar times, limpando horários e status.
    MELHORADA PARA LIDAR COM APÓSTROFOS.
    """
    candidatos = [] 
    for parte in partes_texto:
        p = parte.strip()
        
        # Remove apenas horário no início (formato 00:00)
        p = re.sub(r'^\d{1,2}:\d{2}', '', p).strip()

        if not p: continue 
        if p.isdigit(): continue
        if len(p) < 2: continue 
        if ":" in p and not "'" in p: continue  # Permite apóstrofos mesmo com :
        
        lixo = ["Encerrado", "Adiado", "Intervalo", "Pênaltis", "Ao Vivo", "Fim", "Após", "Agregado", "Tempo"]
        if any(x in p for x in lixo): continue
        
        # Não ignorar strings com apóstrofos - corrige times como O'Higgins
        if "+" in p and not "'" in p: continue  # Permite apóstrofos mesmo com +
        
        # Filtra times femininos (agora mais específico)
        if p.endswith(" F") or p.endswith(" W") or p.endswith(" F.") or p.endswith(" W."):
            continue
        
        # Verifica se é uma odd (número com ponto ou vírgula)
        if re.match(r'^\d+[.,]\d+$', p) and not "'" in p:
            continue
            
        candidatos.append(p)
    
    # Debug: mostra os candidatos encontrados
    if len(candidatos) > 2:
        print(f"   DEBUG: Muitos candidatos encontrados: {candidatos}")
    
    if len(candidatos) >= 2:
        return candidatos[0], candidatos[1]
    return None, None

def extrair_odds(elemento_jogo):
    """
    Captura as odds (1, X, 2) e converte ponto para vírgula (padrão Excel BR).
    """
    try:
        # Tenta encontrar odds em elementos específicos
        odds_elements = elemento_jogo.query_selector_all("[class*='odds__odd']")
        
        # Se não encontrar, tenta outro seletor comum
        if not odds_elements:
            odds_elements = elemento_jogo.query_selector_all(".odds__odd")
        
        # Se ainda não encontrar, tenta por texto
        if not odds_elements:
            odds_elements = elemento_jogo.query_selector_all("div:has-text(/\\d+[.,]\\d+/)")
        
        odds_validas = []
        for odd in odds_elements:
            texto = odd.inner_text().replace("\n", "").strip()
            # Verifica se é uma odd válida (número com ponto ou vírgula)
            if texto and texto != "-" and re.match(r'^\d+[.,]\d+$', texto):
                texto_formatado = texto.replace(".", ",")
                odds_validas.append(texto_formatado)
        
        if len(odds_validas) >= 3:
            return odds_validas[0], odds_validas[1], odds_validas[2]
        elif len(odds_validas) > 0:
            # Preenche com "-" as odds faltantes
            while len(odds_validas) < 3:
                odds_validas.append("-")
            return odds_validas[0], odds_validas[1], odds_validas[2]
    except Exception as e:
        print(f"   DEBUG: Erro ao extrair odds: {e}")
    
    return "-", "-", "-"

def extrair_times_por_elemento(elemento_jogo):
    """
    Tenta extrair times usando seletores CSS específicos.
    Método mais robusto que analisar texto bruto.
    """
    try:
        # Tenta encontrar elementos específicos para times
        time_casa_elem = elemento_jogo.query_selector(".event__participant--home")
        time_fora_elem = elemento_jogo.query_selector(".event__participant--away")
        
        if time_casa_elem and time_fora_elem:
            time_casa = time_casa_elem.inner_text().strip()
            time_fora = time_fora_elem.inner_text().strip()
            
            if time_casa and time_fora:
                # Limpa caracteres indesejados
                time_casa = re.sub(r'^\d{1,2}:\d{2}\s*', '', time_casa)
                time_fora = re.sub(r'^\d{1,2}:\d{2}\s*', '', time_fora)
                
                return time_casa, time_fora
    except:
        pass
    
    return None, None

# ==============================================================================
# AUTOMAÇÃO DE NAVEGAÇÃO E SISTEMA
# ==============================================================================

def aceitar_cookies(page):
    """
    Tenta localizar e fechar o banner de cookies para evitar bloqueio da rolagem.
    """
    print("   -> Verificando banner de cookies...")
    try:
        seletores = [
            "#onetrust-accept-btn-handler",
            "button#onetrust-accept-btn-handler",
            "button:has-text('Aceitar')",
            "button:has-text('I Accept')",
            ".ot-sdk-container button:first-child"
        ]
        
        for seletor in seletores:
            botao = page.locator(seletor).first
            if botao.is_visible(timeout=2000):
                print(f"   -> Aceitando cookies (Seletor: {seletor})...")
                botao.click(force=True)
                time.sleep(1) 
                return True
    except Exception:
        pass
    print("   -> Banner de cookies não detectado ou já fechado.")
    return False

def clicar_aba_odds(page):
    """
    Clica na aba 'Odds' aguardando o elemento aparecer (sem sleep fixo longo).
    """
    print("\n   -> Procurando aba 'Odds'...")
    try:
        aba_odds = page.locator(".filters__tab:has-text('Odds'), .filters__tab:has-text('Cotações')").first
        aba_odds.wait_for(state="visible", timeout=10000)
        aba_odds.click()
        print("   -> Aba 'Odds' clicada! Aguardando carregamento...")
        # Aguarda algum jogo aparecer em vez de sleep fixo
        page.wait_for_selector(".event__match", timeout=10000)
        return True
    except Exception:
        print("   -> Aviso: Aba 'Odds' não encontrada ou já ativa.")
        return False

def expandir_ligas_minimizadas(page):
    """
    Realiza scroll e cliques nos botões 'Exibir jogos' (Lazy Loading).
    """
    print("   -> Rolando página para carregar ligas...")
    for _ in range(3):
        page.mouse.wheel(0, 5000)
        time.sleep(1)
    
    page.mouse.wheel(0, -15000)
    time.sleep(1)

    print("   -> Expandindo ligas minimizadas...")
    contador = 0
    while True:
        botao = page.locator("text=/exibir jogos/i >> visible=true").first
        try:
            if botao.is_visible():
                botao.scroll_into_view_if_needed()
                botao.click(force=True)
                contador += 1
                time.sleep(0.8)
            else:
                break
        except Exception:
            break
    
    if contador > 0: print(f"   -> Sucesso! {contador} ligas foram expandidas.")
    else: print("   -> Nenhuma liga minimizada encontrada.")

def copiar_para_clipboard(texto: str):
    """
    Copia texto para o clipboard no Windows usando pyperclip.
    """
    import pyperclip
    pyperclip.copy(texto)

def menu_inicial():
    print("\n" + "="*40)
    print("   EXTRATOR MASTER FLASHSCORE (FINAL)")
    print("="*40)
    print("Escolha uma opção:")
    print("1 - Extrair Jogos de HOJE")
    print("2 - Extrair Jogos de AMANHÃ")
    print("="*40)
    return input("Digite o número (1 ou 2): ").strip()

def run():
    """
    Função principal de execução do extrator.
    """
    modo = menu_inicial()
    if modo not in ["1", "2"]: return pd.DataFrame()

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
            args=["--disable-blink-features=AutomationControlled"]
        )
        context = browser.new_context(viewport={'width': 1920, 'height': 1080})
        page = context.new_page()
        
        print("\nAcessando Flashscore...")
        page.goto(
            "https://www.flashscore.com.br/",
            wait_until="domcontentloaded",
            timeout=40000
        )

        # Aguarda os jogos aparecerem antes de qualquer ação
        print("   -> Aguardando carregamento da página...")
        try:
            page.wait_for_selector(".event__match", timeout=15000)
        except:
            pass

        aceitar_cookies(page)

        # Navegação de data
        if modo == "2":
            print("\n--- NAVEGANDO PARA AMANHÃ ---")
            hoje = datetime.now()
            texto_hoje = hoje.strftime("%d/%m")
            try:
                elem = page.locator(f"text={texto_hoje}").first
                if elem.is_visible():
                    container = elem.locator("..")
                    botoes = container.locator("button").all()
                    if botoes: botoes[-1].click()
                    else: page.locator(".calendar__navigation--btn").last.click()
                else:
                    page.locator("button[title='Próximo dia']").click()
                # Aguarda novos jogos carregarem
                print("   -> Aguardando jogos de amanhã...")
                try:
                    page.wait_for_selector(".event__match", timeout=10000)
                except:
                    time.sleep(3)
            except:
                print("Aviso: Erro na navegação de data. Mantendo dia atual.")
        else:
            print("\n--- JOGOS DE HOJE ---")

        # Preparação da página
        clicar_aba_odds(page)
        aceitar_cookies(page)
        expandir_ligas_minimizadas(page)

        # Extração de dados
        print("\nLendo dados dos jogos...")
        try:
            page.wait_for_selector(".event__match", timeout=15000)
        except:
            print("Erro: Nenhum jogo carregou na página.")
            browser.close()
            return pd.DataFrame()

        jogos_extraidos = []
        elementos = page.query_selector_all(".sportName.soccer > div")
        
        print(f"Analisando {len(elementos)} linhas brutas...")
        
        liga_atual = "DESCONHECIDA"
        capturar_jogos = False 
        LIGAS_ALVO_NORM = [normalizar_para_comparar(l) for l in LIGAS_ALVO]
        BLOQUEIO_PAISES_TERMOS_NORM = [normalizar_para_comparar(termo) for termo in BLOQUEIO_PAISES_TERMOS]

        for el in elementos:
            texto_bruto = el.inner_text()
            classe = el.get_attribute("class")
            
            # Processamento de cabeçalho (liga)
            if "event__match" not in classe:
                nome_site_norm = normalizar_para_comparar(texto_bruto)
                
                bloqueado = verificar_bloqueio_por_palavra_completa(nome_site_norm, BLOQUEIO_PAISES_TERMOS_NORM)
                
                if bloqueado:
                    capturar_jogos = False
                    continue

                if any(alvo in nome_site_norm for alvo in LIGAS_ALVO_NORM):
                    liga_atual = limpar_liga(texto_bruto.upper())
                    capturar_jogos = True
                    print(f"   -> Capturando jogos da liga: {liga_atual}")
                else:
                    capturar_jogos = False
            
            # Processamento de jogo
            elif "event__match" in classe and capturar_jogos:
                try:
                    # Tenta primeiro extrair por elemento (método mais robusto)
                    time_casa, time_fora = extrair_times_por_elemento(el)
                    
                    # Se não conseguir, usa o método antigo
                    if not time_casa or not time_fora:
                        partes = texto_bruto.split('\n')
                        time_casa, time_fora = extrair_times_inteligente(partes)
                    
                    if time_casa and time_fora:
                        tc_check = time_casa.upper()
                        tf_check = time_fora.upper()
                        eh_invalido = False
                        
                        # Verificação especial para times femininos
                        if time_casa.endswith(" F") or time_casa.endswith(" W") or \
                           time_fora.endswith(" F") or time_fora.endswith(" W"):
                            eh_invalido = True
                        else:
                            # Verificação normal para outros termos proibidos
                            for termo in TERMOS_PROIBIDOS_TIME:
                                if termo in tc_check or termo in tf_check:
                                    eh_invalido = True
                                    break
                        
                        if not eh_invalido:
                            odd_1, odd_x, odd_2 = extrair_odds(el)
                            confronto = f"{formatar_time(time_casa)} X {formatar_time(time_fora)}"
                            
                            # Debug: mostra o jogo extraído
                            print(f"   ✓ {confronto} | Odds: {odd_1}/{odd_x}/{odd_2}")
                            
                            jogos_extraidos.append({
                                "Jogos/Mercados": confronto,
                                "Liga": liga_atual,
                                "Odd Casa": odd_1,
                                "Odd Empate": odd_x,
                                "Odd Fora": odd_2
                            })
                except Exception as e:
                    print(f"   DEBUG: Erro ao processar jogo: {e}")
                    continue

        browser.close()
        return pd.DataFrame(jogos_extraidos)

# ==============================================================================
# EXECUÇÃO PRINCIPAL
# ==============================================================================

if __name__ == "__main__":
    df = run()
    
    if not df.empty:
        print("\n" + "="*40)
        print("RELATÓRIO FINAL".center(40))
        print("="*40)
        print(df.to_string(index=False))

        try:
            texto_clipboard = df.to_csv(sep='\t', index=False, header=False)
            copiar_para_clipboard(texto_clipboard)
            print("\n📋 SUCESSO! Dados copiados para a área de transferência.")
            print("   -> Basta colar (Ctrl+V) no Google Sheets ou Excel.")
        except Exception as e:
            print(f"\n⚠️ Aviso: Erro ao processar clipboard ({e}).")
    else:
        print("\nNenhum jogo encontrado para os critérios selecionados.")