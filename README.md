# flashscore-scraper

Automação em Python para coleta de jogos e odds 1x2 do Flashscore, com filtragem configurável por liga e exportação direta para planilhas.

## O que faz

- Acessa o Flashscore e navega para os jogos do dia atual ou do dia seguinte
- Filtra as ligas de interesse e ignora as bloqueadas (divisões inferiores, futebol feminino, ligas de países não monitorados etc.)
- Extrai times e odds 1x2 de cada partida
- Exporta o resultado formatado para a área de transferência, pronto para colar no Excel ou Google Sheets

## Stack

- [Playwright](https://playwright.dev/python/) — automação do browser
- [pandas](https://pandas.pydata.org/) — estruturação dos dados extraídos
- [pyperclip](https://pypi.org/project/pyperclip/) — cópia para clipboard

## Instalação

```bash
pip install playwright pandas pyperclip
playwright install chromium
```

## Uso

```bash
python flashscore.py
```

O script apresenta um menu:

```
========================================
   EXTRATOR MASTER FLASHSCORE
========================================
1 - Extrair Jogos de HOJE
2 - Extrair Jogos de AMANHÃ
========================================
```

Ao finalizar, os dados são copiados automaticamente para a área de transferência no formato TSV (tab-separated), compatível com colagem direta em planilhas.

## Configuração

As listas de filtragem ficam no início do arquivo e são fáceis de editar:

- `LIGAS_ALVO` — ligas que devem ser capturadas
- `BLOQUEIO_PAISES_TERMOS` — países, divisões e termos que devem ser ignorados

## Decisão de performance

A primeira versão expandia todas as ligas da página para depois filtrar o conteúdo, o que resultava em 10+ minutos de execução em dias com muitos jogos.

A versão atual inverte a ordem: lê o cabeçalho de cada liga, aplica os filtros, e só então expande as aprovadas. Em dias cheios (domingo com ~80 ligas na página), o tempo caiu para menos de 1 minuto.

## Observações

Projeto pessoal para estudo de automação web com Playwright. O Flashscore pode alterar sua estrutura de DOM a qualquer momento, o que pode exigir ajustes nos seletores.
