# -*- coding: utf-8 -*-
# ============================================================
# BOT - GERAÇÃO AUTOMÁTICA DE RELATÓRIOS DE SERVIÇOS
# Python 3.11+  |  Playwright + OpenPyXL  |  Windows
#
# - O login é SEMPRE manual (o bot nunca guarda nem pede senha).
# - Seletores reais obtidos do playwright codegen (seletores.txt).
# - O sistema é ExtJS + GeneXus: as janelas ficam em iframes cujos ids
#   (#ext-gen201, #ext-gen228...) MUDAM a cada execução. Por isso o bot
#   NÃO usa esses ids: ele procura, em todos os iframes de todas as
#   abas, o frame que contém um elemento estável (ex.: #vDATAINICIO).
# ============================================================

import ctypes
import os
import re
import time
import traceback
import unicodedata
import uuid
from ctypes import wintypes
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


# ============================================================
# 1. CONFIGURAÇÕES GERAIS
# ============================================================

# Configure estes valores em um arquivo .env local (não versionado).
# Use somente dados e endereços para os quais você tenha autorização.
from dotenv import load_dotenv

load_dotenv()

SYSTEM_URL = os.getenv("SYSTEM_URL", "").strip()
TEC = int(os.getenv("TEC", "0"))
LINHA = int(os.getenv("LINHA", "0"))
LOJAS = [
    nome.strip()
    for nome in os.getenv("LOJAS", "").split(";")
    if nome.strip()
]

def validar_configuracao():
    """Impede a execução com configurações ausentes."""
    ausentes = []
    if not SYSTEM_URL:
        ausentes.append("SYSTEM_URL")
    if TEC <= 0:
        ausentes.append("TEC")
    if LINHA <= 0:
        ausentes.append("LINHA")
    if not LOJAS:
        ausentes.append("LOJAS")
    if ausentes:
        raise RuntimeError(
            "Configure as seguintes variáveis no arquivo .env: "
            + ", ".join(ausentes)
        )

COLUNAS_MANTER = [
    "OS_Numero",
    "Veiculo_Chassi",
    "OS_KM",
    "Data_Criacao",
]

# Cabeçalho da planilha final: colunas mantidas + colunas fixas à direita.
CABECALHO_FINAL = COLUNAS_MANTER + ["TEC", "LINHA", "M.O", "RESULTADO"]

BASE_DIR = Path(__file__).resolve().parent
PASTA_PERFIL = BASE_DIR / "perfil_sistema"
PASTA_TEMP = BASE_DIR / "temporarios"
PASTA_ERROS = BASE_DIR / "erros"

for _pasta in (PASTA_PERFIL, PASTA_TEMP, PASTA_ERROS):
    _pasta.mkdir(exist_ok=True)

# Timeouts (milissegundos)
TIMEOUT_PADRAO = 20000
TIMEOUT_CARGA = 60000
TIMEOUT_RELATORIO = 180000  # geração do relatório + download pode demorar


# ============================================================
# 2. SELETORES E TEXTOS DO SISTEMA (CENTRALIZADOS AQUI)
# ============================================================
# Tudo que for ajustar no futuro fica neste dicionário.

SELETORES = {
    # ---- Menu (página principal) ----
    "MENU_OFICINA": "Oficina",                       # botão
    # Ordem: clicar Oficina -> passar o mouse em Relatórios -> passar o mouse
    # em O.S. (item pai) -> CLICAR em O.S. (item do submenu à direita).
    # Os dois itens se chamam "O.S."; o bot distingue pela posição na tela.
    "MENU_RELATORIO_REGEX": r"^\s*Relat[óo]rios?\s*$",         # hover
    "MENU_RELATORIO_MARCADOR": r"^\s*Acompanhamento de Produtivo",  # aparece quando o submenu abre
    "MENU_OS_REGEX": r"^\s*O\.S\.?\s*$",                       # item pai (hover) e item final (clique)
    "MENU_OS_MARCADOR": r"^\s*Informa[çc][õo]es da OS",        # aparece quando o submenu de O.S. abre

    # ---- Janela do relatório (iframe) ----
    "DATA_INICIAL": "#vDATAINICIO",                  # também identifica o frame do relatório
    "DATA_FINAL": "#vDATAFIM",
    "BTN_FILTRO": "#IMAGE1",                         # abre o "Filtro de seleção"
    "BTN_GERAR": "#BTNGERAR",

    # ---- Janela "Filtro de seleção" (iframe gxp0_ifrm) ----
    "BTN_MARCAR_ITEM": "#BTNMARCARITEM",             # também identifica o frame do filtro
    "BTN_DESMARCAR_TODOS": "#BTNDESMARCARTODOS",
    "LISTA_DISPONIVEL": "#vDISPONIVEL",              # <select> com itens disponíveis
    "LISTA_SELECIONADO": "#vSELECIONADO",            # <select> com itens já marcados
    "BTN_CONFIRMAR_FILTRO": "#IMGCONFIRMAR",
    "ABA_EMPRESAS_REGEX": r"^\s*Empresas?\b",        # link da aba (ex.: "Empresas (3)")
    "ABA_TMO_REGEX": r"T\.M\.O\.",                   # link da aba (ex.: "T.M.O. (1)")
    "CAMPO_TMO": "#vSELDESCRICAO",
    "BTN_FILTRAR": "Filtrar",                        # botão (nome acessível)

    # ---- Janela do resultado (iframe) ----
    # No codegen o botão se chama "Gera Mala Direta"; o regex aceita "Gerar" também.
    "BTN_MALA_DIRETA_REGEX": r"Gera(r)?\s+Mala\s+Direta",
}

S = SELETORES


# ============================================================
# 3. FUNÇÕES AUXILIARES
# ============================================================

def log(mensagem):
    print(f"[{datetime.now():%H:%M:%S}] {mensagem}")


def normalizar_nome(valor):
    """Normaliza nomes de colunas: sem espaços, sem caixa."""
    return re.sub(r"\s+", "", str(valor)).casefold()


def normalizar_texto(valor):
    """Normaliza texto para comparar: sem acentos, espaços únicos, minúsculo."""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip().casefold()


def pausa(contexto, ms=300):
    """Pequena pausa entre tentativas de uma espera (polling)."""
    try:
        contexto.pages[0].wait_for_timeout(ms)
    except Exception:
        time.sleep(ms / 1000)


def todos_os_frames(contexto):
    """Percorre os frames de TODAS as abas abertas (cobre popups/novas abas)."""
    for pagina in list(contexto.pages):
        try:
            frames = list(pagina.frames)
        except Exception:
            continue
        for frame in frames:
            yield frame


def achar_frame(contexto, fabrica, descricao, timeout_ms=TIMEOUT_PADRAO):
    """
    Procura o frame (em qualquer aba) onde `fabrica(frame)` devolve um
    locator visível. Substitui o uso de '#ext-genXXX iframe', cujo id muda.
    """
    limite = time.monotonic() + timeout_ms / 1000

    while True:
        for frame in todos_os_frames(contexto):
            try:
                loc = fabrica(frame)
                if loc.count() > 0 and loc.first.is_visible():
                    return frame
            except Exception:
                continue  # frame recarregando/desanexado: tenta o próximo

        if time.monotonic() > limite:
            raise PlaywrightTimeoutError(
                f"Tempo esgotado aguardando: {descricao}."
            )
        pausa(contexto)


def aguardar_ate(contexto, condicao, descricao, timeout_ms=TIMEOUT_PADRAO):
    """Repete `condicao()` até ficar verdadeira (espera explícita)."""
    limite = time.monotonic() + timeout_ms / 1000

    while True:
        try:
            if condicao():
                return
        except PlaywrightTimeoutError:
            pass
        except Exception as erro:
            # Erros de frame recarregando são normais em GeneXus.
            if "detached" not in str(erro).lower() and "navigat" not in str(erro).lower():
                raise

        if time.monotonic() > limite:
            raise PlaywrightTimeoutError(
                f"Tempo esgotado aguardando: {descricao}."
            )
        pausa(contexto)


def primeiro_visivel(locator, de_tras_pra_frente=True):
    """Devolve o primeiro elemento visível de um locator (ou None)."""
    total = locator.count()
    indices = range(total - 1, -1, -1) if de_tras_pra_frente else range(total)
    for i in indices:
        item = locator.nth(i)
        if item.is_visible():
            return item
    return None


def somente_digitos(texto):
    return re.sub(r"\D", "", str(texto))


# ---------- Janelas principais (localizadas por elemento estável) ----------

def frame_relatorio(contexto, timeout_ms=TIMEOUT_PADRAO):
    return achar_frame(
        contexto,
        lambda f: f.locator(S["DATA_INICIAL"]),
        "janela do relatório de O.S.",
        timeout_ms,
    )


def frame_filtro(contexto, timeout_ms=TIMEOUT_PADRAO):
    return achar_frame(
        contexto,
        lambda f: f.locator(S["BTN_MARCAR_ITEM"]),
        "janela do Filtro de seleção",
        timeout_ms,
    )


# ---------- Listas <select> do filtro ----------

def ler_opcoes(frame, seletor_lista):
    """Devolve [(indice, texto), ...] das opções de um <select>."""
    opcoes = frame.locator(f"{seletor_lista} option")
    resultado = []
    for i in range(opcoes.count()):
        texto = (opcoes.nth(i).text_content() or "").strip()
        if texto:
            resultado.append((i, texto))
    return resultado


def ler_opcoes_seguro(contexto, seletor_lista):
    """Igual a ler_opcoes, mas relocaliza o frame e tolera recarga da página."""
    try:
        return ler_opcoes(frame_filtro(contexto, 3000), seletor_lista)
    except Exception:
        return []


def casar_opcao(nome, opcoes):
    """
    Acha a opção que corresponde a `nome`: primeiro igualdade exata,
    depois 'contém' (se for único).
    """
    alvo = normalizar_texto(nome)

    exatas = [o for o in opcoes if normalizar_texto(o[1]) == alvo]
    if exatas:
        return exatas[0]

    parciais = [o for o in opcoes if alvo in normalizar_texto(o[1])]
    if len(parciais) == 1:
        return parciais[0]
    if len(parciais) > 1:
        raise RuntimeError(
            f"'{nome}' é ambíguo entre as opções: "
            + " | ".join(o[1] for o in parciais)
        )
    return None


# ============================================================
# 4. PASSO 1 - LER ENTRADAS
# ============================================================

def ler_entrada():
    print("\n========================================")
    print("       BOT - RELATÓRIO")
    print("========================================\n")

    while True:
        codigo = input(
            "Digite o código de mão de obra (ex.: M0051 ou 0685148): "
        ).strip().upper()
        # Aceita letra + dígitos (M0051) OU só dígitos (0685148, mantendo o zero à esquerda).
        if re.fullmatch(r"[A-Z]\d+|\d+", codigo):
            break
        print("[ERRO] Código inválido. Use uma letra seguida de números (M0051) ou só números (0685148).")

    while True:
        texto = input("Data inicial (dd.mm.aa): ").strip()
        try:
            inicio = datetime.strptime(texto, "%d.%m.%y").date()
            break
        except ValueError:
            print("[ERRO] Data inicial inválida. Exemplo: 01.04.26")

    while True:
        texto = input("Data final (dd.mm.aa): ").strip()
        try:
            fim = datetime.strptime(texto, "%d.%m.%y").date()
        except ValueError:
            print("[ERRO] Data final inválida. Exemplo: 30.04.26")
            continue

        if inicio > fim:
            print("[ERRO] A data inicial não pode ser maior que a data final.")
            continue
        break

    log("[OK] Dados de entrada validados.")
    return codigo, inicio, fim


# ============================================================
# 5. PASSO 2 - ABRIR O SISTEMA
# ============================================================

def abrir_sistema(playwright):
    log("Abrindo navegador...")

    contexto = playwright.chromium.launch_persistent_context(
        user_data_dir=str(PASTA_PERFIL),   # mantém a sessão entre execuções
        headless=False,
        accept_downloads=True,
        viewport={"width": 1366, "height": 900},
        locale="pt-BR",
    )
    contexto.set_default_timeout(TIMEOUT_PADRAO)

    pagina = contexto.pages[0] if contexto.pages else contexto.new_page()
    pagina.goto(SYSTEM_URL, wait_until="domcontentloaded", timeout=TIMEOUT_CARGA)

    log("[OK] Sistema corporativo aberto.")
    return contexto


# ============================================================
# 6. LOGIN MANUAL
# ============================================================

def aguardar_login(contexto):
    print("\n========================================")
    print("LOGIN MANUAL")
    print("========================================")
    print("Faça o login no sistema corporativo (usuário e senha) na janela do navegador.")

    while True:
        input("\nDepois de logar, pressione ENTER aqui...")

        try:
            achar_frame(
                contexto,
                lambda f: f.get_by_role("button", name=S["MENU_OFICINA"], exact=True),
                "menu Oficina",
                8000,
            )
            log("[OK] Login identificado. Menu Oficina disponível.")
            return
        except PlaywrightTimeoutError:
            print("[AVISO] Não encontrei o menu 'Oficina'. Confirme que o login terminou.")


# ============================================================
# 7. NAVEGAR PELOS MENUS
# ============================================================

def itens_menu(pagina, regex):
    """Itens de menu (links ou textos) cujo texto casa com o regex."""
    padrao = re.compile(regex, re.I)
    return pagina.get_by_role("link", name=padrao).or_(pagina.get_by_text(padrao))


def visiveis(locator):
    """Lista dos elementos visíveis de um locator."""
    resultado = []
    for i in range(locator.count()):
        item = locator.nth(i)
        if item.is_visible():
            resultado.append(item)
    return resultado


def escolher_por_posicao(itens, lado):
    """Entre vários itens iguais, pega o mais à esquerda ou à direita da tela."""
    def posicao_x(item):
        caixa = item.bounding_box()
        return caixa["x"] if caixa else 0

    return (min if lado == "esquerda" else max)(itens, key=posicao_x)


def passar_mouse_no_menu(contexto, pagina, regex_item, regex_marcador, lado, descricao):
    """
    Passa o mouse sobre um item de menu até o submenu dele abrir
    (confirmado pelo aparecimento de um item marcador do submenu).
    """
    for _ in range(3):
        itens = visiveis(itens_menu(pagina, regex_item))
        if itens:
            escolher_por_posicao(itens, lado).hover()
            try:
                aguardar_ate(
                    contexto,
                    lambda: len(visiveis(itens_menu(pagina, regex_marcador))) > 0,
                    f"submenu de {descricao}",
                    3000,
                )
                return
            except PlaywrightTimeoutError:
                pass  # tenta de novo (o ExtJS às vezes perde o hover)
        pausa(contexto, 500)

    raise RuntimeError(
        f"Não consegui abrir o submenu de '{descricao}' passando o mouse. "
        "Confira MENU_*_REGEX / MENU_*_MARCADOR em SELETORES."
    )


def navegar_menu(contexto):
    frame_menu = achar_frame(
        contexto,
        lambda f: f.get_by_role("button", name=S["MENU_OFICINA"], exact=True),
        "menu Oficina",
    )
    pagina = frame_menu.page
    pagina.bring_to_front()

    frame_menu.get_by_role("button", name=S["MENU_OFICINA"], exact=True).first.click()
    log("[OK] Menu Oficina aberto.")

    # 1) Mouse sobre "Relatórios" -> abre o submenu.
    passar_mouse_no_menu(
        contexto, pagina,
        S["MENU_RELATORIO_REGEX"], S["MENU_RELATORIO_MARCADOR"],
        "esquerda", "Relatórios",
    )
    log("[OK] Mouse sobre Relatórios (submenu aberto).")

    # 2) Mouse sobre "O.S." (item pai, o mais à esquerda) -> abre o submenu.
    passar_mouse_no_menu(
        contexto, pagina,
        S["MENU_OS_REGEX"], S["MENU_OS_MARCADOR"],
        "esquerda", "O.S.",
    )
    log("[OK] Mouse sobre O.S. (submenu aberto).")

    # 3) CLICAR no "O.S." do submenu (agora há dois "O.S." visíveis;
    #    o final é o mais à direita).
    itens_os = visiveis(itens_menu(pagina, S["MENU_OS_REGEX"]))
    if not itens_os:
        raise RuntimeError("Item final 'O.S.' não encontrado no submenu.")
    escolher_por_posicao(itens_os, "direita").click()
    log("[OK] Item O.S. clicado.")

    # Aguarda a janela do relatório (iframe) carregar.
    frame_relatorio(contexto, TIMEOUT_CARGA)
    log("[OK] Tela do relatório de O.S. carregada.")


# ============================================================
# 8. PERÍODO
# ============================================================

def definir_data(contexto, seletor, data):
    """
    Preenche um campo de data do GeneXus (dd/mm/aaaa) e confere o valor.
    Tenta fill() e, se a máscara rejeitar, digita tecla a tecla.
    """
    frame = frame_relatorio(contexto)
    campo = frame.locator(seletor).first
    campo.wait_for(state="visible")

    texto = data.strftime("%d/%m/%Y")
    digitos_ok = {
        somente_digitos(texto),
        somente_digitos(data.strftime("%d/%m/%y")),
    }

    campo.click()
    campo.fill(texto)
    campo.press("Tab")

    if somente_digitos(campo.input_value()) not in digitos_ok:
        # Plano B: digitação real, para máscaras que ignoram fill().
        frame = frame_relatorio(contexto)
        campo = frame.locator(seletor).first
        campo.click()
        campo.press("Control+A")
        campo.press_sequentially(somente_digitos(texto), delay=60)
        campo.press("Tab")

    valor_final = frame_relatorio(contexto).locator(seletor).first.input_value()
    if somente_digitos(valor_final) not in digitos_ok:
        raise RuntimeError(
            f"Não consegui preencher {seletor} com {texto} (ficou '{valor_final}'). "
            "O campo pode exigir o calendário; ajuste definir_data()."
        )


# ============================================================
# 9. FILTRO DE SELEÇÃO (EMPRESAS + T.M.O.)
# ============================================================

def abrir_aba(contexto, regex, nome, obrigatoria=True):
    """Clica no link de uma aba do filtro (ex.: 'T.M.O. (1)')."""
    filtro = frame_filtro(contexto)
    aba = filtro.get_by_role("link", name=re.compile(regex, re.I)).first

    try:
        aba.wait_for(state="visible", timeout=5000)
    except PlaywrightTimeoutError:
        if obrigatoria:
            raise RuntimeError(f"Aba '{nome}' não encontrada no Filtro de seleção.")
        log(f"[AVISO] Aba '{nome}' não encontrada; assumindo que já está ativa.")
        return

    aba.click()
    log(f"[OK] Aba {nome} aberta.")


def desmarcar_todos(contexto):
    """Limpa os itens já marcados da aba atual."""
    filtro = frame_filtro(contexto)
    botao = filtro.locator(S["BTN_DESMARCAR_TODOS"]).first

    try:
        botao.wait_for(state="visible", timeout=4000)
    except PlaywrightTimeoutError:
        return

    botao.click()

    try:
        aguardar_ate(
            contexto,
            lambda: not ler_opcoes_seguro(contexto, S["LISTA_SELECIONADO"]),
            "limpeza dos itens marcados",
            8000,
        )
    except PlaywrightTimeoutError:
        log("[AVISO] Não consegui confirmar a limpeza; a conferência final validará.")


def marcar_item(contexto, indice_disponivel, texto_item):
    """Seleciona o item em #vDISPONIVEL e clica em 'marcar' (>)."""
    filtro = frame_filtro(contexto)

    filtro.locator(S["LISTA_DISPONIVEL"]).select_option(index=indice_disponivel)
    filtro.locator(S["BTN_MARCAR_ITEM"]).first.click()

    # Espera o item aparecer na lista de selecionados (pode haver postback).
    aguardar_ate(
        contexto,
        lambda: casar_opcao(
            texto_item, ler_opcoes_seguro(contexto, S["LISTA_SELECIONADO"])
        ) is not None,
        f"marcação de '{texto_item}'",
        TIMEOUT_PADRAO,
    )


def selecionar_empresas(contexto):
    log("Selecionando empresas...")
    desmarcar_todos(contexto)

    for loja in LOJAS:
        filtro = frame_filtro(contexto)

        ja_marcada = casar_opcao(loja, ler_opcoes(filtro, S["LISTA_SELECIONADO"]))
        if ja_marcada:
            log(f"[OK] Empresa já marcada: {loja}")
            continue

        disponiveis = ler_opcoes(filtro, S["LISTA_DISPONIVEL"])
        escolha = casar_opcao(loja, disponiveis)

        if escolha is None:
            raise RuntimeError(
                f"Empresa '{loja}' não encontrada. Opções disponíveis: "
                + " | ".join(o[1] for o in disponiveis)
            )

        marcar_item(contexto, escolha[0], loja)
        log(f"[OK] Empresa selecionada: {loja}")


def conferir_empresas(contexto):
    """Garante que SOMENTE as 3 lojas estejam marcadas."""
    selecionadas = ler_opcoes_seguro(contexto, S["LISTA_SELECIONADO"])

    faltando = [l for l in LOJAS if casar_opcao(l, selecionadas) is None]
    extras = [
        o[1] for o in selecionadas
        if not any(normalizar_texto(l) in normalizar_texto(o[1]) for l in LOJAS)
    ]

    if faltando or extras or len(selecionadas) != len(LOJAS):
        raise RuntimeError(
            "Conferência das empresas falhou. "
            f"Marcadas: {[o[1] for o in selecionadas]} | "
            f"Faltando: {faltando} | Extras: {extras}. "
            "Se as marcações somem ao trocar de aba, o filtro pode exigir "
            "confirmar cada aba separadamente."
        )

    log("[OK] As 3 empresas foram conferidas.")


def selecionar_tmo(contexto, codigo):
    abrir_aba(contexto, S["ABA_TMO_REGEX"], "T.M.O")

    filtro = frame_filtro(contexto)
    filtro.locator(S["CAMPO_TMO"]).first.wait_for(state="visible")

    # Limpa T.M.O. já marcados antes de pesquisar (evita códigos de outras vezes).
    desmarcar_todos(contexto)

    filtro = frame_filtro(contexto)
    campo = filtro.locator(S["CAMPO_TMO"]).first
    campo.wait_for(state="visible")
    campo.fill(codigo)
    log(f"[OK] Pesquisa de mão de obra: {codigo}")

    filtro.get_by_role("button", name=S["BTN_FILTRAR"]).first.click()

    # Código seguido de dígito = outro código (M0051 x M00510).
    padrao = re.compile(rf"(?<![A-Za-z0-9]){re.escape(codigo)}(?!\d)", re.I)

    def achar_resultado():
        filtro_atual = frame_filtro(contexto, 3000)
        return [o for o in ler_opcoes(filtro_atual, S["LISTA_DISPONIVEL"]) if padrao.search(o[1])]

    try:
        aguardar_ate(
            contexto,
            lambda: len(achar_resultado()) > 0,
            f"resultado da pesquisa do código {codigo}",
            TIMEOUT_PADRAO,
        )
    except PlaywrightTimeoutError:
        vistos = [o[1] for o in ler_opcoes_seguro(contexto, S["LISTA_DISPONIVEL"])][:10]
        raise RuntimeError(
            f"Nenhum T.M.O. encontrado para o código '{codigo}'. "
            f"Opções que apareceram na pesquisa: {vistos}. "
            "Confira se o código existe e se aparece na descrição do T.M.O."
        )

    resultados = achar_resultado()
    if len(resultados) > 1:
        iniciam = [o for o in resultados if normalizar_texto(o[1]).startswith(codigo.casefold())]
        escolha = iniciam[0] if iniciam else resultados[0]
        log(f"[AVISO] {len(resultados)} resultados para {codigo}; usando: {escolha[1]}")
    else:
        escolha = resultados[0]

    marcar_item(contexto, escolha[0], escolha[1])
    log(f"[OK] Código de mão de obra selecionado: {escolha[1]}")


# ============================================================
# 10. APLICAR FILTROS E GERAR
# ============================================================

def voltar_para_empresas(contexto):
    """
    Volta para a aba Empresas e ESPERA as 3 lojas aparecerem marcadas.
    (A lista #vSELECIONADO é a mesma nas duas abas: logo após clicar na aba,
    ela ainda mostra os itens do T.M.O. até a tela terminar de recarregar.)
    """
    def lojas_marcadas():
        textos = [normalizar_texto(o[1]) for o in ler_opcoes_seguro(contexto, S["LISTA_SELECIONADO"])]
        return all(
            any(normalizar_texto(loja) in t for t in textos) for loja in LOJAS
        )

    for _ in range(3):
        abrir_aba(contexto, S["ABA_EMPRESAS_REGEX"], "Empresas", obrigatoria=False)
        try:
            aguardar_ate(contexto, lojas_marcadas, "lojas marcadas na aba Empresas", 8000)
            return
        except PlaywrightTimeoutError:
            pass  # clica na aba de novo

    # Diagnóstico: o que o filtro está mostrando de fato.
    try:
        abas = [t.strip() for t in frame_filtro(contexto, 3000).get_by_role("link").all_text_contents() if t.strip()]
    except Exception:
        abas = []
    marcadas = [o[1] for o in ler_opcoes_seguro(contexto, S["LISTA_SELECIONADO"])]
    raise RuntimeError(
        "Ao voltar para a aba Empresas, as lojas não apareceram marcadas. "
        f"Marcadas agora: {marcadas} | Links do filtro: {abas}. "
        "Se o nome da aba for diferente de 'Empresas', ajuste ABA_EMPRESAS_REGEX."
    )


def aplicar_filtros(contexto, codigo, inicio, fim):
    log("Preenchendo período de abertura da O.S...")
    definir_data(contexto, S["DATA_INICIAL"], inicio)
    definir_data(contexto, S["DATA_FINAL"], fim)
    log("[OK] Período preenchido.")

    # Abre o Filtro de seleção (ícone) - abre uma janela/iframe própria.
    frame_relatorio(contexto).locator(S["BTN_FILTRO"]).first.click()
    frame_filtro(contexto, TIMEOUT_CARGA)
    log("[OK] Filtro de seleção aberto.")

    # --- Empresas (aba padrão ao abrir) ---
    abrir_aba(contexto, S["ABA_EMPRESAS_REGEX"], "Empresas", obrigatoria=False)
    frame_filtro(contexto).locator(S["LISTA_DISPONIVEL"]).first.wait_for(state="attached")
    selecionar_empresas(contexto)
    conferir_empresas(contexto)

    # --- T.M.O. ---
    selecionar_tmo(contexto, codigo)

    # Volta em Empresas só para garantir que a seleção sobreviveu à troca de aba.
    voltar_para_empresas(contexto)
    conferir_empresas(contexto)

    # Confirma o filtro.
    frame_filtro(contexto).locator(S["BTN_CONFIRMAR_FILTRO"]).first.click()

    aguardar_ate(
        contexto,
        lambda: not any(
            f.locator(S["BTN_MARCAR_ITEM"]).count() > 0
            and f.locator(S["BTN_MARCAR_ITEM"]).first.is_visible()
            for f in todos_os_frames(contexto)
        ),
        "fechamento do Filtro de seleção",
        TIMEOUT_PADRAO,
    )
    log("[OK] Filtros confirmados.")

    # Gerar
    frame_relatorio(contexto).locator(S["BTN_GERAR"]).first.click()
    log("[OK] Solicitação de geração enviada.")


# ============================================================
# 11. BAIXAR RELATÓRIO
# ============================================================

def baixar_relatorio(contexto):
    log("Aguardando o relatório ser gerado...")

    regex = re.compile(S["BTN_MALA_DIRETA_REGEX"], re.I)

    def fabrica(frame):
        # SOMENTE o botão de verdade (role=button), como no codegen.
        # Não usar get_by_text: ele pega o rótulo "Gerar Mala Direta"
        # (<span id="TEXTBLOCKMALADIRETA">) do formulário, que não baixa nada.
        return frame.get_by_role("button", name=regex)

    # ---- Escuta de downloads em TODAS as abas (inclusive popups novos) ----
    # O download pode ser disparado por uma aba/popup aberta pelo clique, e
    # page.expect_download() só enxerga a aba onde foi registrado.
    downloads = []
    ligadas = set()

    def ao_baixar(download):
        downloads.append(download)
        log(f"[OK] Download iniciado: {download.suggested_filename}")

    def ao_dialogo(dialogo):
        # Caixas de confirmação do sistema (alert/confirm) travariam o fluxo.
        log(f"[AVISO] Diálogo do sistema: {dialogo.message!r} (aceito automaticamente)")
        try:
            dialogo.accept()
        except Exception:
            pass

    def ligar(pagina):
        if id(pagina) in ligadas:
            return
        ligadas.add(id(pagina))
        pagina.on("download", ao_baixar)
        pagina.on("dialog", ao_dialogo)

    for pagina_aberta in contexto.pages:
        ligar(pagina_aberta)
    contexto.on("page", ligar)

    # O botão fica em OUTRA janela/iframe (id #ext-genXXX variável).
    frame_botao = achar_frame(
        contexto, fabrica, "botão 'Gera Mala Direta'", TIMEOUT_RELATORIO
    )
    log("[OK] Botão Mala Direta encontrado.")

    # Várias tentativas, variando a forma de clicar. O relatório pode demorar
    # a gerar, então a primeira espera é a mais longa.
    esperas_ms = [90000, 60000, 60000]

    for numero, espera in enumerate(esperas_ms, start=1):
        if numero > 1:
            # Relocaliza o botão: o frame pode ter sido recriado.
            frame_botao = achar_frame(
                contexto, fabrica, "botão 'Gera Mala Direta'", 15000
            )

        botao = fabrica(frame_botao).first
        botao.scroll_into_view_if_needed()

        try:
            html = botao.evaluate("el => el.outerHTML")
            log(f"[OK] Elemento do botão: {html[:160]}")
        except Exception:
            pass

        if numero == 1:
            botao.click()                                  # clique normal
        elif numero == 2:
            botao.evaluate("el => el.click()")             # clique direto via JavaScript
        else:
            botao.click(force=True)                        # ignora checagens de sobreposição

        log(f"[OK] Clique em 'Gera Mala Direta' (tentativa {numero}); aguardando download...")

        try:
            aguardar_ate(
                contexto, lambda: len(downloads) > 0, "início do download", espera
            )
            break
        except PlaywrightTimeoutError:
            abas = [p.url for p in contexto.pages]
            log(f"[AVISO] Nenhum download na tentativa {numero}. Abas abertas: {abas}")
    else:
        abas = [p.url for p in contexto.pages]
        raise RuntimeError(
            "O clique em 'Gera Mala Direta' não iniciou nenhum download. "
            f"Abas abertas: {abas}. Verifique no navegador se o arquivo abriu em "
            "outra aba, apareceu algum aviso ou se o botão exige outra ação antes."
        )

    download = downloads[0]
    nome_original = download.suggested_filename

    if not nome_original.lower().endswith(".xlsx"):
        raise RuntimeError(
            f"Arquivo inesperado: '{nome_original}'. Era esperado .xlsx."
        )

    caminho_temp = PASTA_TEMP / f"relatorio_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    download.save_as(str(caminho_temp))

    if not caminho_temp.exists():
        raise RuntimeError("O arquivo baixado não foi salvo na pasta temporária.")

    log(f"[OK] Download concluído: {caminho_temp}")
    return caminho_temp


# ============================================================
# 12. TRATAR PLANILHA
# ============================================================

def converter_identificador(valor, numero_formatado=None):
    """Converte identificadores para texto, preservando zeros à esquerda."""
    if valor is None:
        return ""

    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)

    if isinstance(valor, int):
        formato = str(numero_formatado or "")
        if re.fullmatch(r"0+", formato):  # ex.: formato 000000
            return str(valor).zfill(len(formato))
        return str(valor)

    return str(valor).strip()


def converter_km(valor, linha):
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return None
    if isinstance(valor, (int, float)):
        return int(valor) if float(valor).is_integer() else float(valor)
    try:
        numero = float(str(valor).strip().replace(",", "."))
        return int(numero) if numero.is_integer() else numero
    except ValueError:
        raise ValueError(f"KM inválido na linha {linha}: {valor!r}")


def converter_data(valor, linha):
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    # Texto: tenta os formatos mais comuns (dia primeiro).
    texto = str(valor).strip()
    for formato in (
        "%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
        "%d/%m/%y", "%d.%m.%Y", "%d.%m.%y",
        "%Y-%m-%d", "%Y-%m-%d %H:%M:%S",
    ):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    raise ValueError(f"Data inválida na linha {linha}: {valor!r}")


def tratar_planilha(caminho_temp, codigo):
    log("Iniciando tratamento da planilha...")

    workbook = load_workbook(caminho_temp, data_only=True)
    worksheet = workbook.active

    cabecalhos = [c.value for c in worksheet[1]]
    mapa = {
        normalizar_nome(nome): i
        for i, nome in enumerate(cabecalhos)
        if nome is not None
    }

    faltantes = [c for c in COLUNAS_MANTER if normalizar_nome(c) not in mapa]
    if faltantes:
        encontradas = [str(c) for c in cabecalhos if c is not None]
        workbook.close()
        raise RuntimeError(
            "Colunas obrigatórias não encontradas: " + ", ".join(faltantes)
            + "\nColunas encontradas: " + ", ".join(encontradas)
        )

    # Cada registro vira uma lista na ordem de CABECALHO_FINAL.
    registros = []
    for linha in worksheet.iter_rows(min_row=2):
        if all(c.value is None for c in linha):
            continue  # ignora linhas totalmente vazias

        registro = []
        for coluna in COLUNAS_MANTER:
            celula = linha[mapa[normalizar_nome(coluna)]]
            valor = celula.value

            if coluna in ("OS_Numero", "Veiculo_Chassi"):
                valor = converter_identificador(valor, celula.number_format)
            elif coluna == "OS_KM":
                valor = converter_km(valor, celula.row)
            elif coluna == "Data_Criacao":
                valor = converter_data(valor, celula.row)

            registro.append(valor)

        # Colunas fixas à direita (RESULTADO fica vazia).
        registro += [TEC, LINHA, codigo, None]
        registros.append(registro)

    workbook.close()

    log(f"[OK] {len(registros)} registros tratados.")
    return registros


# ============================================================
# 13. ÁREA DE TRABALHO + SALVAR
# ============================================================

def _desktop_pelo_windows():
    """Pergunta ao Windows onde fica a Área de Trabalho (cobre OneDrive)."""
    if os.name != "nt":
        return None

    class GUID(ctypes.Structure):
        _fields_ = [
            ("Data1", wintypes.DWORD),
            ("Data2", wintypes.WORD),
            ("Data3", wintypes.WORD),
            ("Data4", ctypes.c_ubyte * 8),
        ]

    try:
        u = uuid.UUID("B4BFCC3A-DB2C-424C-B029-7FE99A87C641")  # FOLDERID_Desktop
        guid = GUID(
            u.time_low, u.time_mid, u.time_hi_version,
            (ctypes.c_ubyte * 8).from_buffer_copy(u.bytes[8:]),
        )
        caminho = ctypes.c_wchar_p()
        resultado = ctypes.windll.shell32.SHGetKnownFolderPath(
            ctypes.byref(guid), 0, None, ctypes.byref(caminho)
        )
        if resultado != 0:
            return None

        pasta = Path(caminho.value)
        ctypes.windll.ole32.CoTaskMemFree(ctypes.cast(caminho, ctypes.c_void_p))
        return pasta if pasta.is_dir() else None
    except Exception:
        return None


def localizar_area_de_trabalho():
    pasta = _desktop_pelo_windows()
    if pasta:
        return pasta

    home = Path.home()
    candidatos = [
        home / "OneDrive" / "Área de Trabalho",
        home / "OneDrive" / "Desktop",
        home / "Área de Trabalho",
        home / "Desktop",
    ]

    for variavel in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        valor = os.environ.get(variavel)
        if valor:
            base = Path(valor)
            candidatos += [base / "Área de Trabalho", base / "Desktop"]

    for candidato in candidatos:
        if candidato.is_dir():
            return candidato

    raise FileNotFoundError(
        "Não foi possível localizar a Área de Trabalho. "
        "Verifique a configuração do Windows/OneDrive."
    )


def salvar_na_area_de_trabalho(registros, codigo, inicio, fim):
    pasta = localizar_area_de_trabalho()

    periodo = f"{inicio.strftime('%d.%m.%y')} a {fim.strftime('%d.%m.%y')}"
    caminho_final = pasta / f"{codigo} {periodo}.xlsx"

    if caminho_final.exists():
        resposta = input(
            f"\nO arquivo já existe:\n{caminho_final}\nDeseja sobrescrever? (S/N): "
        ).strip().upper()
        if resposta != "S":
            log("[AVISO] Salvamento cancelado pelo usuário.")
            return None

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Relatorio"

    worksheet.append(CABECALHO_FINAL)
    for registro in registros:
        worksheet.append(registro)

    colunas = {nome: i for i, nome in enumerate(CABECALHO_FINAL, start=1)}

    # Formatos: identificadores como texto, KM numérico, data dd/mm/aaaa.
    for linha in range(2, worksheet.max_row + 1):
        # M.O também como texto: códigos numéricos (0685148) não podem perder o zero.
        for nome in ("OS_Numero", "Veiculo_Chassi", "M.O"):
            worksheet.cell(linha, colunas[nome]).number_format = "@"
        worksheet.cell(linha, colunas["OS_KM"]).number_format = "0"
        worksheet.cell(linha, colunas["Data_Criacao"]).number_format = "dd/mm/yyyy"

    for nome, indice in colunas.items():
        letra = worksheet.cell(1, indice).column_letter
        worksheet.column_dimensions[letra].width = max(14, len(nome) + 4)

    try:
        workbook.save(caminho_final)
    except PermissionError:
        raise PermissionError(
            f"Não foi possível gravar '{caminho_final}'. "
            "Feche o arquivo no Excel e tente novamente."
        )
    finally:
        workbook.close()

    log("[OK] Planilha final salva.")
    return caminho_final


# ============================================================
# 14. CAPTURAR ERROS
# ============================================================

def capturar_erro(contexto, erro):
    momento = datetime.now().strftime("%Y%m%d_%H%M%S")

    print("\n========================================")
    print("ERRO NA EXECUÇÃO")
    print("========================================")
    print(f"Motivo: {erro}")
    print("\nDetalhes técnicos:")
    traceback.print_exc()

    if contexto is None:
        return

    # Screenshot de cada aba aberta.
    try:
        for n, pagina in enumerate(contexto.pages, start=1):
            caminho = PASTA_ERROS / f"erro_{momento}_aba{n}.png"
            try:
                pagina.screenshot(path=str(caminho), full_page=True)
                log(f"[ERRO] Screenshot salvo: {caminho}")
            except Exception as e:
                log(f"[AVISO] Screenshot da aba {n} falhou: {e}")
    except Exception:
        pass

    # Lista de frames (ajuda a achar o seletor certo no codegen).
    try:
        linhas = []
        for frame in todos_os_frames(contexto):
            linhas.append(f"name={frame.name!r} url={frame.url}")
        arq = PASTA_ERROS / f"erro_{momento}_frames.txt"
        arq.write_text("\n".join(linhas), encoding="utf-8")
        log(f"[ERRO] Lista de frames salva: {arq}")
    except Exception:
        pass


# ============================================================
# 15. FUNÇÃO PRINCIPAL
# ============================================================

def main():
    # PASSO 1
    try:
        codigo, inicio, fim = ler_entrada()
    except (KeyboardInterrupt, EOFError):
        print("\n[AVISO] Execução interrompida pelo usuário.")
        return

    with sync_playwright() as playwright:
        contexto = None
        caminho_temp = None
        sucesso = False

        try:
            # PASSO 2
            contexto = abrir_sistema(playwright)
            aguardar_login(contexto)
            navegar_menu(contexto)
            aplicar_filtros(contexto, codigo, inicio, fim)

            # PASSO 3
            caminho_temp = baixar_relatorio(contexto)
            registros = tratar_planilha(caminho_temp, codigo)
            caminho_final = salvar_na_area_de_trabalho(registros, codigo, inicio, fim)

            if caminho_temp.exists():
                caminho_temp.unlink()
                log("[OK] Arquivo temporário removido.")
            sucesso = True

            print("\n========================================")
            if caminho_final:
                log("PROCESSO CONCLUÍDO COM SUCESSO!")
                print(f"\nArquivo final:\n{caminho_final}")
            else:
                log("Processamento concluído, mas o salvamento foi cancelado.")
            print("========================================")

        except KeyboardInterrupt:
            print("\n[AVISO] Execução interrompida pelo usuário.")

        except Exception as erro:
            capturar_erro(contexto, erro)
            if caminho_temp and caminho_temp.exists():
                print(f"\nO arquivo baixado foi mantido para análise: {caminho_temp}")
            print("\nO navegador foi mantido aberto para você inspecionar a tela.")

        finally:
            # Não fecha de forma abrupta: espera o usuário.
            if contexto is not None:
                try:
                    input("\nPressione ENTER para encerrar o navegador...")
                except (KeyboardInterrupt, EOFError):
                    pass
                try:
                    contexto.close()
                except Exception:
                    pass


# ============================================================
# 16. EXECUÇÃO
# ============================================================

if __name__ == "__main__":
    main()