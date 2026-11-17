# -*- coding: utf-8 -*-
"""
====================================================================
 ROBO "RESPOSTA AOS QUESITOS - INAS"
====================================================================

Preenche o modelo "Resposta aos quesitos -  [nome do autor].docx" a partir
de um popup e de consultas ao ECO (tenant GDF), gerando um arquivo novo.

Convencao dos marcadores do modelo:
  {...}  -> dado que vem do ECO
  [...]  -> resposta dada pelo usuario no popup

O DOCX e manipulado como ZIP + XML cru (zipfile + lxml), no mesmo padrao do
Robo Parecer -- NAO usa python-docx. Isso preserva integralmente estilos,
fontes embutidas e as imagens de cabecalho/rodape.

Blocos deste arquivo:
  [1] infra    -- caminhos, credenciais, log
  [2] eco      -- login GDF, historico de solicitacoes, itens da guia
  [3] docx     -- motor de substituicao / remocao / clonagem de paragrafos
  [4] campos   -- especificacao declarativa dos 51 marcadores do modelo
  [5] ui       -- popup tkinter
====================================================================
"""

import configparser
import copy
import glob
import json
import os
import queue
import re
import sys
import tempfile
import threading
import tkinter as tk
import zipfile
from datetime import date, datetime, timedelta
from tkinter import messagebox, ttk

import requests
from urllib.parse import parse_qs, urlparse
from lxml import etree
from requests.adapters import HTTPAdapter

# Supabase e opcional: sem a lib, o registro no banco simplesmente nao acontece
# e a geracao do documento continua funcionando.
try:
    from supabase import create_client
    from postgrest.types import CountMethod, ReturnMethod
except ImportError:
    create_client = None
    CountMethod = None
    ReturnMethod = None

# Credenciais embutidas no lancador (.exe): o cliente NAO recebe secrets.json.
# O credenciais_embed.py existe so na maquina de build (gitignored) e e
# congelado dentro do .exe pelo PyInstaller; aqui o import e opcional para o
# script continuar rodando solto em desenvolvimento.
try:
    from credenciais_embed import CREDENCIAIS as _EMBUTIDAS
except Exception:
    _EMBUTIDAS = {}


# ====================================================================
# [1] INFRA
# ====================================================================

NOME_MODELO = "Resposta aos quesitos -  [nome do autor] - [numero do processo].docx"
VAR_APP_DIR = "ROBO_QUESITOS_APP_DIR"


def _pasta_app():
    """Pasta onde ficam o modelo e o acesso.xlsx.

    Tres cenarios, na ordem: rodando como .exe; rodando via lancador (que
    executa o .py a partir do %TEMP% e exporta a variavel de ambiente);
    rodando o script solto no repositorio.
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)

    do_lancador = os.environ.get(VAR_APP_DIR, "")
    if do_lancador and os.path.isdir(do_lancador):
        return do_lancador

    def _chave(caminho):
        # gettempdir() devolve o nome curto 8.3 no Windows ("THALIS~1.SIL")
        return os.path.normcase(os.path.realpath(caminho))

    aqui = os.path.dirname(os.path.abspath(__file__))
    if _chave(aqui) == _chave(tempfile.gettempdir()):
        return os.getcwd()
    return aqui


CAMINHO_RAIZ = _pasta_app()


def localizar_modelo(pasta=None):
    """Caminho do modelo. Se o nome exato nao existir, aceita qualquer .docx
    da pasta cujo nome comece por "Resposta aos quesitos" -- o arquivo tem
    dois espacos antes de "[nome" e e facil de renomear sem querer."""
    base = pasta or CAMINHO_RAIZ
    exato = os.path.join(base, NOME_MODELO)
    if os.path.isfile(exato):
        return exato
    for caminho in sorted(glob.glob(os.path.join(glob.escape(base), "*.docx"))):
        nome = os.path.basename(caminho)
        if nome.lower().startswith("resposta aos quesitos") and "[" in nome:
            return caminho
    return None


def _sanitizar_nome(texto, padrao="sem nome"):
    """Tira do texto os caracteres proibidos em nome de arquivo.

    `padrao` e o que sai quando nao sobra nada -- para o numero do
    processo, que e opcional, o certo e vazio, nao a palavra "sem nome"."""
    return re.sub(r'[\\/:*?"<>|]+', "-", (texto or "").strip()) or padrao


def formatar_valor(valor):
    """1234.5 -> '1.234,50' (padrao BRL)."""
    try:
        bruto = "{:,.2f}".format(float(valor))
    except (TypeError, ValueError):
        return "0,00"
    return bruto.replace(",", "X").replace(".", ",").replace("X", ".")


def parse_numero(texto):
    """Aceita 1.234,56 / 1234.56 / 1234,56 e devolve float. Vazio -> 0.0."""
    if isinstance(texto, (int, float)):
        return float(texto)
    bruto = str(texto or "").strip()
    if not bruto:
        return 0.0
    bruto = re.sub(r"[^\d,.\-]", "", bruto)
    if "," in bruto:  # virgula e o separador decimal
        bruto = bruto.replace(".", "").replace(",", ".")
    try:
        return float(bruto)
    except ValueError:
        return 0.0


def caminho_saida_livre(pasta, nome_base):
    """'<nome>.docx'; se existir, '<nome> (2).docx', '(3)'... Nunca sobrescreve
    um parecer ja gerado."""
    caminho = os.path.join(pasta, nome_base + ".docx")
    n = 2
    while os.path.exists(caminho):
        caminho = os.path.join(pasta, "%s (%d).docx" % (nome_base, n))
        n += 1
    return caminho


# ====================================================================
# [2] ECO -- integracao com o Maida Health, tenant GDF
# ====================================================================
#
# O ECO do GDF e o mesmo stack Maida dos demais robos; muda apenas o host.
# ACCOUNTS e CONTAS vem confirmados do robo_aprovador_itens. CONTRATO, EVENTOS
# e SOLICITACAO_CADASTRO estao confirmados em uso (historico, detalhamento da
# guia, busca de segurado e carencias). SP_SADT e a traducao ISSEC -> GDF do
# host usado pelo "Registro de Guias de Atendimento", so acionado como
# alternativa quando o detalhamento vem sem itens, e ainda nao foi exercitado.

ACCOUNTS_API = "https://df-accounts-api-live.gdf.live.maida.health"
CONTAS_API = "https://df-analise-de-contas-api-live.gdf.live.maida.health"
CONTRATO_API = "https://df-contrato-api-live.gdf.live.maida.health"
EVENTOS_GUIA_API = "https://df-eventos-guia-api-live.gdf.live.maida.health"
SOLICITACAO_CADASTRO_API = "https://df-solicitacao-cadastro-api-live.gdf.live.maida.health"
SP_SADT_API = "https://df-sp-sadt-api-live.gdf.live.maida.health"

DETALHAMENTO_PATH = "/proxy/regulacao/v2/buscar-guia/detalhamento-solicitacao"

TIMEOUT = 30

SESSION = requests.Session()
_adapter = HTTPAdapter(pool_connections=10, pool_maxsize=10)
SESSION.mount("https://", _adapter)
SESSION.mount("http://", _adapter)


class EcoError(Exception):
    """Falha de comunicacao ou de negocio com o ECO."""


_token = {"valor": None, "lock": threading.Lock()}


def carregar_credenciais():
    """Le usuario e senha da primeira linha do acesso.xlsx, ao lado do script.

    Aceita as duas convencoes de nome de coluna em uso nos outros robos:
    usuario/senha (aprovador de itens) e usuario_eco/senha_eco (registro de
    guias). Cria um modelo em branco se o arquivo nao existir."""
    caminho = os.path.join(CAMINHO_RAIZ, "acesso.xlsx")
    if not os.path.isfile(caminho):
        _criar_acesso_modelo(caminho)
        raise EcoError(
            "Credenciais do ECO nao configuradas.\n\n"
            "Criei o arquivo:\n%s\n\n"
            "Preencha as colunas 'usuario' (CPF) e 'senha' e rode de novo."
            % caminho)

    try:
        from openpyxl import load_workbook
        wb = load_workbook(caminho, data_only=True)
        aba = wb.active
        linhas = list(aba.iter_rows(values_only=True))
    except Exception as e:
        raise EcoError("Nao consegui ler o acesso.xlsx: %s" % e)

    if len(linhas) < 2:
        raise EcoError("O acesso.xlsx esta sem dados. Preencha usuario e senha.")

    cabecalho = [str(c or "").strip().lower() for c in linhas[0]]
    valores = linhas[1]

    def coluna(*nomes):
        for nome in nomes:
            if nome in cabecalho:
                bruto = valores[cabecalho.index(nome)]
                if bruto not in (None, ""):
                    return str(bruto).strip()
        return ""

    usuario = coluna("usuario", "usuario_eco", "login", "cpf")
    senha = coluna("senha", "senha_eco", "password")
    if not usuario or not senha:
        raise EcoError("Preencha usuario e senha no arquivo:\n%s" % caminho)
    return usuario, senha


def _criar_acesso_modelo(caminho):
    from openpyxl import Workbook
    wb = Workbook()
    aba = wb.active
    aba.append(["usuario", "senha"])
    aba.append(["", ""])
    wb.save(caminho)


def get_headers(token):
    return {
        "Authorization": "Bearer %s" % token,
        "Content-Type": "application/json",
        "Accept": "application/json",
    }


# O bloco de login abaixo levanta EcoLoginError; aqui ela e a propria EcoError,
# que a interface ja sabe apresentar ao usuario.
EcoLoginError = EcoError


# --------------------------------------------------------------------------
# Login do ECO: rota legada + SSO MVOnePass
# --------------------------------------------------------------------------
# O ISSEC e os demais clientes migraram o acesso para o MVOnePass. Para quem ja
# migrou, o endpoint legado accounts-api/login responde 400 "Login ou senha
# incorreta" com QUALQUER senha, inclusive a nova. get_token tenta o legado
# (que segue valendo para quem ainda nao migrou) e, quando a credencial e
# recusada, autentica pelo SSO.
#
# O SSO reproduz em requests a mesma sequencia REST que o portal executa no
# navegador — sem Selenium e sem exigir Chrome instalado (~1,5 s). O client_id
# vem do proprio accounts-api, entao o mesmo codigo serve ISSEC, Sassepe, GDF e
# Planserv, e sobrevive a uma troca de client_id pela MV.
ONEPASS_API = "https://onepass.mv.com.br"
AUTH_URL_PATH = "/login/onepass/get-auth-url"
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/149.0.0.0 Safari/537.36")


class _LoginRecusado(Exception):
    """Interna: o login legado recusou a credencial (usuario migrado ao SSO).
    Nunca chega ao usuario — vira sucesso pelo SSO ou EcoLoginError."""


def _login_legado_eco(usuario, senha, accounts_api):
    """Rota 1: POST accounts-api/login com a credencial propria do ECO.

    Levanta _LoginRecusado em 400/401/403 (o caso de quem migrou ao OnePass),
    o que dispara o SSO. Falha de rede e 5xx viram erro direto: se a API esta
    fora do ar, tentar o SSO tambem so atrasaria o erro."""
    try:
        resp = requests.post(
            "%s/login" % accounts_api,
            json={"login": usuario, "password": senha},
            headers={"Content-Type": "application/json"},
            timeout=30,
        )
    except requests.RequestException as e:
        raise EcoLoginError("Falha de conexao no login do ECO: %s" % e)
    if resp.status_code in (400, 401, 403):
        raise _LoginRecusado("%d - %s" % (resp.status_code, resp.text[:200]))
    if resp.status_code != 200:
        raise EcoLoginError("Erro no login do ECO: %d - %s"
                            % (resp.status_code, resp.text[:200]))
    dados = resp.json()
    token = (dados.get("maidaToken") or dados.get("token")
             or dados.get("accessToken"))
    if not token:
        raise EcoLoginError("Token nao encontrado na resposta de login do ECO.")
    return token


def _passo_onepass(sessao, metodo, url, contexto, **kw):
    """Um passo da cadeia do SSO. Converte falha de rede em erro que diz onde
    quebrou."""
    try:
        return sessao.request(metodo, url, timeout=30, **kw)
    except requests.RequestException as e:
        raise EcoLoginError("Falha de conexao no login do MVOnePass (%s): %s"
                            % (contexto, e))


def _login_onepass(usuario, senha, accounts_api):
    """Rota 2: autentica no MVOnePass e devolve o maidaToken do ECO.

      1) accounts-api informa a URL de OAuth do cliente (traz o client_id);
      2) /api/token/authorize abre o contexto OAuth na sessao;
      3) /api/auth/presignin valida a credencial e devolve os dados do usuario;
      4) /api/auth/signin/mfa autentica de fato;
      5) /api/token/getAuthorizationCode/<uuid> devolve o code do OAuth;
      6) o accounts-api troca o code e responde 302 para
         <front>/sso/login?token=<maidaToken> — o token vem na query string.
    """
    sessao = requests.Session()
    sessao.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "application/json, text/plain, */*",
        "Origin": ONEPASS_API,
        "Referer": "%s/login" % ONEPASS_API,
    })
    try:
        # 1) URL de OAuth do cliente (client_id correto por tenant)
        resp = _passo_onepass(sessao, "GET", accounts_api + AUTH_URL_PATH,
                              "obter a URL de SSO")
        if resp.status_code != 200 or not resp.text.strip():
            raise EcoLoginError(
                "O ECO nao informou a URL de SSO do MVOnePass (%d). "
                "Este cliente ja migrou para o OnePass?" % resp.status_code)
        auth_url = resp.text.strip().strip('"')
        query = parse_qs(urlparse(auth_url).query)
        client_id = (query.get("client_id") or [""])[0]
        redirect_uri = (query.get("redirect_uri") or [""])[0]
        if not client_id or not redirect_uri:
            raise EcoLoginError("URL de SSO do ECO em formato inesperado: %s"
                                % auth_url[:120])

        # 2) abre o contexto OAuth na sessao (define os cookies do fluxo)
        _passo_onepass(sessao, "POST", "%s/api/token/authorize" % ONEPASS_API,
                       "abrir o contexto OAuth",
                       json={"client_id": client_id, "environment": "PRD",
                             "response_type": "code", "redirect_uri": redirect_uri,
                             "type": "oauth2"})

        # 3) presignin: e aqui que a credencial e conferida
        resp = _passo_onepass(sessao, "POST", "%s/api/auth/presignin" % ONEPASS_API,
                              "conferir a credencial",
                              json={"username": usuario, "password": senha,
                                    "recaptchaClientResult": ""})
        if resp.status_code in (400, 401, 403):
            raise EcoLoginError(
                "O MVOnePass recusou a credencial — confira usuario e senha no "
                "acesso.xlsx. (%d - %s)" % (resp.status_code, resp.text[:150]))
        if resp.status_code != 200:
            raise EcoLoginError("Erro no MVOnePass ao conferir a credencial: %d - %s"
                                % (resp.status_code, resp.text[:150]))
        dados_usuario = resp.json()
        uuid_usuario = dados_usuario.get("uuidUserData")
        if not uuid_usuario:
            raise EcoLoginError("O MVOnePass autenticou mas nao devolveu o "
                                "identificador do usuario (uuidUserData).")

        # 4) signin: o corpo e o retorno do presignin somado a credencial
        corpo = dict(dados_usuario)
        corpo.update({"username": usuario, "password": senha,
                      "recaptchaClientResult": "", "clientId": client_id})
        resp = _passo_onepass(sessao, "POST", "%s/api/auth/signin/mfa" % ONEPASS_API,
                              "autenticar", json=corpo)
        if resp.status_code in (400, 401, 403):
            raise EcoLoginError(
                "O MVOnePass recusou a autenticacao — se a conta exigir segundo "
                "fator, ela nao pode ser usada pelo robo. (%d - %s)"
                % (resp.status_code, resp.text[:150]))
        if resp.status_code != 200:
            raise EcoLoginError("Erro ao autenticar no MVOnePass: %d - %s"
                                % (resp.status_code, resp.text[:150]))

        # 5) code do OAuth
        resp = _passo_onepass(
            sessao, "GET",
            "%s/api/token/getAuthorizationCode/%s" % (ONEPASS_API, uuid_usuario),
            "obter o codigo de autorizacao")
        if resp.status_code != 200 or not resp.text.strip():
            raise EcoLoginError("O MVOnePass nao devolveu o codigo de autorizacao: "
                                "%d - %s" % (resp.status_code, resp.text[:150]))
        code = resp.text.strip().strip('"')

        # 6) troca do code pelo maidaToken; o token vem na URL do 302
        resp = _passo_onepass(sessao, "GET", redirect_uri,
                              "trocar o codigo pelo token do ECO",
                              params={"code": code}, allow_redirects=False)
        destino = resp.headers.get("location", "")
        token = (parse_qs(urlparse(destino).query).get("token") or [None])[0]
        if not token:
            # defensivo: se um dia responderem o token em JSON em vez de redirect
            try:
                dados = resp.json()
                token = (dados.get("maidaToken") or dados.get("token")
                         or dados.get("accessToken"))
            except ValueError:
                token = None
        if not token:
            raise EcoLoginError("O ECO nao devolveu o token apos o SSO (%d). "
                                "Destino: %s" % (resp.status_code, destino[:120]))
        return token
    finally:
        sessao.close()


def _token_eco(usuario, senha, accounts_api):
    """Token do ECO pela rota que o usuario tiver: legado e, se ele recusar a
    credencial, SSO MVOnePass."""
    try:
        return _login_legado_eco(usuario, senha, accounts_api)
    except _LoginRecusado:
        return _login_onepass(usuario, senha, accounts_api)


def get_token(forcar=False):
    """Token Bearer do ECO, cacheado na sessao. `forcar` refaz o login.

    O lock evita que duas buscas simultaneas disparem dois logins quando o
    token expira."""
    with _token["lock"]:
        if _token["valor"] and not forcar:
            return _token["valor"]
        usuario, senha = carregar_credenciais()
        _token["valor"] = _token_eco(usuario, senha, ACCOUNTS_API)
        return _token["valor"]


def _get(url, params=None, contexto="consultar o ECO"):
    """GET autenticado. Renova o token uma vez em 401 e distingue erro de
    resultado vazio -- os outros robos devolvem [] em qualquer falha, o que
    faz um 500 parecer 'nao encontrado'."""
    token = get_token()
    try:
        resp = SESSION.get(url, headers=get_headers(token), params=params,
                           timeout=TIMEOUT)
        if resp.status_code == 401:
            token = get_token(forcar=True)
            resp = SESSION.get(url, headers=get_headers(token), params=params,
                               timeout=TIMEOUT)
    except requests.RequestException as e:
        raise EcoError("Sem conexao com o ECO ao %s: %s" % (contexto, e))

    if resp.status_code == 404:
        return None
    if resp.status_code != 200:
        raise EcoError("O ECO respondeu HTTP %d ao %s.\n%s"
                       % (resp.status_code, contexto, resp.text[:200]))
    try:
        return resp.json()
    except ValueError:
        raise EcoError("Resposta do ECO nao era JSON ao %s." % contexto)


def so_digitos(texto):
    return re.sub(r"\D", "", str(texto or ""))


def _primeiro_valor(dic, chaves):
    for chave in chaves:
        valor = dic.get(chave)
        if valor not in (None, ""):
            return valor
    return None


_RE_MONGO = re.compile(r"^[0-9a-fA-F]{24}$")
_CAMPOS_ID = ("idGuia", "guiaId", "_id", "id", "codigoGuia")
_CAMPOS_TIPO = ("tipoGuia", "tipo", "tipoProcesso", "tipoGuiaDescricao")
_CAMPOS_NOME = ("nomeBeneficiario", "beneficiario", "nome", "nomeSegurado")
_CAMPOS_CARTEIRINHA = ("codBeneficiario", "numeroCartao", "carteirinha",
                       "matricula", "codigoBeneficiario")


def consultar_historico(campo, valor, size=10):
    """Solicitacoes > Historico de Solicitacoes, filtrando por UM campo.

    Campos uteis: cpfBeneficiario, numeroGuia, senha, codBeneficiario."""
    params = {
        "page": 0, "size": size,
        "tipoGuia": "", "statusSolicitacao": "", "statusRegulacao": "",
        "statusFaturamento": "", "numeroGuiaPrestador": "",
        "senha": "", "numeroGuia": "", "cpfBeneficiario": "",
        "codBeneficiario": "", "codigoOuDescricao": "", "tipoProcesso": "",
    }
    params[campo] = valor
    dados = _get("%s/historico/prestador" % EVENTOS_GUIA_API, params,
                 "buscar o historico de solicitacoes")
    if isinstance(dados, dict):
        return dados.get("content") or dados.get("data") or []
    if isinstance(dados, list):
        return dados
    return []


def extrair_id_e_tipo(item):
    """(id_guia, tipo) do item do historico. Os endpoints de detalhe usam o id
    estilo Mongo (24 hex), nao o id numerico."""
    tipo = str(_primeiro_valor(item, _CAMPOS_TIPO) or "")
    id_guia = _primeiro_valor(item, _CAMPOS_ID)
    if not (id_guia and _RE_MONGO.match(str(id_guia))):
        for valor in item.values():
            if isinstance(valor, str) and _RE_MONGO.match(valor):
                id_guia = valor
                break
    return (str(id_guia) if id_guia is not None else None, tipo)


def _eh_sp_sadt(tipo):
    limpo = re.sub(r"[^A-Za-z]", "", tipo or "").upper()
    return "SPSADT" in limpo or "SADT" in limpo


def buscar_itens_guia(id_guia, tipo=""):
    """Itens da guia, ja normalizados para o bloco do quesito t).

    Usa o endpoint generico de detalhamento (serve para qualquer tipo de guia)
    e, se vier vazio numa guia SP/SADT, tenta o endpoint especifico."""
    detalhe = _get("%s%s/%s" % (SOLICITACAO_CADASTRO_API, DETALHAMENTO_PATH,
                                id_guia),
                   contexto="buscar os itens da guia") or {}
    itens = detalhe.get("itensGuia") if isinstance(detalhe, dict) else None

    if not itens and _eh_sp_sadt(tipo):
        detalhe = _get("%s/guiaspsadt-v2/%s" % (SP_SADT_API, id_guia),
                       contexto="buscar o detalhe SP/SADT") or {}
        itens = detalhe.get("itensGuia") if isinstance(detalhe, dict) else None

    normalizados = []
    for it in (itens or []):
        if not isinstance(it, dict):
            continue
        codigo = _primeiro_valor(it, ("codigo", "codigoProcedimento",
                                      "codigoTuss"))
        descricao = _primeiro_valor(it, ("descricao", "descricaoProcedimento",
                                         "nomeProcedimento"))
        if codigo is None and descricao is None:
            continue
        normalizados.append({
            "codigo": codigo or "",
            "descricao": descricao or "",
            "quantidade": _primeiro_valor(it, ("quantidadeAutorizada",
                                               "qtdAutorizada", "quantidade")) or 0,
            "valor_total": _primeiro_valor(it, ("valorTotal",
                                                "valorTotalAutorizado",
                                                "valorApresentado")) or 0,
        })
    return normalizados


RE_UUID = re.compile(
    r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-"
    r"[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")


def _data_iso(texto):
    """'2024-04-16' -> date. Devolve None se nao for uma data ISO."""
    try:
        return datetime.strptime(str(texto).strip(), "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return None


def formatar_carencias(payload, hoje=None):
    """Traduz a resposta de /carencias/v2 para o texto do quesito c).

    Devolve (carencias, pendente, avisos), onde `carencias` e um dicionario
    chave de CARENCIAS -> texto pronto.

    `dataFimCarencia` e o primeiro dia SEM carencia (limite exclusivo): a tela
    do ECO mostra sempre um dia antes, e e esse texto que vai para o documento.
    Conferido em duas amostras -- ex.: 2024-04-16 aparece como 15/04/2024.

    Funcao pura de proposito: da para testar com o JSON cru, sem credencial."""
    hoje = hoje or date.today()
    carencias = {}
    avisos = []
    pendente = False

    for item in (payload or []):
        if not isinstance(item, dict):
            continue
        tipo = str(item.get("tipoAtendimento") or "").strip().upper()
        chave = CARENCIA_POR_TIPO.get(tipo)
        if not chave:
            chave = CARENCIA_POR_ID.get(item.get("idCarenciaResumoApi"))
        if not chave:
            avisos.append("O ECO devolveu uma carência que o modelo não prevê "
                          "(%s); preencha essa linha à mão." % (tipo or "sem tipo"))
            continue

        fim = _data_iso(item.get("dataFimCarencia"))
        if fim is None:
            avisos.append("A carência de %s veio sem data de fim." % tipo)
            continue

        exibida = fim - timedelta(days=1)
        concluida = hoje >= fim
        if not concluida:
            pendente = True
        carencias[chave] = "%s em %s" % ("Concluída" if concluida else "Encerra",
                                         exibida.strftime("%d/%m/%Y"))

    return carencias, pendente, avisos


def _data_br(iso):
    """'2025-08-06' -> '06/08/2025'. Vazio quando o ECO nao informa a data."""
    data = _data_iso(iso)
    return data.strftime("%d/%m/%Y") if data else ""


def _escolher_segurado(registros):
    """(registro, aviso) a partir do content de /segurados/buscar.

    Um CPF pode ter mais de um cadastro (titular reativado, contrato antigo);
    nesse caso vale o ATIVO, e o usuario e avisado da escolha."""
    validos = [r for r in registros if isinstance(r, dict)]
    if not validos:
        return None, None
    if len(validos) == 1:
        return validos[0], None
    ativos = [r for r in validos
              if str(r.get("situacao") or "").upper() == "ATIVO"]
    escolhido = ativos[0] if ativos else validos[0]
    return escolhido, ("O ECO devolveu %d cadastros para essa busca; usei o de "
                       "situação %s." % (len(validos),
                                         escolhido.get("situacao") or "?"))


def buscar_segurado(cpf="", carteirinha=""):
    """Contratos > Gerenciar Beneficiarios: o cadastro do segurado.

    Devolve (registro, aviso). Do registro saem o `id` -- o UUID que abre as
    carencias -- alem de `nome`, `numeroCartao` e `dataInicio`, que e o
    "Beneficiario ativado em" mostrado na tela de carencias.

    O CPF pode vir mascarado. Um CPF que nao existe volta como pagina vazia
    (HTTP 200), nao como 404."""
    filtros = {}
    if cpf:
        filtros["cpf"] = so_digitos(cpf)
    elif carteirinha:
        filtros["numeroCartao"] = so_digitos(carteirinha)
    # Sem filtro nenhum o endpoint pagina os 131 mil segurados do contrato.
    if not filtros:
        return None, None

    pagina = _get("%s/segurados/buscar" % CONTRATO_API, filtros,
                  contexto="buscar o beneficiário em Contratos")
    registros = pagina.get("content") if isinstance(pagina, dict) else pagina
    return _escolher_segurado(registros or [])


def buscar_id_segurado_por_cpf(cpf):
    """Id do segurado a partir do CPF. None quando o ECO nao conhece o CPF."""
    registro, _aviso = buscar_segurado(cpf=cpf)
    return str(registro["id"]) if registro and registro.get("id") else None


def buscar_carencias_segurado(id_segurado):
    """Lista crua de carencias do segurado. None quando o ECO nao conhece o id."""
    return _get("%s/segurados/%s/carencias/v2" % (CONTRATO_API, id_segurado),
                contexto="buscar as carências do beneficiário")


def buscar_beneficiario_por_cpf(cpf, id_segurado=None, carteirinha=""):
    """Contratos > Gerenciar Beneficiarios: nome, carteirinha, data de adesao
    e as carencias.

    Duas chamadas: /segurados/buscar traz o cadastro (inclusive a data de
    adesao, no campo dataInicio) e /segurados/{id}/carencias/v2 traz o quesito
    c). So a linha de consultas e exames laboratoriais continua manual -- o ECO
    nao acompanha essa carencia.

    Com `id_segurado` (o UUID colado no popup) a busca do cadastro e pulada, e
    nome, carteirinha e data de adesao nao vem junto."""
    # carencia_pendente = None significa "nao sei"; so vira bool quando o ECO
    # de fato devolveu carencias. Sem isso o radio do quesito c) seria marcado
    # como "cumpriu a carencia" mesmo numa busca que nao trouxe nada.
    resultado = {
        "nome": "",
        "carteirinha": "",
        "data_adesao": "",
        "idade": None,
        "carencias": {},
        "carencia_pendente": None,
        "avisos": [],
    }

    if not id_segurado and (cpf or carteirinha):
        registro, aviso = buscar_segurado(cpf=cpf, carteirinha=carteirinha)
        if aviso:
            resultado["avisos"].append(aviso)
        if not registro:
            resultado["avisos"].append(
                "Não encontrei esse beneficiário em Contratos > Gerenciar "
                "Beneficiários; a data de adesão e o quesito c) precisam ser "
                "preenchidos à mão.")
            return resultado
        resultado["nome"] = str(registro.get("nome") or "").strip()
        resultado["carteirinha"] = str(registro.get("numeroCartao") or "").strip()
        resultado["data_adesao"] = _data_br(registro.get("dataInicio"))
        # A idade e o unico dado do beneficiario que vai para o banco -- o
        # registro e anonimizado, sem nome nem carteirinha (mesma decisao do
        # Robo Parecer).
        if isinstance(registro.get("idade"), int):
            resultado["idade"] = registro["idade"]
        if not resultado["data_adesao"]:
            resultado["avisos"].append(
                "O cadastro veio sem data de ativação; digite a data de adesão "
                "do quesito a).")
        id_segurado = registro.get("id")

    if not id_segurado:
        return resultado

    payload = buscar_carencias_segurado(id_segurado)
    if not payload:
        resultado["avisos"].append(
            "O ECO não devolveu carências para esse beneficiário; preencha o "
            "quesito c) à mão.")
        return resultado

    carencias, pendente, avisos = formatar_carencias(payload)
    resultado["carencias"] = carencias
    if carencias:
        resultado["carencia_pendente"] = pendente
    resultado["avisos"].extend(avisos)
    return resultado


def buscar_dados_eco(cpf="", numero_guia=""):
    """Ponto de entrada da busca. Devolve o dicionario que alimenta o popup,
    junto de uma lista de avisos para mostrar ao usuario.

    A guia manda nos dados do atendimento; o CPF manda nos dados cadastrais.
    Sem CPF, a carteirinha que veio no historico da guia serve de filtro, entao
    a busca so pelo numero da guia tambem traz o cadastro e as carencias.

    `numero_guia` aceita varias guias separadas por virgula: os itens de todas
    entram na mesma lista, e a primeira guia encontrada manda nos dados
    cadastrais.

    O campo de CPF ainda aceita o id do segurado copiado da URL do ECO, util
    quando a busca por CPF nao acha o cadastro."""
    bruto = str(cpf or "").strip()
    id_segurado = bruto if RE_UUID.match(bruto) else ""
    cpf_digitos = "" if id_segurado else so_digitos(bruto)
    guias = [g for g in (so_digitos(p) for p in str(numero_guia or "").split(","))
             if g]
    if not cpf_digitos and not guias and not id_segurado:
        raise EcoError("Informe o CPF do beneficiario ou o numero da guia.")

    resultado = {"nome_beneficiario": "", "carteirinha": "", "data_adesao": "",
                 "motivo_negativa": "", "itens": [], "carencias": {},
                 "carencia_pendente": None, "idade": None}
    avisos = []

    # (numero, item do historico) de cada guia que o ECO reconheceu.
    achados = []
    if guias:
        for numero in guias:
            historico = consultar_historico("numeroGuia", numero)
            if not historico:
                avisos.append("Nenhuma guia encontrada no ECO com o numero %s."
                              % numero)
                continue
            if len(historico) > 1:
                avisos.append("O ECO devolveu %d guias para o numero %s; usei "
                              "a primeira." % (len(historico), numero))
            achados.append((numero, historico[0]))
    elif cpf_digitos:
        # O historico so casa o CPF mascarado -- e como o campo esta gravado
        # no ECO. Com os 11 digitos crus a busca volta sempre vazia.
        historico = consultar_historico("cpfBeneficiario",
                                        _mascara_cpf(cpf_digitos))
        if not historico:
            avisos.append("Nenhuma solicitacao encontrada no ECO para esse CPF.")
        else:
            if len(historico) > 1:
                avisos.append("O beneficiario tem %d solicitacoes; usei a mais "
                              "recente. Informe o numero da guia para escolher "
                              "outra." % len(historico))
            achados.append((str(historico[0].get("numeroGuia") or "?"),
                            historico[0]))

    if achados:
        primeiro = achados[0][1]
        resultado["nome_beneficiario"] = str(
            _primeiro_valor(primeiro, _CAMPOS_NOME) or "").strip()
        resultado["carteirinha"] = str(
            _primeiro_valor(primeiro, _CAMPOS_CARTEIRINHA) or "").strip()
        for numero, item in achados:
            id_guia, tipo = extrair_id_e_tipo(item)
            if not id_guia:
                avisos.append("Guia %s encontrada, mas sem o id interno para "
                              "buscar os itens." % numero)
                continue
            itens = buscar_itens_guia(id_guia, tipo)
            if not itens:
                avisos.append("A guia %s foi encontrada, mas veio sem itens."
                              % numero)
            resultado["itens"].extend(itens)

    # Sem CPF nem UUID, a carteirinha que o historico trouxe abre o cadastro --
    # e o que faz a busca so pelo numero da guia preencher o quesito c).
    carteirinha_busca = ("" if (cpf_digitos or id_segurado)
                         else resultado["carteirinha"])

    if cpf_digitos or id_segurado or carteirinha_busca:
        cadastro = buscar_beneficiario_por_cpf(cpf_digitos, id_segurado,
                                               carteirinha_busca)
        for chave, destino in (("nome", "nome_beneficiario"),
                               ("carteirinha", "carteirinha"),
                               ("data_adesao", "data_adesao")):
            if cadastro.get(chave):
                resultado[destino] = cadastro[chave]
        resultado["carencias"] = cadastro.get("carencias") or {}
        resultado["carencia_pendente"] = cadastro.get("carencia_pendente")
        resultado["idade"] = cadastro.get("idade")
        avisos.extend(cadastro.get("avisos") or [])
        if resultado["carencias"]:
            avisos.append("A carência de consultas e exames laboratoriais não "
                          "vem do ECO; digite essa linha à mão.")

    return resultado, avisos


# ====================================================================
# [3] DOCX -- motor de edicao
# ====================================================================

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# As duas familias de marcadores do modelo, na mesma varredura.
RE_PLACEHOLDER = re.compile(r"\{[^{}]*\}|\[[^\[\]]*\]")

# Comeco de um quesito ("a) Qual a data..."), usado pelas duas passadas de
# layout do bloco [3].
RE_QUESITO = re.compile(r"^\s*[a-t]\)\s")


def w(tag):
    return "{%s}%s" % (W, tag)


def texto_p(p):
    """Texto visivel de um paragrafo, concatenando todos os <w:t>."""
    return "".join((t.text or "") for t in p.iter(w("t")))


def paragrafos(tree):
    return list(tree.iter(w("p")))


# --------------------------------------------------------------------
# Mesclagem de runs: o Word quebra o texto em varios <w:r>, e um marcador
# como "{valor unitario}" costuma vir partido em 4 ou 5 pedacos.
# --------------------------------------------------------------------

def _rpr_chave(r):
    rpr = r.find(w("rPr"))
    return b"" if rpr is None else etree.tostring(rpr)


def _run_simples(r):
    """Run que contem apenas <w:rPr>? e exatamente um <w:t> (texto puro)."""
    filhos = [c for c in r if c.tag != w("rPr")]
    return len(filhos) == 1 and filhos[0].tag == w("t")


def mesclar_runs(tree):
    """Funde runs ADJACENTES de formatacao identica (mesmo <w:rPr>), juntando
    os textos. Reduz a fragmentacao dos marcadores. Como so junta runs de
    formatacao igual, nada da aparencia muda."""
    for p in tree.iter(w("p")):
        r = p.find(w("r"))
        while r is not None:
            nxt = r.getnext()
            if (nxt is not None and nxt.tag == w("r")
                    and _run_simples(r) and _run_simples(nxt)
                    and _rpr_chave(r) == _rpr_chave(nxt)):
                t1, t2 = r.find(w("t")), nxt.find(w("t"))
                texto = (t1.text or "") + (t2.text or "")
                t1.text = texto
                if texto != texto.strip():
                    t1.set(XML_SPACE, "preserve")
                p.remove(nxt)
                continue  # tenta mesclar r com o proximo
            n = r.getnext()
            while n is not None and n.tag != w("r"):
                n = n.getnext()
            r = n


# --------------------------------------------------------------------
# Substituicao cross-run
# --------------------------------------------------------------------

def _preserve_espacos(t):
    if (t.text or "") != (t.text or "").strip():
        t.set(XML_SPACE, "preserve")
    else:
        t.attrib.pop(XML_SPACE, None)


def _novo_run(run_modelo, valor):
    """Run novo so com o valor, herdando o <w:rPr> do run de referencia."""
    novo = etree.Element(w("r"))
    rpr = run_modelo.find(w("rPr"))
    if rpr is not None:
        novo.append(copy.deepcopy(rpr))
    t = etree.SubElement(novo, w("t"))
    t.text = valor
    _preserve_espacos(t)
    return novo


def _substituir_span(ts, inicio, fim, valor):
    """Substitui a faixa [inicio, fim) do texto concatenado dos <w:t> de um
    paragrafo pelo valor. O valor entra num run PROPRIO (clonado do primeiro
    run da faixa), o texto das bordas e preservado e os runs do meio sao
    esvaziados.

    Quem chama deve aplicar as substituicoes de TRAS PARA FRENTE, para que os
    offsets anteriores continuem validos."""
    offsets = []
    off = 0
    for t in ts:
        tam = len(t.text or "")
        offsets.append((off, off + tam))
        off += tam

    ai = next(i for i, (a, b) in enumerate(offsets) if b > inicio)
    bi = max(i for i, (a, b) in enumerate(offsets) if a < fim)

    ta, tb = ts[ai], ts[bi]
    run_a = ta.getparent()
    prefixo = (ta.text or "")[:inicio - offsets[ai][0]]
    sufixo = (tb.text or "")[fim - offsets[bi][0]:]

    ta.text = prefixo
    _preserve_espacos(ta)
    run_sufixo = None
    if ai == bi:
        if sufixo:
            run_sufixo = _novo_run(run_a, sufixo)
    else:
        tb.text = sufixo
        _preserve_espacos(tb)
        for t in ts[ai + 1:bi]:
            t.text = ""

    run_valor = _novo_run(run_a, valor)
    run_a.addnext(run_valor)
    if run_sufixo is not None:
        run_valor.addnext(run_sufixo)


def _fim_estendido(texto, m):
    """Fim real do marcador.

    O modelo tem um defeito de digitacao no quesito r): "[Sim/Nao/Nao se
    aplica]]". Sem isto o segundo "]" sobraria no documento gerado."""
    fim = m.end()
    if m.group(0).startswith("["):
        while fim < len(texto) and texto[fim] == "]":
            fim += 1
    return fim


def _inicio_absorvido(texto, inicio):
    """Recua o inicio sobre os espacos a esquerda. Usado quando o valor e
    vazio, para o paragrafo nao terminar com ". " ou espaco duplo."""
    while inicio > 0 and texto[inicio - 1] == " ":
        inicio -= 1
    return inicio


def _precisa_espaco(texto, inicio, valor):
    """Nos quesitos f) e h) o modelo cola o marcador no fim da pergunta
    ("...ANS?[Sim/Nao/Parcialmente]"), o que geraria "ANS?Sim". Insere um
    espaco nesses casos.

    Nao se aplica quando o marcador vem logo apos outro marcador -- e o caso
    do quesito c), onde as frases de "Nao"/"Sim" sao adjacentes e apenas uma
    delas recebe texto."""
    if not valor or inicio == 0:
        return False
    return texto[inicio - 1] not in " \t}]"


def substituir_em_paragrafo(p, por_literal):
    """Substitui, num unico paragrafo, os marcadores cujo texto literal esta
    em `por_literal` ({literal: valor}). Devolve quantos foram aplicados."""
    ts = list(p.iter(w("t")))
    if not ts:
        return 0
    full = "".join(t.text or "" for t in ts)
    pares = []
    for m in RE_PLACEHOLDER.finditer(full):
        if m.group(0) in por_literal:
            pares.append((m.start(), _fim_estendido(full, m),
                          por_literal[m.group(0)]))
    for inicio, fim, valor in reversed(pares):
        _substituir_span(ts, inicio, fim, valor)
    return len(pares)


def extrair_marcadores(tree):
    """Todos os marcadores do documento, na ordem de leitura."""
    achados = []
    for p in tree.iter(w("p")):
        for m in RE_PLACEHOLDER.finditer(texto_p(p)):
            achados.append(m.group(0))
    return achados


def substituir_posicional(tree, valores):
    """Substitui cada marcador, na ordem de leitura, pelo item correspondente
    da lista `valores` -- tuplas (texto, absorve_separador).

    `absorve_separador` recua o inicio sobre os espacos a esquerda quando o
    texto e vazio (justificativa nao preenchida), para nao sobrar ". " solto.

    Devolve quantas substituicoes foram aplicadas."""
    idx = 0
    aplicados = 0
    for p in tree.iter(w("p")):
        ts = list(p.iter(w("t")))
        if not ts:
            continue
        full = "".join(t.text or "" for t in ts)
        matches = list(RE_PLACEHOLDER.finditer(full))
        if not matches:
            continue
        pares = []
        for m in matches:
            if idx >= len(valores):
                break
            texto, absorve = valores[idx]
            idx += 1
            inicio = m.start()
            if absorve and not texto:
                inicio = _inicio_absorvido(full, inicio)
            elif _precisa_espaco(full, inicio, texto):
                texto = " " + texto
            pares.append((inicio, _fim_estendido(full, m), texto))
        for inicio, fim, texto in reversed(pares):
            _substituir_span(ts, inicio, fim, texto)
            aplicados += 1
    return aplicados


# --------------------------------------------------------------------
# Operacoes estruturais (o Robo Parecer nao tem estas)
# --------------------------------------------------------------------

def localizar_paragrafo(tree, trecho, exato=False):
    """Primeiro paragrafo cujo texto contem (ou e igual a) `trecho`."""
    alvo = trecho.strip()
    for p in tree.iter(w("p")):
        texto = texto_p(p)
        if (texto.strip() == alvo) if exato else (alvo in texto):
            return p
    return None


def localizar_paragrafos(tree, trecho):
    alvo = trecho.strip()
    return [p for p in tree.iter(w("p")) if alvo in texto_p(p)]


def remover_paragrafo(p):
    pai = p.getparent()
    if pai is not None:
        pai.remove(p)


def clonar_paragrafo(p, quantidade):
    """Insere `quantidade` copias logo depois de `p`, preservando toda a
    formatacao. Devolve as copias na ordem em que aparecem no documento."""
    clones = []
    anterior = p
    for _ in range(quantidade):
        novo = copy.deepcopy(p)
        anterior.addnext(novo)
        clones.append(novo)
        anterior = novo
    return clones


def marcar_checkbox(p, opcao):
    """Troca "( ) Sim" ou "( ) Nao" por "(X) ..." no paragrafo.

    Os quesitos j) e k) usam caixas em texto puro, nao marcadores."""
    if not opcao:
        return False
    ts = list(p.iter(w("t")))
    if not ts:
        return False
    full = "".join(t.text or "" for t in ts)
    alvo = "( ) %s" % opcao
    inicio = full.find(alvo)
    if inicio < 0:
        return False
    _substituir_span(ts, inicio, inicio + len(alvo), "(X) %s" % opcao)
    return True


# --------------------------------------------------------------------
# Leitura / gravacao do pacote
# --------------------------------------------------------------------

def _xml_para_bytes(tree):
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8",
                          standalone=True)


def sanitizar_valores(tree):
    """O Word recusa atributos numericos fracionarios. Arredonda os que a
    edicao pode ter deixado quebrados e garante o w:gutter em pgMar."""
    inteiros = ("line", "before", "after", "left", "right", "hanging",
                "firstLine", "start", "end", "top", "bottom", "header",
                "footer", "gutter", "w", "h")
    for elem in tree.iter():
        for nome in list(elem.attrib):
            if nome.startswith("{%s}" % W) and nome.split("}")[1] in inteiros:
                valor = elem.attrib[nome]
                try:
                    if "." in valor:
                        elem.attrib[nome] = str(int(round(float(valor))))
                except ValueError:
                    pass
    for pg in tree.iter(w("pgMar")):
        if pg.get(w("gutter")) is None:
            pg.set(w("gutter"), "0")


def abrir_documento(caminho_modelo):
    """Devolve (ordem_das_entradas, dict_de_partes, arvore_do_document_xml)."""
    with zipfile.ZipFile(caminho_modelo, "r") as z:
        ordem = z.namelist()
        partes = {n: z.read(n) for n in ordem}
    tree = etree.fromstring(partes["word/document.xml"])
    mesclar_runs(tree)
    return ordem, partes, tree


def gravar_documento(caminho_saida, ordem, partes, tree):
    sanitizar_valores(tree)
    partes["word/document.xml"] = _xml_para_bytes(tree)
    with zipfile.ZipFile(caminho_saida, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in ordem:
            zo.writestr(n, partes[n])
    return caminho_saida


# ====================================================================
# [4] CAMPOS -- especificacao declarativa do modelo
# ====================================================================

# Sequencia EXATA dos 51 marcadores do modelo, na ordem de leitura. Serve de
# assinatura: se o modelo for editado, a validacao acusa antes de gerar um
# documento com os valores trocados de lugar.
CARENCIA_MOLDE = "{Concluída/ Encerra em data da conclusão/ do fim}"
JUST_SIM_NAO = ("[Informar a justificativa. (check de Sim/Não e campo de para "
                "colocar justificativa.)]")
JUST_PARCIAL = ("[Informar a justificativa. (check de Sim/Não/Parcialmente e "
                "campo de para colocar justificativa.)]")
JUST_NAO_APLICA = ("[Informar a justificativa. (check de Sim/Não/Não se aplica "
                   "e campo de para colocar justificativa.)]")

MARCADORES = [
    "[data atual]",                                                        # 01
    "{nome do beneficiário}",                                              # 02
    "{número da carteirinha do beneficiário}",                             # 03
    "{número do processo}",                                            # 04
    "{data da adesão}",                                                    # 05
    ("{Informar o motivo da negativa do pedido. (eco com opção de escrever "
     "manual)}"),                                                          # 06
    ("{Não, o beneficiário cumpriu a carência. (check para o usuário escolher "
     "entre o Não ou o Sim)}"),                                            # 07
    ("{Sim, o beneficiário ainda se encontra com carência pendente. (se for "
     "marcado Sim, trazemos do eco as carências e adicionamos logo abaixo "
     "nessa lista.)}"),                                                    # 08
    CARENCIA_MOLDE,                                                        # 09
    CARENCIA_MOLDE,                                                        # 10
    CARENCIA_MOLDE,                                                        # 11
    CARENCIA_MOLDE,                                                        # 12
    CARENCIA_MOLDE,                                                        # 13
    CARENCIA_MOLDE,                                                        # 14
    "[Sim/Não]",                                                           # 15
    ("[Informar, se aplicável, a justificativa e a data de conclusão da "
     "carência. (check de Sim/Não e campo de para colocar justificativa]"),  # 16
    "[Sim/Não/Parcialmente]",                                              # 17
    JUST_PARCIAL,                                                          # 18
    "[Sim/Não/Parcialmente]",                                              # 19
    JUST_PARCIAL,                                                          # 20
    "[Sim/Não]",                                                           # 21
    JUST_SIM_NAO,                                                          # 22
    ("[Informar o tratamento/procedimento adequado e, se aplicável, a "
     "possibilidade de avaliação pela coordenação médica específica. (campo "
     "para informar)]"),                                                   # 23
    "[Urgência/Emergência/Eletiva]",                                       # 24
    ("[observação (check de Urgência/Emergência/Eletiva e campo de para "
     "colocar observação.)]"),                                             # 25
    ("[Informar, se aplicável, qual(is) tratamento(s)/procedimento(s) "
     "alternativo(s).]"),                                                  # 26
    ("[Informar o(s) tratamento(s)/procedimento(s) alternativo(s) previsto(s) "
     "no Rol da ANS, se houver.]"),                                        # 27
    ("[Informar a viabilidade administrativa: autorizado, não autorizado, "
     "parcialmente autorizado ou outra situação aplicável.]"),             # 28
    ("[Sim/Não. Informar a justificativa, se aplicável. (check de Sim/Não e "
     "campo de para colocar justificativa.)]"),                            # 29
    ("[selecionar um ou mais itens (marca no check os que quer manter da lista "
     "e ao gerar o arquivo modificado traz apenas esses marcados)]"),      # 30
    "[Sim/Não]",                                                           # 31
    JUST_SIM_NAO,                                                          # 32
    "[Sim/Não/Não se aplica]",                                             # 33
    JUST_SIM_NAO,                                                          # 34
    "[Sim/Não/Não se aplica]",                                             # 35
    JUST_NAO_APLICA,                                                       # 36
    "[Sim/Não/Não se aplica]",                                             # 37
    ("[Informar a justificativa e, se disponível, a pontuação obtida. (check "
     "de Sim/Não/Não se aplica e campo de para colocar justificativa e "
     "pontuação obtida.)]"),                                               # 38
    "[Sim/Não/Não se aplica]",                                             # 39
    JUST_NAO_APLICA,                                                       # 40
    "[Informar se o tratamento possui valor mensal, contínuo ou único.]",  # 41
    ("{buscar itens das guias. (traremos todos os itens da guia e colocaremos "
     "abaixo listados}"),                                                  # 42
    "{Código do material}",                                                # 43
    "{Descrição do material}",                                             # 44
    "{valor unitário}",                                                    # 45
    "{quantidade autorizada}",                                             # 46
    "{Código do material}",                                                # 47
    "{Descrição do material}",                                             # 48
    "{valor unitário}",                                                    # 49
    "{quantidade autorizada}",                                             # 50
    "{valor total. (soma dos valores dos itens)}",                         # 51
    "[nome do assistente administrativo]",                                 # 52
    "[cargo]",                                                             # 53
]

# Quesitos j) e k): caixas em texto puro, sem marcador. Texto exato do
# paragrafo no modelo, usado para localizar e marcar com (X).
CHECKBOX_J = "( ) Sim ( ) Não"
CHECKBOX_K = "( ) Sim ( ) Não? Se sim, quais?"

# Os 6 tipos de carencia do quesito c), na ordem em que aparecem no modelo.
CARENCIAS = [
    ("lab", "Consultas e exames laboratoriais"),
    ("demais", "Demais casos (cirurgias, internações eletivas...)"),
    ("parto", "Parto (caso se aplique)"),
    ("urgencia", "Urgência e emergência"),
    ("consultas", "Consultas eletivas"),
    ("exames", "Exames diagnósticos"),
]

# tipoAtendimento do ECO -> chave de CARENCIAS. Sao cinco: "lab" (consultas e
# exames laboratoriais) NAO tem correspondente no ECO e continua sendo digitada
# a mao -- o proprio nome do tipo "...EXCETO_LABORATORIAIS" indica que o ECO
# nao acompanha essa carencia. Lido por formatar_carencias(), no bloco [2].
CARENCIA_POR_TIPO = {
    "URGENCIA_EMERGENCIA": "urgencia",
    "CONSULTAS_ELETIVAS": "consultas",
    "EXAMES_DIAGNOSTICOS": "exames",
    "INTERNACAO_REMOCAO_TERAPIA_HOME_CARE_EXAMES_EXCETO_LABORATORIAIS": "demais",
    "PARTO": "parto",
}

# Fallback pelo idCarenciaResumoApi, caso o ECO renomeie algum tipo.
CARENCIA_POR_ID = {1: "urgencia", 2: "consultas", 3: "exames", 4: "parto",
                   5: "demais"}

# Quesito n): os 7 percentuais. O texto e o do paragrafo no modelo, usado para
# localizar e remover os nao marcados.
COPARTICIPACAO = [
    "30% (trinta por cento) para atendimento ambulatorial em geral;",
    ("5% (cinco por cento) para atendimento ambulatorial de quimioterapia, "
     "radioterapia e terapia renal substitutiva;"),
    ("5% (cinco por cento) para procedimentos cirúrgicos ambulatoriais, "
     "internações, cirurgias, internação domiciliar e assistência em "
     "hospital-dia;"),
    ("50% (cinquenta por cento) para internações psiquiátricas superiores a "
     "180 (cento e oitenta) dias, contínuas ou fragmentadas; e"),
    ("50% (cinquenta por cento) para cirurgias bucomaxilofaciais não "
     "relacionadas a trauma;"),
    ("assistência multidisciplinar: 50% (cinquenta por cento) para assistência "
     "em fisioterapia, fonoaudiologia, psicologia e terapia ocupacional, "
     "quando realizadas em regime ambulatorial; e"),
    "telemedicina: 30% (trinta por cento) para teleconsulta.",
]

FRASE_CARENCIA_NAO = "Não, o beneficiário cumpriu a carência."
FRASE_CARENCIA_SIM = "Sim, o beneficiário ainda se encontra com carência pendente."


def validar_modelo(tree):
    """Compara os marcadores do modelo com a sequencia esperada. Devolve uma
    lista de avisos (vazia = modelo integro)."""
    achados = extrair_marcadores(tree)
    if achados == MARCADORES:
        return []
    avisos = []
    if len(achados) != len(MARCADORES):
        avisos.append("O modelo tem %d marcadores; o esperado sao %d."
                      % (len(achados), len(MARCADORES)))
    for i, (esperado, achado) in enumerate(zip(MARCADORES, achados), start=1):
        if esperado != achado:
            avisos.append("Marcador %d mudou:\n    esperado: %s\n    achado:   %s"
                          % (i, esperado, achado))
            if len(avisos) >= 6:
                avisos.append("(...)")
                break
    return avisos


def normalizar_item(item):
    """Item da guia -> {codigo, descricao, quantidade, valor_unitario,
    valor_total}.

    O ECO devolve o valor TOTAL da linha e a quantidade autorizada; o modelo
    pede o valor UNITARIO. Quando so o total vem, o unitario e derivado."""
    codigo = str(item.get("codigo") or "").strip()
    descricao = str(item.get("descricao") or item.get("procedimento") or "").strip()

    qtd = parse_numero(item.get("quantidade", item.get("quantidadeAutorizada", 0)))
    unitario = item.get("valor_unitario")
    total = item.get("valor_total", item.get("valorTotal", item.get("valor_cobrado")))

    unitario = parse_numero(unitario) if unitario not in (None, "") else None
    total = parse_numero(total) if total not in (None, "") else None

    if unitario is None:
        unitario = (total / qtd) if (total is not None and qtd) else (total or 0.0)
    if total is None:
        total = unitario * qtd if qtd else unitario

    return {
        "codigo": codigo,
        "descricao": descricao,
        "quantidade": int(qtd) if float(qtd).is_integer() else qtd,
        "valor_unitario": unitario,
        "valor_total": total,
    }


def _resposta_com_justificativa(resposta, justificativa):
    """"Sim" + "porque X" -> "Sim. porque X"; sem justificativa -> "Sim"."""
    resposta = (resposta or "").strip()
    justificativa = (justificativa or "").strip()
    if resposta and justificativa:
        sep = "" if resposta.endswith((".", "!", "?")) else "."
        return "%s%s %s" % (resposta, sep, justificativa)
    return resposta or justificativa


def preencher_bloco_itens(tree, itens):
    """Quesito t): remove a linha de instrucao, replica a linha-molde uma vez
    por item da guia e escreve o VALOR TOTAL."""
    instrucao = localizar_paragrafo(tree, "{buscar itens das guias")
    if instrucao is not None:
        remover_paragrafo(instrucao)

    moldes = localizar_paragrafos(tree, "{Código do material}")
    total = sum(i["valor_total"] for i in itens)

    if not moldes:
        return total

    # A segunda linha do modelo e so exemplo de repeticao.
    for extra in moldes[1:]:
        remover_paragrafo(extra)
    molde = moldes[0]

    if not itens:
        remover_paragrafo(molde)
    else:
        destinos = [molde] + clonar_paragrafo(molde, len(itens) - 1)
        for p, item in zip(destinos, itens):
            substituir_em_paragrafo(p, {
                "{Código do material}": item["codigo"],
                "{Descrição do material}": item["descricao"],
                "{valor unitário}": formatar_valor(item["valor_unitario"]),
                "{quantidade autorizada}": str(item["quantidade"]),
            })

    p_total = localizar_paragrafo(tree, "{valor total.")
    if p_total is not None:
        substituir_em_paragrafo(
            p_total, {MARCADORES[50]: formatar_valor(total)})
    return total


def aplicar_coparticipacao(tree, selecionados):
    """Quesito n): mantem so os percentuais marcados, removendo o paragrafo
    dos demais."""
    marcados = set(selecionados or [])
    for i, texto in enumerate(COPARTICIPACAO):
        if i in marcados:
            continue
        p = localizar_paragrafo(tree, texto, exato=True)
        if p is not None:
            remover_paragrafo(p)


def remover_quebras_manuais(tree):
    """Tira as quebras de linha manuais (Shift+Enter) de dentro dos paragrafos
    do corpo.

    O modelo tem 28 delas, sobrando de quando o espacamento era feito na mao, e
    cada uma abre uma linha vazia que ninguem controla -- era o vao gigante
    acima das respostas de a, c, f, g, h, i, m, n, o, p, q, r e s. Agora quem
    manda no espacamento e normalizar_espacamento(), com paragrafos vazios de
    verdade.

    Quebra de PAGINA (<w:br w:type="page"/>) fica: essa e estrutural."""
    for p in _corpo_dos_quesitos(tree):
        for br in list(p.iter(w("br"))):
            if br.get(w("type")):
                continue
            pai = br.getparent()
            if pai is not None:
                pai.remove(br)


def separar_respostas(tree):
    """Quebra em duas linhas os quesitos em que a resposta sai emendada na
    pergunta -- no modelo atual a, f, g, h, i e m.

    O corte e no ultimo "?" antes do primeiro marcador, e os espacos da emenda
    ficam de fora da segunda linha. Nao mexe na ORDEM dos marcadores, so no
    paragrafo em que eles moram, entao a passada posicional segue alinhada."""
    for p in list(tree.iter(w("p"))):
        full = texto_p(p)
        if not RE_QUESITO.match(full):
            continue
        marcador = RE_PLACEHOLDER.search(full)
        if marcador is None:
            continue
        corte = full.rfind("?", 0, marcador.start())
        if corte < 0:
            continue
        corte += 1
        resto = corte
        while resto < len(full) and full[resto] == " ":
            resto += 1
        if resto >= len(full):
            continue

        novo = copy.deepcopy(p)
        p.addnext(novo)
        _substituir_span(list(p.iter(w("t"))), corte, len(full), "")
        _substituir_span(list(novo.iter(w("t"))), 0, resto, "")


def _paragrafo_vazio(p):
    return not texto_p(p).strip()


def _corpo_dos_quesitos(tree):
    """Os paragrafos entre "QUESITOS:" e "Assinatura:". Cabecalho e rodape tem
    espacamento proprio e ficam de fora."""
    todos = paragrafos(tree)
    ini = fim = None
    for i, p in enumerate(todos):
        texto = texto_p(p).strip()
        if ini is None and texto.startswith("QUESITOS:"):
            ini = i
        elif texto.startswith("Assinatura:"):
            fim = i
            break
    if ini is None:
        return []
    return todos[ini + 1:fim if fim is not None else len(todos)]


def normalizar_espacamento(tree):
    """Arruma o espacamento do corpo, depois de a substituicao ja ter dito
    quais respostas ficaram vazias:

    1. paragrafo so com espacos (o "   " do quesito t) passa a contar como vazio;
    2. dois ou mais vazios seguidos viram um -- e o buraco que a justificativa
       nao respondida deixava;
    3. cada enunciado fica com exatamente uma linha em branco ANTES e uma
       DEPOIS, entao toda resposta sai isolada por uma linha em branco de cada
       lado.

    O modelo so tem esse respiro em alguns quesitos, e o resto vem grudado; a
    regra vale para todos."""
    for p in _corpo_dos_quesitos(tree):
        if _paragrafo_vazio(p):
            for t in p.iter(w("t")):
                t.text = ""

    anterior_vazio = False
    for p in _corpo_dos_quesitos(tree):
        vazio = _paragrafo_vazio(p)
        if vazio and anterior_vazio:
            remover_paragrafo(p)
            continue
        anterior_vazio = vazio

    corpo = _corpo_dos_quesitos(tree)
    molde_vazio = next((p for p in corpo if _paragrafo_vazio(p)), None)

    def linha_em_branco():
        if molde_vazio is not None:
            return copy.deepcopy(molde_vazio)
        return etree.Element(w("p"))

    def vizinho_vazio(vizinho):
        return (vizinho is not None and vizinho.tag == w("p")
                and _paragrafo_vazio(vizinho))

    for p in corpo:
        if not RE_QUESITO.match(texto_p(p)):
            continue
        if not vizinho_vazio(p.getprevious()):
            p.addprevious(linha_em_branco())
        if not vizinho_vazio(p.getnext()):
            p.addnext(linha_em_branco())


def aplicar_carencias(tree, dados):
    """Quesito c): tira do documento a linha de carencia que ficou sem valor.

    O ECO nao acompanha a carencia de consultas e exames laboratoriais, entao
    essa linha so sai se o usuario digitar. Devolve as chaves que continuam no
    documento, na ordem de leitura -- montar_valores() precisa emitir um valor
    para cada uma delas, e so para elas."""
    moldes = localizar_paragrafos(tree, CARENCIA_MOLDE)
    mantidas = []
    for (chave, _rotulo), p in zip(CARENCIAS, moldes):
        if str(dados.get("carencia_%s" % chave, "") or "").strip():
            mantidas.append(chave)
        else:
            remover_paragrafo(p)
    return mantidas


def montar_valores(dados, carencias_visiveis=None):
    """Monta a lista posicional (texto, absorve_separador) dos marcadores que
    sobram depois do bloco de itens do quesito t).

    `carencias_visiveis` sao as chaves que aplicar_carencias() deixou no
    documento; None mantem as seis, para a funcao poder ser testada sozinha."""
    g = dados.get
    # None = ninguem respondeu o quesito c); as duas frases saem vazias, em vez
    # de o documento afirmar que o beneficiario cumpriu a carencia.
    pendente = g("carencia_pendente")
    if carencias_visiveis is None:
        carencias_visiveis = [chave for chave, _rotulo in CARENCIAS]

    valores = [
        (g("assinatura_data", ""), False),                        # 01 topo
        (g("nome_beneficiario", ""), False),                      # 02
        (g("carteirinha", ""), False),                            # 03
        (g("numero_processo", ""), False),                        # 04
        (g("data_adesao", ""), False),                            # 05
        (g("motivo_negativa", ""), False),                        # 06
        (FRASE_CARENCIA_NAO if pendente is False else "", False),  # 07
        (FRASE_CARENCIA_SIM if pendente else "", False),          # 08
    ]
    for chave in carencias_visiveis:                              # 09-14
        valores.append((g("carencia_%s" % chave, ""), False))

    def par(letra):
        """Resposta curta + justificativa: a justificativa absorve o espaco
        anterior quando fica vazia."""
        return [(g("%s_resp" % letra, ""), False),
                (g("%s_just" % letra, ""), True)]

    valores += par("d")                                           # 15-16
    valores += par("e")                                           # 17-18
    valores += par("f")                                           # 19-20
    valores += par("g")                                           # 21-22
    valores.append((g("h_texto", ""), False))                     # 23
    valores.append((g("i_resp", ""), False))                      # 24
    valores.append((g("i_obs", ""), True))                        # 25
    valores.append((g("j_texto", ""), False))                     # 26
    valores.append((g("k_texto", ""), False))                     # 27
    valores.append((_resposta_com_justificativa(                  # 28
        g("l_resp", ""), g("l_just", "")), False))
    valores.append((_resposta_com_justificativa(                  # 29
        g("m_resp", ""), g("m_just", "")), False))
    valores.append(("", False))                                   # 30 instrucao
    valores += par("o")                                           # 31-32
    valores += par("p")                                           # 33-34
    valores += par("q")                                           # 35-36
    valores += par("r")                                           # 37-38
    valores += par("s")                                           # 39-40
    # 41 (valor mensal/continuo/unico) nao entra: o paragrafo dele e removido
    # em gerar_documento(), como a linha de instrucao do bloco de itens.
    valores.append((g("assinatura_nome", ""), False))             # 52
    valores.append((g("assinatura_cargo", ""), False))            # 53
    return valores


def gerar_documento(dados, caminho_modelo=None, pasta_saida=None):
    """Gera o DOCX preenchido. Devolve (caminho, avisos)."""
    caminho_modelo = caminho_modelo or localizar_modelo()
    if not caminho_modelo or not os.path.isfile(caminho_modelo):
        raise IOError('Modelo nao encontrado. Coloque "%s" na pasta %s.'
                      % (NOME_MODELO, CAMINHO_RAIZ))

    ordem, partes, tree = abrir_documento(caminho_modelo)
    avisos = validar_modelo(tree)

    itens = [normalizar_item(i) for i in (dados.get("itens") or [])]

    # Ordem obrigatoria: as operacoes estruturais primeiro. O bloco do quesito
    # t) consome os marcadores 42-51, e o quesito c) pode apagar linhas -- a
    # passada posicional so funciona sobre o que sobrou.
    preencher_bloco_itens(tree, itens)
    # O quesito t) so lista os itens: a linha "Informar se o tratamento possui
    # valor mensal..." sai do documento, como a linha de instrucao do bloco.
    instrucao_t = localizar_paragrafo(tree, "[Informar se o tratamento possui")
    if instrucao_t is not None:
        remover_paragrafo(instrucao_t)
    carencias_visiveis = aplicar_carencias(tree, dados)
    aplicar_coparticipacao(tree, dados.get("n_selecionados"))
    # Antes de separar: a separacao copia o paragrafo, e uma quebra que ficasse
    # ali viraria duas.
    remover_quebras_manuais(tree)
    separar_respostas(tree)

    for trecho, opcao in ((CHECKBOX_J, dados.get("j_opcao")),
                          (CHECKBOX_K, dados.get("k_opcao"))):
        p = localizar_paragrafo(tree, trecho, exato=True)
        if p is not None:
            marcar_checkbox(p, opcao)

    valores = montar_valores(dados, carencias_visiveis)
    substituir_posicional(tree, valores)

    # Processo e opcional: sem numero, a linha inteira sai, em vez de deixar
    # "N° do Processo:" pendurado no cabecalho. Depois da substituicao, senao o
    # marcador ficaria sem par na passada posicional.
    if not (dados.get("numero_processo") or "").strip():
        linha_processo = localizar_paragrafo(tree, "do Processo:")
        if linha_processo is not None:
            remover_paragrafo(linha_processo)

    normalizar_espacamento(tree)

    restantes = extrair_marcadores(tree)
    if restantes:
        avisos.append("Sobraram %d marcador(es) sem preencher: %s"
                      % (len(restantes), ", ".join(restantes[:3])))

    nome = _sanitizar_nome(dados.get("nome_beneficiario") or "sem nome")
    processo = _sanitizar_nome(dados.get("numero_processo"), padrao="")
    base = "Resposta aos quesitos - %s" % nome
    if processo:
        base += " - %s" % processo
    caminho = caminho_saida_livre(pasta_saida or CAMINHO_RAIZ, base)
    gravar_documento(caminho, ordem, partes, tree)
    return caminho, avisos


# ====================================================================
# [6] BANCO -- registro no Supabase
# ====================================================================
#
# Mesmo desenho do Robo Parecer: a chave anon fica embutida no .exe e a tabela
# so aceita INSERT/UPDATE (sem SELECT), entao o upsert e feito na mao -- INSERT
# e, no 23505, UPDATE. Falha de banco NUNCA interrompe a geracao do documento.

TABELA_RESPOSTAS = "respostas_quesitos"


def load_secrets(nome="secrets.json"):
    """Credenciais do banco. Base: CREDENCIAIS embutidas no .exe. Um
    secrets.json (pasta do exe/script, depois cwd) e as variaveis de ambiente
    SUPABASE_URL/SUPABASE_KEY sobrescrevem, nessa ordem (uso em
    desenvolvimento). Sem nada disso, {} = registro desativado."""
    dados = dict(_EMBUTIDAS)
    for pasta in (CAMINHO_RAIZ, os.getcwd()):
        caminho = os.path.join(pasta, nome)
        if os.path.isfile(caminho):
            try:
                with open(caminho, "r", encoding="utf-8") as f:
                    dados.update(json.load(f) or {})
                break
            except Exception as e:
                print("[banco] nao consegui ler %s: %s" % (nome, e))
    for chave in ("SUPABASE_URL", "SUPABASE_KEY"):
        valor = os.environ.get(chave)
        if valor:
            dados[chave] = valor
    return dados


_SECRETS = load_secrets()
SUPABASE_URL = _SECRETS.get("SUPABASE_URL", "")
SUPABASE_KEY = _SECRETS.get("SUPABASE_KEY", "")

_supabase = {"client": None, "tentou": False}


def _ler_robo_token():
    """Token dos robos (cabecalho x-robo-token). Sem ele o RLS do Supabase recusa
    a gravacao. Vem do config.ini ao lado do .exe, secao [supabase], chave
    robo_token. A variavel de ambiente SUPABASE_ROBO_TOKEN sobrescreve (dev)."""
    import configparser
    token = os.environ.get("SUPABASE_ROBO_TOKEN", "").strip()
    if token:
        return token
    cfg = configparser.ConfigParser()
    try:
        cfg.read(os.path.join(os.getcwd(), "config.ini"), encoding="utf-8")
        return cfg.get("supabase", "robo_token", fallback="").strip()
    except Exception:
        return ""


# Token embutido: chega nas maquinas pelo auto-update (sem trocar config.ini).
# config.ini [supabase] robo_token ou SUPABASE_ROBO_TOKEN sobrescrevem.
_ROBO_TOKEN_PADRAO = "YZRcbsUk6JHEajqSzfxV11cO0b2Z-uRrDXbD4TAVuf8"
ROBO_TOKEN = _ler_robo_token() or _ROBO_TOKEN_PADRAO


def _criar_client_supabase(url, key):
    """create_client ja com o cabecalho x-robo-token (ver _ler_robo_token)."""
    if ROBO_TOKEN:
        try:
            from supabase import ClientOptions
            return create_client(url, key, options=ClientOptions(headers={"x-robo-token": ROBO_TOKEN}))
        except ImportError:
            pass
    return create_client(url, key)


def get_supabase():
    """Client do Supabase, ou None quando nao da (lib ausente ou credenciais
    nao configuradas). Tolerante: o registro nunca derruba a automacao."""
    if _supabase["client"] is not None:
        return _supabase["client"]
    if _supabase["tentou"]:
        return None
    _supabase["tentou"] = True

    if create_client is None:
        print("[banco] biblioteca 'supabase' ausente; registro desativado.")
        return None
    if not SUPABASE_URL or not SUPABASE_KEY:
        print("[banco] credenciais ausentes; registro desativado.")
        return None
    try:
        _supabase["client"] = _criar_client_supabase(SUPABASE_URL, SUPABASE_KEY)
        return _supabase["client"]
    except Exception as e:
        print("[banco] erro ao conectar: %s" % e)
        return None


def normalizar_guias(texto):
    """'11672188, 10814349' -> '10814349,11672188'.

    So digitos, sem repetidas e em ordem: e a chave do upsert, entao as mesmas
    guias digitadas em ordem diferente tem de dar a MESMA string, senao viram
    duas linhas."""
    numeros = {so_digitos(p) for p in str(texto or "").split(",")}
    return ",".join(sorted(n for n in numeros if n))


def _data_para_iso(texto):
    """'23/05/2022' -> '2022-05-23'. None quando nao for uma data valida."""
    try:
        return datetime.strptime(str(texto or "").strip(),
                                 "%d/%m/%Y").date().isoformat()
    except (TypeError, ValueError):
        return None


def _e_violacao_unicidade(e):
    """True se a excecao for violacao de unicidade (SQLSTATE 23505), ou seja,
    ja existe linha com essas guias."""
    return getattr(e, "code", None) == "23505" or "23505" in str(e)


# Colunas que podem nao existir na base: o robo chega as maquinas por
# auto-update (basta um git push), mas a migracao do banco e rodada a mao no SQL
# Editor. Sem este fallback, o robo publicado antes do ALTER TABLE perderia o
# registro INTEIRO, nao so a coluna nova.
COLUNAS_OPCIONAIS = ("status", "idade_beneficiario", "assinatura_cargo",
                     "n_percentuais", "numero_processo", "l_justificativa")


def _coluna_ausente(e):
    """Nome da coluna que o banco nao reconheceu, ou None se o erro for outro.
    O PostgREST responde PGRST204; 42703 e o SQLSTATE equivalente."""
    texto = "%s %s" % (getattr(e, "message", "") or "", e)
    if getattr(e, "code", None) not in ("PGRST204", "42703") \
            and "PGRST204" not in texto and "42703" not in texto:
        return None
    m = re.search(r"'([^']+)' column", texto)
    return m.group(1) if m else None


def _executar_tolerante(operacao, dados, removidas):
    """Roda operacao(dados) e, se o banco reclamar de uma coluna OPCIONAL que
    ainda nao existe, tira a coluna e repete, anotando o nome em 'removidas'.

    Qualquer outro erro sobe -- inclusive o 23505, que e o sinal de "ja existe"
    que faz o registro cair no UPDATE. Poda 'dados' in place de proposito, para
    o UPDATE seguinte ja sair sem a coluna. O laco sempre termina: cada volta
    remove uma chave de um dict finito."""
    while True:
        try:
            return operacao(dados)
        except Exception as e:
            col = _coluna_ausente(e)
            if col is None or col not in COLUNAS_OPCIONAIS or col not in dados:
                raise
            del dados[col]
            removidas.append(col)


def _aviso_migracao(removidas):
    if not removidas:
        return None
    return ("A(s) coluna(s) %s ainda não existe(m) no banco: a resposta foi "
            "registrada SEM esse(s) dado(s). Rode o respostas_quesitos.sql no "
            "Supabase." % ", ".join("'%s'" % c
                                    for c in dict.fromkeys(removidas)))


def montar_registro(dados, arquivo, itens):
    """Dicionario da linha da tabela a partir do que o popup coletou."""
    g = dados.get
    total = sum(i["valor_unitario"] * i["quantidade"] for i in itens)
    percentuais = [COPARTICIPACAO[i] for i in (g("n_selecionados") or [])
                   if 0 <= i < len(COPARTICIPACAO)]

    registro = {
        "guias": normalizar_guias(g("guias", "")),
        # String vazia, nunca None: a chave e (numero_processo, guias) e no
        # PostgreSQL cada NULL conta como distinto -- com None, os casos sem
        # processo voltariam a duplicar a cada geracao.
        "numero_processo": (g("numero_processo", "") or "").strip(),
        "data_documento": _data_para_iso(g("assinatura_data", "")),
        "arquivo": os.path.basename(arquivo or ""),
        "status": "concluido",
        "idade_beneficiario": g("idade_beneficiario") or None,
        "data_adesao": _data_para_iso(g("data_adesao", "")),
        "motivo_negativa": g("motivo_negativa", "") or None,
        "carencia_pendente": g("carencia_pendente"),
        "h_texto": g("h_texto", "") or None,
        "i_resposta": g("i_resp", "") or None,
        "i_observacao": g("i_obs", "") or None,
        "j_opcao": g("j_opcao", "") or None,
        "j_texto": g("j_texto", "") or None,
        "k_opcao": g("k_opcao", "") or None,
        "k_texto": g("k_texto", "") or None,
        "l_texto": g("l_resp", "") or None,
        "l_justificativa": g("l_just", "") or None,
        "m_resposta": g("m_resp", "") or None,
        "m_justificativa": g("m_just", "") or None,
        "n_percentuais": " | ".join(percentuais) or None,
        "qtd_itens": len(itens),
        "valor_total": round(total, 2),
        "assinatura_nome": g("assinatura_nome", "") or None,
        "assinatura_cargo": g("assinatura_cargo", "") or None,
    }
    for chave, _rotulo in CARENCIAS:
        registro["carencia_%s" % chave] = g("carencia_%s" % chave, "") or None
    for letra in ("d", "e", "f", "g", "o", "p", "q", "r", "s"):
        registro["resposta_%s" % letra] = g("%s_resp" % letra, "") or None
        registro["justificativa_%s" % letra] = g("%s_just" % letra, "") or None
    return registro


def registrar_resposta(dados, arquivo, itens):
    """Registra a resposta gerada, com upsert pelas guias: regerar as mesmas
    guias atualiza a linha em vez de duplicar.

    Nao usa o upsert nativo do PostgREST de proposito -- o ON CONFLICT dele
    exige policy de SELECT, e a chave anon embutida no .exe so tem
    INSERT/UPDATE. Devolve (registrou, aviso); nunca levanta excecao."""
    client = get_supabase()
    if client is None:
        return False, None

    registro = montar_registro(dados, arquivo, itens)
    guias = registro["guias"]
    if not guias:
        return False, ("A resposta não foi registrada no banco: o registro é "
                       "identificado pelas guias, e nenhuma foi informada na "
                       "busca.")

    processo = registro["numero_processo"]
    tbl = client.table(TABELA_RESPOSTAS)
    removidas = []
    # returning=minimal: o robo nao le a tabela (a anon nao tem SELECT).
    try:
        _executar_tolerante(
            lambda d: tbl.insert(d, returning=ReturnMethod.minimal).execute(),
            registro, removidas)
        return True, _aviso_migracao(removidas)
    except Exception as e:
        if not _e_violacao_unicidade(e):
            return False, ("Não consegui registrar no banco (%s). O documento "
                           "foi gerado normalmente." % e)

    try:
        atualizacao = {k: v for k, v in registro.items()
                       if k not in ("guias", "numero_processo")}
        atualizacao["created_at"] = datetime.now().astimezone().isoformat()
        # count=exact porque um UPDATE que nao casa linha nenhuma volta 204,
        # sem erro: sem contar, o robo diria "registrado" tendo gravado nada.
        # Foi o que aconteceu quando faltava a policy de SELECT -- o filtro
        # `guias=eq.` nao enxergava a linha (ver respostas_quesitos.sql).
        resposta = _executar_tolerante(
            lambda d: tbl.update(d, count=CountMethod.exact,
                                 returning=ReturnMethod.minimal).eq(
                "guias", guias).eq("numero_processo", processo).execute(),
            atualizacao, removidas)
        if getattr(resposta, "count", None) == 0:
            return False, ("O banco não atualizou o registro das guias %s "
                           "(nenhuma linha afetada). Confira se o "
                           "respostas_quesitos.sql foi aplicado por inteiro. "
                           "O documento foi gerado normalmente." % guias)
        return True, _aviso_migracao(removidas)
    except Exception as e:
        return False, ("Não consegui atualizar o registro no banco (%s). O "
                       "documento foi gerado normalmente." % e)


# ====================================================================
# [5] UI -- popup
# ====================================================================

# Quesitos com o mesmo formato: resposta curta + justificativa livre.
QUESITOS_PADRAO = [
    ("d", "O tratamento/procedimento pretendido se enquadra nas carências "
          "previstas no regulamento, conforme a data da adesão do beneficiário?",
     ["Sim", "Não"], "Justificativa e data de conclusão da carência"),
    ("e", "O tratamento/procedimento pretendido se enquadra no rol dos "
          "procedimentos previstos no regulamento do INAS/DF?",
     ["Sim", "Não", "Parcialmente"], "Justificativa"),
    ("f", "O tratamento/procedimento pretendido se enquadra no rol dos "
          "procedimentos previstos na Agência Nacional de Saúde - ANS?",
     ["Sim", "Não", "Parcialmente"], "Justificativa"),
    ("g", "O tratamento/procedimento pretendido se adequa(m) ao protocolo "
          "clínico da moléstia de que padece a parte autora?",
     ["Sim", "Não"], "Justificativa"),
]

QUESITOS_FINAIS = [
    ("m", "Existe disponibilidade administrativa de fornecimento do "
          "tratamento/procedimento?", ["Sim", "Não"], "Justificativa"),
    ("o", "Os valores pleiteados estão de acordo com as tabelas do INAS?",
     ["Sim", "Não"], "Justificativa"),
    ("p", "Caso não se trate de tratamento/procedimento previsto no contrato, "
          "os valores apontados estão compatíveis com o custo do "
          "serviço/medicamento e valores de mercado?",
     ["Sim", "Não", "Não se aplica"], "Justificativa"),
    ("q", "Serviço de home care é necessário para a desospitalização?",
     ["Sim", "Não", "Não se aplica"], "Justificativa"),
    ("r", "De acordo com o score/tabela Nead e ABEMID o paciente é elegível "
          "para home care?",
     ["Sim", "Não", "Não se aplica"], "Justificativa e pontuação obtida"),
    ("s", "Caso o tratamento/procedimento não esteja previsto no rol de "
          "procedimentos da ANS, a indicação é respaldada em Medicina Baseada "
          "em Evidência e Plano Terapêutico com Prognóstico de Evolução?",
     ["Sim", "Não", "Não se aplica"], "Justificativa"),
]

VIABILIDADES = ["autorizado", "não autorizado", "parcialmente autorizado"]

FONTE_ROTULO = ("TkDefaultFont", 9, "bold")
AZUL = "#006BFF"  # azul Maida


# --------------------------------------------------------------------
# Mascaras de digitacao
# --------------------------------------------------------------------

def _mascara_cpf(texto):
    bruto = str(texto or "").strip()
    # PONTE TEMPORARIA: o campo tambem aceita o id do segurado colado da URL do
    # ECO (ver buscar_dados_eco). Um CPF mascarado tem no maximo 14 caracteres,
    # entao qualquer coisa maior passa intacta em vez de virar so digitos.
    if len(bruto) > 14:
        return bruto
    d = so_digitos(bruto)[:11]
    if len(d) > 9:
        return "%s.%s.%s-%s" % (d[:3], d[3:6], d[6:9], d[9:])
    if len(d) > 6:
        return "%s.%s.%s" % (d[:3], d[3:6], d[6:])
    if len(d) > 3:
        return "%s.%s" % (d[:3], d[3:])
    return d


def _mascara_data(texto):
    d = so_digitos(texto)[:8]
    if len(d) > 4:
        return "%s/%s/%s" % (d[:2], d[2:4], d[4:])
    if len(d) > 2:
        return "%s/%s" % (d[:2], d[2:])
    return d


def _anexar_mascara(var, entry, fn_mascara):
    """Reformata o campo a cada tecla. A flag de guarda evita a recursao do
    trace disparando a si mesmo."""
    guarda = {"on": False}

    def _ao_digitar(*_a):
        if guarda["on"]:
            return
        novo = fn_mascara(var.get())
        if novo != var.get():
            guarda["on"] = True
            var.set(novo)
            guarda["on"] = False
            entry.after_idle(lambda: (entry.icursor(tk.END),
                                      entry.xview_moveto(1.0)))

    var.trace_add("write", _ao_digitar)


# --------------------------------------------------------------------
# config.ini -- lembra o nome do assistente entre execucoes
# --------------------------------------------------------------------

def _caminho_config():
    return os.path.join(CAMINHO_RAIZ, "config.ini")


def ler_assinatura():
    """(nome, cargo) da ultima execucao. ("", "") quando ainda nao ha nada."""
    cfg = configparser.ConfigParser()
    try:
        cfg.read(_caminho_config(), encoding="utf-8")
        return (cfg.get("assinatura", "nome", fallback=""),
                cfg.get("assinatura", "cargo", fallback=""))
    except (configparser.Error, OSError):
        return "", ""


def salvar_assinatura(nome, cargo=""):
    cfg = configparser.ConfigParser()
    try:
        cfg.read(_caminho_config(), encoding="utf-8")
        if not cfg.has_section("assinatura"):
            cfg.add_section("assinatura")
        cfg.set("assinatura", "nome", nome or "")
        cfg.set("assinatura", "cargo", cargo or "")
        with open(_caminho_config(), "w", encoding="utf-8") as f:
            cfg.write(f)
    except (configparser.Error, OSError):
        pass  # lembrar a assinatura e conveniencia, nao pode travar a geracao


# ======================================================================
# IDENTIDADE VISUAL MAIDA
# So aparencia: cabecalho com a logo e cores. Nao cria, remove nem
# reordena nenhum campo das janelas.
# ======================================================================
MAIDA_AZUL = "#006BFF"
MAIDA_AZUL_ESCURO = "#0052C4"
MAIDA_AMARELO = "#FFC800"
MAIDA_ROSA = "#E6007E"
MAIDA_ALTURA_CABECALHO = 92  # px somados a altura da janela p/ caber a faixa

# Logo branca "maida health" (PNG 150x69, fundo transparente) embutida para
# funcionar quando o lancador baixa so este .py do GitHub.
_LOGO_MAIDA_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAJYAAABFCAMAAACfde9RAAAA/1BMVEUAAAD9/v33/P730BL8+QTl"
    "+P7q+P2s5fv5AnTlyC/TxVD9sArk2mPYxkp67v5ep+wNqP38q1XMvU6pr2noxi4H+v+nsOugs6EM"
    "dPcAAP//AAD/AGtybPXYD4bZxUKgJZ3/AP9/f3/KFIy0AGrpCIHgDJq7uyp/AH+oxZz/fwB/fwC3"
    "wmH/f/+2HZXSEn4nWLEA/wDXvjx4P7j/f39fp7fptOnksqXfDnwAAH9/VarZvkSeuYsAAKqq/1Vi"
    "OsSu3PgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    "AAAAAAAAAAAAAABNph7xAAAAQHRSTlMA+wn0BVuoGfijWAMfnQUPBwVsGWMBBxkFAQEDBpfIIgEC"
    "XQPZHQMCFQICQwJPcwYBggwCDAULnQIGh0IDAw1JaKMwPAAAB45JREFUeNrNmQl72ywMgGUF7Npx"
    "nLSpc3e9r7Xr7u279///1ceNsHGWeF03nq3FGMSLkIRMAZ6l1Ag8TTgiRl8jZGmSIiC8bBFUiShp"
    "fGLBI98mL821gSzZMjFCqt6miPUvUFaScMi2YL20uuwuiXmr3wjLTtxpW78Ka6sn/jIs2Drfj2CJ"
    "lVI/qbGqsDNKYVsvWbsNMctEcxcWxsQ0mfRv40hz84hVZ1fRN5yjoTI/I8awvJhuMvlikWH2jxYv"
    "/y/FQis7XWP2xRhxvAgwlko3DZFCU9+4bMUmlhIzFu+zSacBiD4VtwHPgJlHnjVUAK6r6FuDX3KW"
    "BtM++n5SaANL/MycGF5DTGGiyQRDB5aS54xwSf6EFA5uHj3E7GsViBRCkgCrU0ygqypNgk7BkCSp"
    "GDajZhMaw8NHncyxYl93iKFe9aWOi/BjxtYfgHfMNLNY6vBxkPHObapI6Mhic4WFW9VjdCoBTbBQ"
    "ulayBatLTIMLk+8WVDromC2tsaZYS2fg0bk7xWSh3actw7SP7jnVuk9j7xQKxQrUn6ZpE2uLmJiy"
    "eCWclvQS3uQMN4NHonsVNkjfLMDyhpXiUgY5bGyifz0B6pLBNnLXGEQKruNX6izZr5KbcFilSYuF"
    "E79I3+rzhZgJOYecmDqNqctNLIJj5QalakRmZ0vJKlN9XBDoNMSy0yycA2NC1u7FZLU+eogYUc4u"
    "L1dOtDa4GdosE43z+RHcbVnVjGJyTx1W1doTT0r2w4txPqByyFvZduuwVFpJkl+NZQ8hL5qompwp"
    "HsuZVnAqu2CyXQzCCt5eXy/gO1jQwiIHPjrdUiy0Bk3mHXttOTFZRAzewunBwcHV6d5YGV1mDIvH"
    "/L2NFRWDq7cHsnztgbXZTVt0XruxM7JhLpPzBg2fYaOwDvbG4tg2Ch6zLZ/bZkhQt9iW1NZCUZ3s"
    "jsWbWtg4p6NYOG6FoSAEtMQIK/Mj1nAhbet6dywyeBOmwiEWiQY6kfaxhZOgwk3utwlfL+H0zcXp"
    "7p5oQ5g5ALBxJMSiPJpE3UXTcWMtLTHiab1L3KJYnCawQQobYLldFE8yCGTBtESMeksTRj3p7eXl"
    "2R7aqrIgMUjDpJdgdWYQ6nzEeosYOela/dvZtrA7Mws3sSvf4h0ZczO1WUxgD6wteWwDq/lxEHrm"
    "NjG4XC1ODq4uPuyBFc/l21jxLwwaLzrF4CVcXIkI8RSeKduxOgX62G4/bVr64sFnHe/cRB1Or0yP"
    "tPEVkYUc3H0OYjAfd7Zs2tEmRGHHxrVpU52pHfzoDh81cWqPKMNhpSxxmTY2ANB9LXNDqeImBjqp"
    "KVjz09yISbwY+0l+uz61WKIDr+hCOA8+JpG3bkDU5YyKSbJhou1pEo6THf+QVzbYvsiwFyn2xuaz"
    "rNfwuF7DkzkT7W4F91QYXnEEQit/E7PROsbYOMKCm/jFh61VatxK1t9oZb0BewQEt07RiyPSVKH9"
    "qqvphRC27sEq3KjPn45bMnn7VVvKxYfTE011Ndn9Wu6csf53hSUrbZWxoasOXXW1MUhWWb9FWQOh"
    "OtHn9S7lNZR5AT319RqK0YP4qaxvnudjY7V3+UhXV/AnodqsznaVzCAfDMb9LooZTAaDgV4Tg2Iw"
    "KGFqq4WqrkwYVVT/wRm8IJaXU8Khqh4NBscw1Jv4ZKguYA8qIWP0fFjMYxWqKsrk4uvJyZNITFdn"
    "8Bth2XK9p+ifjXW9Xq8vr8+gD9b5R1Y23ZHdl5GQhvfnrI11z+6lbX2UAywWMtb7Ty7a5HVM9KFR"
    "RVn1azgNet8w0ki1BfBemrxs1FhTZfLs8AewJrAoy3IMJH4JoRPRNpPR2zXeyL8FlHcT06iwXplo"
    "fyjkFIdyZSZAwF1ZzqFnSFRY8+OBLHkJfn+muW4r/EHNYH6ck0aLNQXdV5XCBIjC9XzXF4vIHBpd"
    "Hbm2fG64lBZs4xe1WxprCA0RR+Q5X/Q5cy1WnudaqLSPUgPkI/1urgSXZjbTOGNMYy3Fm3I0GukB"
    "xVxrS/UcqZ/QH0vC3MnaFM4N1ehOBkNZy5dM7lSp99k0jqBEb1ve5MFiFSLxWRRkC/bHGuu0RKwu"
    "h6E4dZUwmZ8wUz8ENpNU0tgFoyR8EB5gsUQkYTJAsCEznihtTA4vtGJ7YekUYqpmrsXaCgnA/NJz"
    "6ehygqVy+HemcbglnOrx78xRWfbzRHZOgoUmrbJxlcki1TUTCKLxyMhnbKwa41jKCAutIcaO5apv"
    "+oVT7WtDpiI+o46ly1RjScMznqqevn/4MDh22URvLH0QreourE/WqYasjfX+J2NpbY1yUiZM9Zuy"
    "1y+mrVETS/16aPRTjUdGPmPV4MWxbpTTbYbCwYfSx1VI+Fd5/URsnzh3tN9rrFcvhYU2RKkD+VOp"
    "vweV8+UL3VgMolg2aS5cDH1OrFIH9EJEALlwvXU6yg+ORZ6RHQ8iWKNYLv+cWPZMNMUcarbRHe3z"
    "EOuv2CYeEsS+WKouw6nPa6R+5voagTbmDzIIA5s4aPJBVuqqwprC373CqVDNyH6+IkxtXfyYFyIt"
    "GImMgCwBprpxCTPZU7CIX/dOzsKMFWJmKzNoXKgz35T/Ab/eZOXJdCutAAAAAElFTkSuQmCC"
)


def aplicar_tema_maida(janela):
    """Fundo branco e titulos dos blocos em azul Maida (antes de criar os widgets)."""
    janela.configure(bg="white")
    janela.option_add("*Background", "white")
    janela.option_add("*Frame.Background", "white")
    janela.option_add("*Labelframe.foreground", MAIDA_AZUL)
    janela.option_add("*Button.Background", "#F2F6FF")
    janela.option_add("*Button.ActiveBackground", "#DCE7FF")
    janela.option_add("*selectBackground", MAIDA_AZUL)
    janela.option_add("*selectForeground", "white")
    try:
        estilo = ttk.Style(janela)
        estilo.configure("TCheckbutton", background="white")
        estilo.configure("TRadiobutton", background="white")
        estilo.map("TCombobox",
                   fieldbackground=[("readonly", "white")],
                   selectbackground=[("readonly", MAIDA_AZUL)],
                   selectforeground=[("readonly", "white")])
        janela.option_add("*TCombobox*Listbox.selectBackground", MAIDA_AZUL)
    except tk.TclError:
        pass


def aplicar_cabecalho_maida(janela, compacto=False):
    """Faixa azul com a logo no topo + linha amarela com detalhe rosa."""
    faixa = tk.Frame(janela, bg=MAIDA_AZUL)
    faixa.pack(side="top", fill="x")
    try:
        cheia = tk.PhotoImage(master=janela, data=_LOGO_MAIDA_B64)
        menor = cheia.subsample(2)
        logo = tk.Label(faixa, image=menor if compacto else cheia, bg=MAIDA_AZUL, bd=0)
        logo.imagens = (cheia, menor)  # mantem a referencia (senao a imagem some)
    except tk.TclError:
        logo = tk.Label(faixa, text="maida health", fg="white", bg=MAIDA_AZUL,
                        font=("Segoe UI", 12 if compacto else 16, "bold"))
        logo.imagens = None
    logo.pack(pady=(5, 5) if compacto else (10, 9))
    janela._logo_maida = logo  # usado por encaixar_na_tela_maida
    detalhe = tk.Frame(janela, bg=MAIDA_AMARELO, height=4)
    detalhe.pack(side="top", fill="x")
    tk.Frame(detalhe, bg=MAIDA_ROSA, width=48, height=4).place(relx=1.0, anchor="ne")
    return faixa


def _area_util_maida(janela):
    """(x, y, largura, altura) da area util da tela, sem a barra de tarefas."""
    try:
        import ctypes
        from ctypes import wintypes
        r = wintypes.RECT()
        if ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0):
            return r.left, r.top, r.right - r.left, r.bottom - r.top
    except Exception:
        pass
    return 0, 0, janela.winfo_screenwidth(), janela.winfo_screenheight() - 80


def encaixar_na_tela_maida(janela, largura, altura_desejada=None):
    """Dimensiona a janela para nunca passar da area util da tela.

    Sem altura_desejada usa a altura que o conteudo pede. Se nao couber,
    troca a logo pela versao compacta; o que ainda faltar e cortado da
    altura (as janelas encolhem a area com rolagem).
    """
    x0, y0, larg_util, alt_util = _area_util_maida(janela)
    alt_util -= 40  # barra de titulo da janela

    def medir():
        janela.update_idletasks()
        return altura_desejada or janela.winfo_reqheight() + 10

    altura = medir()
    logo = getattr(janela, "_logo_maida", None)
    if altura > alt_util and logo is not None and getattr(logo, "imagens", None):
        logo.configure(image=logo.imagens[1])
        logo.pack_configure(pady=(5, 5))
        altura = medir()
        if altura_desejada:
            altura -= MAIDA_ALTURA_CABECALHO // 2
    altura = min(altura, alt_util)
    largura = min(largura, larg_util)
    x = x0 + max(0, (larg_util - largura) // 2)
    janela.geometry("%dx%d+%d+%d" % (largura, altura, x, y0))


def iniciar_interface():
    root = tk.Tk()
    root.title("Robô Resposta aos Quesitos — INAS")
    aplicar_tema_maida(root)
    aplicar_cabecalho_maida(root)
    altura = min(780 + MAIDA_ALTURA_CABECALHO, root.winfo_screenheight() - 110)
    root.geometry("720x%d+%d+10"
                  % (altura, max(0, (root.winfo_screenwidth() - 720) // 2)))
    root.minsize(620, 460)

    # vars = StringVar por chave; textos = widgets Text por chave
    estado = {"vars": {}, "textos": {}, "linhas_itens": [],
              "idade": None, "buscando": False}

    # --- Rodape: empacotado ANTES da area rolavel e ancorado embaixo, para
    #     nunca ser espremido para fora da janela quando falta altura ---
    btn_gerar = tk.Button(root, text="Gerar Documento", bg=MAIDA_AZUL, fg="white",
                          font=FONTE_ROTULO)
    btn_gerar.pack(side="bottom", pady=8)
    label_status = tk.Label(root, text="Pronto", fg=MAIDA_AZUL)
    label_status.pack(side="bottom", pady=(0, 2))

    # --- Area rolavel ---
    moldura = tk.Frame(root)
    moldura.pack(fill="both", expand=True, padx=8, pady=(8, 4))
    canvas = tk.Canvas(moldura, highlightthickness=0)
    barra = tk.Scrollbar(moldura, orient="vertical", command=canvas.yview)
    interior = tk.Frame(canvas)
    interior_id = canvas.create_window((0, 0), window=interior, anchor="nw")
    canvas.configure(yscrollcommand=barra.set)
    barra.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    def _ajustar_scroll(_evt=None):
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.itemconfigure(interior_id, width=canvas.winfo_width())

    interior.bind("<Configure>", _ajustar_scroll)
    canvas.bind("<Configure>", _ajustar_scroll)
    canvas.bind_all("<MouseWheel>",
                    lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

    # ----------------------------------------------------------------
    # Helpers de montagem
    # ----------------------------------------------------------------
    def secao(titulo, cor=None):
        lf = tk.LabelFrame(interior, text=titulo, padx=8, pady=6,
                           font=FONTE_ROTULO, fg=cor or "black")
        lf.pack(fill="x", padx=4, pady=(6, 0))
        return lf

    def enunciado(pai, texto):
        tk.Label(pai, text=texto, anchor="w", justify="left", wraplength=620,
                 fg="#333333").pack(fill="x", pady=(0, 4))

    def entrada(pai, chave, rotulo, mascara=None, largura=None):
        if rotulo:
            tk.Label(pai, text=rotulo, anchor="w",
                     font=FONTE_ROTULO).pack(fill="x", pady=(4, 0))
        var = tk.StringVar()
        ent = tk.Entry(pai, textvariable=var, width=largura or 60)
        ent.pack(fill="x" if largura is None else "none",
                 anchor="w", pady=(1, 2))
        if mascara:
            _anexar_mascara(var, ent, mascara)
        estado["vars"][chave] = var
        return var

    def area_texto(pai, chave, rotulo, altura=4):
        """Campo de texto com barra de rolagem SEMPRE visivel e dois botoes
        que crescem e encolhem o campo em 3 linhas."""
        cabecalho = tk.Frame(pai)
        cabecalho.pack(fill="x", pady=(4, 0))
        if rotulo:
            tk.Label(cabecalho, text=rotulo, anchor="w",
                     font=FONTE_ROTULO).pack(side="left")

        caixa = tk.Frame(pai)
        caixa.pack(fill="x", pady=(1, 2))
        barra_txt = tk.Scrollbar(caixa, orient="vertical")
        barra_txt.pack(side="right", fill="y")
        txt = tk.Text(caixa, height=altura, wrap="word", relief="sunken", bd=1,
                      yscrollcommand=barra_txt.set)
        txt.pack(side="left", fill="both", expand=True)
        barra_txt.config(command=txt.yview)

        def redimensionar(passo):
            def acao():
                txt.config(height=max(2, int(txt.cget("height")) + passo))
            return acao

        for simbolo, passo in (("＋", 3), ("－", -3)):
            tk.Button(cabecalho, text=simbolo, width=2, relief="flat",
                      command=redimensionar(passo)).pack(side="right", padx=1)

        estado["textos"][chave] = txt
        return txt

    def escolha(pai, chave, opcoes, valor_inicial=""):
        var = tk.StringVar(value=valor_inicial)
        linha = tk.Frame(pai)
        linha.pack(fill="x", anchor="w", pady=(2, 0))
        for opcao in opcoes:
            # ttk, nao tk: o radio classico desenha o estado DESMARCADO com um
            # ponto escuro no meio, quase igual ao marcado, e o usuario le a
            # tela toda como ja respondida. O widget nativo faz circulo vazio
            # contra bolinha cheia.
            ttk.Radiobutton(linha, text=opcao, variable=var,
                            value=opcao).pack(side="left", padx=(0, 14))
        estado["vars"][chave] = var
        return var

    def bloco_quesito(letra, pergunta, opcoes, rotulo_just):
        lf = secao("Quesito %s)" % letra)
        enunciado(lf, pergunta)
        escolha(lf, "%s_resp" % letra, opcoes)
        area_texto(lf, "%s_just" % letra, rotulo_just)

    # ----------------------------------------------------------------
    # Secao 0 -- busca no ECO
    # ----------------------------------------------------------------
    busca = secao("Busca no ECO (GDF)", AZUL)
    linha_busca = tk.Frame(busca)
    linha_busca.pack(fill="x")

    tk.Label(linha_busca, text="CPF do beneficiário",
             font=FONTE_ROTULO).grid(row=0, column=0, sticky="w")
    var_cpf = tk.StringVar()
    ent_cpf = tk.Entry(linha_busca, textvariable=var_cpf, width=20)
    ent_cpf.grid(row=1, column=0, sticky="w", padx=(0, 12))
    _anexar_mascara(var_cpf, ent_cpf, _mascara_cpf)

    tk.Label(linha_busca, text="Nº da(s) guia(s)",
             font=FONTE_ROTULO).grid(row=0, column=1, sticky="w")
    var_guia = tk.StringVar()
    tk.Entry(linha_busca, textvariable=var_guia,
             width=28).grid(row=1, column=1, sticky="w", padx=(0, 12))

    btn_buscar = tk.Button(linha_busca, text="Buscar no ECO", bg=AZUL,
                           fg="white")
    btn_buscar.grid(row=1, column=2, sticky="w")

    label_busca = tk.Label(
        busca,
        text=("Busque pelo CPF ou pelo nº da guia: vêm nome, carteirinha, data "
              "de adesão e as carências. Para juntar os itens de várias guias, "
              "separe os números por vírgula. O campo de CPF também aceita o id "
              "do beneficiário copiado da URL do ECO."),
        anchor="w", justify="left", wraplength=620, fg="#666666")
    label_busca.pack(fill="x", pady=(4, 0))

    # ----------------------------------------------------------------
    # Secao 1 -- beneficiario
    # ----------------------------------------------------------------
    benef = secao("Beneficiário")
    entrada(benef, "numero_processo", "Nº do Processo")
    entrada(benef, "nome_beneficiario", "Nome do beneficiário")
    entrada(benef, "carteirinha", "Nº da carteirinha")
    entrada(benef, "data_adesao", "a) Data de adesão ao plano",
            _mascara_data, largura=14)

    # ----------------------------------------------------------------
    # Secao 2 -- quesitos
    # ----------------------------------------------------------------
    lf_b = secao("Quesito b)")
    enunciado(lf_b, "Qual o motivo da negativa do pedido solicitado pelo "
                    "beneficiário?")
    area_texto(lf_b, "motivo_negativa",
               "Motivo (vem do ECO quando disponível; pode escrever à mão)", 5)

    lf_c = secao("Quesito c)")
    enunciado(lf_c, "O beneficiário encontra-se em período de carência? Qual a "
                    "data que encerrou a carência?")
    escolha(lf_c, "carencia_pendente",
            ["Não, cumpriu a carência", "Sim, ainda há carência pendente"])
    tk.Label(lf_c, text="Carências — linha em branco não sai no documento. O "
                        "ECO não informa a de laboratoriais; digite se quiser "
                        "que ela apareça.",
             anchor="w", justify="left", wraplength=620,
             fg="#666666").pack(fill="x", pady=(6, 0))
    # "lab" continua em CARENCIAS (a posicao dos marcadores depende disso), mas
    # sai do popup: o ECO nao informa essa carencia e, sem valor, a linha e
    # apagada do documento por aplicar_carencias().
    for chave, rotulo in CARENCIAS:
        if chave == "lab":
            continue
        entrada(lf_c, "carencia_%s" % chave, rotulo)

    for letra, pergunta, opcoes, rotulo in QUESITOS_PADRAO:
        bloco_quesito(letra, pergunta, opcoes, rotulo)

    lf_h = secao("Quesito h)")
    enunciado(lf_h, "Em caso negativo, indicar o(s) tratamento/procedimento(s) "
                    "adequado(s) bem como disponibilizar, desde já, a "
                    "realização de avaliação da parte autora pela coordenação "
                    "médica específica?")
    area_texto(lf_h, "h_texto", "Tratamento adequado / avaliação", 3)

    lf_i = secao("Quesito i)")
    enunciado(lf_i, "De acordo com os documentos apresentados, o "
                    "tratamento/procedimento possui natureza de urgência, "
                    "emergência ou eletiva?")
    escolha(lf_i, "i_resp", ["Urgência", "Emergência", "Eletiva"])
    area_texto(lf_i, "i_obs", "Observação")

    lf_j = secao("Quesito j)")
    enunciado(lf_j, "Existe tratamento/procedimento alternativo(s) mais "
                    "barato(s) custeados pelo SUS?")
    escolha(lf_j, "j_opcao", ["Sim", "Não"])
    area_texto(lf_j, "j_texto", "Quais tratamentos/procedimentos alternativos")

    lf_k = secao("Quesito k)")
    enunciado(lf_k, "Existe(m) tratamento/procedimento(s) alternativo(s) no "
                    "Rol da ANS?")
    escolha(lf_k, "k_opcao", ["Sim", "Não"])
    area_texto(lf_k, "k_texto", "Quais, se houver")

    lf_l = secao("Quesito l)")
    enunciado(lf_l, "Qual a viabilidade administrativa para o atendimento da "
                    "decisão judicial?")
    escolha(lf_l, "l_resp", VIABILIDADES)
    area_texto(lf_l, "l_just", "Justificativa")

    bloco_quesito(*QUESITOS_FINAIS[0])  # m)

    lf_n = secao("Quesito n)")
    enunciado(lf_n, "Qual o percentual de coparticipação no caso concreto? "
                    "Marque os itens que devem PERMANECER no documento; os "
                    "desmarcados são removidos.")
    # O ttk nao aceita wraplength como opcao do widget, so via estilo -- e os
    # percentuais sao textos longos que precisam quebrar linha.
    ttk.Style().configure("Quesito.TCheckbutton", wraplength=600)
    vars_n = []
    for texto in COPARTICIPACAO:
        var = tk.IntVar(value=0)
        ttk.Checkbutton(lf_n, text=texto, variable=var, onvalue=1, offvalue=0,
                        style="Quesito.TCheckbutton").pack(fill="x", anchor="w")
        vars_n.append(var)

    for letra, pergunta, opcoes, rotulo in QUESITOS_FINAIS[1:]:
        bloco_quesito(letra, pergunta, opcoes, rotulo)

    lf_t = secao("Quesito t)")
    enunciado(lf_t, "Qual o valor mensal (contínuo) ou único do "
                    "tratamento/procedimento requerido?")
    tk.Label(lf_t, text="Itens (vêm do ECO; dá para editar, incluir e remover)",
             anchor="w", font=FONTE_ROTULO).pack(fill="x", pady=(4, 0))

    # Tabela dos itens: altura fixa com rolagem propria, porque uma guia pode
    # trazer dezenas de linhas.
    caixa_itens = tk.Frame(lf_t, height=170)
    caixa_itens.pack(fill="x", pady=(1, 2))
    caixa_itens.pack_propagate(False)
    barra_itens = tk.Scrollbar(caixa_itens, orient="vertical")
    barra_itens.pack(side="right", fill="y")
    canvas_itens = tk.Canvas(caixa_itens, highlightthickness=0,
                             yscrollcommand=barra_itens.set)
    canvas_itens.pack(side="left", fill="both", expand=True)
    barra_itens.config(command=canvas_itens.yview)
    grade_itens = tk.Frame(canvas_itens)
    grade_id = canvas_itens.create_window((0, 0), window=grade_itens, anchor="nw")
    grade_itens.bind(
        "<Configure>",
        lambda e: canvas_itens.configure(scrollregion=canvas_itens.bbox("all")))
    canvas_itens.bind(
        "<Configure>",
        lambda e: canvas_itens.itemconfigure(grade_id, width=e.width))

    label_total = tk.Label(lf_t, text="VALOR TOTAL: R$ 0,00", anchor="e",
                           font=FONTE_ROTULO)
    label_total.pack(fill="x")

    # ----------------------------------------------------------------
    # Secao 3 -- assinatura
    # ----------------------------------------------------------------
    assin = secao("Assinatura")
    nome_salvo, cargo_salvo = ler_assinatura()
    var_nome = entrada(assin, "assinatura_nome", "Nome do assistente "
                                                 "administrativo")
    var_nome.set(nome_salvo)
    var_cargo = entrada(assin, "assinatura_cargo", "Cargo")
    var_cargo.set(cargo_salvo)
    tk.Label(assin, text='O "(Maida Health)" já vem fixo no modelo.',
             anchor="w", fg="#666666").pack(fill="x")
    var_data = entrada(assin, "assinatura_data", "Data (sai no topo do "
                                                 "documento)", _mascara_data,
                       largura=14)
    var_data.set(datetime.now().strftime("%d/%m/%Y"))

    # ----------------------------------------------------------------
    # Coleta dos valores
    # ----------------------------------------------------------------
    def texto_de(chave):
        return estado["textos"][chave].get("1.0", "end").strip()

    def valor_de(chave):
        return estado["vars"][chave].get().strip()

    def recalcular_total():
        total = sum(parse_numero(linha["valor"].get())
                    * parse_numero(linha["qtd"].get())
                    for linha in estado["linhas_itens"])
        label_total.config(text="VALOR TOTAL: R$ %s" % formatar_valor(total))

    def nova_linha(item=None):
        """Acrescenta uma linha a tabela. Sem item, vem em branco -- e o
        'adicionar manualmente', para o que nao veio do ECO."""
        norm = normalizar_item(item or {})
        linha = {
            "codigo": tk.StringVar(value=norm["codigo"]),
            "descricao": tk.StringVar(value=norm["descricao"]),
            "valor": tk.StringVar(value=formatar_valor(norm["valor_unitario"])
                                  if item else ""),
            "qtd": tk.StringVar(value=str(norm["quantidade"]) if item else ""),
        }
        for chave in ("valor", "qtd"):
            linha[chave].trace_add("write", lambda *_a: recalcular_total())
        estado["linhas_itens"].append(linha)
        return linha

    def carregar_itens_do_eco(itens):
        """Troca a tabela pelos itens da busca. O que o usuario tiver incluido
        ou editado a mao se perde -- e o comportamento esperado, ja que a busca
        e o inicio de um novo caso."""
        estado["linhas_itens"] = []
        for item in itens or []:
            nova_linha(item)
        mostrar_itens()

    def remover_linha(linha):
        estado["linhas_itens"].remove(linha)
        mostrar_itens()

    def mostrar_itens():
        """Redesenha a tabela do quesito t) a partir de estado["linhas_itens"],
        que e a fonte de verdade -- nao mais o que veio cru do ECO."""
        for filho in grade_itens.winfo_children():
            filho.destroy()

        grade_itens.columnconfigure(1, weight=1)
        for coluna, titulo in ((0, "Código"), (1, "Descrição"),
                               (2, "Valor unit."), (3, "Qtd."), (4, "")):
            tk.Label(grade_itens, text=titulo, font=FONTE_ROTULO,
                     anchor="w").grid(row=0, column=coluna, sticky="w", padx=2)

        if not estado["linhas_itens"]:
            tk.Label(grade_itens, text="(nenhum item — busque no ECO ou "
                                       "adicione manualmente)",
                     anchor="w", fg="#666666").grid(row=1, column=0, columnspan=5,
                                                    sticky="w", pady=4)

        for i, linha in enumerate(estado["linhas_itens"], start=1):
            tk.Entry(grade_itens, textvariable=linha["codigo"], width=12).grid(
                row=i, column=0, padx=2, pady=1)
            tk.Entry(grade_itens, textvariable=linha["descricao"]).grid(
                row=i, column=1, sticky="we", padx=2, pady=1)
            tk.Entry(grade_itens, textvariable=linha["valor"], width=12,
                     justify="right").grid(row=i, column=2, padx=2, pady=1)
            tk.Entry(grade_itens, textvariable=linha["qtd"], width=6,
                     justify="right").grid(row=i, column=3, padx=2, pady=1)
            tk.Button(grade_itens, text="×", width=2, relief="flat", fg="#a00000",
                      command=lambda l=linha: remover_linha(l)).grid(
                row=i, column=4, padx=2)
        recalcular_total()

    def adicionar_item():
        nova_linha()
        mostrar_itens()

    # before=label_total: o botao e empacotado depois no codigo, mas deve
    # aparecer logo abaixo da tabela, acima do total.
    tk.Button(lf_t, text="+ Adicionar item", relief="flat",
              command=adicionar_item).pack(anchor="w", pady=(2, 0),
                                           before=label_total)

    mostrar_itens()

    def coletar():
        dados = {chave: var.get().strip()
                 for chave, var in estado["vars"].items()}
        dados.update({chave: texto_de(chave) for chave in estado["textos"]})
        # None enquanto o quesito c) nao for respondido: o documento nao pode
        # afirmar que o beneficiario cumpriu a carencia por omissao.
        resposta_c = valor_de("carencia_pendente")
        dados["carencia_pendente"] = (resposta_c.startswith("Sim")
                                      if resposta_c else None)
        dados["n_selecionados"] = [i for i, v in enumerate(vars_n) if v.get()]
        # Campos da secao de busca: nao sao StringVar do formulario, mas o
        # registro no banco e identificado pelas guias.
        dados["guias"] = var_guia.get().strip()
        dados["idade_beneficiario"] = estado["idade"]
        # Os itens saem da tabela, ja com valor e quantidade como o usuario
        # deixou -- e nao mais como vieram crus do ECO.
        dados["itens"] = [{"codigo": linha["codigo"].get().strip(),
                           "descricao": linha["descricao"].get().strip(),
                           "valor_unitario": parse_numero(linha["valor"].get()),
                           "quantidade": parse_numero(linha["qtd"].get())}
                          for linha in estado["linhas_itens"]]
        return dados

    # ----------------------------------------------------------------
    # Busca no ECO (thread + fila; a janela nao pode congelar)
    # ----------------------------------------------------------------
    def on_buscar():
        if estado["buscando"]:
            return
        cpf, guia = var_cpf.get().strip(), var_guia.get().strip()
        if not so_digitos(cpf) and not so_digitos(guia):
            messagebox.showwarning("Busca no ECO",
                                   "Informe o CPF do beneficiário ou o número "
                                   "da guia.")
            return

        estado["buscando"] = True
        btn_buscar.config(state="disabled", text="Buscando...")
        label_busca.config(text="Consultando o ECO...", fg="#666666")
        fila = queue.Queue()

        def trabalho():
            try:
                fila.put(("ok", buscar_dados_eco(cpf, guia)))
            except Exception as e:  # inclusive EcoError
                fila.put(("erro", e))

        threading.Thread(target=trabalho, daemon=True).start()

        def esperar():
            try:
                tipo, carga = fila.get_nowait()
            except queue.Empty:
                root.after(120, esperar)
                return
            estado["buscando"] = False
            btn_buscar.config(state="normal", text="Buscar no ECO")
            if tipo == "erro":
                label_busca.config(text=str(carga), fg="#a00000")
                messagebox.showerror("ECO", str(carga))
                return
            resultado, avisos = carga
            aplicar_resultado(resultado, avisos)

        root.after(120, esperar)

    def aplicar_resultado(resultado, avisos):
        for chave in ("nome_beneficiario", "carteirinha", "data_adesao"):
            if resultado.get(chave):
                estado["vars"][chave].set(resultado[chave])
        if resultado.get("motivo_negativa"):
            widget = estado["textos"]["motivo_negativa"]
            widget.delete("1.0", "end")
            widget.insert("1.0", resultado["motivo_negativa"])
        carencias = resultado.get("carencias") or {}
        if carencias:
            # Sobrescreve as cinco linhas que o ECO informa -- inclusive com
            # vazio -- para nao misturar dados de duas buscas seguidas. A linha
            # de laboratoriais nunca vem do ECO e fica como o usuario digitou.
            for chave in CARENCIA_POR_TIPO.values():
                estado["vars"]["carencia_%s" % chave].set(carencias.get(chave, ""))
        if resultado.get("carencia_pendente") is not None:
            estado["vars"]["carencia_pendente"].set(
                "Sim, ainda há carência pendente" if resultado["carencia_pendente"]
                else "Não, cumpriu a carência")
        if resultado.get("idade") is not None:
            estado["idade"] = resultado["idade"]
        carregar_itens_do_eco(resultado.get("itens"))
        label_busca.config(
            text="\n".join(avisos) if avisos else "Dados carregados do ECO.",
            fg="#a06000" if avisos else "#006000")

    btn_buscar.config(command=on_buscar)

    # ----------------------------------------------------------------
    # Geracao
    # ----------------------------------------------------------------
    OBRIGATORIOS = [
        ("nome_beneficiario", "Nome do beneficiário"),
        ("carteirinha", "Nº da carteirinha"),
        ("data_adesao", "Data de adesão (quesito a)"),
        ("assinatura_nome", "Nome do assistente administrativo"),
        ("assinatura_cargo", "Cargo"),
        ("assinatura_data", "Data (topo do documento)"),
    ]

    def on_gerar():
        dados = coletar()
        faltando = [rotulo for chave, rotulo in OBRIGATORIOS
                    if not dados.get(chave)]
        for letra, _p, _o, _r in QUESITOS_PADRAO + QUESITOS_FINAIS:
            if not dados.get("%s_resp" % letra):
                faltando.append("Resposta do quesito %s)" % letra)
        if dados.get("carencia_pendente") is None:
            faltando.append("Resposta do quesito c)")
        if not dados.get("i_resp"):
            faltando.append("Resposta do quesito i)")
        if not dados["n_selecionados"]:
            faltando.append("Percentuais de coparticipação (quesito n)")

        if faltando:
            resumo = "\n".join("  • %s" % f for f in faltando[:12])
            if len(faltando) > 12:
                resumo += "\n  • (mais %d)" % (len(faltando) - 12)
            if not messagebox.askyesno(
                    "Campos em branco",
                    "Estes campos ficaram sem preencher:\n\n%s\n\n"
                    "Gerar mesmo assim?" % resumo):
                return

        btn_gerar.config(state="disabled", text="Gerando...")
        label_status.config(text="Processando...")
        root.update()
        try:
            caminho, avisos = gerar_documento(dados)
        except Exception as e:
            messagebox.showerror("Erro ao gerar", str(e))
            return
        finally:
            btn_gerar.config(state="normal", text="Gerar Documento")
            label_status.config(text="Pronto")

        salvar_assinatura(dados.get("assinatura_nome", ""),
                          dados.get("assinatura_cargo", ""))

        # O registro vem DEPOIS do documento e nunca o impede: o que o usuario
        # precisa e do .docx; o banco e historico.
        label_status.config(text="Registrando no banco...")
        root.update()
        registrou, aviso_banco = registrar_resposta(dados, caminho,
                                                    dados.get("itens") or [])
        label_status.config(text="Pronto")
        if aviso_banco:
            avisos = list(avisos) + [aviso_banco]
        elif not registrou:
            avisos = list(avisos) + [
                "A resposta não foi registrada no banco (credenciais ausentes "
                "ou biblioteca 'supabase' não instalada)."]

        mensagem = "Documento gerado:\n\n%s" % caminho
        if avisos:
            messagebox.showwarning("Gerado com avisos",
                                   "%s\n\nAvisos:\n%s"
                                   % (mensagem, "\n".join(avisos)))
        else:
            messagebox.showinfo("Sucesso", mensagem)

    btn_gerar.config(command=on_gerar)

    if not localizar_modelo():
        label_status.config(text='Modelo "%s" não encontrado na pasta do robô'
                                 % NOME_MODELO, fg="#a00000")

    canvas.yview_moveto(0)
    root.mainloop()


if __name__ == "__main__":
    iniciar_interface()
