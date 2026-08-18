# -*- coding: utf-8 -*-
"""
=====================================================================
 LANCADOR do "Robo Resposta aos Quesitos - INAS" (auto-atualizacao)
=====================================================================

O usuario recebe UM .exe estavel. A cada abertura, este lancador baixa a
versao mais recente de robo_quesitos.py do repositorio privado e a executa
com runpy. Atualizar a logica do robo = "git push" no .py; so e preciso
rebuildar o .exe quando mudam as DEPENDENCIAS (imports de terceiros).

REGRA DE OURO: o PyInstaller analisa SO ESTE ARQUIVO -- nunca o .py baixado
em runtime. Por isso o bloco abaixo espelha todos os imports de terceiros do
robo_quesitos.py, inclusive submodulos e os que la sao LAZY (openpyxl, dentro
de carregar_credenciais). Se um import novo aparecer no robo, ele precisa
aparecer aqui tambem, senao o .exe quebra com ModuleNotFoundError.

Pasta do usuario: robo_quesitos.exe + config.ini + acesso.xlsx +
"Resposta aos quesitos -  [nome do autor].docx".
=====================================================================
"""

# --- imports espelhados do robo_quesitos.py (forcam o empacotamento) ---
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
from lxml import etree
from requests.adapters import HTTPAdapter

# Lazy no robo (dentro de carregar_credenciais / gerar planilha modelo):
# sem estas duas linhas o .exe so quebraria na hora de ler o acesso.xlsx.
from openpyxl import Workbook, load_workbook

# Registro no Supabase. No robo o import e opcional (try/except ImportError),
# mas aqui e obrigatorio: e o que faz o PyInstaller congelar a lib.
from supabase import create_client
from postgrest.types import ReturnMethod

# Credenciais do Supabase: modulo gitignored que existe SO na maquina de build.
# Importado aqui, o PyInstaller o congela DENTRO do .exe -- o usuario nao recebe
# nenhum arquivo de segredo. O robo baixado o encontra pelo FrozenImporter.
try:
    import credenciais_embed  # noqa: F401
except Exception as _e:
    print("[lancador] AVISO: credenciais_embed ausente no build (%s);"
          " o registro no banco ficara desativado." % _e)

# --- infra do proprio lancador ---
import runpy
import urllib.error
import urllib.request

# Verificacao SSL pelo cofre de certificados do Windows. Redes corporativas que
# interceptam HTTPS (proxy com CA propria) quebram a verificacao padrao do .exe:
# o bundle embutido pelo PyInstaller nao conhece a CA do orgao e o download
# falha com CERTIFICATE_VERIFY_FAILED. O truststore roteia a verificacao para o
# cofre do Windows, onde essa CA ja esta instalada. Como o robo roda no MESMO
# processo (runpy), isto tambem cobre o HTTPS dele (ECO e Supabase).
try:
    import truststore
    truststore.inject_into_ssl()
except Exception as _e:
    print("[lancador] truststore indisponivel (%s)" % _e)

# Ancora o cwd na pasta do .exe (onde estao config.ini, acesso.xlsx e o
# modelo .docx), nao no %TEMP% de onde o .py sera executado.
if getattr(sys, "frozen", False):
    PASTA_APP = os.path.dirname(sys.executable)
else:
    PASTA_APP = os.path.dirname(os.path.abspath(__file__))
os.chdir(PASTA_APP)

# O robo tem um _pasta_app() que ja cai em os.getcwd() quando roda do temp;
# a variavel abaixo e o caminho explicito, que ele prefere. Cinto e suspensorio.
os.environ.setdefault("ROBO_QUESITOS_APP_DIR", PASTA_APP)

# Bumpar a cada .exe distribuido: e o unico jeito de saber qual build uma
# maquina tem sem inspecionar o binario.
VERSAO_LANCADOR = "2026-08-18 log+aviso"


def registrar(msg):
    """Grava em lancador.log ao lado do .exe, alem do print.

    O build usa console=False (robo_quesitos.spec), entao print() nao chega a
    ninguem: sem este arquivo, uma falha de download fica invisivel e a maquina
    roda a copia velha do cache sem qualquer sinal.
    """
    print("[lancador] %s" % msg)
    try:
        with open(os.path.join(PASTA_APP, "lancador.log"), "a",
                  encoding="utf-8") as f:
            f.write("%s - %s\n" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg))
    except Exception:
        # Log e diagnostico: nunca pode impedir o robo de rodar.
        pass


registrar("=== Lancador %s ===" % VERSAO_LANCADOR)

OWNER = "tcidrack"
REPO = "robo-respostas-aos-quesitos"
ARQ = "robo_quesitos.py"

# Token NAO embutido: vem do config.ini, para que expirar o token exija apenas
# trocar um arquivo de texto na pasta do usuario -- sem rebuildar o .exe.
_cfg = configparser.ConfigParser()
_cfg.read(os.path.join(PASTA_APP, "config.ini"), encoding="utf-8")
TOKEN = _cfg.get("github", "token", fallback="").strip()

URL = "https://api.github.com/repos/%s/%s/contents/%s" % (OWNER, REPO, ARQ)
CACHE = os.path.join(tempfile.gettempdir(), ARQ)


def _baixar(url, headers):
    """Baixa a URL com verificacao TLS (via truststore / cofre do Windows). Se a
    verificacao falhar, NAO baixa por canal inseguro: propaga o erro e o
    chamador cai no cache local.

    NUNCA use ssl._create_unverified_context() aqui: este lancador BAIXA E
    EXECUTA codigo Python; baixar sem verificar TLS entregaria execucao remota
    de codigo a quem estiver na rede. Cair no cache e o comportamento seguro.
    """
    req = urllib.request.Request(url, headers=headers)
    return urllib.request.urlopen(req, timeout=15).read()


baixou = False
motivo_falha = ""

if TOKEN:
    try:
        dados = _baixar(URL, {
            "Authorization": "Bearer %s" % TOKEN,
            "Accept": "application/vnd.github.raw",
            "User-Agent": "lancador-robo-quesitos",
        })
        with open(CACHE, "wb") as f:
            f.write(dados)
        baixou = True
        registrar("versao mais recente baixada do GitHub (%d bytes)" % len(dados))
    except Exception as e:
        motivo_falha = str(e)
        registrar("FALHA no download (%s) - tentando cache local" % e)
else:
    motivo_falha = "token do GitHub ausente no config.ini"
    registrar("%s - tentando cache local" % motivo_falha)

if not os.path.exists(CACHE):
    registrar("sem download e sem cache - encerrando")
    messagebox.showerror(
        "Robo Resposta aos Quesitos - Lancador",
        "Nao foi possivel baixar o robo e nao ha copia local.\n\n"
        "Motivo: %s\n\n"
        "Verifique o token no config.ini e a conexao, depois tente de novo."
        % motivo_falha)
    sys.exit(1)

if not baixou:
    # Avisa que vai rodar codigo possivelmente desatualizado, em vez de deixar o
    # usuario acreditando que esta na versao mais recente. Sem isto, uma maquina
    # sem rede ou com token vencido fica travada numa versao antiga para sempre.
    idade = datetime.fromtimestamp(os.path.getmtime(CACHE)).strftime("%d/%m/%Y %H:%M")
    registrar("executando cache local de %s" % idade)
    messagebox.showwarning(
        "Robo Resposta aos Quesitos - Lancador",
        "Nao foi possivel buscar a versao mais recente no GitHub.\n\n"
        "Motivo: %s\n"
        "Sera usada a copia local de %s, que pode estar desatualizada.\n\n"
        "Se o robo apresentar problemas ja corrigidos, avise o suporte."
        % (motivo_falha, idade))

runpy.run_path(CACHE, run_name="__main__")
