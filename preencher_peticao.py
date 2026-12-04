#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Preenche o Modelo de Peticao Inicial (Reparadoras) a partir dos documentos
de um cliente, usando a API da Anthropic (Claude).

Uso:
    python preencher_peticao.py "C:\\caminho\\para\\pasta do cliente"

Opcoes:
    --output CAMINHO.html   onde salvar o HTML preenchido (padrao: dentro da
                             propria pasta do cliente)
    --template CAMINHO.html modelo base (padrao: o modelo desta pasta)
    --model MODEL_ID         modelo da API a usar (padrao: claude-haiku-4-5)
    --dry-run                lista os arquivos e os lotes que seriam enviados,
                              sem chamar a API (para testar antes de gastar)

Requer a variavel de ambiente ANTHROPIC_API_KEY configurada com uma chave
valida, obtida em https://console.anthropic.com/settings/keys

No Windows (PowerShell), para configurar permanentemente:
    setx ANTHROPIC_API_KEY "sua-chave-aqui"
(feche e abra o terminal de novo depois de rodar o setx)
"""
import argparse
import base64
import csv
import datetime
import html
import io
import json
import os
import re
import sys
import time
import unicodedata
import urllib.request
from pathlib import Path

import gemini_client
import leitor_documentos as leitor

# O console do Windows (cp1252) nao tem varios caracteres usados nas mensagens
# (ex: ⚠) e derruba o script com UnicodeEncodeError bem no final, depois de já
# ter gerado o HTML -- forcar UTF-8 evita esse crash e exibe os acentos certo.
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

try:
    from bs4 import BeautifulSoup, Comment, NavigableString, Tag
except ImportError:
    print("Falta instalar dependencias. Rode:")
    print('  .venv\\Scripts\\python.exe -m pip install anthropic beautifulsoup4')
    sys.exit(1)

# python-docx so e usado por render_docx() (botao "Gerar Word") -- import
# protegido aqui em cima (em vez de local, como pymupdf) porque Pt/Cm/
# WD_ALIGN_PARAGRAPH sao usados em varias funcoes auxiliares menores
# (_docx_*) espalhadas pelo modulo, e importar em cada uma seria repetitivo.
try:
    from docx.shared import Pt, Cm, Emu
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    Pt = Cm = Emu = WD_ALIGN_PARAGRAPH = None

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = SCRIPT_DIR / "Modelo petição inicial reparadoras (2).html"


def _load_dotenv():
    """Le SCRIPT_DIR/.env (formato CHAVE=valor) e injeta em os.environ.

    Evita depender de `setx`/variavel de ambiente do Windows, que so tem
    efeito em janelas/processos abertos DEPOIS do comando -- o Explorer nao
    recarrega sozinho, entao um .bat clicado direto no Explorer continua
    sem enxergar a variavel ate reiniciar o computador. Um arquivo local
    lido a cada execucao nao tem esse problema.
    """
    env_path = SCRIPT_DIR / ".env"
    if not env_path.is_file():
        return
    for line in env_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key, value = key.strip(), value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


_load_dotenv()
# DEFAULT_MODEL pode vir do .env (ex: OMNIROUTE_MODEL=adapta-web/auto para
# rotear pelo OmniRoute em vez de chamar a Anthropic direto). Se
# ANTHROPIC_BASE_URL estiver setado no .env, o SDK da anthropic ja usa esse
# endereco automaticamente -- nao precisa de nenhum outro ajuste aqui.
DEFAULT_MODEL = os.environ.get("OMNIROUTE_MODEL") or "claude-haiku-4-5"

def provider():
    """Provedor de leitura: somente Gemini (GEMINI_API_KEY ou GOOGLE_API_KEY).
    A Anthropic e o leitor externo ficam desativados."""
    return "gemini"


def make_client():
    """Cliente a passar para processar_lotes/completar_dados_operadora: o
    adaptador do Gemini, None (o leitor nao usa cliente) ou o SDK da Anthropic."""
    p = provider()
    if p == "gemini":
        return gemini_client.GeminiClient()
    if p == "leitor":
        return None
    import anthropic

    return anthropic.Anthropic()


MAX_BATCH_BYTES_B64 = 12 * 1024 * 1024  # ~12MB base64 por lote (margem sob o limite de 32MB da API)
MAX_FILES_PER_BATCH = 8

SUPPORTED_EXT = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
}
# Extensoes aceitas so no UPLOAD (nunca mandadas direto pra IA como base64) --
# .xlsx e convertido pra .png por _converter_planilhas_para_imagem() antes de
# find_documents() rodar; .docx (Word) e extraido como texto puro na hora de
# montar os blocos (ver _docx_como_markdown/build_content_blocks) -- sem essa
# lista, app.py descartaria esses arquivos no upload antes mesmo disso
# acontecer. SharePoint ja baixa qualquer extensao sem filtro nenhum (ver
# sharepoint_client.download_client_folder) -- quem decide o que de fato e
# lido e find_documents(), abaixo.
UPLOAD_EXTRA_EXT = {".xlsx", ".docx"}

# Imagens em OUTROS formatos (WhatsApp/celular/scanner): convertidas pra JPG/PNG
# antes de ir pra IA (ver _converter_imagens). HEIC/HEIF só funciona com o
# pacote pillow-heif instalado (está no requirements.txt).
IMAGEM_EXTRA_EXT = {".webp", ".gif", ".bmp", ".tif", ".tiff", ".jfif", ".jpe", ".heic", ".heif", ".avif"}
# Documentos de TEXTO em outros formatos: o texto é extraído (ver
# _texto_de_arquivo) e vai pra IA como texto, igual ao Word.
TEXTO_EXTRA_EXT = {".txt", ".csv", ".md", ".log", ".rtf", ".html", ".htm", ".eml", ".odt", ".pptx"}
# Tudo que o sistema consegue ler (PDF, imagens, planilha, Word e os acima).
FORMATOS_LEGIVEIS = (
    set(SUPPORTED_EXT) | UPLOAD_EXTRA_EXT | IMAGEM_EXTRA_EXT | TEXTO_EXTRA_EXT
)
# Formatos que NÃO dá pra ler automaticamente: o aviso na tela manda converter.
FORMATOS_SEM_SUPORTE = {
    ".doc": "Word antigo (.doc): salve como .docx ou PDF",
    ".xls": "Excel antigo (.xls): salve como .xlsx ou PDF",
    ".ppt": "PowerPoint antigo (.ppt): salve como PDF",
    ".msg": "e-mail do Outlook (.msg): salve como PDF ou .eml",
    ".pages": "Pages: exporte para PDF",
    ".numbers": "Numbers: exporte para PDF",
    ".zip": "arquivo compactado (.zip): descompacte a pasta antes de enviar",
    ".rar": "arquivo compactado (.rar): descompacte a pasta antes de enviar",
    ".7z": "arquivo compactado (.7z): descompacte a pasta antes de enviar",
}
# .doc (formato binario antigo do Word) NAO e suportado -- so .docx (Open
# XML); python-docx nao le .doc.
WORD_EXT = {".docx"}
# Qualquer arquivo cujo conteúdo entra na IA como TEXTO (Word + TEXTO_EXTRA_EXT).
TEXTO_EXT = WORD_EXT | TEXTO_EXTRA_EXT

MUNICIPIOS_SP_PATH = SCRIPT_DIR / "municipios_sp_tjsp.csv"


# ---------------------------------------------------------------------------
# Comarca dinamica (TJSP) -- descobre automaticamente qual comarca atende o
# municipio do cliente, em vez de depender de alguem preencher isso a mao.
# So cobre SP (onde o escritorio atua) e falha em silencio (retorna None) se
# qualquer coisa der errado -- o campo so fica em branco pra preencher manual,
# nunca trava o resto da extracao.
# ---------------------------------------------------------------------------

def _normalize_text(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode("ascii")
    return s.strip().lower()


def _load_municipios_sp():
    if not MUNICIPIOS_SP_PATH.is_file():
        return {}
    result = {}
    with open(MUNICIPIOS_SP_PATH, encoding="utf-8") as f:
        for row in csv.DictReader(f):
            nome = row.get("municipio_tjsp_corrigido") or row.get("municipio_tjsp")
            codigo = row.get("id_municipio_tjsp")
            if nome and codigo:
                result[_normalize_text(nome)] = codigo
    return result


# Em hospedagem serverless (Vercel seta VERCEL=1) o disco do deploy e
# somente leitura -- so /tmp aceita escrita. Sem isso o log so falharia
# silenciosamente (_log_tjsp engole a excecao), o que ja seria inofensivo,
# mas em /tmp ele de fato funciona pra ajudar a diagnosticar algo no ar.
_TJSP_DEBUG_LOG = (Path("/tmp") if os.environ.get("VERCEL") else SCRIPT_DIR) / "_tjsp_debug.log"


def _log_tjsp(msg):
    """Log temporario de diagnostico das consultas ao TJSP (comarca/foro) --
    nunca lanca excecao nem afeta o resultado, so ajuda a investigar falhas
    intermitentes de rede sem precisar pedir print pro usuario."""
    try:
        with open(_TJSP_DEBUG_LOG, "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now().isoformat(timespec='seconds')} {msg}\n")
    except Exception:
        pass


def lookup_comarca_sp(municipio, uf):
    """Consulta a busca oficial do TJSP para achar a comarca responsavel por
    um municipio de SP. Retorna None (nunca lanca excecao) se a UF nao for
    SP, o municipio nao for reconhecido, a rede falhar, ou a pagina do TJSP
    mudar de formato -- nesses casos o campo fica em branco para
    preenchimento manual, como antes."""
    if not uf or _normalize_text(uf) != "sp":
        _log_tjsp(f"comarca_sp: uf={uf!r} nao e SP, abortando")
        return None
    if not municipio:
        _log_tjsp("comarca_sp: municipio vazio, abortando")
        return None
    codigo = _load_municipios_sp().get(_normalize_text(municipio))
    if not codigo:
        _log_tjsp(f"comarca_sp: municipio={municipio!r} nao encontrado no CSV")
        return None
    try:
        req = urllib.request.Request(
            "https://www.tjsp.jus.br/ListaTelefonica/RetornarResultadoBusca",
            data=f"parmsEntrada={codigo}&codigoTipoBusca=1".encode("ascii"),
            headers={
                "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
                "X-Requested-With": "XMLHttpRequest",
                "User-Agent": "Mozilla/5.0",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = html.unescape(resp.read().decode("utf-8", errors="replace"))
    except Exception as e:
        _log_tjsp(f"comarca_sp: EXCECAO na requisicao (municipio={municipio!r}, codigo={codigo}): {e!r}")
        return None

    m = re.search(r"Comarca\s+([^-<]+?)\s*-\s*\d", body)
    if not m:
        _log_tjsp(f"comarca_sp: resposta sem 'Comarca ...' reconhecivel (municipio={municipio!r}); corpo[:200]={body[:200]!r}")
        return None
    resultado = m.group(1).strip()
    _log_tjsp(f"comarca_sp: OK municipio={municipio!r} -> {resultado!r}")
    return resultado


def lookup_foro_capital_sp(cep):
    """Consulta a ferramenta oficial 'Competencia Territorial - Capital' do
    TJSP (https://www.tjsp.jus.br/app/CompetenciaTerritorial) para achar o
    Foro Regional responsavel por um CEP da cidade de Sao Paulo (que tem
    dezenas de foros regionais por bairro, sem uma regra fixa por
    municipio). Retorna None (nunca lanca excecao) se o CEP nao for
    reconhecido, a rede falhar, ou a pagina mudar de formato -- nesses casos
    o campo fica em branco para preenchimento manual, como antes."""
    if not cep:
        _log_tjsp("foro_capital: cep vazio, abortando")
        return None
    cep_digitos = re.sub(r"\D", "", cep)
    if len(cep_digitos) != 8:
        _log_tjsp(f"foro_capital: cep={cep!r} nao tem 8 digitos ({cep_digitos!r}), abortando")
        return None
    try:
        req = urllib.request.Request(
            "https://www.tjsp.jus.br/APP/CompetenciaTerritorial/Home/ListarCompetencias",
            data=f"busca={cep_digitos}&tipoBusca=1".encode("ascii"),
            headers={
                "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
                "X-Requested-With": "XMLHttpRequest",
                "User-Agent": "Mozilla/5.0",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = resp.read().decode("utf-8", errors="replace")
    except Exception as e:
        _log_tjsp(f"foro_capital: EXCECAO na requisicao (cep={cep_digitos}): {e!r}")
        return None

    foros = set(re.findall(r'"Foro"\s*:\s*"([^"]+)"', body))
    if len(foros) != 1:
        # Sem resultado, ou resultado ambiguo (mais de um foro pro mesmo CEP
        # -- nao deveria acontecer, mas por seguranca nao arriscamos escolher).
        _log_tjsp(f"foro_capital: cep={cep_digitos} -> {len(foros)} foro(s) encontrado(s) {foros!r}; corpo[:200]={body[:200]!r}")
        return None
    resultado = next(iter(foros)).strip()
    _log_tjsp(f"foro_capital: OK cep={cep_digitos} -> {resultado!r}")
    return resultado


def resolve_comarca_foro(data):
    """Texto pronto pra o campo comarca_foro, ou None se precisar de
    preenchimento manual (fora de SP, ou busca sem sucesso)."""
    comarca = lookup_comarca_sp(data.get("cliente_cidade"), data.get("cliente_uf"))
    if not comarca:
        return None
    if _normalize_text(comarca) == "sao paulo":
        foro = lookup_foro_capital_sp(data.get("cliente_cep"))
        if not foro:
            return None
        # O artigo certo (do/da/de + nome) varia por foro e nao da pra
        # deduzir com seguranca so pelo nome -- por isso o campo continua
        # .fill (editavel) e usa "DE" como conector neutro; revisar antes de
        # protocolar, igual aos demais campos preenchidos pela IA.
        return f"REGIONAL DE {foro.upper()} DA COMARCA DE SÃO PAULO"
    return f"DA COMARCA DE {comarca.upper()}/SP"

MESES_PT = [
    "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
]

# ---------------------------------------------------------------------------
# Schema de extracao — cada chave vira um campo do JSON que a IA devolve.
# ---------------------------------------------------------------------------

def _nullable_string():
    # A API rejeita schemas com muitos campos de tipo uniao (["string","null"]):
    # "Schemas contains too many parameters with union types". Por isso usamos
    # string simples e tratamos "" como "nao encontrado" no restante do codigo.
    return {"type": "string"}


def _nullable_bool():
    return {"type": "boolean"}


SCHEMA_PROPERTIES = {
    "cliente_nome_completo": _nullable_string(),
    "cliente_estado_civil": _nullable_string(),
    "cliente_profissao": _nullable_string(),
    "cliente_rg": _nullable_string(),
    "cliente_cpf": _nullable_string(),
    "cliente_endereco_logradouro": _nullable_string(),
    "cliente_endereco_numero": _nullable_string(),
    "cliente_endereco_complemento": _nullable_string(),
    "cliente_bairro": _nullable_string(),
    "cliente_cidade": _nullable_string(),
    "cliente_uf": _nullable_string(),
    "cliente_cep": _nullable_string(),
    "cliente_email": _nullable_string(),
    "cliente_idade": _nullable_string(),
    "operadora_nome": _nullable_string(),
    "operadora_cnpj": _nullable_string(),
    "operadora_logradouro": _nullable_string(),
    "operadora_numero": _nullable_string(),
    "operadora_complemento": _nullable_string(),
    "operadora_bairro": _nullable_string(),
    "operadora_cidade": _nullable_string(),
    "operadora_uf": _nullable_string(),
    "operadora_cep": _nullable_string(),
    "operadora_email": _nullable_string(),
    "carteirinha_numero": _nullable_string(),
    "plano_nome_autogestao": _nullable_string(),
    "peso_perdido_kg": _nullable_string(),
    "comorbidades_fisicas_1": _nullable_string(),
    "comorbidades_fisicas_2": _nullable_string(),
    "comorbidades_psicologicas": _nullable_string(),
    "outros_laudos_paragrafo": _nullable_string(),
    "menciona_lipedema": _nullable_bool(),
    "lipedema_paragrafo_1": _nullable_string(),
    "lipedema_paragrafo_2": _nullable_string(),
    "medico_nome_crm": _nullable_string(),
    "procedimentos_total_no_laudo": {"type": "integer"},
    "procedimentos_lista": {"type": "array", "items": {"type": "string"}},
    "psicologa_nome_crp": _nullable_string(),
    "danos_psicologicos_paragrafo": _nullable_string(),
    "danos_morais_laudo_1": _nullable_string(),
    "danos_morais_laudo_2": _nullable_string(),
    "danos_morais_relacao": _nullable_string(),
    "fatos_lista": {
        "type": "array",
        "items": {
            "type": "object",
            "properties": {
                "data": {"type": "string"},  # AAAA-MM-DD; "" se o documento nao tiver data
                "texto": {"type": "string"},
            },
            "required": ["data", "texto"],
            "additionalProperties": False,
        },
    },
    "recebeu_negativa_formal": _nullable_bool(),
    "tem_declaracao_gratuidade": _nullable_bool(),
    "gratuidade_documentos_total": {"type": "integer"},
    "gratuidade_documentos_lista": {"type": "array", "items": {"type": "string"}},
    "gratuidade_renda_mensal": _nullable_string(),
    "gratuidade_percentual_comprometido": _nullable_string(),
    "gratuidade_saldo_residual": _nullable_string(),
    "observacoes_divergencias": _nullable_string(),
    "carteirinha_frente_arquivo": _nullable_string(),
    "carteirinha_frente_pagina": _nullable_string(),
    "carteirinha_verso_arquivo": _nullable_string(),
    "carteirinha_verso_pagina": _nullable_string(),
    "laudo_cirurgiao_arquivo": _nullable_string(),
    "laudo_comorbidades_pagina": _nullable_string(),
    "laudo_comorbidades_trecho": _nullable_string(),
    "laudo_procedimentos_pagina": _nullable_string(),
    "laudo_procedimentos_pagina_2": _nullable_string(),
    "laudo_urgencia_pagina": _nullable_string(),
    "laudo_urgencia_trecho": _nullable_string(),
    "laudo_psicologico_arquivo": _nullable_string(),
    "laudo_psicologico_conclusao_pagina": _nullable_string(),
    "laudo_psicologico_conclusao_trecho": _nullable_string(),
    "gratuidade_planilha_arquivo": _nullable_string(),
}

SCHEMA = {
    "type": "object",
    "properties": SCHEMA_PROPERTIES,
    "required": list(SCHEMA_PROPERTIES.keys()),
    "additionalProperties": False,
}

# Campos de texto "de historia" onde o estilo formal da peticao importa.
SYSTEM_PROMPT = """Você é um assistente jurídico que extrai dados de documentos de um caso \
real para preencher uma petição inicial contra uma operadora de plano de saúde, pedindo a \
cobertura de cirurgias plásticas reparadoras pós-bariátricas (a cliente já fez cirurgia \
bariátrica antes e perdeu peso; agora precisa de cirurgias reparadoras — dermolipectomia, \
mastopexia, etc. — e o plano negou ou não respondeu).

Você recebe vários documentos (PDFs e imagens): documentos pessoais da cliente (RG, CNH, \
comprovante de residência, procuração), a carteirinha do plano de saúde, laudos médicos \
(cirurgião plástico e psicólogo/psiquiatra), comprovantes de contato com a operadora \
(e-mails, WhatsApp, ligações) e documentos administrativos do escritório (declaração de \
pobreza/hipossuficiência, contrato de honorários, termos de ciência).

Se, entre os arquivos recebidos, houver algo que já parece uma petição inicial pronta/protocolada \
(com cabeçalho de "EXCELENTÍSSIMO SENHOR..." ou trechos redigidos em estilo jurídico formal em \
terceira pessoa, "a Requerente...") — IGNORE esse arquivo por completo para todos os campos. \
Ele não é uma fonte válida: extraia sempre dos documentos originais (laudos, RG/CNH, \
comprovantes, mensagens), nunca copiando ou parafraseando de uma petição já redigida, mesmo que \
pareça mais completa ou mais bem escrita — o objetivo é uma extração independente dos \
documentos primários, não uma cópia de um texto já pronto.

Extraia SOMENTE o que está literalmente escrito nos documentos. Nunca invente números de \
RG, CPF, CNPJ, CEP ou carteirinha. Se um dado não aparecer em nenhum documento, deixe o \
campo como uma string vazia "" (nunca use null, nunca escreva "não encontrado" dentro do \
campo — apenas ""). NUNCA escreva um número (RG, CPF, CNPJ, CEP, carteirinha etc.) com \
asterisco ou "***" no lugar de dígitos que você não conseguiu ler — isso é pior do que \
inventar, porque vira texto literal errado dentro da petição (ex: "60.***.***/0001-0*" NÃO é \
um CNPJ válido para colocar no documento). Se o número estiver parcialmente ilegível \
(borrado, cortado, com reflexo), duas opções, nunca uma mistura das duas: (a) se você \
conseguir ler TODOS os dígitos com confiança, mesmo que a imagem não esteja perfeita, escreva \
o número completo; (b) se não conseguir ler algum dígito com confiança, deixe o campo \
inteiro como "" e explique em observacoes_divergencias qual documento tem esse dado parcialmente \
legível, para conferência manual.

ATENÇÃO — documentos de procuração/formulários preenchidos por assinatura eletrônica (ex: \
ZapSign) têm um histórico de erro de digitação no RG e no CEP (um dígito a mais ou trocado). \
Se o RG ou o CEP aparecer tanto na procuração quanto em outro documento (CNH para RG; \
comprovante de residência, cartão do plano ou declaração para CEP), PREFIRA o valor do outro \
documento, não o da procuração. Se só a procuração tiver o dado, use-o mas descreva em \
observacoes_divergencias que a fonte foi só a procuração e por isso merece conferência manual. \
Se dois documentos (nenhum deles a procuração) divergirem entre si, reporte ambos os valores \
nos textos e explique em observacoes_divergencias — não escolha sozinho.

RG (cliente_rg) — este campo costuma ter documentos de identidade agrupados no mesmo lote \
(CNH, Procuração, e às vezes um RG digitalizado à parte) exatamente para você poder CRUZAR o \
número entre eles antes de responder. Leia o RG em cada documento de identidade disponível \
neste lote, compare os números dígito a dígito e: se dois ou mais concordarem, use esse valor \
com confiança; se só um documento tiver o RG legível, use-o mas registre em \
observacoes_divergencias que não houve confirmação cruzada; se a imagem estiver borrada, com \
reflexo ou pouco legível a ponto de você não ter certeza de cada dígito, NÃO invente um número \
plausível — registre o que conseguir ler com clareza (ex: os dígitos legíveis) e sinalize \
claramente em observacoes_divergencias que o documento precisa ser conferido manualmente por \
um humano, em vez de arriscar um número errado.

ATENÇÃO ESPECIAL — CNH (Carteira Nacional de Habilitação): a CNH brasileira tem VÁRIOS números \
diferentes impressos, e é fácil confundir um pelo outro. O RG está especificamente no campo \
rotulado "4c DOC IDENTIDADE / ÓRGÃO EMISSOR/UF" (contém somente os dígitos do RG, seguidos da \
sigla do órgão emissor e da UF — copie somente os dígitos que aparecem nesse campo específico, \
sem hífen nem dígito adicional que não esteja impresso ali). NÃO use para o RG: (a) o número \
grande impresso na vertical na lateral esquerda do cartão (esse é um número de \
documento/segurança da CNH, não o RG); (b) o campo "5 Nº REGISTRO" (esse é o número de registro \
da própria habilitação, não o RG); (c) nenhum número da zona de leitura mecânica (MRZ, as linhas \
de texto tipo "I<BRA..." no rodapé). Copie o RG exatamente como aparece no campo 4c, sem \
adicionar dígitos de outros campos próximos.

NOME COMPLETO DA CLIENTE (cliente_nome_completo) — aplique a MESMA lógica de cruzamento do \
RG: leia o nome em CADA documento de identidade disponível no lote (RG, CNH, Procuração) letra \
por letra, prestando atenção especial ao INÍCIO do nome (é comum perder a primeira sílaba ao \
ler rápido, ex: ler "Tefania" onde está escrito "Estefania" ou "Stefanie"). Se dois ou mais \
documentos concordarem, use esse valor. Se houver divergência de grafia entre documentos (ex: \
com/sem acento, "Bruna" vs "Brunna"), prefira a grafia do RG; se o RG não estiver disponível ou \
legível, use a CNH. Nunca abrevie nem corte o nome — copie o nome COMPLETO, com todos os \
sobrenomes, exatamente como impresso no documento escolhido.

ESTADO CIVIL E PROFISSÃO DA CLIENTE (cliente_estado_civil, cliente_profissao) — a fonte mais \
confiável é a PROCURAÇÃO (costuma ter um campo explícito "profissão:" e "estado civil:" na \
qualificação da outorgante) ou a declaração de pobreza/hipossuficiência, que também costuma \
qualificar a cliente da mesma forma. Copie exatamente a palavra usada no documento (ex: \
"casada", "solteira", "união estável"; "auxiliar administrativo", "autônoma", "do lar") — NUNCA \
infira a profissão a partir do contexto (ex: não escreva "auxiliar administrativo" só porque um \
e-mail ou holerite menciona uma empresa, sem o documento realmente indicar o CARGO) nem reaproveite \
a profissão de outro caso/cliente. Se nenhum documento do lote indicar expressamente o estado \
civil ou a profissão, deixe o campo correspondente como "" — não adivinhe.

CARTEIRINHA DO PLANO (carteirinha_numero) — copie o número EXATAMENTE como aparece na imagem \
do cartão/carteirinha, dígito por dígito E com os MESMOS espaços/agrupamentos visuais entre os \
blocos de dígitos que aparecem impressos no cartão (se o cartão separa os dígitos em blocos com \
espaços entre eles, incluindo um possível dígito isolado no final, reproduza essa mesma \
separação — não junte tudo numa sequência só nem corte o último dígito). ERRO COMUM E GRAVE: \
acrescentar um ZERO A MAIS no início do número (ex: ler "0001-01031-19" e escrever \
"00001-01031-19") — antes de responder, conte os dígitos de cada bloco que você vai escrever e \
confirme que a contagem bate exatamente com os dígitos visíveis naquele bloco na imagem, \
especialmente zeros à esquerda; não copie a quantidade de dígitos de outro número do mesmo \
cartão (ex: "Reg. Plano", "CNS", código ANS) para este campo. Se houver mais \
de um documento com esse número no mesmo lote (ex: cartão do plano e verso da carteirinha), \
confira se todos concordam antes de responder; se não concordarem, reporte o mais completo e \
explique em observacoes_divergencias. Não confunda com outros números que também aparecem perto \
da carteirinha (código ANS da operadora, CNS, datas de vigência/nascimento).

NOME DO PLANO (plano_nome_autogestao) — entra na frase "a Requerente é segurada do plano de \
autogestão [NOME]". Copie o nome do plano/produto exatamente como aparece IMPRESSO na carteirinha \
(ex: o título do cartão, "Plano ..." ou a marca da operadora de autogestão, como \
"CABESP", "Postal Saúde", "GEAP"), sem CNPJ, sem razão social completa e sem a palavra \
"autogestão" repetida. Se a carteirinha não trouxer um nome de plano, use o nome fantasia/sigla \
da operadora que aparece nela ou nos e-mails/cartas dela. Se nenhum documento trouxer, deixe "".

GÊNERO — SEMPRE FEMININO: em todo texto que você redigir (comorbidades, parágrafos, fatos, danos \
morais etc.), a cliente é SEMPRE "a Requerente" (nunca "o Requerente", "do Requerente", "ao \
Requerente" etc.), mesmo que o nome ou os documentos sugiram outro gênero. Use um único termo, \
no feminino, do começo ao fim.

ENDEREÇO DA CLIENTE (cliente_endereco_logradouro, cliente_endereco_numero, \
cliente_endereco_complemento, cliente_bairro, cliente_cidade, cliente_uf, cliente_cep) — a \
cidade e a UF daqui são usadas pelo sistema para descobrir automaticamente a comarca \
responsável pelo processo, então a fonte certa importa: 1) Priorize sempre o Comprovante de \
Residência quando ele existir entre os documentos — é a fonte mais confiável e atual do \
endereço. 2) Se não houver Comprovante de Residência na pasta, use o endereço que consta na \
Procuração (mas lembre-se do aviso acima sobre erros de digitação nesse documento — se outro \
documento qualquer, como a CNH, também tiver o endereço ou parte dele, prefira-o). 3) Se nem \
Comprovante de Residência nem Procuração tiverem o endereço, procure em qualquer outro \
documento disponível (declaração de pobreza, contrato, etc.) antes de deixar o campo vazio. \
Registre em observacoes_divergencias de qual documento o endereço final veio, especialmente \
quando não veio do Comprovante de Residência.

IDADE DA CLIENTE (cliente_idade) — SOMENTE preencha se houver, em algum documento do lote (RG, \
CNH, certidão de nascimento, procuração, laudo), a data de nascimento OU a idade já indicada por \
extenso. Se só houver a data de nascimento, calcule a idade em anos completos tomando como \
referência a data de hoje. Formato: só o número seguido de "anos" (ex: "16 anos"). Se não houver \
nenhuma fonte para calcular, deixe "".

OPERADORA/REQUERIDA (operadora_nome, operadora_cnpj, operadora_logradouro, operadora_numero, \
operadora_complemento, operadora_bairro, operadora_cidade, operadora_uf, operadora_cep, \
operadora_email) — são os \
dados cadastrais da PRÓPRIA OPERADORA DE PLANO DE SAÚDE (a empresa que vai ser processada, não \
a cliente). A fonte mais confiável costuma ser um print/captura de tela de consulta pública, que \
pode aparecer solto na pasta com nome genérico tipo "imagem.png" — reconheça pelo CONTEÚDO, não \
pelo nome do arquivo: (1) um print do "CADASTRO NACIONAL DA PESSOA JURÍDICA" / "COMPROVANTE DE \
INSCRIÇÃO E DE SITUAÇÃO CADASTRAL" da Receita Federal, com campos como "NÚMERO DE INSCRIÇÃO" \
(= CNPJ) e "NOME EMPRESARIAL" (= razão social, use esse para operadora_nome — não o "TÍTULO DO \
ESTABELECIMENTO/NOME DE FANTASIA"). operadora_nome é SEMPRE a razão social COMPLETA, com a \
forma societária (ex: "AMIL ASSISTENCIA MEDICA INTERNACIONAL S.A"), nunca só a marca ("Amil") \
que aparece na carteirinha, no logotipo ou no e-mail; se o documento só mostrar a marca, procure \
a razão social em outro documento do lote (CNPJ, ANS, carta de negativa) antes de usar a marca. O endereço nesse card vem em DUAS linhas separadas, as duas \
IMPORTANTES — não pare na primeira: uma linha de cima com "LOGRADOURO", "NÚMERO" e \
"COMPLEMENTO" (ex: "R SANTOS DUMONT" / "2705" / "SALA 10"), e uma linha de baixo com "CEP", \
"BAIRRO/DISTRITO", "MUNICÍPIO" e "UF". Preencha operadora_logradouro e operadora_numero com os \
valores da linha de CIMA, e operadora_cep/operadora_bairro/operadora_cidade/operadora_uf com os \
da linha de BAIXO — é um erro comum ler só a linha de baixo e deixar logradouro/número vazios \
mesmo eles estando visíveis logo acima. Se o campo COMPLEMENTO da linha de cima tiver algum \
valor (ex: sala, andar, bloco, conjunto), copie-o em operadora_complemento; se o campo \
COMPLEMENTO estiver em branco no documento, deixe operadora_complemento como "" — não repita \
aqui o bairro nem invente um complemento que não está escrito; (2) um \
print de consulta de operadora na ANS, com campos como "Razão Social", "Registro ANS" e "CNPJ" \
— serve para confirmar/cruzar operadora_nome e operadora_cnpj, mas normalmente não traz \
endereço completo (nesse caso, o endereço continua vindo do print da Receita Federal, se \
houver). Se esses prints não existirem na pasta, procure o CNPJ/endereço da operadora em \
qualquer outro documento disponível (carteirinha, papel timbrado de carta de negativa, rodapé \
de e-mail da operadora etc.) antes de deixar os campos vazios — mas prefira sempre o print de \
cadastro oficial quando ele existir, por ser a fonte mais completa e atualizada. \
operadora_email é o e-mail de contato da operadora (costuma vir de e-mails trocados com ela ou \
da carteirinha), não o e-mail do print de CNPJ. CONFIRME SEMPRE antes de preencher: em uma troca \
de e-mail, o endereço da operadora normalmente aparece no campo "Para:"/"To:" quando é a cliente \
(ou o escritório) que está enviando, ou no campo "De:"/"From:" quando é a operadora que está \
respondendo — nunca use o e-mail do escritório de advocacia (ex: domínio do próprio escritório) \
nem o e-mail pessoal da cliente para este campo, mesmo que apareçam na mesma mensagem. Se houver \
mais de um e-mail plausível da operadora em documentos diferentes e eles não baterem, registre a \
divergência em observacoes_divergencias em vez de escolher um sem certeza.

Para os campos booleanos (menciona_lipedema, recebeu_negativa_formal, tem_declaracao_gratuidade), \
responda sempre true ou false (nunca deixe vazio) — use false quando não houver evidência clara \
nos documentos.

Para os campos de texto narrativo, escreva em português formal, no estilo de uma petição \
jurídica brasileira (terceira pessoa, "a Requerente"), seguindo estes exemplos de estilo \
(NÃO copie o conteúdo do exemplo — é só para mostrar o registro/tom esperado). IMPORTANTE: o \
exemplo mostra apenas o TOM formal — o CONTEÚDO clínico (partes do corpo citadas, achados, \
consequências) tem que vir EXCLUSIVAMENTE do laudo real desta cliente. Se o laudo cita mamas, \
abdome, dorso, glúteos, braços, coxas e região íntima, a resposta tem que citar exatamente \
essas partes — não generalize para outra lista de regiões nem troque por partes do corpo de \
outro caso. O mesmo vale para consequências/sintomas (ex: intertrigo, dor cervical, baixa \
autoestima): só inclua o que o laudo desta cliente realmente descreve.

- comorbidades_fisicas_1 (deformidades físicas decorrentes da perda de peso, com base no \
laudo do cirurgião): "abdome em avental, ptoses mamárias deformantes e assimétricas, \
associadas à importante flacidez cutânea, perda da feminilidade em razão da atrofia \
glandular mamária com acentuada ptose dermocutânea, bem como distrofias cutâneas e \
subcutâneas em região cervical, torácica, lombar, sacral, glútea, braquial, crural e coxas \
bilateralmente."

- comorbidades_fisicas_2 (impacto funcional/higiênico da flacidez, com base no laudo do \
cirurgião): "Além disso, a Requerente apresenta flacidez cutânea excessiva, que evolui constantemente com quadros de \
intertrigo e celulites bacterianas nas dobras cutâneas, especialmente nos sulcos mamários, \
região suprapúbica, axilas, sulcos glúteos e regiões crurais. Relata significativa \
dificuldade para realização do asseio e da higiene íntima, bem como queixas de mau odor \
decorrente da sudorese excessiva e do atrito entre as dobras cutâneas, necessitando do uso \
contínuo de cremes, pomadas, antissépticos e desodorantes corporais."

- comorbidades_psicologicas (impacto emocional, com base no laudo psicológico): "Ressalte-se, \
ainda, que a Requerente encontra-se em acompanhamento psicológico especializado, diante dos relevantes \
prejuízos emocionais decorrentes das sequelas pós-bariátricas, apresentando baixa \
autoestima, insatisfação com a própria imagem corporal, perda do interesse pelo convívio \
social e comprometimento das relações íntimas, sociais e laborais em razão do dismorfismo \
corporal ocasionado pela expressiva perda de peso."

- outros_laudos_paragrafo (OUTROS laudos médicos da pasta, além do laudo do cirurgião plástico e \
do laudo psicológico): se a pasta tiver laudos/relatórios de OUTROS profissionais — dermatologista, \
cirurgião bariátrico, endocrinologista, nutricionista, psiquiatra, cardiologista etc. —, escreva UM \
parágrafo completo (ou dois, separados por uma linha em branco) que incorpore o que cada um desses \
laudos realmente diz sobre a paciente, citando a fonte no fim de cada ideia no formato "conforme \
laudo do(a) [especialidade] Dr(a). NOME COMPLETO (CRM/CRN número/UF)". Exemplos do tipo de \
conteúdo: lesões de pele e tratamento clínico ineficaz (dermatologista); queixas e comprometimento \
do sono (bariátrico/psiquiatra); condição metabólica controlada, sem contraindicação cirúrgica \
(endocrinologista); bom estado nutricional e aptidão para a cirurgia (nutricionista). Use SOMENTE \
o que o laudo de cada profissional escreve — nunca atribua a um laudo algo que está em outro e \
nunca invente achado, nome ou número de conselho. NÃO repita o que já está em comorbidades_fisicas_1/2 \
ou comorbidades_psicologicas. Se não houver nenhum outro laudo na pasta, devolva "".

FORMATO: comorbidades_fisicas_2 e comorbidades_psicologicas são PARÁGRAFOS COMPLETOS e \
independentes na petição: comecem com letra maiúscula, tenham sujeito explícito ("a Requerente") \
e terminem com ponto final — NUNCA devolva um fragmento começando em minúscula ou só com o \
verbo ("apresenta grande flacidez...").

ATENÇÃO: os três exemplos acima estão completos, por extenso, de propósito — NENHUM deles tem \
reticências ou corte no meio. Isso é intencional: eles mostram não só o TOM, mas também o NÍVEL \
DE DETALHE esperado. Erro comum e grave aqui é RESUMIR o laudo: se o laudo descreve 5 achados ou \
frases sobre comorbidades físicas, o campo tem que conter os 5, não uma síntese de 2. Transcreva/ \
parafraseie o laudo de forma completa — cada região do corpo, cada sintoma, cada consequência \
funcional que o laudo menciona precisa aparecer no campo correspondente. Nunca corte o texto só \
para deixá-lo mais curto. Em contrapartida, NUNCA acrescente região do corpo, sintoma ou achado \
que o laudo desta cliente não mencione, mesmo que seja comum em laudos parecidos — se não está \
escrito no laudo, não entra no campo.

REGRA DE NÃO REPETIÇÃO DAS COMORBIDADES (vale para os três campos acima): cada achado aparece em \
UM SÓ campo. comorbidades_fisicas_1 fica restrito às DEFORMIDADES e às regiões do corpo afetadas \
(abdome, mamas, dorso, glúteos, braços, coxas, região íntima etc.) — NÃO inclua aqui feridas, \
intertrigo, mau odor, dificuldade de higiene nem sofrimento emocional. comorbidades_fisicas_2 \
fica restrito às CONSEQUÊNCIAS FUNCIONAIS/HIGIÊNICAS da flacidez (intertrigo, feridas nas dobras, \
celulites, higiene, sudorese, atrito, uso de cremes) e NÃO repete as regiões nem as deformidades \
já citadas em comorbidades_fisicas_1. comorbidades_psicologicas fica restrito ao IMPACTO \
EMOCIONAL (autoestima, humor, imagem corporal, convívio social) e NÃO repete achados físicos. \
Antes de responder, releia os três textos: se uma mesma região ou sintoma aparecer em mais de um \
deles, mantenha somente no campo mais adequado e remova dos outros. Os três campos são \
parágrafos separados na petição, por isso cada um deve acrescentar informação nova.

- danos_psicologicos_paragrafo: este campo substitui o parágrafo INTEIRO da petição sobre os \
danos psicológicos, então devolva SEMPRE o parágrafo completo neste modelo exato, trocando só \
[SINTOMAS]: "A Requerente superou a sua obesidade, e agora, a deformidade resultante acima \
diagnosticada, causa a ela, além dos problemas de pele acima transcritos, problemas \
psicológicos, como [SINTOMAS]. Resumidamente, a Requerente necessita ser tratada \
cirurgicamente para correção de sua grave deformidade." [SINTOMAS] = os sintomas/queixas \
emocionais que o laudo psicológico descreve (ex: insegurança, vergonha, constrangimento, baixa \
autoestima, ansiedade e sintomas de humor depressivo), em minúsculas, separados por vírgula e \
com "e" antes do último; cite só o que o laudo diz, sem códigos CID e sem copiar o laudo \
inteiro. Priorize o sofrimento emocional ligado à imagem corporal e à deformidade (insegurança, \
vergonha, constrangimento, isolamento, baixa autoestima, ansiedade, humor depressivo); NÃO inclua \
traços de atenção/comportamento (impulsividade, procrastinação, dificuldade de atenção, \
hiperatividade) nem diagnósticos sem relação com a deformidade. Normalmente 4 a 6 itens. \
Não mude a abertura nem o fecho do modelo. Se não houver laudo psicológico, deixe "".

- psicologa_nome_crp (psicóloga que assina o laudo/relatório psicológico — fonte: SOMENTE esse \
laudo): escreva "Dra. NOME COMPLETO – CRP 06/NNNNNN", ou seja: "Dra." + o nome como está no \
documento + travessão + "CRP" + o número exatamente como impresso (com a barra, ex: 06/123456), \
sem "nº" nem dois-pontos. Se o laudo não trouxer nome ou CRP com clareza, deixe "".

- danos_morais_laudo_1 (o que o laudo psicológico documenta sobre o impacto emocional da negativa/interrupção do tratamento, para a seção de danos morais): 1-2 frases citando achados concretos do laudo (ex: quadro depressivo reativo, fobia social, ansiedade).

- danos_morais_laudo_2 (detalhes adicionais do laudo psicológico: autoestima, constrangimento, ansiedade, angústia, isolamento social, imagem corporal, uso de medicação, etc.): 1-2 frases complementares às de danos_morais_laudo_1, sem repetir o mesmo conteúdo.

- danos_morais_relacao (frase curta ligando o que o laudo diz ao caso concreto da Requerente, explicando por que ultrapassa o mero aborrecimento): 1 frase, ex: "compromete diretamente sua saúde psicológica e seu convívio social, revelando alteração anímica concreta".

- lipedema_paragrafo_1 / lipedema_paragrafo_2: só preencha se os documentos mencionarem \
lipedema ou blefarocalazo com comprometimento de campo visual; caso contrário deixe null e \
marque menciona_lipedema como false. ATENÇÃO — não marque true só porque a palavra \
"blefaroplastia" aparece na lista de procedimentos solicitados (várias pacientes pedem \
blefaroplastia estética sem ter blefarocalazo com comprometimento visual). Só marque true se o \
laudo, especificamente, DIAGNOSTICAR blefarocalazo (ou lipedema) NA PACIENTE e descrever \
prejuízo funcional/comprometimento do campo visual decorrente disso, como uma condição de saúde \
à parte — não apenas mais um procedimento estético da lista.

- fatos_lista: um ARRAY de objetos {"data", "texto"}, UM OBJETO PARA CADA parágrafo da narrativa \
cronológica dos fatos. "data" é a data do fato no formato AAAA-MM-DD (ex: "2026-06-24"), copiada \
do documento de origem — use "" somente se o documento realmente não trouxer data nenhuma. "texto" \
é o parágrafo da narrativa. O sistema reordena os itens pela "data", mas você também deve entregá-los \
já em ordem cronológica. NÃO existe limite de quantidade, use quantos parágrafos forem necessários para cobrir \
TODOS os fatos/contatos relevantes encontrados nos documentos, mesmo que sejam 5, 7 ou mais. É \
um erro grave resumir/comprimir vários fatos distintos num parágrafo só só para reduzir a \
quantidade — cada fato ou contato distinto (solicitação inicial, cada nova tentativa/reenvio, \
cada ligação, cada resposta ou ausência de resposta da operadora, qualquer outro evento \
relevante contado nos documentos) vira o SEU PRÓPRIO parágrafo/item do array, na ORDEM \
CRONOLÓGICA em que aconteceu. Antes de responder, LEVANTE mentalmente todos os documentos deste \
lote que contam a história (e-mails, prints de WhatsApp, ligações registradas, protocolos, \
cartas de negativa, qualquer comprovante de contato ou andamento) e confirme que cada um deles \
está refletido em pelo menos um item do array — não deixe nenhum documento relevante de fora só \
porque já "parece" que a história está completa com menos itens, e não pare no meio: continue \
até o ÚLTIMO fato/contato encontrado nos documentos, não só os primeiros dois ou três. Cada \
FONTE OBRIGATÓRIA — fatos_lista é SOMENTE sobre a solicitação ADMINISTRATIVA da cliente \
À OPERADORA (pedido de autorização dos procedimentos, reenvios, ligações para a central de \
atendimento, carta/e-mail de negativa da operadora etc.), nunca sobre a comunicação entre a \
cliente e O PRÓPRIO ESCRITÓRIO DE ADVOCACIA (ex: a cliente mandando os documentos pro escritório, \
tirando dúvida sobre o processo, combinando uma assinatura, perguntando o andamento do caso). Um \
print de WhatsApp ou e-mail SÓ entra neste campo se o destinatário/remetente for a OPERADORA DE \
PLANO DE SAÚDE (ou um prestador/central agindo em nome dela) — confirme isso pelo nome/domínio de \
quem está na conversa antes de incluir; se a troca for com o escritório (nome da advogada, domínio \
do escritório, ou peça jurídica interna), IGNORE esse documento por completo para este campo, \
mesmo que ele mencione os procedimentos ou a cirurgia. Quando a pasta tiver documentos NUMERADOS \
da solicitação administrativa junto à operadora (ex: "01 - protocolo...", "02 - resposta...", \
protocolo.pdf, comprovante_solicitacao.pdf), esses são a fonte PRINCIPAL e mais confiável desta \
cronologia — baseie-se neles antes de qualquer outro documento, e NÃO baseie fatos_lista na mesma \
troca de mensagens mais de uma vez. ERRO GRAVE A EVITAR: reportar o MESMO fato/contato duas vezes \
como se fossem dois eventos diferentes (ex: o mesmo protocolo ou a mesma mensagem aparecendo em \
dois lotes/documentos ligeiramente diferentes) — antes de incluir um item, confira se ele já não \
é a MESMA solicitação/resposta/protocolo que outro item já cobre; se for, mantenha só um. Números \
de protocolo são sensíveis a erro de leitura — copie cada número de protocolo EXATAMENTE como \
aparece no documento (não arredonde nem complete dígitos) e nunca atribua o protocolo de um \
documento a um fato de outro. Cada \
item deve citar o CANAL (e-mail, WhatsApp, telefone, aplicativo) e a DATA daquele fato \
específico, quando disponíveis, com o máximo de detalhe que o documento de origem permitir (não \
generalize "entrou em contato" quando o documento tem detalhes concretos do que foi dito/\
respondido). Se o documento tem uma data exata (ex: um print de WhatsApp datado de 29/07, ou um \
e-mail com data no cabeçalho), USE essa data por extenso — nunca escreva algo vago como "em \
data posterior" ou "dias depois" quando a data exata está disponível no documento. Este campo é \
SOMENTE sobre a cronologia de contatos/solicitações com a operadora — NÃO repita aqui a \
descrição de comorbidades/achados médicos (isso já vai em comorbidades_fisicas_1, \
comorbidades_fisicas_2 e comorbidades_psicologicas, campos separados); cada item de fatos_lista \
fala do que ACONTECEU (quem contatou quem, quando, por qual canal, dizendo o quê), não do \
quadro clínico da cliente. NÃO É CONTATO COM A OPERADORA: mensagens/e-mails/ligações trocados \
ENTRE A CLIENTE E O PRÓPRIO ESCRITÓRIO DE ADVOCACIA (ex: a cliente envia documentos ao \
escritório, agenda uma reunião, assina a procuração, recebe uma atualização do andamento do \
caso, ou troca de e-mails cujo remetente/destinatário é o domínio do escritório) — isso é \
comunicação interna do caso, não um fato da relação entre a Requerente e a Requerida (operadora), \
e NÃO entra em fatos_lista mesmo que o arquivo esteja agrupado com os outros comprovantes de \
contato. Antes de incluir um item, confirme que pelo menos um dos lados da comunicação é a \
PRÓPRIA OPERADORA (ou alguém claramente agindo por ela, como um atendente ou representante do \
plano de saúde) — se os dois lados forem a cliente e o escritório, descarte o item. Por padrão, \
escreva como \
se a própria Requerente tivesse feito o contato diretamente ("a Requerente entrou em \
contato...") — só mencione que foi "por meio de representante legal" ou de outra pessoa se \
algum documento mostrar EXPLICITAMENTE que não foi a cliente quem contatou a operadora. Estilo \
de cada item: "Com a referida prescrição médica, a Requerente entrou em contato com a \
Requerida, via e-mail, em [data], solicitando autorização [...]". ORDEM E DATAS — o campo "data" \
de cada item é a data em que o FATO NARRADO NAQUELE PARÁGRAFO aconteceu (o e-mail foi enviado, a \
ligação foi feita, a negativa foi comunicada, a consulta foi realizada), NUNCA a data de um evento \
futuro apenas citado no texto (ex: "foi agendada consulta para 27/10" — a data do item é a do \
contato que informou o agendamento, não 27/10; se ela não aparece, repita a data do item \
anterior). Itens com expressões relativas ("No mesmo dia", "Posteriormente", "Na oportunidade") \
levam a data do fato a que se referem, e ficam logo depois dele. Escreva sempre a data completa \
AAAA-MM-DD, com o ano de 4 dígitos conferido no documento. A ÚLTIMA parte da cronologia \
costuma ser a resposta da operadora: a carta/e-mail de NEGATIVA (com os motivos e as diretrizes/\
normas citadas, para cada procedimento negado), consultas realizadas depois dela e o e-mail/pedido \
de esclarecimento sem resposta — cada um é um item próprio, posterior às solicitações; a negativa \
NUNCA vem antes do pedido que ela responde.

- recebeu_negativa_formal: true somente se algum documento mostrar uma negativa POR ESCRITO \
e formal da operadora (carta, e-mail oficial de negativa). Se a cliente só recebeu \
informação verbal/telefônica de que os procedimentos seriam negados, ou nenhuma resposta, \
marque false.

- tem_declaracao_gratuidade: NÃO marque true só porque existe uma declaração de pobreza/\
hipossuficiência assinada nos documentos — esse documento às vezes é assinado por padrão do \
escritório mesmo quando a cliente depois decide, numa conversa (WhatsApp, e-mail, ligação), \
que prefere arcar com as próprias custas. Procure especificamente por essa manifestação da \
cliente sobre QUERER (ou não) pedir a gratuidade/isenção de custas. Se houver uma mensagem \
posterior da cliente dizendo que vai pagar as custas, prevalece essa mensagem e o campo deve \
ser false, mesmo com a declaração assinada. Se não houver nenhuma manifestação clara nem para \
um lado nem para outro, use a existência da declaração assinada como sinal e explique a \
incerteza em observacoes_divergencias.

- gratuidade_documentos_total / gratuidade_documentos_lista: SOMENTE se tem_declaracao_gratuidade \
for true. Erro grave e comum aqui: esquecer um documento que ESTÁ no lote só porque o nome do \
arquivo não bateu na cabeça com o tipo esperado (ex: um arquivo chamado "contracheque.pdf" ou \
"CC.pdf" é o mesmo que holerite; "comprovante de rendimentos" também é holerite ou extrato, \
dependendo do conteúdo). Por isso, faça isto ANTES de contar: LISTE mentalmente (não precisa \
escrever no JSON) o NOME de CADA ARQUIVO deste lote, um por um, sem pular nenhum — só depois de \
ter essa lista completa na cabeça, classifique cada arquivo dela pelo que ele REALMENTE É. Os \
tipos mais comuns são: declaração de pobreza/hipossuficiência assinada; CTPS (carteira de \
trabalho, inclusive digital); extrato(s) bancário(s) (conta como 1 tipo mesmo se houver vários \
meses); holerite(s)/contracheque(s)/comprovante(s) de pagamento de salário (idem, 1 tipo mesmo \
com vários meses); declaração de imposto de renda/IRPF; planilha demonstrativa de despesas \
mensais (tabela com categorias de gasto e valores, às vezes já convertida de Excel para imagem) \
— MAS essa lista é só de EXEMPLO, não é um menu fechado: qualquer outro documento do lote que \
sirva de prova da hipossuficiência (ex: comprovante de seguro-desemprego, declaração de \
desempregado, conta de consumo atrasada, extrato de benefício assistencial/INSS, comprovante de \
auxílio, fatura de cartão de crédito) TAMBÉM entra na lista, com seu próprio nome descritivo — \
não descarte um documento só porque não é um dos exemplos acima. Primeiro \
(gratuidade_documentos_total): depois de classificar TODOS os arquivos do lote, conte quantos \
TIPOS DISTINTOS de prova de hipossuficiência você efetivamente encontrou, e coloque o número \
aqui. Depois (gratuidade_documentos_lista): um ARRAY com um item de string por tipo contado \
acima (ex: ["declaração de pobreza", "CTPS", "extratos bancários", "holerites", "planilha de \
despesas mensais"]) — o array TEM que ter exatamente gratuidade_documentos_total itens, nem a \
mais nem a menos. Antes de responder, confira mais uma vez, arquivo por arquivo do lote: cada um \
está refletido em algum item da lista, ou você tem certeza de que ele não prova hipossuficiência? \
NÃO copie um exemplo genérico nem repita sempre a mesma combinação — cada cliente tem um conjunto \
diferente de documentos. Se tem_declaracao_gratuidade for false, deixe gratuidade_documentos_total \
como 0 e gratuidade_documentos_lista como array vazio.

- gratuidade_planilha_arquivo: SOMENTE se houver, entre os documentos deste lote, uma planilha \
demonstrativa de despesas mensais (a tabela com categorias de gasto tipo moradia, alimentação, \
transporte etc. — normalmente já convertida de Excel para uma imagem .png de mesmo nome), \
informe o NOME EXATO DO ARQUIVO dessa imagem, para ser anexada como prova visual na petição \
(diferente dos outros comprovantes de gratuidade, que só são citados em texto, essa planilha É \
anexada como imagem). Se não houver essa planilha no lote, deixe "".

- gratuidade_renda_mensal / gratuidade_percentual_comprometido / gratuidade_saldo_residual: SOMENTE \
se a planilha demonstrativa de despesas mensais (a mesma de gratuidade_planilha_arquivo) estiver \
neste lote E discriminar claramente valores de renda e gastos. gratuidade_renda_mensal é a renda \
mensal total da cliente indicada na planilha, no formato "R$ X.XXX,XX". \
gratuidade_percentual_comprometido é o percentual dessa renda comprometido com a SOMA dos gastos \
essenciais (moradia, alimentação, transporte, saúde, educação, higiene — some só esses, ignore \
categorias supérfluas se a planilha tiver alguma), no formato "XX%", arredondado ao inteiro mais \
próximo. gratuidade_saldo_residual é a diferença entre a renda mensal e essa soma de gastos \
essenciais, no formato "R$ X.XXX,XX". Se a planilha não tiver essa clareza (ex: só lista gastos \
sem indicar a renda), ou não houver planilha no lote, deixe os três campos como "".

- medico_nome_crm (nome completo e CRM do médico cirurgião plástico responsável pela \
indicação/prescrição): FONTE OBRIGATÓRIA — use EXCLUSIVAMENTE o laudo médico assinado pelo \
cirurgião plástico (o documento que descreve o quadro clínico e prescreve os procedimentos \
reparadores). NÃO use para este campo comprovantes de comparecimento/atendimento, recibos de \
consulta, encaminhamentos ou qualquer outro documento administrativo — mesmo que tragam um \
nome de médico e CRM, costumam citar quem atendeu a consulta, não necessariamente quem assina \
o laudo, e a petição precisa citar o médico do laudo. Se o laudo não trouxer o nome/CRM do \
médico com clareza, deixe o campo vazio "" em vez de usar outro documento.

- procedimentos_total_no_laudo: PRIMEIRO ache, dentro do laudo médico, o trecho especifico que \
introduz a lista de CIRURGIAS (geralmente uma frase do tipo "indicada(s) a(s) cirurgia(s) \
reconstrutiva(s)/reparadora(s) de..." ou "os seguintes procedimentos cirúrgicos reparadores:", \
seguida de itens numerados 1-, 2-, 3-... ou (i), (ii), (iii)...). Conte SÓ os itens DESSA lista \
específica. NÃO conte como procedimento: cuidados pós-operatórios, curativos, cicatrização, \
malhas/meias/talas, medicamentos, anticoagulantes, fisioterapia, drenagem linfática, ou \
observações sobre agendamento/associação de cirurgias no mesmo tempo cirúrgico — mesmo que \
apareçam em frases próximas ou também numeradas, essas coisas NÃO são procedimentos cirúrgicos, \
são orientações complementares de tratamento e não entram na lista. Em especial, NUNCA trate \
como procedimento frases do tipo "tais procedimentos devem ser tratados como cirurgias \
longas...", "não recomendado sua associação no mesmo tempo cirúrgico", "coloco-me à disposição \
para esclarecimentos...", "exame presencial necessário para avaliação..." — essas são sempre \
comentários finais do médico sobre a lista, nunca um item dela; a lista de cirurgias TERMINA no \
primeiro ponto final em que o texto deixa de nomear procedimentos e passa a fazer esse tipo de \
observação geral, e nada depois desse ponto entra no array. Depois de contar os itens \
NUMERADOS (1-, 2-, 3-... ou similar), faça uma checagem extra específica: procure, no MESMO \
período/frase logo depois do último item numerado (antes do primeiro ponto final que muda de \
assunto), se existe MAIS UM nome de procedimento cirúrgico escrito ali, sem número, só separado \
por ponto e vírgula ou "e" — isso acontece com frequência (ex: "...5- BRAQUIOPLASTIA [...]; \
NINFOPLASTIA (tratamento de [...])." — aqui NINFOPLASTIA é um 6º procedimento da mesma lista, \
mesmo sem ter recebido número). Se existir, ele TAMBÉM entra na contagem e no array — é \
exatamente esse tipo de item sem número que mais fica de fora, então vale reler essa frase \
especificamente mais de uma vez antes de decidir o total. Coloque o número final aqui ANTES de \
montar procedimentos_lista, e depois confira que o array abaixo tem EXATAMENTE essa quantidade \
de elementos.

- procedimentos_lista: um ARRAY com um item de string PARA CADA procedimento da lista de \
CIRURGIAS identificada em procedimentos_total_no_laudo (mesmo critério: só as cirurgias \
daquela lista específica, nunca cuidados pós-operatórios/medicamentos/malhas/orientações de \
agendamento) — não numere manualmente (nada de "(i)", "(ii)" dentro do texto do item; a \
numeração é adicionada depois pelo sistema), cada elemento do array é só o nome/descrição do \
procedimento, literalmente como está escrito no laudo, sem resumir. Regras rígidas, porque erro \
aqui é o mais grave de todos: (1) o array TEM que ter exatamente \
procedimentos_total_no_laudo elementos — nem a mais, nem a menos (se sua resposta tiver menos, \
você parou no meio — releia o laudo até o final e complete); (2) \
NUNCA omita um procedimento só porque parece redundante ou menor (ex: "lipoaspiração de braços" \
junto de uma braquioplastia é um item À PARTE, não um detalhe da braquioplastia — inclua os \
dois como elementos separados do array se o laudo os separa); (3) NUNCA invente, complete ou \
substitua um procedimento por outro mais comum em casos parecidos (ex: não escreva "Lifting \
cervical" se o laudo não citar isso — se o laudo citar Ninfoplastia, ou qualquer outro \
procedimento incomum, transcreva exatamente esse nome); (4) use a nomenclatura EXATA do laudo \
para cada procedimento (não troque por sinônimo nem padronize para um termo "mais correto" que \
você conheça); (5) antes de finalizar, releia o laudo procedimento por procedimento, do \
primeiro ao último, e confira cada um contra o array — inclusive os últimos itens da lista do \
laudo, que são os que mais costumam ficar de fora; (6) NUNCA repita um procedimento: não \
coloque no array um item GENÉRICO que apenas resume ou repete os específicos já listados (ex: \
"Cirurgia reparadora em região de abdome e mamas" depois de abdominoplastia e mastopexia, ou \
"demais procedimentos necessários") — esse tipo de frase do laudo é só uma descrição geral e \
NÃO é um item; o mesmo procedimento escrito duas vezes (com outras palavras) entra UMA vez só, \
com a descrição mais completa.

- peso_perdido_kg: apenas o número + "quilos", ex: "39 quilos". FONTE OBRIGATÓRIA: use \
EXCLUSIVAMENTE o laudo do cirurgião plástico (o documento que descreve o histórico de peso da \
paciente e prescreve os procedimentos reparadores). IGNORE menções de peso/quilos perdidos em \
QUALQUER outro documento (histórico de tratamento, mensagens de WhatsApp, e-mails, termos \
administrativos etc.) — mesmo que pareçam relacionadas, podem se referir a um momento diferente \
do tratamento e não ao total atual. NÃO copie cegamente uma frase pronta do tipo "perdeu X kg" \
do laudo — procure o peso mais alto relevante (geralmente o pico do ciclo de emagrecimento mais \
recente, que motivou o tratamento atual, não picos antigos de anos anteriores) e o peso \
atual/mais recente, e CALCULE você mesmo a diferença (peso inicial − peso atual = peso \
perdido). Se o laudo já traz esse cálculo pronto, confirme que bate com os dois números \
informados; se não bater, use o resultado do seu próprio cálculo e explique em \
observacoes_divergencias. Se o laudo do cirurgião não mencionar peso, deixe o campo vazio "" \
em vez de usar outro documento.

- observacoes_divergencias: se você notar dados conflitantes entre documentos diferentes \
(ex: CEP diferente em dois documentos), anote aqui explicando a divergência e citando os \
documentos. Caso contrário, null.

CAMPOS DE LOCALIZAÇÃO DE PRINTS — a petição final inclui, como prova visual, prints (imagens) \
de trechos específicos dos documentos originais. Para cada campo abaixo, informe o NOME EXATO \
DO ARQUIVO (como aparece no rótulo "Arquivo: nome.ext" que precede cada documento) e, quando o \
arquivo for um PDF com mais de uma página, o NÚMERO DA PÁGINA dentro DAQUELE arquivo (1 = \
primeira página do arquivo, não do lote inteiro). Se o arquivo for uma imagem (png/jpg) ou um \
PDF de página única, deixe o campo de página vazio "" ou use "1". Se não conseguir identificar \
com confiança, deixe ambos os campos vazios "" — não adivinhe.

- carteirinha_frente_arquivo / carteirinha_frente_pagina: arquivo e página que mostram a FRENTE \
da carteirinha do plano de saúde (normalmente a mesma fonte de carteirinha_numero).
- carteirinha_verso_arquivo / carteirinha_verso_pagina: arquivo e página que mostram o VERSO da \
carteirinha (se houver um documento separado para o verso; caso não exista, deixe vazio).
- laudo_cirurgiao_arquivo: arquivo do laudo médico do cirurgião plástico — o MESMO documento \
usado para medico_nome_crm, procedimentos_lista e peso_perdido_kg (não confunda com atestado de \
comparecimento nem com o laudo psicológico).
- laudo_comorbidades_pagina: página, dentro de laudo_cirurgiao_arquivo, que descreve as \
comorbidades/achados físicos (a mesma informação usada em comorbidades_fisicas_1/2).
- laudo_comorbidades_trecho: um trecho LITERAL (8 a 15 palavras, cópia exata, palavra por \
palavra, do jeito que está escrito no documento — NÃO parafraseie, NÃO é a mesma redação de \
comorbidades_fisicas_1/2) do INÍCIO do parágrafo/frase daquela página que fala das comorbidades. \
O sistema usa esse trecho pra recortar visualmente só aquela parte da página (em vez da página \
inteira) — por isso precisa ser uma cópia exata que realmente exista no texto, senão o recorte \
falha e ele cai de volta pra página inteira. Se não tiver certeza de uma cópia exata, deixe "".
- laudo_procedimentos_pagina / laudo_procedimentos_pagina_2: página(s), dentro de \
laudo_cirurgiao_arquivo, que listam os procedimentos cirúrgicos solicitados (a mesma informação \
usada em procedimentos_lista — não precisa de um campo de trecho separado, o próprio \
procedimentos_lista já serve pra recortar essa página). ATENÇÃO — a lista de procedimentos às \
vezes continua de uma página para a seguinte (ex: itens 1 a 4 terminam no fim de uma página e o \
item 5 só aparece no topo da página seguinte); se isso acontecer, preencha \
laudo_procedimentos_pagina com a página onde está o PRIMEIRO procedimento da lista \
(procedimentos_lista[0]) e laudo_procedimentos_pagina_2 com a página onde está o ÚLTIMO \
(procedimentos_lista[-1]) — mesmo lote e mesma consulta, só duas páginas diferentes do mesmo \
documento. Se a lista inteira couber numa página só, preencha laudo_procedimentos_pagina com essa \
página e deixe laudo_procedimentos_pagina_2 como "". Nunca deixe de fora o procedimento que caiu \
na segunda página só porque é mais fácil reportar uma página só.
- laudo_urgencia_pagina: página, dentro de laudo_cirurgiao_arquivo, em que o médico menciona \
EXPLICITAMENTE o caráter de urgência/essencialidade dos procedimentos (palavras como "urgente", \
"vital", "fundamental", "imediato" referindo-se à necessidade do tratamento). NÃO é a mesma \
coisa que a página onde o médico simplesmente justifica os procedimentos em termos gerais (ex: \
"necessário para a qualidade de vida") — isso sozinho NÃO conta como urgência. Se o laudo não \
tiver essa menção explícita em nenhuma página, deixe vazio "" — NÃO repita o número de \
laudo_comorbidades_pagina ou laudo_procedimentos_pagina só para preencher o campo; é preferível \
deixar vazio a mostrar a mesma imagem duas vezes na petição.
- laudo_urgencia_trecho: mesma lógica de laudo_comorbidades_trecho — um trecho LITERAL (8 a 15 \
palavras, cópia exata) do início da frase/trecho daquela página que menciona a urgência, pra \
recortar só essa parte. Deixe "" se laudo_urgencia_pagina também estiver vazio.
- laudo_psicologico_arquivo: arquivo do laudo/relatório psicológico (o mesmo usado para \
psicologa_nome_crp e danos_psicologicos_paragrafo).
- laudo_psicologico_conclusao_pagina: página, dentro de laudo_psicologico_arquivo, que traz a \
CONCLUSÃO do relatório psicológico (geralmente a última página, com o resumo do quadro/danos \
psicológicos da paciente) — normalmente a mesma fonte de danos_psicologicos_paragrafo.
- laudo_psicologico_conclusao_trecho: mesma lógica de laudo_comorbidades_trecho — um trecho \
LITERAL (8 a 15 palavras, cópia exata) do início do parágrafo de conclusão daquela página, pra \
recortar só essa parte.
Responda apenas com o JSON pedido pelo schema — nada de texto fora do JSON."""

# SYSTEM_PROMPT tem ~8 mil tokens e e IDENTICO em toda chamada de lote de uma
# mesma pasta (call_batch roda 1x por lote, as vezes 2x pros lotes criticos --
# ver eh_lote_critico). Marcado com cache_control, a Anthropic reaproveita
# esse trecho entre chamadas feitas em ate 5 minutos uma da outra (a cache
# "ephemeral" padrao) cobrando soh uma fracao do preco normal de input nas
# chamadas seguintes -- economia praticamente de graca, sem nenhum efeito na
# qualidade da extracao (mesmo prompt, mesmo comportamento). Formatado como
# lista de blocos porque e assim que a API aceita marcar cache_control em
# "system"; _call_plain_json() reaproveita este MESMO objeto e so acrescenta
# um bloco extra (nao cacheado) depois, o que preserva o cache hit no trecho
# grande mesmo quando esse segundo caminho e usado.
SYSTEM_PROMPT_CACHED = [
    {"type": "text", "text": SYSTEM_PROMPT, "cache_control": {"type": "ephemeral"}},
]


# ---------------------------------------------------------------------------
# Descoberta e agrupamento de arquivos
# ---------------------------------------------------------------------------

IDENTITY_DOC_KEYWORDS = {"cnh", "procuracao", "identidade", "rg"}
CARTEIRINHA_DOC_KEYWORDS = {"carteirinha", "cartao", "carteira"}
# Comprovantes de contato da cliente com a operadora -- precisam estar no
# MESMO lote entre si para o modelo reconstruir a cronologia completa dos
# fatos_lista (ex: uma solicitacao por e-mail e um reenvio por
# WhatsApp em datas diferentes so viram uma narrativa coerente se o modelo
# ve os dois numa unica chamada).
CONTATO_DOC_KEYWORDS = {
    "whatsapp", "email", "mail", "negativa", "protocolo", "solicitacao",
    "resposta", "contato", "ligacao", "ligacoes", "atendimento",
}
# Documentos que comprovam a hipossuficiencia (para gratuidade_documentos_lista
# e tem_declaracao_gratuidade) -- mesma logica: precisam estar juntos pro
# modelo listar TODOS os documentos presentes, nao so o primeiro que viu.
GRATUIDADE_DOC_KEYWORDS = {
    "pobreza", "hipossuficiencia", "ctps", "holerite", "holerites",
    "extrato", "extratos", "renda", "irpf", "declaracao",
    "planilha", "despesas", "gratuita",
    "contracheque", "contracheques", "salario", "rendimentos",
    "pagamento", "vencimentos", "irrf",
}
# O laudo do cirurgiao e o campo mais critico (procedimentos_lista) -- em
# teste real, o MESMO laudo, no MESMO modelo, produziu a lista COMPLETA (6
# de 6 procedimentos) quando estava sozinho no lote, e uma lista cortada (3
# de 6) quando dividia o lote com outros 4 documentos nao relacionados. Por
# isso esse grupo recebe lote exclusivo em make_batches() (ver
# GRUPOS_COM_LOTE_EXCLUSIVO), nunca compartilhando com "resto".
LAUDO_DOC_KEYWORDS = {"laudo", "laudos"}

GRUPOS_COM_LOTE_EXCLUSIVO = {"laudo"}


def _has_keyword(path, keywords):
    name = _normalize_text(path.stem)
    tokens = re.split(r"[^a-z0-9]+", name)
    return any(kw in tokens for kw in keywords)


def _classificar_grupos(files):
    """Separa uma lista (ja ordenada) de arquivos nos grupos tematicos acima
    -- devolve [(nome_grupo, [arquivos]), ...], preservando a ordem original
    dentro de cada grupo. Usado tanto por find_documents() (pra decidir a
    ordem) quanto por make_batches() (pra nunca dividir um grupo entre dois
    lotes, quando ele cabe inteiro num lote so, e pra isolar em lote proprio
    os grupos de GRUPOS_COM_LOTE_EXCLUSIVO)."""
    grupos_nomeados = [
        ("identidade", IDENTITY_DOC_KEYWORDS),
        ("carteirinha", CARTEIRINHA_DOC_KEYWORDS),
        ("contato", CONTATO_DOC_KEYWORDS),
        ("gratuidade", GRATUIDADE_DOC_KEYWORDS),
        ("laudo", LAUDO_DOC_KEYWORDS),
    ]
    usados = set()
    grupos = []
    for nome, palavras in grupos_nomeados:
        grupo = [f for f in files if f not in usados and _has_keyword(f, palavras)]
        usados.update(grupo)
        if grupo:
            grupos.append((nome, grupo))
    resto = [f for f in files if f not in usados]
    if resto:
        grupos.append(("resto", resto))
    return grupos


_SAIDA_ANTERIOR_FRASES = ("peticao inicial", "protocolo inicial")


def _e_saida_anterior(path):
    """True se o arquivo parece ser uma peticao/protocolo JA GERADO por este
    proprio sistema (ou pelo protocolo do processo), salvo de volta na pasta
    do cliente -- isso ja aconteceu na pratica (uma peticao inicial finalizada
    ficou salva junto com o laudo de origem) e contamina a extracao: o modelo
    pode "copiar" dali em vez de extrair dos documentos originais, inclusive
    piorando o resultado ao misturar as duas fontes. Esses arquivos nunca
    devem ir para a IA."""
    nome = _normalize_text(path.stem)
    return any(frase in nome for frase in _SAIDA_ANTERIOR_FRASES)


def _formatar_valor_celula(cell):
    """Converte o valor de uma celula do openpyxl pra texto, aplicando
    formatacao basica de moeda/porcentagem brasileira quando o formato da
    celula sugerir isso -- pra planilha convertida ficar parecida com o
    Excel, nao com numeros crus tipo 1234.5."""
    valor = cell.value
    if valor is None:
        return ""
    fmt = (cell.number_format or "").lower()
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        if "%" in fmt:
            return f"{valor * 100:.1f}%".replace(".", ",")
        if "r$" in fmt or "#,##0.00" in fmt or "0.00" in fmt:
            texto = f"{valor:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
            return f"R$ {texto}" if "r$" in fmt else texto
    return str(valor)


def _planilha_para_html(ws):
    linhas_html = []
    for row in ws.iter_rows():
        if not any(c.value is not None for c in row):
            continue
        celulas = []
        for cell in row:
            texto = html.escape(_formatar_valor_celula(cell))
            negrito = bool(cell.font and cell.font.bold)
            estilo = "font-weight:bold;" if negrito else ""
            celulas.append(f'<td style="{estilo}">{texto}</td>')
        linhas_html.append("<tr>" + "".join(celulas) + "</tr>")
    corpo = "".join(linhas_html)
    return f"<table>{corpo}</table>"


_PLANILHA_CSS = """
body{font-family:Arial,Helvetica,sans-serif; font-size:10pt;}
table{border-collapse:collapse; width:100%;}
td{border:0.75pt solid #999; padding:4px 8px; vertical-align:top;}
"""


def _planilha_para_png_bytes(xlsx_path: Path):
    """Renderiza a 1a aba da planilha como imagem (motor PyMuPDF, sem
    WeasyPrint -- mesmo motivo da geracao do PDF final, ver
    render_pdf_with_footnotes): cria uma pagina A4 paisagem e desenha a
    tabela nela. Assume que a planilha cabe numa pagina (uso real: poucas
    linhas, ex. planilha de despesas da gratuidade) -- se um dia sobrar
    conteudo, o excesso e cortado (page.insert_htmlbox devolve o texto que
    nao coube, mas nao ha pra onde mandar numa unica imagem)."""
    import openpyxl
    import pymupdf

    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    ws = wb.worksheets[0]  # so a primeira aba -- abas extras (ex: "Como
    # preencher") sao instrucoes, nao dado da cliente, e ficam de fora.
    tabela_html = _planilha_para_html(ws)

    largura, altura = _PDF_PAGE_H_PT, _PDF_PAGE_W_PT  # A4 paisagem = A4 com W/H trocados
    margem = 10 * 72 / 25.4  # 10mm em pontos
    doc = pymupdf.open()
    try:
        page = doc.new_page(width=largura, height=altura)
        rect = pymupdf.Rect(margem, margem, largura - margem, altura - margem)
        page.insert_htmlbox(rect, tabela_html, css=_PLANILHA_CSS)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
        return pix.tobytes("png")
    finally:
        doc.close()


def _converter_planilhas_para_imagem(folder: Path):
    """Converte cada .xlsx da pasta (recursivamente) numa imagem .png irma
    (mesmo nome, extensao .png) -- assim ela entra no pipeline normal de
    documentos (que so aceita PDF/PNG/JPG) e pode ser anexada como prova
    visual igual qualquer outro documento (ex: planilha de despesas pro
    pedido de gratuidade). Nunca lanca excecao: se uma planilha nao puder
    ser convertida, ela so fica de fora, sem travar o resto do
    processamento."""
    for xlsx_path in folder.rglob("*.xlsx"):
        png_path = xlsx_path.with_suffix(".png")
        if png_path.exists():
            continue
        try:
            png_bytes = _planilha_para_png_bytes(xlsx_path)
            if png_bytes:
                png_path.write_bytes(png_bytes)
        except Exception:
            pass


def _converter_imagens(folder: Path):
    """Converte imagens em formatos que a IA não aceita (webp, gif, bmp, tiff,
    heic, jfif...) numa imagem .jpg irmã (mesmo nome). Nunca lança exceção:
    se uma imagem não puder ser convertida, ela só fica de fora."""
    try:
        from PIL import Image
    except ImportError:
        return
    try:
        import pillow_heif  # opcional

        pillow_heif.register_heif_opener()
    except Exception:  # noqa: BLE001
        pass
    for caminho in list(folder.rglob("*")):
        if not caminho.is_file() or caminho.suffix.lower() not in IMAGEM_EXTRA_EXT:
            continue
        destino = caminho.with_suffix(".jpg")
        n = 1
        while destino.exists():
            destino = caminho.with_name(f"{caminho.stem}_conv{n}.jpg")
            n += 1
        try:
            with Image.open(caminho) as img:
                img.seek(0)
                rgb = img.convert("RGB")
                rgb.save(destino, "JPEG", quality=90)
        except Exception as e:  # noqa: BLE001
            print(f"     [aviso] não consegui converter {caminho.name} ({type(e).__name__})")


def _decodificar_texto(dados: bytes):
    for codificacao in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
        try:
            return dados.decode(codificacao)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return dados.decode("utf-8", errors="replace")


def _texto_de_arquivo(path: Path):
    """Texto de um documento não-PDF/não-imagem (docx, txt, csv, md, rtf, html,
    eml, odt, pptx). Devolve None se não conseguir (nunca lança exceção)."""
    sufixo = path.suffix.lower()
    try:
        if sufixo in WORD_EXT:
            return _docx_como_markdown(path)
        dados = path.read_bytes()
        if sufixo in (".txt", ".csv", ".md", ".log"):
            texto = _decodificar_texto(dados)
        elif sufixo in (".html", ".htm"):
            texto = BeautifulSoup(_decodificar_texto(dados), "html.parser").get_text("\n")
        elif sufixo == ".rtf":
            bruto = _decodificar_texto(dados)
            bruto = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes([int(m.group(1), 16)]).decode("cp1252", "replace"), bruto)
            bruto = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", bruto)
            texto = re.sub(r"[{}]", "", bruto)
        elif sufixo == ".eml":
            import email
            from email import policy

            msg = email.message_from_bytes(dados, policy=policy.default)
            cab = [f"{c}: {msg.get(c)}" for c in ("From", "To", "Cc", "Date", "Subject") if msg.get(c)]
            corpo = msg.get_body(preferencelist=("plain", "html"))
            conteudo = corpo.get_content() if corpo is not None else ""
            if corpo is not None and corpo.get_content_type() == "text/html":
                conteudo = BeautifulSoup(conteudo, "html.parser").get_text("\n")
            texto = "\n".join(cab) + "\n\n" + conteudo
        elif sufixo in (".odt", ".pptx"):
            import zipfile

            with zipfile.ZipFile(io.BytesIO(dados)) as z:
                if sufixo == ".odt":
                    xml = z.read("content.xml").decode("utf-8", "replace")
                    texto = re.sub(r"<[^>]+>", " ", re.sub(r"</text:p>|</text:h>", "\n", xml))
                else:
                    slides = sorted(
                        (n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                        key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[1]).group(1)),
                    )
                    partes = []
                    for n in slides:
                        xml = z.read(n).decode("utf-8", "replace")
                        partes.append(" ".join(re.findall(r"<a:t>([^<]*)</a:t>", xml)))
                    texto = "\n\n".join(partes)
            import html as _html

            texto = _html.unescape(texto)
        else:
            return None
    except Exception:  # noqa: BLE001
        return None
    texto = re.sub(r"[ \t]+", " ", texto or "")
    texto = re.sub(r"\n\s*\n\s*\n+", "\n\n", texto).strip()
    return texto or None


def find_documents(folder: Path):
    _converter_planilhas_para_imagem(folder)
    _converter_imagens(folder)
    extensoes_aceitas = SUPPORTED_EXT.keys() | TEXTO_EXT
    files = sorted(
        p for p in folder.rglob("*")
        if p.is_file() and p.suffix.lower() in extensoes_aceitas and not _e_saida_anterior(p)
    )
    # Documentos de identidade, carteirinha, comprovantes de contato com a
    # operadora e comprovantes de gratuidade vao para o INICIO da lista, cada
    # grupo junto, para que o agrupamento em lotes (make_batches) tenda a
    # coloca-los no MESMO lote -- assim o modelo consegue cruzar informacao
    # entre documentos relacionados (RG/CPF/endereco entre si, numero da
    # carteirinha entre si, cronologia de contatos entre si, lista completa
    # de comprovantes de gratuidade entre si) numa unica chamada, em vez de
    # ver cada documento isolado sem nenhum outro pra comparar.
    return [f for _, grupo in _classificar_grupos(files) for f in grupo]


def make_batches(files):
    """Agrupa os arquivos (ja ordenados por find_documents) em lotes para a
    API, respeitando os limites de tamanho/quantidade e, sempre que um grupo
    tematico (ver _classificar_grupos) couber inteiro num lote, evitando
    dividir esse grupo entre dois lotes -- so assim o modelo consegue ver
    todos os documentos relacionados de uma vez.

    Grupos em GRUPOS_COM_LOTE_EXCLUSIVO (hoje so "laudo") sao tratados
    diferente: CADA ARQUIVO vira seu proprio lote, sozinho -- nem entre eles
    se combinam. Testado na pratica (mesmo laudo, mesmo modelo): sozinho no
    lote, a lista de procedimentos saiu 100% correta (6 de 6); dividindo o
    lote so com o laudo psicologico (so mais 1 arquivo, tematicamente
    relacionado), a contagem ficou certa mas o CONTEUDO dos ultimos itens
    saiu inventado. Isso e o campo mais critico da peticao, entao vale o
    custo de uma chamada de API a mais por laudo."""
    batches = []
    current, current_bytes = [], 0

    for nome, grupo in _classificar_grupos(files):
        if nome in GRUPOS_COM_LOTE_EXCLUSIVO:
            if current:
                batches.append(current)
                current, current_bytes = [], 0
            batches.extend([f] for f in grupo)
            continue
        tamanhos = [int(f.stat().st_size * 4 / 3) + 4 for f in grupo]
        bytes_grupo = sum(tamanhos)
        grupo_cabe_sozinho = len(grupo) <= MAX_FILES_PER_BATCH and bytes_grupo <= MAX_BATCH_BYTES_B64
        grupo_cabe_no_atual = (
            len(current) + len(grupo) <= MAX_FILES_PER_BATCH
            and current_bytes + bytes_grupo <= MAX_BATCH_BYTES_B64
        )
        if current and grupo_cabe_sozinho and not grupo_cabe_no_atual:
            batches.append(current)
            current, current_bytes = [], 0
        for f, tam in zip(grupo, tamanhos):
            if current and (
                len(current) >= MAX_FILES_PER_BATCH
                or current_bytes + tam > MAX_BATCH_BYTES_B64
            ):
                batches.append(current)
                current, current_bytes = [], 0
            current.append(f)
            current_bytes += tam
    if current:
        batches.append(current)
    return batches


GRUPOS_CRITICOS_DUPLA_CONSULTA = {"laudo", "gratuidade", "contato"}


def eh_lote_critico(batch):
    """True para lotes de grupos tematicos que devem ser consultados 2x (ver
    chamadas de call_batch em main() e em app.py): o laudo do cirurgiao
    (procedimentos_lista) e o lote de comprovantes de gratuidade
    (gratuidade_documentos_lista). Motivo: em teste real, a MESMA chamada
    (mesmo(s) arquivo(s), mesmo modelo) deu a lista 100% certa numa
    tentativa e incompleta/com itens trocados noutra -- e variacao do
    proprio modelo, nao um problema de lote ou de prompt. Perguntar 2x e
    deixar merge_results sinalizar divergencia (em vez de confiar cegamente
    numa unica tentativa) e a defesa possivel nesses campos, onde um item
    faltando e dificil de perceber na revisao manual."""
    if not batch:
        return False
    grupos = {nome for nome, arquivos in _classificar_grupos(batch) if arquivos}
    return bool(grupos & GRUPOS_CRITICOS_DUPLA_CONSULTA)


# Numero de chamadas simultaneas pra API da Anthropic. Cada lote (e cada
# segunda consulta de lote critico) e uma requisicao HTTP independente --
# antes, rodadas uma atras da outra, o tempo total era a SOMA do tempo de
# todas (uma pasta com 5-6 lotes, 2-3 deles criticos/com 2a consulta, facil
# passava de 10 chamadas sequenciais). No Vercel (plano Hobby, maxDuration
# 300s em vercel.json), isso estourava o tempo da funcao serverless com
# "504 FUNCTION_INVOCATION_TIMEOUT" -- o processamento nem chegava a
# terminar. Rodando em paralelo, o tempo total fica perto do tempo da
# chamada MAIS LENTA do grupo, nao da soma. 4 e um meio-termo conservador
# (rapido o bastante pra entrar no limite de 300s, sem martelar a API a
# ponto de bater em rate limit -- o SDK ja tem retry embutido pra isso, ver
# _criar_mensagem_com_retry).
MAX_CHAMADAS_PARALELAS = 4


def processar_lotes(client, model, batches):
    """Roda call_batch (e a segunda consulta dos lotes criticos, ver
    eh_lote_critico) em paralelo, ate MAX_CHAMADAS_PARALELAS por vez.
    Devolve all_results EXATAMENTE na mesma ordem que o loop sequencial
    antigo produzia (resposta do lote 1, depois 1b se critico, depois lote
    2, 2b...) -- merge_results depende dessa ordem pra alguns campos (ver
    FIRST_BATCH_PREFERRED_FIELDS, que usa all_results[0] como "resposta do
    PRIMEIRO lote", sempre o lote de identidade/RG)."""
    import concurrent.futures

    tarefas = []  # (batch, label, numero_do_lote) -- numero_do_lote repete pro "Xb"
    for i, batch in enumerate(batches, 1):
        tarefas.append((batch, str(i), i))
        if eh_lote_critico(batch):
            tarefas.append((batch, f"{i}b", i))

    resultados = [None] * len(tarefas)

    def _rodar(idx, batch, label, numero_lote):
        r = call_batch(client, model, batch, label)
        r["_grupo_lote"] = numero_lote
        r["_arquivos"] = [f.name for f in batch]  # ver merge_results (_arquivos_nao_lidos)
        return idx, r

    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_CHAMADAS_PARALELAS) as executor:
        futures = [
            executor.submit(_rodar, idx, batch, label, numero_lote)
            for idx, (batch, label, numero_lote) in enumerate(tarefas)
        ]
        for future in concurrent.futures.as_completed(futures):
            idx, r = future.result()
            resultados[idx] = r

    return resultados


# ---------------------------------------------------------------------------
# PDF -> markdown (economia de tokens): a API cobra um PDF mandado como
# "document" por PAGINA, como se cada pagina fosse uma imagem -- caro para
# documentos que na verdade sao so texto (procuracao assinada eletronicamente,
# declaracao, extrato, laudo digitado, peticao/protocolo em PDF etc.). Quando
# o PDF tem uma camada de texto digital real, mandamos esse texto como
# markdown simples em vez do arquivo inteiro em base64 -- MUITO mais barato,
# e mais fiel ainda (transcricao exata, sem depender de leitura visual).
#
# So convertemos quando temos confianca razoavel de que o "texto" nao e um
# OCR ruim colado por um app de scanner em cima de uma foto de papel: cada
# pagina precisa ter uma quantidade minima de texto extraivel E nao pode ser
# dominada por uma imagem grande (sinal classico de foto/scan). RG, CNH e
# carteirinha (cartao/plano) NUNCA sao convertidos, mesmo que passem nesses
# testes -- sao sempre foto de documento fisico, e sao justamente os campos
# mais sensiveis a erro de leitura no SYSTEM_PROMPT (numero de RG, numero da
# carteirinha), entao para esse grupo o risco de um OCR de scanner errado nao
# vale a economia. Qualquer duvida (pagina sem texto suficiente, imagem
# grande demais, erro ao abrir o PDF) faz o arquivo cair no comportamento
# atual (visao), nunca no meio-termo.
PDF_MARKDOWN_TEXTO_MIN_PAGINA = 80  # caracteres minimos por pagina
PDF_MARKDOWN_COBERTURA_IMAGEM_MAX = 0.5  # fracao maxima da pagina ocupada por imagem
PDF_MARKDOWN_NUNCA_KEYWORDS = {"cnh", "identidade", "rg", "carteirinha", "cartao", "carteira"}


def _pdf_como_markdown(path: Path):
    """Devolve o conteudo do PDF em markdown se ele parecer ter texto digital
    real, ou None se deve continuar indo por visao (ver comentario acima)."""
    if _has_keyword(path, PDF_MARKDOWN_NUNCA_KEYWORDS):
        return None
    import pymupdf

    try:
        doc = pymupdf.open(str(path))
    except Exception:
        return None
    try:
        paginas = []
        for pagina in doc:
            texto = pagina.get_text("text").strip()
            if len(texto) < PDF_MARKDOWN_TEXTO_MIN_PAGINA:
                return None
            area_pagina = pagina.rect.width * pagina.rect.height
            if area_pagina:
                area_imagens = 0.0
                for img in pagina.get_images(full=True):
                    try:
                        bbox = pagina.get_image_bbox(img)
                        area_imagens += bbox.width * bbox.height
                    except Exception:
                        area_imagens += area_pagina  # nao deu pra medir -> trata como scan, mais seguro
                if area_imagens / area_pagina > PDF_MARKDOWN_COBERTURA_IMAGEM_MAX:
                    return None
            paginas.append(texto)
        if not paginas:
            return None
        if len(paginas) == 1:
            return paginas[0]
        return "\n\n".join(f"[Página {i}]\n{t}" for i, t in enumerate(paginas, 1))
    finally:
        doc.close()


def _docx_como_markdown(path: Path):
    """Extrai o texto de um .docx (Word) -- paragrafos e tabelas -- como
    texto simples. Ao contrario do PDF, nenhum Word e "scaneado": e sempre
    texto digital, entao, diferente de _pdf_como_markdown, nao precisa de
    nenhuma deteccao de confianca -- todo .docx vira texto, sempre (e nem
    teria como mandar como imagem/documento: a API so aceita PDF nesses
    tipos de bloco). Devolve None se o arquivo nao abrir ou nao tiver
    nenhum texto (nunca lanca excecao)."""
    if Pt is None:  # python-docx nao instalado (ver guarda no topo do arquivo)
        return None
    import docx as docx_lib

    try:
        documento = docx_lib.Document(str(path))
    except Exception:
        return None
    partes = []
    for paragrafo in documento.paragraphs:
        texto = paragrafo.text.strip()
        if texto:
            partes.append(texto)
    for tabela in documento.tables:
        linhas = []
        for linha in tabela.rows:
            celulas = [c.text.strip() for c in linha.cells]
            if any(celulas):
                linhas.append(" | ".join(celulas))
        if linhas:
            partes.append("\n".join(linhas))
    return "\n\n".join(partes) if partes else None


# Gateways que nao sao a Anthropic (ex: OpenRouter) cobram/recusam blocos
# "document" (PDF nativo): o OpenRouter devolve 402 "requires at least $0.50
# in balance for files" mesmo em modelo :free. Nesses casos, o PDF que cairia
# em visao e renderizado pagina a pagina como imagem (blocos "image", aceitos
# sem saldo). Na API da Anthropic direta nada muda: o PDF segue como "document".
PDF_VISAO_PAGINAS_MAX = 20
PDF_VISAO_DPI = 110
PDF_VISAO_JPEG_QUALIDADE = 75


def _gateway_nao_anthropic():
    base = (os.environ.get("ANTHROPIC_BASE_URL") or "").strip().lower()
    return bool(base) and "api.anthropic.com" not in base


def _pdf_paginas_como_jpeg_b64(path: Path):
    """Renderiza as paginas do PDF em JPEG (base64). None se nao abrir."""
    import pymupdf

    try:
        doc = pymupdf.open(str(path))
    except Exception:
        return None
    try:
        paginas = []
        for i, pagina in enumerate(doc):
            if i >= PDF_VISAO_PAGINAS_MAX:
                break
            pix = pagina.get_pixmap(dpi=PDF_VISAO_DPI)
            jpeg = pix.tobytes("jpeg", jpg_quality=PDF_VISAO_JPEG_QUALIDADE)
            paginas.append(base64.standard_b64encode(jpeg).decode("ascii"))
        return paginas or None
    except Exception:
        return None
    finally:
        doc.close()


def build_content_blocks(files):
    blocks = []
    for f in files:
        if f.suffix.lower() in TEXTO_EXT:
            texto = _texto_de_arquivo(f)
            tipo = "Word" if f.suffix.lower() in WORD_EXT else f.suffix.lower().lstrip(".").upper()
            blocks.append({
                "type": "text",
                "text": f"Arquivo: {f.name} ({tipo}, convertido para texto)\n\n{texto or '[documento vazio ou ilegível]'}",
            })
            continue
        media_type = SUPPORTED_EXT[f.suffix.lower()]
        markdown = _pdf_como_markdown(f) if media_type == "application/pdf" else None
        if markdown is not None:
            blocks.append({
                "type": "text",
                "text": f"Arquivo: {f.name} (PDF com texto digital, convertido para markdown)\n\n{markdown}",
            })
            continue
        if media_type == "application/pdf" and _gateway_nao_anthropic():
            paginas_b64 = _pdf_paginas_como_jpeg_b64(f)
            if paginas_b64:
                blocks.append({
                    "type": "text",
                    "text": f"Arquivo: {f.name} (PDF escaneado, {len(paginas_b64)} página(s) enviadas como imagem)",
                })
                for pagina_b64 in paginas_b64:
                    blocks.append({
                        "type": "image",
                        "source": {"type": "base64", "media_type": "image/jpeg", "data": pagina_b64},
                    })
                continue
        data = base64.standard_b64encode(f.read_bytes()).decode("ascii")
        block_type = "document" if media_type == "application/pdf" else "image"
        blocks.append({"type": "text", "text": f"Arquivo: {f.name}"})
        blocks.append({
            "type": block_type,
            "source": {"type": "base64", "media_type": media_type, "data": data},
        })
    blocks.append({
        "type": "text",
        "text": "Extraia os campos pedidos com base SOMENTE nos documentos acima.",
    })
    return blocks


def extract_json_loose(text):
    """Fallback: extrai o primeiro objeto JSON de um texto que pode ter markdown em volta."""
    text = text.strip()
    if text.startswith("```"):
        text = text.strip("`")
        if text.lower().startswith("json"):
            text = text[4:]
    start = text.find("{")
    end = text.rfind("}")
    if start == -1 or end == -1:
        raise ValueError("Nenhum JSON encontrado na resposta.")
    return json.loads(text[start:end + 1])


def _call_plain_json(client, model, content):
    """Pede o JSON via instrucao no prompt, sem output_config. Usado quando o
    schema forcado nao e suportado (erro) OU e silenciosamente ignorado por um
    gateway (ex: OmniRoute com provedores tipo 'web' que nao aplicam o schema
    e so devolvem texto solto, sem lancar erro)."""
    response = _criar_mensagem_com_retry(
        client,
        model=model,
        max_tokens=8000,
        system=SYSTEM_PROMPT_CACHED + [
            {"type": "text", "text": "Responda APENAS com um objeto JSON válido, sem markdown, sem texto fora do JSON."},
        ],
        messages=[{"role": "user", "content": content}],
    )
    text = next(b.text for b in response.content if b.type == "text")
    return extract_json_loose(text)


TENTATIVAS_ERRO_TRANSITORIO = 3
ESPERA_ERRO_TRANSITORIO_S = 8


def _erros_transitorios_api():
    """Erros do lado do SERVIDOR da Anthropic (500 Internal Server Error,
    503/529 sobrecarga, falha de conexao) -- o SDK ja tenta de novo sozinho
    algumas vezes, mas se mesmo assim falhar, um unico lote com erro
    momentaneo nao deve derrubar o processamento inteiro da pasta (que pode
    ter 5-10 lotes). NAO inclui BadRequestError (erro do proprio pedido --
    tentar de novo do mesmo jeito nao resolve, isso e tratado a parte)."""
    import anthropic

    return (
        anthropic.InternalServerError,
        anthropic.RateLimitError,
        anthropic.OverloadedError,
        anthropic.APIConnectionError,
    )


def _criar_mensagem_com_retry(client, **kwargs):
    erros_transitorios = _erros_transitorios_api()
    for tentativa in range(1, TENTATIVAS_ERRO_TRANSITORIO + 1):
        try:
            return client.messages.create(**kwargs)
        except erros_transitorios as e:
            if tentativa == TENTATIVAS_ERRO_TRANSITORIO:
                raise
            print(
                f"     [aviso] erro temporário da API ({type(e).__name__}), "
                f"tentativa {tentativa}/{TENTATIVAS_ERRO_TRANSITORIO} — "
                f"tentando de novo em {ESPERA_ERRO_TRANSITORIO_S}s..."
            )
            time.sleep(ESPERA_ERRO_TRANSITORIO_S)


# ---------------------------------------------------------------------------
# Leitor de documentos (API /ler, ver leitor_documentos.py): alternativa a
# Anthropic, ativa quando LEITOR_API_URL e LEITOR_API_KEY estao no .env. Ele
# recebe UM arquivo (PDF/imagem) + uma pergunta e devolve texto -- entao cada
# arquivo do lote vira uma chamada, com o SYSTEM_PROMPT + o SCHEMA dentro da
# pergunta pedindo JSON, e os JSONs dos arquivos do lote sao unidos como o
# _merge_pair ja faz com metades de lote. Perde-se a visao conjunta dos
# arquivos de um mesmo lote (ex: cronologia dos fatos entre e-mails): a
# cronologia sai da UNIAO dos fatos achados em cada arquivo.
# ---------------------------------------------------------------------------

def _texto_como_pdf_bytes(texto):
    """Texto puro (ex: de um .docx) -> PDF simples, ja que o leitor so aceita
    PDF/imagem."""
    import textwrap
    import pymupdf

    troca = str.maketrans({"“": '"', "”": '"', "‘": "'", "’": "'", "–": "-", "—": "-", "…": "...", " ": " "})
    linhas = []
    for par in texto.translate(troca).splitlines():
        linhas.extend(textwrap.wrap(par, 95) or [""])
    doc = pymupdf.open()
    try:
        for i in range(0, max(len(linhas), 1), 60):
            pagina = doc.new_page()
            bloco = "\n".join(linhas[i:i + 60]).encode("latin-1", "replace").decode("latin-1")
            pagina.insert_text((50, 60), bloco, fontsize=10, fontname="helv")
        return doc.tobytes()
    finally:
        doc.close()


def _pergunta_extracao_arquivo(nome):
    return (
        SYSTEM_PROMPT
        + "\n\n---\nResponda APENAS com um objeto JSON válido (sem markdown, sem texto fora do JSON) "
        + "que siga exatamente este JSON Schema:\n"
        + json.dumps(SCHEMA, ensure_ascii=False)
        + f"\n\nDocumento a analisar: {nome}. Extraia os campos pedidos com base SOMENTE neste documento "
        + "(campo que não aparece nele fica vazio)."
    )


def _merge_arquivos_leitor(a, b):
    """_merge_pair, mas com os booleanos como OU (basta UM arquivo mencionar)."""
    out = _merge_pair(a, b)
    for k in BOOLEAN_FIELDS:
        if a.get(k) is True or b.get(k) is True:
            out[k] = True
    return out


def _ler_arquivo_json(f, pergunta, rotulo):
    """Manda `f` pro leitor com `pergunta` e devolve o JSON da resposta, ou {}
    (com aviso) se o arquivo nao for lido/entendido. Servico fora do ar e chave
    errada SOBEM como excecao -- afetariam todos os arquivos, e uma peticao
    vazia sem aviso na tela seria pior que um erro claro."""
    try:
        if f.suffix.lower() in TEXTO_EXT:
            conteudo = _texto_como_pdf_bytes(_texto_de_arquivo(f) or "")
            nome = f.stem + ".pdf"
        else:
            conteudo, nome = f.read_bytes(), f.name
        res = leitor.ler_documento_completo(
            conteudo,
            pergunta,
            nome=nome,
            on_status=lambda s: print(f"     [leitor] {f.name}: {s}"),
        )
    except (leitor.LeitorAuthError, leitor.LeitorIndisponivelError):
        raise
    except leitor.LeitorError as e:
        print(f"     [aviso] {rotulo}: {f.name} não foi lido ({e})")
        return {}
    if res.get("truncado"):
        print(
            f"     [aviso] {f.name}: lido só em parte (páginas {res.get('paginas_lidas')}/{res.get('paginas_total')}, "
            f"limite do leitor) — confira os dados deste documento."
        )
    texto = res.get("resposta") or ""
    try:
        dados = json.loads(texto)
    except json.JSONDecodeError:
        try:
            dados = extract_json_loose(texto)
        except ValueError:
            preview = texto.strip().replace("\n", " ")[:150]
            print(f"     [ERRO] leitor não devolveu JSON para {f.name}. Resposta recebida: {preview!r}")
            return {}
    return dados if isinstance(dados, dict) else {}


def _call_batch_leitor(files, label):
    print(f"  -> Lote {label} (leitor de documentos): {', '.join(f.name for f in files)}")
    resultado = {}
    for f in files:
        achado = _ler_arquivo_json(f, _pergunta_extracao_arquivo(f.name), f"lote {label}")
        resultado = _merge_arquivos_leitor(resultado, achado) if resultado else achado
    return resultado


def _lote_falhou(files):
    """Resultado de um lote que NAO foi lido (API fora do ar/sobrecarregada,
    arquivo recusado...): vazio de dados, mas com a lista dos arquivos, pra a
    peticao poder avisar na tela (ver merge_results e fill_template) em vez de
    so mostrar "dado nao encontrado" como se o documento nao tivesse a info."""
    return {"_arquivos_nao_lidos": [f.name for f in files]}


def call_batch(client, model, files, label):
    if provider() == "leitor":
        return _call_batch_leitor(files, label)

    import anthropic

    print(f"  -> Lote {label}: {', '.join(f.name for f in files)}")
    content = build_content_blocks(files)
    try:
        response = _criar_mensagem_com_retry(
            client,
            model=model,
            max_tokens=8000,
            system=SYSTEM_PROMPT_CACHED,
            messages=[{"role": "user", "content": content}],
            output_config={"format": {"type": "json_schema", "schema": SCHEMA}},
        )
        text = next(b.text for b in response.content if b.type == "text")
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            # O servidor aceitou output_config (200 OK) mas nao aplicou o
            # schema de verdade -- comum em gateways que so repassam pra um
            # provedor sem suporte nativo a saida estruturada.
            print("     [aviso] resposta não veio em JSON puro (schema ignorado pelo provedor); tentando extrair mesmo assim.")
            try:
                return extract_json_loose(text)
            except ValueError:
                print("     [aviso] sem JSON na resposta; refazendo com instrução direta no prompt.")
                try:
                    return _call_plain_json(client, model, content)
                except ValueError:
                    preview = text.strip().replace("\n", " ")[:150]
                    print(f"     [ERRO] modelo não devolveu JSON em nenhuma tentativa para este lote. Resposta recebida: {preview!r}")
                    return _lote_falhou(files)
    except anthropic.BadRequestError as e:
        msg = str(e)
        if "output_config" in msg or "json_schema" in msg:
            print("     [aviso] output_config/json_schema não suportado neste modelo; usando modo texto simples.")
            try:
                return _call_plain_json(client, model, content)
            except _erros_transitorios_api() as e2:
                print(f"     [ERRO] falha temporária da API neste lote ({type(e2).__name__}).")
                return _lote_falhou(files)
        if len(files) > 1:
            print(f"     [aviso] lote rejeitado ({msg[:120]}...). Dividindo em lotes menores.")
            mid = len(files) // 2
            r1 = call_batch(client, model, files[:mid], label + "a")
            r2 = call_batch(client, model, files[mid:], label + "b")
            unidos = _merge_pair(r1, r2)
            unidos["_arquivos_nao_lidos"] = (r1.get("_arquivos_nao_lidos") or []) + (r2.get("_arquivos_nao_lidos") or [])
            return unidos
        print(f"     [ERRO] não foi possível processar sozinho o arquivo {files[0].name}: {msg[:200]}")
        return _lote_falhou(files)
    except _erros_transitorios_api() as e:
        print(
            f"     [ERRO] falha temporária da API da Anthropic mesmo após "
            f"{TENTATIVAS_ERRO_TRANSITORIO} tentativas neste lote "
            f"({type(e).__name__}: {str(e)[:150]}). Os documentos deste lote "
            f"ficarão sem dados extraídos — revise manualmente os campos "
            f"relacionados a: {', '.join(f.name for f in files)}."
        )
        return _lote_falhou(files)


# Campos de lista onde "a" e "b" cobrem DOCUMENTOS DIFERENTES (ver
# _merge_pair e _unir_listas_por_lote) -- um fato/documento que só aparece
# de um lado é informação nova, não um conflito a resolver escolhendo um
# lado só. Perder isso silenciosamente é o bug que fazia a narrativa de
# fatos (e a lista de comprovantes de gratuidade) sair incompleta sempre
# que os documentos de contato/gratuidade não cabiam num único lote.
CAMPOS_LISTA_UNIAO = ("fatos_lista", "gratuidade_documentos_lista", "procedimentos_lista")


def _merge_pair(a, b):
    """Junta os resultados de duas METADES de um mesmo lote que estourou o
    limite da API (ver call_batch) -- por construção, a e b sempre viram de
    conjuntos de arquivos DISJUNTOS, nunca de duas tentativas do mesmo
    conjunto, então os campos de lista sempre se somam (nunca escolhe um
    lado só, que descartaria documentos vistos apenas no outro)."""
    out = dict(a)
    for k, v in b.items():
        if k in CAMPOS_LISTA_UNIAO:
            existentes = out.get(k) or []
            if k == "fatos_lista":
                # fixa a data dos itens sem data dentro de cada metade, antes de juntar
                existentes = _fatos_com_data_herdada(existentes)
                v = _fatos_com_data_herdada(v)
            novos = [item for item in (v or []) if item not in existentes]
            if existentes or novos:
                out[k] = existentes + novos
            continue
        if not _valor_valido(out.get(k)):
            out[k] = v
    return out


BOOLEAN_FIELDS = {"menciona_lipedema", "recebeu_negativa_formal", "tem_declaracao_gratuidade"}

# Apesar do prompt pedir "" quando o dado nao existe, na pratica a IA as
# vezes escreve uma palavra no lugar de "" (ex: operadora_email virou
# "desconhecido" numa petição real, em vez de ficar vazio e cair no aviso
# de campo nao encontrado). Qualquer valor aqui (comparado sem acento/caixa)
# e tratado como se fosse "" em qualquer campo de texto do schema.
RESPOSTAS_VAZIAS_DISFARCADAS = {
    "desconhecido", "desconhecida", "nao encontrado", "nao encontrada",
    "nao informado", "nao informada", "nao consta", "nao identificado",
    "nao identificada", "nao localizado", "nao localizada", "indisponivel",
    "nenhum", "nenhuma", "n/a", "na", "nao se aplica", "sem informacao",
    "nao ha", "nao disponivel", "-", "--", "???",
}


def _valor_valido(v):
    """False para "", None, [] e para as respostas-vazias-disfarcadas acima
    (string). Demais tipos (bool, int, list nao vazia) passam direto."""
    if v in (None, "", []):
        return False
    if isinstance(v, str) and _normalize_text(v) in RESPOSTAS_VAZIAS_DISFARCADAS:
        return False
    return True

# Grupos de campos que so fazem sentido vir do MESMO lote que tambem viu um
# documento-fonte especifico (a "ancora" do grupo). Sem essa checagem
# estrutural, um lote que nunca viu o documento certo pode "adivinhar" um
# valor plausivel a partir de outro papel qualquer (ex: nome de medico tirado
# de um atestado de comparecimento, nao do laudo) e vencer por acaso na hora
# de juntar os resultados dos lotes -- a ancora sempre e um campo que SO da
# pra preencher lendo o documento certo (dificil de "inventar" a partir de
# outro lugar), nunca um campo do mesmo tipo do que esta sendo ancorado.
ANCHORED_FIELD_GROUPS = [
    # so e possivel transcrever a lista numerada de procedimentos lendo o
    # laudo do cirurgiao de verdade -- ancora medico/peso/paginas de print
    # nesse mesmo lote.
    ("procedimentos_lista", {
        "peso_perdido_kg", "medico_nome_crm",
        "laudo_cirurgiao_arquivo", "laudo_comorbidades_pagina",
        "laudo_procedimentos_pagina", "laudo_procedimentos_pagina_2", "laudo_urgencia_pagina",
    }),
    # so da pra escrever o paragrafo de danos psicologicos lendo o laudo
    # psicologico de verdade.
    ("danos_psicologicos_paragrafo", {
        "laudo_psicologico_arquivo", "laudo_psicologico_conclusao_pagina",
    }),
    # carteirinha_numero so vem do documento da carteirinha -- ancora os
    # campos de print (frente/verso) no mesmo lote.
    ("carteirinha_numero", {
        "carteirinha_frente_arquivo", "carteirinha_frente_pagina",
        "carteirinha_verso_arquivo", "carteirinha_verso_pagina",
        "plano_nome_autogestao",
    }),
    # renda/percentual/saldo so fazem sentido calculados a partir da planilha
    # de despesas de verdade -- ancora no mesmo lote que viu essa planilha,
    # senao um lote sem a planilha poderia "chutar" valores plausiveis a
    # partir de outro documento (ex: extrato bancario) sem o comparativo
    # renda x gastos essenciais que a planilha discrimina.
    ("gratuidade_planilha_arquivo", {
        "gratuidade_renda_mensal", "gratuidade_percentual_comprometido",
        "gratuidade_saldo_residual",
    }),
]

# find_documents() sempre poe os documentos de identidade (CNH, RG, Procuracao)
# no INICIO da lista, entao eles caem no primeiro lote (all_results[0]). Um
# lote sem CNH pode ver o RG em outro documento administrativo do escritorio
# (contrato, termo de ciencia -- preenchidos a partir de formulario, sujeitos
# a erro de digitacao) e reportar um valor diferente do que a CNH mostra. Da
# preferencia ao primeiro lote quando ele tiver um valor, em vez de deixar o
# primeiro resultado nao-vazio (de qualquer lote) vencer por acaso.
FIRST_BATCH_PREFERRED_FIELDS = {"cliente_rg"}


def _anchor_field_for(key):
    for anchor, dependents in ANCHORED_FIELD_GROUPS:
        if key in dependents:
            return anchor
    return None


def merge_results(all_results):
    merged = {}
    conflicts = {}
    for key in SCHEMA_PROPERTIES:
        values = []
        for r in all_results:
            v = r.get(key)
            if _valor_valido(v):
                values.append(v)
        if key in BOOLEAN_FIELDS:
            # Um lote sem os documentos relevantes tende a responder False; isso
            # nao e um conflito de verdade — se QUALQUER lote viu evidencia (True),
            # prevalece True.
            merged[key] = any(v is True for v in values)
            continue
        if key in CAMPOS_LISTA_UNIAO:
            # Cada LOTE (grupo de arquivos; ver _grupo_lote em main()/app.py)
            # contribui com sua própria lista. Duas respostas do MESMO lote
            # (retry de lote crítico, ver eh_lote_critico) são duas tentativas
            # do MESMO conjunto de documentos -- escolhe a mais longa, como
            # antes. Mas respostas de lotes DIFERENTES descrevem documentos
            # DIFERENTES -- um fato/documento que só apareceu num lote é
            # informação nova, não um "perdedor" a descartar; por isso a
            # lista final é a UNIÃO (sem duplicar) da melhor resposta de cada
            # lote, não só a resposta mais longa entre todos os lotes. Sem
            # isso, fatos_lista/gratuidade_documentos_lista saíam incompletos
            # sempre que os documentos de contato/gratuidade não coubessem
            # num único lote (make_batches pode dividir esses grupos quando
            # são grandes demais -- só "laudo" tem lote exclusivo garantido).
            melhor_por_lote = {}
            for r in all_results:
                v = r.get(key)
                if not _valor_valido(v):
                    continue
                if key == "fatos_lista":
                    # fixa a data dos itens sem data DENTRO do proprio lote,
                    # antes da uniao (ver _fatos_com_data_herdada)
                    v = _fatos_com_data_herdada(v)
                lote = r.get("_grupo_lote")
                if lote not in melhor_por_lote or len(v) > len(melhor_por_lote[lote]):
                    melhor_por_lote[lote] = v
            escolhas = list(melhor_por_lote.values())
            unidos = []
            for lista in escolhas:
                for item in lista:
                    if item not in unidos:
                        unidos.append(item)
            merged[key] = unidos or None
            if len(escolhas) > 1:
                conflicts[key] = escolhas
            continue
        anchor_field = _anchor_field_for(key)
        if anchor_field:
            anchored = [
                r.get(key) for r in all_results
                if _valor_valido(r.get(key))
                and _valor_valido(r.get(anchor_field))
            ]
            if anchored:
                uniq_anchored = list(dict.fromkeys(anchored))
                merged[key] = uniq_anchored[0]
                if len(uniq_anchored) > 1:
                    conflicts[key] = uniq_anchored
                continue
            # Nenhum lote viu o documento-ancora junto com esse campo -- cai
            # no comportamento normal abaixo (ou fica vazio, se nao houver
            # nenhum valor).
        if key in FIRST_BATCH_PREFERRED_FIELDS and all_results:
            primeiro = all_results[0].get(key)
            if _valor_valido(primeiro):
                merged[key] = primeiro
                outros = [v for v in values if v != primeiro]
                if outros:
                    conflicts[key] = [primeiro] + list(dict.fromkeys(outros))
                continue
        if not values:
            merged[key] = None
            continue
        uniq = []
        for v in values:
            if v not in uniq:
                uniq.append(v)
        merged[key] = uniq[0]
        if len(uniq) > 1:
            conflicts[key] = uniq
    merged["fatos_lista"] = _ordenar_fatos(merged.get("fatos_lista"))
    _drop_duplicate_urgencia_photo(merged)
    # Arquivos que NENHUMA consulta conseguiu ler (API sobrecarregada etc.).
    # Um lote critico e consultado 2x: se a 2a leu o arquivo, ele conta como lido.
    perdidos, cobertos = set(), set()
    for r in all_results:
        falhos = set(r.get("_arquivos_nao_lidos") or [])
        perdidos |= falhos
        cobertos |= set(r.get("_arquivos") or []) - falhos
    merged["_arquivos_nao_lidos"] = sorted(perdidos - cobertos)
    return merged, conflicts


def _data_para_iso(data):
    """Normaliza a data de um fato para AAAA-MM-DD (aceita tambem DD/MM/AAAA e
    DD/MM/AA, caso o modelo devolva fora do formato pedido). Devolve "" se nao
    der."""
    data = (data or "").strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", data):
        return data
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})\b", data)
    if m:
        ano = m.group(3) if len(m.group(3)) == 4 else "20" + m.group(3)
        return f"{ano}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    return ""


def _fatos_com_data_herdada(itens):
    """Devolve os itens de UMA lista de fatos como dicts {"data" ISO, "texto"},
    com a data dos itens sem data herdada do item anterior DA MESMA LISTA (ex:
    "No mesmo dia, ..." logo depois de um e-mail datado). Tem que rodar antes
    de juntar listas de lotes diferentes: depois da uniao, o "item anterior" de
    um fato sem data seria de outro lote e ele iria parar no lugar errado."""
    saida = []
    data_anterior = ""
    for item in itens or []:
        if isinstance(item, dict):
            data = _data_para_iso(item.get("data"))
            texto = (item.get("texto") or "").strip()
            herdada = bool(item.get("data_herdada")) and bool(data)
        else:
            data, texto, herdada = "", str(item or "").strip(), False
        if not data:
            data = data_anterior
            herdada = bool(data)
        data_anterior = data
        if texto:
            # "data_herdada": a data nao e do proprio fato (serve so para
            # ordenar); _fatos_sao_o_mesmo a trata como desconhecida
            saida.append({"data": data, "texto": texto, "data_herdada": herdada})
    return saida


# Palavras que NAO identificam o fato: o estilo imposto aos itens ("Com a
# referida prescricao medica, a Requerente entrou em contato com a Requerida,
# via ...") e o canal (e-mail/site/app) mudam de um relato para outro do MESMO
# fato, entao ficam fora da comparacao.
_FATO_PALAVRAS_IGNORADAS = {
    "referida", "prescricao", "medica", "requerente", "requerida", "entrou", "contato", "meio",
    "via", "mail", "email", "site", "aplicativo", "app", "whatsapp", "telefone", "telefonico",
    "operadora", "plano", "saude", "especificada", "data", "ocasiao", "momento", "oportunidade",
    "numero", "protocolo", "gerando", "gerado", "registrado", "para", "como", "pela", "pelo",
    "pelos", "pelas", "uma", "umas", "dos", "das", "que", "seu", "sua", "seus", "suas", "nos",
    "nas", "entre", "sobre", "mesmo", "mesma", "dia", "assim", "bem", "com", "por",
}


def _fato_palavras(texto):
    """Conjunto de palavras que identificam o fato (sem acento, sem numeros,
    sem as palavras de _FATO_PALAVRAS_IGNORADAS)."""
    palavras = re.findall(r"[a-z]+", _normalize_text(texto))
    return {p for p in palavras if len(p) > 3 and p not in _FATO_PALAVRAS_IGNORADAS}


def _fato_protocolos(texto):
    """Numeros de protocolo citados no texto (sequencias de 6+ digitos
    seguidos; datas e CPF/CNPJ tem pontuacao no meio, nao entram)."""
    return set(re.findall(r"(?<![\d./-])\d{6,}(?![\d/-])", texto))


def _fatos_sao_o_mesmo(a, b):
    """True se os itens a e b ({"data", "texto"}) relatam o MESMO fato com
    outras palavras -- o mesmo pedido descrito a partir de documentos
    diferentes (print do e-mail, tela do protocolo no site...) vira itens
    quase iguais em lotes diferentes, e a uniao de lotes so tira os
    IDENTICOS (ver merge_results). Conservador: so junta quando nenhum
    indicio aponta para fatos diferentes."""
    da = "" if a.get("data_herdada") else a["data"]
    db = "" if b.get("data_herdada") else b["data"]
    if da and db and da != db:
        return False  # datas diferentes: fatos diferentes (mesmo que citem o mesmo protocolo)
    pa, pb = _fato_protocolos(a["texto"]), _fato_protocolos(b["texto"])
    if pa and pb and not (pa & pb):
        return False  # protocolos diferentes: pedidos diferentes (ex: e-mail e app no mesmo dia)
    wa, wb = _fato_palavras(a["texto"]), _fato_palavras(b["texto"])
    if not wa or not wb:
        return False
    cobertura = len(wa & wb) / min(len(wa), len(wb))
    if pa & pb:
        return cobertura >= 0.3  # mesmo protocolo e mesma data (ou uma sem data)
    return bool(da and db) and cobertura >= 0.5  # sem protocolo em comum: exige mesma data


def _deduplicar_fatos(itens):
    """Junta itens que relatam o mesmo fato (ver _fatos_sao_o_mesmo),
    ficando com o mais completo: o que tem data, depois o mais longo. A
    posicao na lista e a do primeiro dos itens juntados."""
    itens = [dict(i) for i in itens]
    mudou = True
    while mudou:
        mudou = False
        for i in range(len(itens)):
            for j in range(i + 1, len(itens)):
                if _fatos_sao_o_mesmo(itens[i], itens[j]):
                    a, b = itens[i], itens[j]
                    melhor = max(
                        (a, b), key=lambda f: (bool(f["data"] and not f.get("data_herdada")), len(f["texto"]))
                    )
                    itens[i] = dict(melhor)
                    del itens[j]
                    mudou = True
                    break
            if mudou:
                break
    return itens


def _ordenar_fatos(itens):
    """fatos_lista vira texto corrido em ordem cronologica. Cada item traz a
    data do proprio fato; itens sem data herdam a data do item anterior (ex:
    um complemento logo depois de um e-mail datado), para ficarem ao lado do
    fato a que se referem. Itens que relatam o mesmo fato sao juntados (ver
    _deduplicar_fatos). Empate de data preserva a ordem original. Devolve
    a lista de strings, pronta para a petição."""
    if not itens:
        return []
    itens = _deduplicar_fatos(_fatos_com_data_herdada(itens))
    marcados = [(f["data"], ordem, f["texto"]) for ordem, f in enumerate(itens)]
    marcados.sort(key=lambda t: (t[0], t[1]))
    return [texto for _, _, texto in marcados]


def _drop_duplicate_urgencia_photo(merged):
    """A pagina de urgencia (laudo_urgencia_pagina) e a que mais depende de
    julgamento do modelo -- nem todo laudo menciona urgencia explicitamente.
    Se o modelo "chutou" a mesma pagina ja usada para comorbidades ou
    procedimentos (em vez de deixar vazio como instruido), a peticao
    acabaria mostrando a MESMA imagem duas vezes, o que parece erro para
    quem revisa. Melhor omitir o print de urgencia nesse caso do que
    duplicar."""
    urgencia_pagina = (merged.get("laudo_urgencia_pagina") or "").strip()
    if not urgencia_pagina:
        return
    outras_paginas = {
        (merged.get("laudo_comorbidades_pagina") or "").strip(),
        (merged.get("laudo_procedimentos_pagina") or "").strip(),
    }
    if urgencia_pagina in outras_paginas - {""}:
        merged["laudo_urgencia_pagina"] = None


# ---------------------------------------------------------------------------
# Dados cadastrais da operadora -- segunda passada focada
# ---------------------------------------------------------------------------
# Na passada principal, a operadora divide o lote com dezenas de outros
# campos (laudo, RG, gratuidade...), e o CNPJ/endereço do cartão da Receita
# Federal costumam sair vazios mesmo com o documento na pasta. Por isso, se
# algum desses campos ficou em branco, fazemos uma consulta curta, só sobre a
# operadora, percorrendo os lotes até preencher tudo -- só preenche o que
# estava vazio, nunca sobrescreve o que a passada principal já achou.

OPERADORA_CAMPOS = [
    "operadora_nome", "operadora_cnpj", "operadora_logradouro", "operadora_numero",
    "operadora_complemento", "operadora_bairro", "operadora_cidade", "operadora_uf",
    "operadora_cep", "operadora_email",
]
OPERADORA_CAMPOS_OBRIGATORIOS = [
    "operadora_cnpj", "operadora_logradouro", "operadora_numero", "operadora_bairro",
    "operadora_cidade", "operadora_uf", "operadora_cep",
]

OPERADORA_SYSTEM_PROMPT = """Você extrai SOMENTE os dados cadastrais da OPERADORA DE PLANO DE SAÚDE \
(a empresa requerida, não a cliente) a partir dos documentos enviados, para a qualificação da \
requerida numa petição inicial. Use apenas o que está escrito nos documentos; nunca invente.

Fontes, em ordem de confiança:
1) Comprovante de inscrição e de situação cadastral no CNPJ (Receita Federal): "NOME EMPRESARIAL" \
(razão social) vai em operadora_nome, e "NÚMERO DE INSCRIÇÃO" (o CNPJ) vai em operadora_cnpj. O \
endereço vem em DUAS linhas e as duas são obrigatórias: a linha de cima traz LOGRADOURO, NÚMERO e \
COMPLEMENTO (ex: "R SANTOS DUMONT" / "2705" / "SALA 10"); a linha de baixo traz CEP, \
BAIRRO/DISTRITO, MUNICÍPIO e UF. Preencha logradouro e número com a linha de cima, e \
cep/bairro/cidade/uf com a linha de baixo. Não pare na primeira linha. Se o campo COMPLEMENTO \
tiver valor, copie-o em operadora_complemento; se estiver em branco, deixe operadora_complemento \
como "" (não invente nem repita o bairro ali).
2) Consulta de operadora na ANS (Razão Social, Registro ANS, CNPJ) — confirma nome e CNPJ.
3) Carteirinha, papel timbrado de carta de negativa, rodapé de e-mail da operadora.

operadora_email é o e-mail de contato DA OPERADORA: em troca de e-mails, vem em "De:"/"From:" quando \
a operadora responde, ou em "Para:"/"To:" quando a cliente ou o escritório envia. NUNCA use o e-mail \
do escritório de advocacia nem o da cliente.

Se um número (CNPJ, CEP) estiver parcialmente ilegível, NÃO escreva asteriscos nem dígitos chutados: \
deixe o campo vazio "". Responda apenas com o JSON pedido — nada de texto fora do JSON."""

OPERADORA_SCHEMA = {
    "type": "object",
    "properties": {k: {"type": "string"} for k in OPERADORA_CAMPOS},
    "required": OPERADORA_CAMPOS,
    "additionalProperties": False,
}


def operadora_incompleta(data):
    return any(not _valor_valido(data.get(k)) for k in OPERADORA_CAMPOS_OBRIGATORIOS)


# Tokens que indicam razao social completa (forma societaria/juridica). Um
# nome sem nenhum deles e curto ("Amil", "Unimed Paulistana") e quase sempre
# e a MARCA/nome fantasia lido da carteirinha ou de um e-mail, nao o "NOME
# EMPRESARIAL" do cartao de CNPJ ("AMIL ASSISTENCIA MEDICA INTERNACIONAL S.A").
_RAZAO_SOCIAL_RE = re.compile(
    r"(?:\bs\.?\s?/?\s?a\.?(?=\s|$)|\bltda\b|\beireli\b|\bepp\b|\bsociedade\b|\bassocia[cç][aã]o\b"
    r"|\bcooperativa\b|\bfunda[cç][aã]o\b|\bsa\b)",
    re.IGNORECASE,
)


def _nome_operadora_incompleto(nome):
    """True se `nome` esta vazio ou parece so a marca (<= 2 palavras e sem
    forma societaria), a ser substituido pela razao social completa."""
    if not _valor_valido(nome):
        return True
    return len(str(nome).split()) <= 2 and not _RAZAO_SOCIAL_RE.search(str(nome))


def _melhor_nome_operadora(atual, novo):
    """Entre o nome que a passada principal achou (`atual`) e o da consulta
    focada na operadora (`novo`), devolve o que deve ficar: so troca quando
    `atual` e so a marca e `novo` e a razao social completa que a contem
    (ex: "Amil" -> "AMIL ASSISTENCIA MEDICA INTERNACIONAL S.A")."""
    if not _valor_valido(novo):
        return atual
    novo = str(novo).strip()
    if not _valor_valido(atual):
        return novo
    if not _nome_operadora_incompleto(atual):
        return atual
    palavras_atual = set(_normalize_text(str(atual)).split())
    palavras_novo = set(_normalize_text(novo).split())
    if palavras_atual <= palavras_novo and len(novo) > len(str(atual)):
        return novo
    return atual


def _operadora_precisa_mais_consulta(data):
    """Como operadora_incompleta(), mas tambem conta operadora_email como
    pendente -- o e-mail nao e um campo "obrigatorio" (a peticao sai correta
    sem ele, so com o endereco), mas se ele ficou vazio so porque o lote que
    tinha o endereco (ex: print de CNPJ) nao era o MESMO lote que tinha o
    e-mail (ex: a carteirinha ou uma carta de negativa), completar_dados_
    operadora nao pode parar de consultar lotes assim que o endereco
    completar -- senao nunca chega a ver o lote que de fato tinha o
    e-mail. Tambem conta o nome da operadora quando ele parece so a marca
    (ver _nome_operadora_incompleto)."""
    return (
        operadora_incompleta(data)
        or not _valor_valido(data.get("operadora_email"))
        or _nome_operadora_incompleto(data.get("operadora_nome"))
    )


def _call_operadora_leitor(files, label):
    print(f"  -> Consulta da operadora (leitor), lote {label}: {', '.join(f.name for f in files)}")
    pergunta = (
        OPERADORA_SYSTEM_PROMPT
        + "\n\nResponda APENAS com um objeto JSON válido, sem markdown, que siga este JSON Schema:\n"
        + json.dumps(OPERADORA_SCHEMA, ensure_ascii=False)
        + "\n\nBase-se SOMENTE no documento analisado."
    )
    resultado = {}
    for f in files:
        achado = _ler_arquivo_json(f, pergunta, f"operadora, lote {label}")
        for k in OPERADORA_CAMPOS:
            if not _valor_valido(resultado.get(k)) and _valor_valido(achado.get(k)):
                resultado[k] = str(achado[k]).strip()
    return resultado


def _call_operadora(client, model, files, label):
    if provider() == "leitor":
        return _call_operadora_leitor(files, label)
    print(f"  -> Consulta da operadora, lote {label}: {', '.join(f.name for f in files)}")
    content = build_content_blocks(files)
    try:
        response = _criar_mensagem_com_retry(
            client,
            model=model,
            max_tokens=2000,
            system=OPERADORA_SYSTEM_PROMPT + "\n\nResponda APENAS com um objeto JSON válido, sem markdown.",
            messages=[{"role": "user", "content": content}],
        )
        text = next(b.text for b in response.content if b.type == "text")
        return extract_json_loose(text)
    except Exception as e:
        print(f"     [aviso] consulta da operadora falhou neste lote ({type(e).__name__}): {str(e)[:150]}")
        return {}


def completar_dados_operadora(client, model, files, data):
    """Preenche in-place os campos da operadora que a passada principal deixou
    vazios, consultando TODOS os lotes de uma vez (em paralelo, ver
    MAX_CHAMADAS_PARALELAS) -- antes consultava lote por lote e parava assim
    que completasse, o que economizava chamadas, mas em serie: numa pasta
    com varios lotes, essa varredura sequencial podia sozinha empurrar o
    processamento pra alem do limite de tempo da funcao serverless (ver
    processar_lotes). So roda mesmo quando falta algo (ver
    _operadora_precisa_mais_consulta), entao o custo extra de nao parar cedo
    e raro na pratica. Devolve o proprio `data`."""
    import concurrent.futures

    if not _operadora_precisa_mais_consulta(data):
        return data
    print("  -> Dados da operadora incompletos; consultando de novo só essa parte...")
    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_CHAMADAS_PARALELAS) as executor:
        futures = [
            executor.submit(_call_operadora, client, model, batch, str(i))
            for i, batch in enumerate(make_batches(files), 1)
        ]
        for future in concurrent.futures.as_completed(futures):
            achado = future.result()
            for k in OPERADORA_CAMPOS:
                if k == "operadora_nome":
                    # tambem troca a marca ("Amil") pela razao social completa
                    data[k] = _melhor_nome_operadora(data.get(k), achado.get(k))
                elif not _valor_valido(data.get(k)) and _valor_valido(achado.get(k)):
                    data[k] = achado[k].strip()
    return data


# ---------------------------------------------------------------------------
# Montagem do texto de qualificação e preenchimento do HTML
# ---------------------------------------------------------------------------

def build_qualificacao_partes(d):
    """Retorna (nome, resto) separados -- o nome precisa ficar em negrito e
    caixa alta no HTML final, igual ao padrao do escritorio, e por isso nao
    da pra montar como uma unica string de texto puro."""
    nome = (d.get("cliente_nome_completo") or "(NOME NÃO ENCONTRADO)").strip()
    partes = ["brasileira"]
    if d.get("cliente_estado_civil"):
        partes.append(d["cliente_estado_civil"])
    if d.get("cliente_profissao"):
        partes.append(d["cliente_profissao"])
    texto = ", ".join(partes)

    rg = d.get("cliente_rg") or "(RG NÃO ENCONTRADO)"
    cpf = d.get("cliente_cpf") or "(CPF NÃO ENCONTRADO)"
    texto += (
        f", portadora da cédula de identidade RG Nº {rg}, regularmente "
        f"inscrita no C.P.F sob o Nº {cpf}"
    )

    logradouro = d.get("cliente_endereco_logradouro") or "(ENDEREÇO NÃO ENCONTRADO)"
    numero = d.get("cliente_endereco_numero") or "S/N"
    complemento = d.get("cliente_endereco_complemento")
    bairro = d.get("cliente_bairro") or "(BAIRRO NÃO ENCONTRADO)"
    cidade = d.get("cliente_cidade") or "(CIDADE NÃO ENCONTRADA)"
    uf = d.get("cliente_uf") or "(UF)"
    cep = d.get("cliente_cep") or "(CEP NÃO ENCONTRADO)"

    endereco = f"residente e domiciliada na {logradouro}, Nº {numero}"
    if complemento:
        endereco += f", {complemento}"
    endereco += f", bairro {bairro}, {cidade}/{uf}, CEP: {cep}"

    return nome, texto + ", " + endereco


def data_atual_extenso():
    hoje = datetime.date.today()
    return f"{hoje.day} de {MESES_PT[hoje.month - 1]} de {hoje.year}"


_TITULO_PALAVRAS_MINUSCULAS = {
    "de", "da", "do", "das", "dos", "e", "em", "para", "com", "por", "a", "o", "as", "os",
}
# Sigla societaria (sem pontuacao) que precisa ficar em caixa alta, nunca
# titulo-caso ("Ltda" fica errado, tem que ser "LTDA") -- lista fechada, ao
# contrario de qualquer palavra curta generica (ver _TITULO_TEM_PONTO_RE
# abaixo pra "S.A."/"S/A", que sao pegas por outro criterio).
_TITULO_SIGLAS_SEM_PONTO = {"ltda", "me", "epp", "eireli"}
# "S.A." / "S/A" / "S.A" -- qualquer token com ponto ou barra vira caixa
# alta inteira (preposicao de 1-2 letras nunca tem ponto/barra, entao nao ha
# risco de pegar "de"/"a" por engano).
_TITULO_TEM_PONTO_RE = re.compile(r"[./]")


def _so_primeira_maiuscula(texto):
    """Os dados da operadora (nome, logradouro, bairro, cidade) costumam vir
    em CAIXA ALTA (copiados do cartao de CNPJ), mas no corpo da peticao
    devem aparecer em Título Caso (cada palavra com a inicial maiuscula,
    preposicoes em minuscula, siglas tipo "S.A."/"LTDA" mantidas em caixa
    alta) -- diferente do nome da Requerente, que fica em negrito E caixa
    alta por padrao do escritorio. ANTES deixava so a 1a letra da string
    INTEIRA maiuscula e o resto tudo minusculo (ex: "UNIMED SEGUROS SAUDE
    S.A." virava "Unimed seguros saude s.a.", parecendo um nome truncado/
    errado) -- bug real, nao questao de extracao da IA. Nao usar para UF
    (sigla de 2 letras, sempre maiuscula) nem para CNPJ/numero/CEP/e-mail."""
    texto = (texto or "").strip()
    if not texto:
        return texto
    palavras = texto.split(" ")
    resultado = []
    for i, palavra in enumerate(palavras):
        if not palavra:
            resultado.append(palavra)
            continue
        baixa = palavra.lower()
        if _TITULO_TEM_PONTO_RE.search(palavra) or baixa.strip("-") in _TITULO_SIGLAS_SEM_PONTO:
            resultado.append(palavra.upper())
            continue
        if i > 0 and baixa in _TITULO_PALAVRAS_MINUSCULAS:
            resultado.append(baixa)
        else:
            resultado.append(baixa[0].upper() + baixa[1:])
    return " ".join(resultado)


def _sem_frases_repetidas(texto):
    """Tira frases idênticas repetidas dentro do mesmo texto (a IA às vezes
    devolve a frase final do modelo duas vezes: "Resumidamente, a Requerente
    necessita ser tratada... Resumidamente, a Requerente necessita...")."""
    if not texto:
        return texto
    partes = re.split(r"(?<=[.!?])\s+", texto.strip())
    vistos, saida = set(), []
    for parte in partes:
        chave = re.sub(r"\W+", " ", _normalize_text(parte)).strip().lower()
        if len(chave) > 25 and chave in vistos:
            continue
        vistos.add(chave)
        saida.append(parte)
    return " ".join(saida)


def _nome_requerida(nome):
    """Razão social da Requerida em CAIXA ALTA, como na petição final do
    escritório ("NOTRE DAME INTERMEDICA SAUDE S.A"); "SA" solto vira "S.A"."""
    nome = (nome or "").strip()
    if not nome:
        return nome
    nome = re.sub(r"\bS\.?/?A\.?$", "S.A", nome.upper())
    return nome


_TIPOS_LOGRADOURO_RE = re.compile(
    r"^(rua|r\.?|avenida|av\.?|alameda|al\.?|rodovia|rod\.?|pra[çc]a|pç\.?|travessa|tv\.?|estrada|"
    r"est\.?|largo|viela|via|vila|ladeira|parque|beco|viaduto|marginal)\b",
    re.IGNORECASE,
)


def _logradouro_requerida(logradouro):
    """O modelo já traz "com sede na Rua " antes do campo: se o logradouro
    veio com o tipo ("Avenida Paulista"), o campo leva o tipo e o "Rua " do
    modelo é removido na hora de preencher (ver fill_template)."""
    return _so_primeira_maiuscula(logradouro)


def set_field_text(elem, text):
    node = elem
    while True:
        kids = list(node.contents)
        if len(kids) == 1 and isinstance(kids[0], Tag):
            node = kids[0]
        else:
            break
    node.string = text if text is not None else ""


# ---------------------------------------------------------------------------
# Prints de documentos embutidos na peticao (prova visual) -- cada item aqui
# vira um <img> dentro do <div class="doc-photo" data-photo="{id}"> do
# template, na pagina/arquivo que a IA indicou nos campos correspondentes.
# ---------------------------------------------------------------------------

# 5o elemento (opcional, "" quando ausente): nome do campo com um trecho
# LITERAL do documento, usado para recortar visualmente so a parte citada
# da pagina em vez da pagina inteira (ver _achar_area_dos_trechos). Vazio
# pros slots onde a pagina inteira e o proprio conteudo relevante
# (carteirinha) -- procedimentos e tratado a parte, direto em
# _insert_doc_photos, porque a "citacao" dele e a lista inteira, nao um
# campo de texto so.
PHOTO_SLOTS = [
    ("carteirinha_frente", "carteirinha_frente_arquivo", "carteirinha_frente_pagina",
     "Carteirinha do plano de saúde — frente", None),
    ("carteirinha_verso", "carteirinha_verso_arquivo", "carteirinha_verso_pagina",
     "Carteirinha do plano de saúde — verso", None),
    ("laudo_comorbidades", "laudo_cirurgiao_arquivo", "laudo_comorbidades_pagina",
     "Laudo médico — comorbidades", "laudo_comorbidades_trecho"),
    ("laudo_procedimentos", "laudo_cirurgiao_arquivo", "laudo_procedimentos_pagina",
     "Laudo médico — procedimentos solicitados", None),
    ("laudo_urgencia", "laudo_cirurgiao_arquivo", "laudo_urgencia_pagina",
     "Laudo médico — urgência", "laudo_urgencia_trecho"),
    ("laudo_psicologico_conclusao", "laudo_psicologico_arquivo", "laudo_psicologico_conclusao_pagina",
     "Laudo psicológico — conclusão", "laudo_psicologico_conclusao_trecho"),
    ("gratuidade_planilha", "gratuidade_planilha_arquivo", None,
     "Planilha demonstrativa de despesas mensais", None),
]


def _build_files_lookup(files):
    lookup = {}
    for f in files:
        lookup[_normalize_text(f.name)] = f
        lookup[_normalize_text(f.as_posix())] = f
    return lookup


def _resolve_source_file(files_lookup, arquivo_name):
    if not arquivo_name:
        return None
    key = _normalize_text(str(arquivo_name).strip())
    if key in files_lookup:
        return files_lookup[key]
    base_key = _normalize_text(Path(str(arquivo_name).strip()).name)
    return files_lookup.get(base_key)


def _achar_area_dos_trechos(pymupdf_mod, page, trechos):
    """Localiza um ou mais trechos LITERAIS de texto na pagina e devolve um
    retangulo cobrindo o(s) PARAGRAFO(S) INTEIRO(S) (bloco de texto, via
    page.get_text("blocks")) onde eles comecam -- a largura fica sempre a
    pagina inteira, pra nunca cortar o lado de linhas mais longas do mesmo
    paragrafo. Devolve None (o chamador cai de volta pra pagina inteira) se:
    nao ha trecho pra buscar, a pagina nao tem camada de texto pesquisavel
    (comum em PDF escaneado sem OCR), ou nenhum trecho foi encontrado.

    Antes, a altura usada era so a margem fixa de +40pt abaixo da LINHA onde
    o trecho (um recorte de 8-15 palavras do INICIO do paragrafo) foi
    achado -- o suficiente pra poucas linhas, mas cortava no meio qualquer
    paragrafo de laudo mais longo (comorbidades, procedimentos). Usar o
    bloco de texto real resolve isso pro paragrafo inteiro, qualquer que
    seja o tamanho dele, sem precisar adivinhar uma margem fixa."""
    if not trechos:
        return None
    if isinstance(trechos, str):
        trechos = [trechos]
    blocos = page.get_text("blocks")  # cada item: (x0, y0, x1, y1, texto, ...)
    area = None
    for trecho in trechos:
        # o modelo copia o trecho do laudo, mas quebras de linha, espacos duplos
        # e hifenizacao do PDF atrapalham a busca literal -- normaliza e tenta
        # fragmentos cada vez menores ate achar algo na pagina
        trecho = re.sub(r"\s+", " ", (trecho or "")).strip()
        if len(trecho) < 8:
            continue
        rects = []
        for fragmento in (trecho, trecho[: max(8, len(trecho) // 2)], trecho[:30]):
            rects = page.search_for(fragmento)
            if rects:
                break
        for r in rects:
            bloco = next(
                (b for b in blocos if b[0] <= r.x0 <= b[2] and b[1] <= r.y0 <= b[3]),
                None,
            )
            alvo = pymupdf_mod.Rect(bloco[:4]) if bloco else r
            area = alvo if area is None else area | alvo
    if area is None:
        return None
    margem_vertical_topo = 18
    margem_vertical_baixo = 24
    return pymupdf_mod.Rect(
        0, max(0, area.y0 - margem_vertical_topo),
        page.rect.width, min(page.rect.height, area.y1 + margem_vertical_baixo),
    )


PRINT_JPEG_QUALIDADE = 85
PRINT_IMAGEM_MAX_LADO_PX = 1600  # foto de RG/carteirinha/print cabe bem nisso e fica leve


def _imagem_arquivo_para_jpeg(path: Path) -> bytes:
    """PNG/JPG de documento -> JPEG reduzido (lado maior <= PRINT_IMAGEM_MAX_LADO_PX),
    com a rotacao do EXIF aplicada (foto tirada no celular) e transparencia
    trocada por fundo branco. Motivo: a peticao final vai no HTML que o
    navegador envia de volta pro servidor -- o limite de corpo de requisicao
    do Vercel e ~4,5 MB, e um PNG de scanner sozinho ja come boa parte disso."""
    import io
    from PIL import Image, ImageOps

    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA")
            fundo = Image.new("RGB", im.size, (255, 255, 255))
            fundo.paste(rgba, mask=rgba.split()[-1])
            im = fundo
        elif im.mode != "RGB":
            im = im.convert("RGB")
        im.thumbnail((PRINT_IMAGEM_MAX_LADO_PX, PRINT_IMAGEM_MAX_LADO_PX))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=PRINT_JPEG_QUALIDADE, optimize=True)
        return buf.getvalue()


def _render_doc_photo_base64(path: Path, pagina_str, trechos_busca=None):
    """Retorna (base64, media_type, recortada) da pagina pedida (se for PDF) ou
    da propria imagem (se ja for PNG/JPG), sempre em JPEG para manter o HTML
    leve. `recortada` e True quando so a faixa do trecho foi usada (e False
    quando veio a pagina inteira). Se trechos_busca for informado, recorta so
    a faixa da pagina onde ele aparece (ver _achar_area_dos_trechos) --
    caindo de volta pra pagina inteira se nao achar. Nunca lanca excecao --
    (None, None, False) se o arquivo nao existir, a pagina nao for legivel,
    etc: o print simplesmente fica de fora da peticao em vez de travar a
    geracao."""
    try:
        ext = path.suffix.lower()
        if ext in (".png", ".jpg", ".jpeg"):
            return base64.standard_b64encode(_imagem_arquivo_para_jpeg(path)).decode("ascii"), "image/jpeg", False
        if ext == ".pdf":
            import pymupdf
            doc = pymupdf.open(str(path))
            try:
                if pagina_str:
                    m = re.search(r"\d+", str(pagina_str))
                    pagina = int(m.group()) if m else 1
                elif doc.page_count == 1:
                    pagina = 1
                else:
                    # PDF com varias paginas e nenhuma pagina indicada -- nao
                    # da pra saber qual mostrar (ex: campo de urgencia vazio
                    # porque o laudo nao menciona isso). Sem uma pagina certa,
                    # e melhor nao inserir print nenhum do que arriscar
                    # mostrar a pagina errada ou repetir outro print.
                    return None, None, False
                idx = max(0, min(pagina - 1, doc.page_count - 1))
                page = doc.load_page(idx)
                clip = _achar_area_dos_trechos(pymupdf, page, trechos_busca)
                if clip is not None:
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=clip)
                else:
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
                jpeg = pix.tobytes("jpg", jpg_quality=PRINT_JPEG_QUALIDADE)
                return base64.standard_b64encode(jpeg).decode("ascii"), "image/jpeg", clip is not None
            finally:
                doc.close()
    except Exception:
        pass
    return None, None, False


def _insert_one_photo(soup, files_lookup, slot_id, arquivo_valor, pagina_valor, caption,
                      trechos_busca=None, paginas_inteiras_usadas=None):
    """Preenche (ou remove, se nao houver imagem) um <div class="doc-photo">
    -- devolve True se preencheu, False se removeu (sem documento, ou pagina
    inteira que ja apareceu em outro slot). paginas_inteiras_usadas registra
    as paginas mostradas sem recorte: sem isso, quando o trecho nao acha o
    texto, o laudo inteiro entrava na peticao uma vez por slot."""
    div = soup.find("div", attrs={"data-photo": slot_id})
    if div is None:
        return None
    path = _resolve_source_file(files_lookup, arquivo_valor)
    b64, media_type, recortada = (None, None, False)
    if path is not None:
        b64, media_type, recortada = _render_doc_photo_base64(path, pagina_valor, trechos_busca)
    if not b64:
        div.decompose()
        return False
    if paginas_inteiras_usadas is not None and not recortada:
        chave = (path.as_posix(), re.sub(r"\D", "", str(pagina_valor or "")) or "1")
        if chave in paginas_inteiras_usadas:
            div.decompose()
            return False
        paginas_inteiras_usadas.add(chave)
    img = soup.new_tag("img")
    img["src"] = f"data:{media_type};base64,{b64}"
    img["alt"] = caption
    if not recortada:
        # pagina inteira (nao um recorte do trecho) precisa de mais largura
        # pra ficar legivel -- ver .doc-photo img.full-page no CSS.
        img["class"] = "full-page"
    div.clear()
    div.append(img)
    cap = soup.new_tag("p")
    cap["class"] = "doc-photo-caption"
    cap.string = caption
    div.append(cap)
    return True


def _insert_procedimentos_photo(soup, files_lookup, slot_id, arquivo_valor, pagina_valor,
                                 pagina2_valor, caption, procedimentos, paginas_inteiras_usadas):
    """Caso especial de _insert_one_photo pra "laudo_procedimentos": a lista de
    procedimentos às vezes continua da página X pra página X+1 do laudo (ex:
    itens 1-4 terminam no fim de uma página, item 5 só aparece no topo da
    seguinte) -- um recorte de UMA página só então mostra a lista cortada,
    faltando o(s) último(s) item(ns). Se laudo_procedimentos_pagina_2 veio
    preenchido (página diferente da primeira), recorta as DUAS páginas (a
    primeira pelo primeiro procedimento, a segunda pelo último) e empilha as
    duas imagens no mesmo bloco .doc-photo, uma embaixo da outra."""
    div = soup.find("div", attrs={"data-photo": slot_id})
    if div is None:
        return None
    path = _resolve_source_file(files_lookup, arquivo_valor)
    if path is None or not procedimentos:
        if div is not None:
            div.decompose()
        return False

    pagina1_num = re.sub(r"\D", "", str(pagina_valor or "")) or None
    pagina2_num = re.sub(r"\D", "", str(pagina2_valor or "")) or None
    paginas_distintas = bool(pagina2_num) and pagina2_num != pagina1_num

    if paginas_distintas:
        partes = [
            (pagina_valor, [procedimentos[0]]),
            (pagina2_valor, [procedimentos[-1]]),
        ]
    else:
        # tudo numa pagina so -- recorta do primeiro ao ultimo item, como
        # antes (cobre a lista inteira mesmo quando e longa, em vez de uma
        # margem fixa que podia cortar o fim).
        partes = [(pagina_valor, [procedimentos[0], procedimentos[-1]] if len(procedimentos) > 1 else [procedimentos[0]])]

    imgs_inseridas = 0
    div.clear()
    for pagina, trechos in partes:
        b64, media_type, recortada = _render_doc_photo_base64(path, pagina, trechos)
        if not b64:
            continue
        if not recortada:
            chave = (path.as_posix(), re.sub(r"\D", "", str(pagina or "")) or "1")
            if chave in paginas_inteiras_usadas:
                continue
            paginas_inteiras_usadas.add(chave)
        img = soup.new_tag("img")
        img["src"] = f"data:{media_type};base64,{b64}"
        img["alt"] = caption
        if not recortada:
            img["class"] = "full-page"
        div.append(img)
        imgs_inseridas += 1

    if not imgs_inseridas:
        div.decompose()
        return False
    cap = soup.new_tag("p")
    cap["class"] = "doc-photo-caption"
    cap.string = caption
    div.append(cap)
    return True


def _insert_doc_photos(soup, data, files):
    filled, skipped = [], []
    files_lookup = _build_files_lookup(files) if files else {}
    paginas_inteiras_usadas = set()
    procedimentos = data.get("procedimentos_lista") or []
    for slot_id, arquivo_field, pagina_field, caption, trecho_field in PHOTO_SLOTS:
        if slot_id == "laudo_procedimentos":
            resultado = _insert_procedimentos_photo(
                soup, files_lookup, slot_id, data.get(arquivo_field), data.get(pagina_field),
                data.get("laudo_procedimentos_pagina_2"), caption, procedimentos,
                paginas_inteiras_usadas,
            )
            if resultado is None:
                continue
            (filled if resultado else skipped).append(slot_id)
            continue
        trechos = data.get(trecho_field) if trecho_field else None
        resultado = _insert_one_photo(
            soup, files_lookup, slot_id, data.get(arquivo_field), data.get(pagina_field), caption, trechos,
            paginas_inteiras_usadas=paginas_inteiras_usadas,
        )
        if resultado is None:
            continue
        (filled if resultado else skipped).append(slot_id)

    return filled, skipped


# ---------------------------------------------------------------------------
# Geracao do PDF final -- motor proprio em PyMuPDF, sem WeasyPrint. Antes
# usava CSS Paged Media avancado (float:footnote, position:running()) que
# so o WeasyPrint suporta bem, e que por sua vez depende de bibliotecas
# nativas de sistema (Pango/Cairo) indisponiveis em hospedagem serverless
# (Vercel). Aqui a mesma logica -- nota de rodape real na pagina exata da
# citacao, com timbrado repetindo em toda pagina -- e reimplementada em
# Python puro sobre PyMuPDF (pymupdf.Story), que ja e dependencia do
# projeto e nao precisa de nada alem do proprio pacote pip.
#
# Como o motor HTML do PyMuPDF nao tem um algoritmo de nota de rodape
# embutido (nenhum, alem do WeasyPrint/Prince, tem), a posicao de cada
# nota e calculada aqui: o corpo e "fluido" pagina a pagina reservando uma
# altura de rodape por pagina, comeca em zero e vai ajustando por
# convergencia (poucas iteracoes bastam, ja que o numero de notas costuma
# ser pequeno) ate a altura reservada bater com o que as notas realmente
# citadas naquela pagina precisam.
# ---------------------------------------------------------------------------
_PDF_PAGE_W_PT = 210 * 72 / 25.4  # largura A4 em pontos
_PDF_PAGE_H_PT = 297 * 72 / 25.4  # altura A4 em pontos
_PDF_SIDE_MARGIN_PT = 65 * 72 / 96  # padding lateral de main.petition (65px CSS) em pontos

_PDF_BODY_CSS = """
main{padding:0; line-height:1.15; font-size:13pt; font-family:Cambria,'Times New Roman',Georgia,serif; text-align:justify;}
/* Igual ao .cond.hide do editor (ver <style> do modelo): sem esta regra, o
   motor do PDF ignora a classe "hide" que o JS do editor aplica nos blocos
   condicionais desmarcados no painel, e desenha as duas variantes de cada
   grupo (ex: gratuidade de adulto E de menor, Do Direito padrao E de
   autogestao) -- petição com seções I) e II) repetidas e contraditórias. */
.cond.hide{display:none;}
main p{margin:0 0 12px 0; text-indent:4.75cm;}
main p.noindent{text-indent:0;}
main p.closing-block{text-align:center;}
h2.title{text-align:center; font-size:13pt; line-height:1.15; margin:26px 0; text-indent:0; font-weight:bold;}
h3.sec{font-size:13pt; line-height:1.15; text-indent:0; margin:26px 0 14px 0; font-weight:bold;}
h4.subsec{font-size:13pt; line-height:1.15; text-indent:0; margin:20px 0 12px 0; font-weight:bold;}
.cond-badge{font-family:Arial,Helvetica,sans-serif; font-size:9pt; color:#7a2432;}
blockquote.quote{margin:0; margin-left:5cm; font-size:11pt; line-height:1.15; text-indent:0; color:#222;}
blockquote.quote cite{display:block; margin-top:6px; font-style:normal; font-size:11pt;}
sup a{color:#2b5fa3; text-decoration:none; font-size:0.75em;}
.doc-photo{margin:10px 0 18px 0; text-align:center;}
/* width (nao max-width): max-width so ENCOLHE uma imagem maior que o limite
   -- nunca AUMENTA uma menor ate la. Como cada foto/recorte vem de um
   documento com resolucao nativa diferente (pagina inteira, recorte de
   paragrafo, cartao da carteirinha...), max-width sozinho fazia cada imagem
   sair num tamanho relativo bem diferente das outras (de ~10% a ~80% da
   largura da pagina pra fotos que deveriam parecer do mesmo porte) --
   width fixo normaliza todas pro mesmo tamanho relativo; height:auto
   mantem a proporcao de cada uma (testado: PyMuPDF preserva a proporcao
   corretamente mesmo com width vindo de uma regra e height:auto de outra). */
.doc-photo img{width:60%; height:auto; border:1px solid #bbb;}
/* full-page: o recorte do trecho falhou (PDF escaneado sem texto pesquisavel,
   ou o trecho literal nao bateu) e caiu pra pagina inteira -- 60% deixa o
   texto da pagina inteira ilegivel (minusculo), entao essas usam quase toda
   a largura disponivel pra compensar. */
.doc-photo img.full-page{width:95%;}
.doc-photo-caption{font-family:Arial,Helvetica,sans-serif; font-size:9pt; color:#666; margin:4px 0 0 0; text-indent:0;}
table.docrow{width:100%; border-collapse:collapse; margin:10px 0 18px 0;}
table.docrow td{text-align:center; vertical-align:top; padding:0 6px;}
table.docrow img{width:100%; height:auto; border:1px solid #bbb;}
"""

_PDF_FOOTNOTE_CSS = """
div.fn{font-size:9.5pt; color:#444; margin:0 0 4px 0; text-indent:0; font-family:Cambria,'Times New Roman',Georgia,serif;}
div.fn a{color:#2b5fa3;}
"""

_PDF_HEADER_GAP_PT = 18  # folga entre o timbrado do cabecalho e o 1o texto (~0,6 cm)
_PDF_MAX_PAGINAS = 300  # trava de seguranca contra loop infinito em HTML malformado
_PDF_MAX_ITERACOES_RODAPE = 4


def _pdf_img_size(data_uri):
    """(largura, altura) em px de uma imagem data:URI, ou None se falhar."""
    try:
        import io
        from PIL import Image
        raw = base64.b64decode(data_uri.split(",", 1)[1])
        with Image.open(io.BytesIO(raw)) as im:
            return im.size
    except Exception:
        return None


def _pdf_bytes_da_imagem(data_uri):
    """Bytes de uma imagem data:URI (base64), ou None se nao for uma."""
    if not data_uri or not data_uri.startswith("data:image/"):
        return None
    try:
        return base64.b64decode(data_uri.split(",", 1)[1])
    except Exception:
        return None


def _pdf_agrupar_doc_photos_em_tabela(soup):
    """Converte cada <div class="doc-photos-row"> (que no navegador usa
    display:flex, sem suporte no motor HTML do PyMuPDF) numa <table>
    equivalente, uma coluna por doc-photo, pra manter as imagens lado a
    lado no PDF em vez de empilhadas."""
    for row in soup.find_all("div", class_="doc-photos-row"):
        fotos = [f for f in row.find_all("div", class_="doc-photo", recursive=False) if f.find("img")]
        if not fotos:
            row.decompose()
            continue
        if len(fotos) == 1:
            # so sobrou 1 foto (ex: verso da carteirinha nao encontrado) --
            # uma tabela de 1 coluna faria essa foto sozinha ocupar 100% da
            # largura do conteudo (table.docrow img{width:100%}), bem maior
            # do que o esperado (e desproporcional perto das outras fotos,
            # todas em 60%). Sem a tabela, ela cai no <div class="doc-photo">
            # normal e usa o mesmo tamanho-padrao de qualquer foto solta.
            row.replace_with(fotos[0].extract())
            continue
        table = soup.new_tag("table")
        table["class"] = "docrow"
        tr = soup.new_tag("tr")
        largura = f"{100 // len(fotos)}%"
        for foto in fotos:
            td = soup.new_tag("td")
            td["style"] = f"width:{largura};"
            td.append(foto.extract())
            tr.append(td)
        table.append(tr)
        row.replace_with(table)


def _pdf_flow_body(body_html, nota_id_por_marca, alturas_rodape_por_pagina, header_h, footer_h):
    """Flui o corpo (pymupdf.Story) pagina a pagina, entre o cabecalho e o
    rodape (header_h/footer_h) e reservando em cada pagina a altura de nota
    de rodape informada em alturas_rodape_por_pagina (paginas sem entrada
    usam 0). Devolve (rects, citas_por_pagina): os retangulos de conteudo
    usados em cada pagina, e um dict pagina->set de ids de nota cujas
    citacoes calharam naquela pagina."""
    import io
    import pymupdf

    story = pymupdf.Story(html=body_html, user_css=_PDF_BODY_CSS)
    citas_por_pagina = {}

    def registrar(pos):
        # open_close: 1/2 = abre/fecha (elementos de bloco, cada um vira um
        # evento separado); 3 = elemento inline reportado de uma vez so (e
        # o caso do <sup> da citacao) -- aceitar qualquer valor e simples e
        # seguro aqui porque so estamos ADICIONANDO a um set (duplicata na
        # mesma pagina nao muda nada).
        if pos.id in nota_id_por_marca:
            citas_por_pagina.setdefault(pos.page_num, set()).add(nota_id_por_marca[pos.id])

    # place() so calcula a proposta de layout -- e draw() que "confirma" o
    # conteudo daquela pagina e avanca o fluxo pra proxima; sem chamar
    # draw() aqui (mesmo sem precisar do pixel final), place() ficaria
    # sempre devolvendo a mesma pagina. Desenha num DocumentWriter
    # descartavel so por isso -- cabecalho/rodape/notas ficam de fora
    # dessa passada de medicao, so entram na passada final (ja com a
    # altura de rodape convergida).
    buf_descartavel = io.BytesIO()
    writer_descartavel = pymupdf.DocumentWriter(buf_descartavel)
    mediabox = pymupdf.Rect(0, 0, _PDF_PAGE_W_PT, _PDF_PAGE_H_PT)

    rects = []
    page_num = 0
    more = 1
    while more:
        base = _PDF_PAGE_H_PT - footer_h - alturas_rodape_por_pagina.get(page_num, 0.0)
        rect = pymupdf.Rect(_PDF_SIDE_MARGIN_PT, header_h, _PDF_PAGE_W_PT - _PDF_SIDE_MARGIN_PT, base)
        dev = writer_descartavel.begin_page(mediabox)
        more, _ = story.place(rect)
        story.draw(dev)
        writer_descartavel.end_page()
        story.element_positions(registrar, {"page_num": page_num})
        rects.append(rect)
        page_num += 1
        if page_num > _PDF_MAX_PAGINAS:
            raise RuntimeError("Petição com número anormal de páginas -- abortando geração de PDF.")
    writer_descartavel.close()
    return rects, citas_por_pagina


def _pdf_altura_notas(notes_html, ids_notas, largura):
    """Altura (pt) necessaria pra caber o texto das notas dadas na largura
    informada, medida de verdade com Story.fit_height (nao e um chute)."""
    import pymupdf

    if not ids_notas:
        return 0.0
    html = "".join(notes_html[nid] for nid in ids_notas)
    story = pymupdf.Story(html=html, user_css=_PDF_FOOTNOTE_CSS)
    resultado = story.fit_height(largura, height_min=5, height_max=_PDF_PAGE_H_PT)
    return resultado.rect.height + 6  # respiro entre o corpo e a nota


def render_pdf_with_footnotes(html_content: str) -> bytes:
    """Gera o PDF final a partir do HTML ja preenchido/editado (recebido tal
    como esta na tela, com os campos preenchidos e as condicoes marcadas),
    com as referencias como notas de rodape reais na pagina onde a citacao
    caiu, e o timbrado (cabecalho/rodape) repetindo em toda pagina."""
    import io
    import pymupdf

    soup = BeautifulSoup(html_content, "html.parser")
    toolbar = soup.find("div", class_="toolbar")
    if toolbar is not None:
        toolbar.decompose()

    thead_img = soup.select_one("thead img")
    tfoot_img = soup.select_one("tfoot img")
    header_src = thead_img["src"] if thead_img and thead_img.get("src") else None
    footer_src = tfoot_img["src"] if tfoot_img and tfoot_img.get("src") else None
    header_size = _pdf_img_size(header_src) if header_src else None
    footer_size = _pdf_img_size(footer_src) if footer_src else None
    header_h = _PDF_PAGE_W_PT * (header_size[1] / header_size[0]) if header_size else 0.0
    footer_h = _PDF_PAGE_W_PT * (footer_size[1] / footer_size[0]) if footer_size else 0.0

    # notas de rodape: guarda o texto de cada <p class="fn" id="notaN"> (ja
    # vem com o "N. " no inicio, escrito no proprio modelo) e tira o bloco
    # de endnotes do corpo -- cada nota e desenhada a parte, na pagina certa.
    notes_html = {}
    endnotes = soup.find("div", class_="endnotes")
    if endnotes is not None:
        for p in endnotes.find_all("p", class_="fn", id=True):
            notes_html[p["id"]] = f'<div class="fn">{p.decode_contents()}</div>'
        endnotes.decompose()

    # marca cada citacao com um id rastreavel, pra saber em qual pagina ela
    # caiu depois de fluir o corpo (ver _pdf_flow_body/element_positions)
    nota_id_por_marca = {}
    for i, a in enumerate(soup.find_all("a", href=re.compile(r"^#nota\d+$"))):
        nota_id = a["href"].lstrip("#")
        if nota_id not in notes_html:
            continue
        marca = f"__cite_{nota_id}_{i}"
        (a.find_parent("sup") or a)["id"] = marca
        nota_id_por_marca[marca] = nota_id

    main = soup.find("main", class_="petition") or soup.find("main")
    if main is None:
        raise ValueError('Modelo sem <main class="petition"> -- não é possível gerar o PDF.')
    # sup.note sao os icones 🛈 de nota INTERNA da equipe (title com instrucao
    # de preenchimento) -- no navegador, o CSS @media print os esconde, mas
    # este motor de PDF nao usa aquele CSS (tem o seu proprio, _PDF_BODY_CSS)
    # e ate agora deixava o emoji vazar pro PDF final como um glifo quebrado
    # (a fonte do corpo nao tem esse emoji), logo depois de titulos como
    # "III) - DOS FATOS". Precisam ser removidos ANTES das citacoes de
    # referencia serem marcadas acima, porque sup.note e sup.cite citacao sao
    # a mesma tag <sup> em contextos diferentes.
    for nota_interna in main.find_all("sup", class_="note"):
        nota_interna.decompose()
    _pdf_agrupar_doc_photos_em_tabela(main)
    body_html = str(main)

    largura_conteudo = _PDF_PAGE_W_PT - 2 * _PDF_SIDE_MARGIN_PT
    # o corpo comeca um respiro ABAIXO do timbrado (a imagem do cabecalho acaba
    # logo depois do sublinhado do logo; sem folga o texto encosta nele)
    corpo_topo = header_h + _PDF_HEADER_GAP_PT if header_h else 0.0
    alturas = {}
    for _ in range(_PDF_MAX_ITERACOES_RODAPE):
        rects, citas_por_pagina = _pdf_flow_body(body_html, nota_id_por_marca, alturas, corpo_topo, footer_h)
        novas_alturas = {
            pn: _pdf_altura_notas(notes_html, sorted(notas), largura_conteudo)
            for pn, notas in citas_por_pagina.items()
        }
        if novas_alturas == alturas:
            break
        alturas = novas_alturas
    # rects/citas_por_pagina refletem a ultima iteracao (convergida, ou a
    # ultima tentativa se o limite de iteracoes foi atingido -- na pratica,
    # com poucas notas por documento, converge nas 2 primeiras)

    body_story = pymupdf.Story(html=body_html, user_css=_PDF_BODY_CSS)
    _IMG_CSS = "img{width:100%; display:block;}"

    # O timbrado (cabecalho/rodape, com as faixas azuis do designer) e colocado
    # DEPOIS, direto na pagina, por insert_image: no Story, "img{width:100%}"
    # saia com so ~62% (cabecalho) / ~72% (rodape) da largura da pagina e
    # deslocado pela margem padrao do Story, e as faixas paravam no meio da
    # pagina em vez de sangrar de borda a borda. So cai de volta no Story se a
    # imagem nao for um data:URI que de pra decodificar.
    header_bytes = _pdf_bytes_da_imagem(header_src)
    footer_bytes = _pdf_bytes_da_imagem(footer_src)

    buf = io.BytesIO()
    writer = pymupdf.DocumentWriter(buf)
    mediabox = pymupdf.Rect(0, 0, _PDF_PAGE_W_PT, _PDF_PAGE_H_PT)
    for page_num, rect in enumerate(rects):
        dev = writer.begin_page(mediabox)
        # cabecalho/rodape (so no caminho de reserva) sao uma Story NOVA a
        # cada pagina -- assim como o corpo, uma Story "consome" o que ja foi
        # desenhado a cada place()+draw(); reaproveitar a mesma instancia
        # faria a imagem aparecer só na primeira pagina e sumir nas seguintes.
        if header_src and not header_bytes:
            header_story = pymupdf.Story(html=f'<img src="{header_src}">', user_css=_IMG_CSS)
            header_story.place(pymupdf.Rect(0, 0, _PDF_PAGE_W_PT, header_h))
            header_story.draw(dev)
        if footer_src and not footer_bytes:
            footer_story = pymupdf.Story(html=f'<img src="{footer_src}">', user_css=_IMG_CSS)
            footer_story.place(pymupdf.Rect(0, _PDF_PAGE_H_PT - footer_h, _PDF_PAGE_W_PT, _PDF_PAGE_H_PT))
            footer_story.draw(dev)
        body_story.place(rect)
        body_story.draw(dev)
        notas_pagina = sorted(citas_por_pagina.get(page_num, ()))
        if notas_pagina:
            nota_html = "".join(notes_html[nid] for nid in notas_pagina)
            nota_story = pymupdf.Story(html=nota_html, user_css=_PDF_FOOTNOTE_CSS)
            nota_rect = pymupdf.Rect(
                _PDF_SIDE_MARGIN_PT, rect.y1, _PDF_PAGE_W_PT - _PDF_SIDE_MARGIN_PT, _PDF_PAGE_H_PT - footer_h
            )
            nota_story.place(nota_rect)
            nota_story.draw(dev)
        writer.end_page()
    writer.close()

    if not (header_bytes or footer_bytes):
        return buf.getvalue()
    doc = pymupdf.open(stream=buf.getvalue(), filetype="pdf")
    try:
        rect_header = pymupdf.Rect(0, 0, _PDF_PAGE_W_PT, header_h)
        rect_footer = pymupdf.Rect(0, _PDF_PAGE_H_PT - footer_h, _PDF_PAGE_W_PT, _PDF_PAGE_H_PT)
        xref_header = xref_footer = 0
        for page in doc:
            # overlay=False: a imagem fica ATRAS do texto; a 1a insercao grava a
            # imagem no PDF e as demais paginas reaproveitam o mesmo xref (o
            # PDF nao carrega uma copia do timbrado por pagina).
            if header_bytes:
                xref_header = page.insert_image(
                    rect_header, stream=None if xref_header else header_bytes,
                    xref=xref_header, keep_proportion=False, overlay=False,
                )
            if footer_bytes:
                xref_footer = page.insert_image(
                    rect_footer, stream=None if xref_footer else footer_bytes,
                    xref=xref_footer, keep_proportion=False, overlay=False,
                )
        return doc.tobytes(garbage=3, deflate=True)
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Geracao do Word (.docx) -- pedido mais frequente dos advogados: poder
# ajustar a formatacao (imagens, quebras de pagina, paragrafos) direto no
# Word, sem precisar reabrir o navegador/reconverter o PDF a cada ajuste
# fino. Converte a MESMA arvore HTML (ja com os campos preenchidos/editados
# na tela) em paragrafos/imagens/tabelas nativos do docx, em vez de gerar um
# PDF e tentar "importa-lo" de volta (perderia a edicao nativa, que e
# exatamente o que se pediu).
#
# Diferenca de proposito em relacao ao PDF: no PDF a nota de rodape (classe
# "Referencias") e calculada pra cair na pagina exata da citacao (ver
# render_pdf_with_footnotes acima, com todo aquele algoritmo de
# convergencia). Aqui isso seria inutil -- o Word reflui o texto sozinho
# toda vez que alguem edita, entao qualquer posicionamento fixo calculado
# agora ficaria errado no minuto seguinte. As referencias entram como uma
# secao numerada no fim do documento (com link clicavel), do jeito que
# qualquer petição em Word normalmente traz -- e o advogado que reposicionar
# manualmente se quiser outra coisa, ja que o arquivo e totalmente editavel.
# ---------------------------------------------------------------------------

# Padrao de formatacao do escritorio em Word (pedido explicitamente, nao
# inferido): texto normal Cambria 13; citacoes e leis (blockquote.quote, e
# as referencias no fim, que sao da mesma familia) Cambria 11; espacamento
# antes/depois ZERO em todo paragrafo; espacamento entre linhas multiplos
# 1,15 (ja e o padrao da fonte "Normal" abaixo).
_DOCX_BODY_FONT = "Cambria"
_DOCX_BODY_SIZE_PT = 13
_DOCX_QUOTE_SIZE_PT = 11
_DOCX_FN_SIZE_PT = 11
_DOCX_CAPTION_SIZE_PT = 9
# Padrao observado na petição final do escritório (ajustada à mão no Word):
# texto JUSTIFICADO, recuo de 1ª linha de 5 cm e UMA LINHA EM BRANCO entre
# parágrafos (parágrafo vazio de verdade, como o advogado faz), 16 linhas em
# branco depois do endereçamento ao juízo e 3 antes/depois do título da ação.
_DOCX_RECUO_PRIMEIRA_LINHA_CM = 5.0
_DOCX_LINHAS_APOS_ENDERECAMENTO = 16
_DOCX_LINHAS_ENTRE_QUALIFICACAO_E_TITULO = 3
# Tamanho máximo das imagens dos laudos (o robô às vezes só consegue a página
# inteira): sem isso a página do laudo ocupava a folha toda no Word.
_DOCX_IMG_MAX_LARGURA_CM = 13.5
_DOCX_IMG_MAX_ALTURA_CM = 10.0
_DOCX_IMG_MAX_ALTURA_PAGINA_CM = 15.0


def _docx_add_runs(paragraph, node, bold=False, italic=False, underline=False, size_pt=None, notas_ids=None):
    """Percorre recursivamente os filhos de `node` (uma Tag do BeautifulSoup)
    adicionando runs de texto no paragrafo docx, carregando negrito/italico/
    sublinhado herdados das tags ancestrais (strong/b, em/i, u). <sup
    class="note"> (dica interna da equipe) nunca aparece no documento final
    -- mesmo tratamento do PDF. <sup><a href="#notaN"> (citacao) vira uma
    NOTA DE RODAPE DE VERDADE do Word (ver _docx_inserir_referencia_nota) --
    o proprio Word recalcula em qual pagina ela cai a cada edicao, sem
    nenhum calculo nosso (ao contrario do PDF). <br> e <cite> (dentro de
    blockquote) viram quebra de linha dentro do MESMO paragrafo, nao um
    paragrafo novo -- mantem a citação como um bloco visual so, igual ao
    HTML original."""
    from docx.enum.text import WD_BREAK

    for child in node.children:
        if isinstance(child, Comment):
            continue
        if isinstance(child, NavigableString):
            texto = str(child)
            if texto:
                run = paragraph.add_run(texto)
                run.bold, run.italic, run.underline = bold, italic, underline
                if size_pt:
                    run.font.size = Pt(size_pt)
            continue
        if not isinstance(child, Tag):
            continue
        nome = child.name
        classes = child.get("class") or []
        if nome == "sup" and "note" in classes:
            continue
        if nome == "br":
            paragraph.add_run().add_break(WD_BREAK.LINE)
            continue
        if nome == "cite":
            paragraph.add_run().add_break(WD_BREAK.LINE)
            _docx_add_runs(paragraph, child, bold, italic, underline, size_pt, notas_ids)
            continue
        if nome == "sup":
            link = child.find("a", href=_DOCX_HREF_NOTA_RE)
            nota_id = notas_ids.get(link["href"].lstrip("#")) if (link is not None and notas_ids) else None
            if nota_id is not None:
                _docx_inserir_referencia_nota(paragraph, nota_id)
                continue
            # sem o mapeamento (endnotes ausente/editado) -- cai pro
            # comportamento antigo, so o numero em sobrescrito, pra nao
            # perder a citacao de vista.
            run = paragraph.add_run(child.get_text())
            run.bold, run.italic, run.underline = bold, italic, underline
            run.font.superscript = True
            if size_pt:
                run.font.size = Pt(size_pt)
            continue
        nb, ni, nu = bold, italic, underline
        if nome in ("strong", "b"):
            nb = True
        if nome in ("em", "i"):
            ni = True
        if nome == "u":
            nu = True
        _docx_add_runs(paragraph, child, nb, ni, nu, size_pt, notas_ids)


def _docx_insert_picture(doc, img_tag, largura_cropada, largura_full_page):
    """Insere a imagem de um <img> (data URI base64) centralizada, com a
    largura cheia (full-page, quando o recorte do trecho falhou -- ver
    classe "full-page" aplicada em _insert_one_photo/_insert_procedimentos_photo)
    ou a largura de recorte (menor, pra foto/trecho especifico). Devolve
    True se inseriu."""
    src = img_tag.get("src") or ""
    if not src.startswith("data:image/"):
        return False
    try:
        dados = base64.b64decode(src.split(",", 1)[1])
    except Exception:
        return False
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.first_line_indent = 0
    classes = img_tag.get("class") or []
    pagina_inteira = "full-page" in classes
    dados, proporcao = _docx_aparar_imagem(dados)
    if proporcao:
        # cabe em largura E altura máximas, mantendo a proporção
        max_h = Cm(_DOCX_IMG_MAX_ALTURA_PAGINA_CM if pagina_inteira else _DOCX_IMG_MAX_ALTURA_CM)
        max_w = Cm(_DOCX_IMG_MAX_LARGURA_CM)
        largura = int(min(max_w, max_h / proporcao))
    else:
        largura = largura_full_page if pagina_inteira else largura_cropada
    run = par.add_run()
    try:
        run.add_picture(io.BytesIO(dados), width=largura)
    except Exception:
        return False
    _docx_linha_em_branco(doc)
    return True


def _docx_linha_em_branco(doc, n=1):
    """Parágrafo vazio, igual ao que o advogado digita à mão entre parágrafos."""
    for _ in range(n):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = 0


def _docx_aparar_imagem(dados):
    """Tira as bordas brancas da imagem (a página do laudo vem com margem
    grande) e devolve (bytes, altura/largura). Se algo falhar devolve
    (dados originais, None)."""
    try:
        from PIL import Image, ImageChops

        img = Image.open(io.BytesIO(dados))
        img.load()
        rgb = img.convert("RGB")
        fundo = Image.new("RGB", rgb.size, (255, 255, 255))
        diff = ImageChops.difference(rgb, fundo).convert("L").point(lambda v: 255 if v > 24 else 0)
        caixa = diff.getbbox()
        if caixa:
            pad = max(6, int(min(rgb.size) * 0.01))
            caixa = (
                max(0, caixa[0] - pad), max(0, caixa[1] - pad),
                min(rgb.size[0], caixa[2] + pad), min(rgb.size[1], caixa[3] + pad),
            )
            # só corta se sobrar uma área relevante (evita cortar imagem quase vazia)
            if (caixa[2] - caixa[0]) > rgb.size[0] * 0.2 and (caixa[3] - caixa[1]) > rgb.size[1] * 0.2:
                img = img.crop(caixa)
        saida = io.BytesIO()
        fmt = "PNG" if (img.format or "").upper() == "PNG" or img.mode in ("RGBA", "P") else "JPEG"
        if fmt == "JPEG" and img.mode != "RGB":
            img = img.convert("RGB")
        img.save(saida, format=fmt, **({"quality": 90} if fmt == "JPEG" else {}))
        return saida.getvalue(), img.size[1] / img.size[0]
    except Exception:
        return dados, None


def _docx_insert_doc_photo(doc, div, largura_cropada, largura_full_page):
    img = div.find("img")
    if img is None:
        return
    if not _docx_insert_picture(doc, img, largura_cropada, largura_full_page):
        return
    # sem legenda: na petição final do escritório as imagens entram sozinhas


def _docx_insert_doc_photos_row(doc, row, largura_coluna):
    """div.doc-photos-row no navegador usa flex pra por as fotos lado a lado
    (ex: frente/verso da carteirinha) -- aqui vira uma tabela sem bordas, uma
    coluna por foto, pra manter o mesmo lado-a-lado no Word."""
    fotos = [f for f in row.find_all("div", class_="doc-photo", recursive=False) if f.find("img")]
    if not fotos:
        return
    table = doc.add_table(rows=1, cols=len(fotos))
    table.autofit = True
    for cell, foto in zip(table.rows[0].cells, fotos):
        img = foto.find("img")
        src = img.get("src") or "" if img is not None else ""
        if not src.startswith("data:image/"):
            continue
        try:
            dados = base64.b64decode(src.split(",", 1)[1])
        except Exception:
            continue
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        try:
            run.add_picture(io.BytesIO(dados), width=largura_coluna)
        except Exception:
            continue
    # linha em branco depois da tabela, pra nao colar o proximo paragrafo nela
    doc.add_paragraph()


_DOCX_HREF_NOTA_RE = re.compile(r"^#nota\d+$")


def _docx_render_block(doc, tag, largura_cropada, largura_full_page, notas_ids=None):
    """Renderiza um filho direto de <main> (ou de um wrapper transparente
    como div.cond/div[data-field-list]) como um ou mais paragrafos/imagens/
    tabelas do docx. div.cond com a classe "hide" (secao condicional
    desmarcada no painel) e omitido por inteiro -- a petição em Word
    reflete exatamente o que o advogado deixou visivel na tela. O bloco
    div.endnotes NUNCA chega aqui -- render_docx ja extrai o conteudo dele
    pras notas de rodape de verdade e remove a div da arvore antes de
    chamar esta funcao."""
    if isinstance(tag, Comment):
        return
    if isinstance(tag, NavigableString):
        texto = str(tag).strip()
        if texto:
            doc.add_paragraph(texto)
        return
    if not isinstance(tag, Tag):
        return
    nome = tag.name
    classes = tag.get("class") or []

    if nome == "div":
        if "hide" in classes:
            return
        if "doc-photo" in classes:
            _docx_insert_doc_photo(doc, tag, largura_cropada, largura_full_page)
            return
        if "doc-photos-row" in classes:
            _docx_insert_doc_photos_row(doc, tag, largura_cropada)
            return
        # wrapper transparente (cond, data-field-list, etc.) -- so repassa
        # os filhos, sem criar paragrafo proprio pra div em si.
        for filho in tag.children:
            _docx_render_block(doc, filho, largura_cropada, largura_full_page, notas_ids)
        return

    if nome in ("h2", "h3", "h4"):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = 0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if nome == "h2" else WD_ALIGN_PARAGRAPH.JUSTIFY
        _docx_add_runs(p, tag, notas_ids=notas_ids)
        # título da ação: 3 linhas em branco depois; demais títulos: 1
        _docx_linha_em_branco(doc, _DOCX_LINHAS_ENTRE_QUALIFICACAO_E_TITULO if nome == "h2" else 1)
        return

    if nome == "p":
        texto = tag.get_text(" ", strip=True)
        centralizado = "closing-block" in classes or texto.startswith("Dá-se à causa")
        qualificacao = tag.find(attrs={"data-field": "qualificacao_requerente"}) is not None
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = (
            0 if (("noindent" in classes and not qualificacao) or centralizado)
            else Cm(_DOCX_RECUO_PRIMEIRA_LINHA_CM)
        )
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centralizado else WD_ALIGN_PARAGRAPH.JUSTIFY
        _docx_add_runs(p, tag, notas_ids=notas_ids)
        if texto.startswith("EXCELENTÍSSIMO"):
            _docx_linha_em_branco(doc, _DOCX_LINHAS_APOS_ENDERECAMENTO)
        elif qualificacao:
            _docx_linha_em_branco(doc, _DOCX_LINHAS_ENTRE_QUALIFICACAO_E_TITULO)
        elif texto.startswith("Contra "):
            pass  # na petição final o título "I) - DA GRATUIDADE" vem logo depois
        else:
            _docx_linha_em_branco(doc)
        return

    if nome == "blockquote":
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(5)
        p.paragraph_format.first_line_indent = 0
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _docx_add_runs(p, tag, size_pt=_DOCX_QUOTE_SIZE_PT, notas_ids=notas_ids)
        _docx_linha_em_branco(doc)
        return

    # tag solta nao mapeada (ex: tabela colada de outro lugar) -- melhor
    # preservar o texto corrido do que perder o conteudo silenciosamente.
    texto = tag.get_text(" ", strip=True)
    if texto:
        doc.add_paragraph(texto)


def _docx_set_brand_image(story, img_tag, largura_pagina, margem_esq, margem_dir):
    """Preenche o cabecalho/rodape do Word com o timbrado (mesma imagem do
    <thead>/<tfoot> do HTML) -- diferente do motor de PDF, o Word repete
    cabecalho/rodape em toda pagina sozinho, sem precisar de nenhum calculo
    de altura por pagina. A imagem sangra a pagina INTEIRA (sem respeitar a
    margem lateral do corpo), igual ao PDF e ao navegador -- por padrao o
    paragrafo do cabecalho/rodape do Word fica restrito a mesma largura util
    do corpo, entao sem a indentacao negativa abaixo a barra sairia mais
    estreita (e com escala diferente) do que no PDF/navegador, dando a
    impressao de um timbrado "diferente". Devolve a ALTURA real da imagem
    nessa largura (em EMU), usada por quem chama pra reservar a margem
    certa, ou None se nao inseriu nada."""
    if img_tag is None:
        return None
    src = img_tag.get("src") or ""
    if not src.startswith("data:image/"):
        return None
    try:
        dados = base64.b64decode(src.split(",", 1)[1])
    except Exception:
        return None
    p = story.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    # espacamento SIMPLES: o estilo Normal usa 1,15 e o Word escalaria a linha
    # da imagem junto, abrindo uma folga em branco ao lado das faixas.
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.left_indent = Emu(-margem_esq)
    p.paragraph_format.right_indent = Emu(-margem_dir)
    run = p.add_run()
    try:
        run.add_picture(io.BytesIO(dados), width=largura_pagina)
    except Exception:
        return None
    tamanho = _pdf_img_size(src)
    if not tamanho:
        return None
    return int(largura_pagina * (tamanho[1] / tamanho[0]))


# ---------------------------------------------------------------------------
# Notas de rodape DE VERDADE no Word -- ao contrario do PDF (onde a posicao
# de cada nota e calculada a mao, uma vez, na geracao -- ver
# render_pdf_with_footnotes), o Word tem seu PROPRIO mecanismo de nota de
# rodape (word/footnotes.xml, um <w:footnoteReference> no corpo apontando
# pra ela) que recalcula sozinho, a cada edicao do advogado, em qual pagina
# a nota cai. python-docx nao tem uma API pronta pra isso (so sabe editar
# paragrafos/imagens/tabelas do corpo) -- a parte e montada aqui na mao, em
# XML cru, seguindo o formato OOXML.
# ---------------------------------------------------------------------------

_DOCX_FOOTNOTES_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
)
_DOCX_FOOTNOTES_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
)
_DOCX_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_DOCX_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _docx_texto_antes_depois_do_link(p_tag, link):
    """Devolve (texto_antes, texto_depois) do <a> dentro do paragrafo de
    referencia -- mesma extracao usada tanto pro hyperlink dentro do corpo
    (caminho antigo, mantido como reserva) quanto pra nota de rodape real."""
    filhos = list(p_tag.children)
    idx = filhos.index(link)
    antes = "".join(s.get_text() if isinstance(s, Tag) else str(s) for s in filhos[:idx])
    depois = "".join(s.get_text() if isinstance(s, Tag) else str(s) for s in filhos[idx + 1:])
    return antes, depois


def _docx_criar_parte_notas(document, notas):
    """Monta word/footnotes.xml com uma <w:footnote> por item de `notas`
    (lista de (id_int, p_tag), na ordem 1, 2, 3...) e relaciona a parte ao
    documento principal -- depois disso, qualquer <w:footnoteReference
    w:id="N"/> no corpo do texto vira uma nota de rodape de verdade."""
    import xml.sax.saxutils as sax
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    part = Part(PackURI("/word/footnotes.xml"), _DOCX_FOOTNOTES_CONTENT_TYPE, b"", document.part.package)

    tamanho_tw = int(_DOCX_FN_SIZE_PT * 2)  # w:sz e em "half-points"
    fonte_attrs = f'w:ascii="{_DOCX_BODY_FONT}" w:hAnsi="{_DOCX_BODY_FONT}"'

    def run_texto(texto):
        texto = (texto or "")
        if not texto:
            return ""
        return (
            f'<w:r><w:rPr><w:rFonts {fonte_attrs}/><w:sz w:val="{tamanho_tw}"/></w:rPr>'
            f'<w:t xml:space="preserve">{sax.escape(texto)}</w:t></w:r>'
        )

    partes_xml = [
        f'<w:footnotes xmlns:w="{_DOCX_W_NS}" xmlns:r="{_DOCX_R_NS}">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0">'
        '<w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    ]
    for id_int, p_tag in notas:
        link = p_tag.find("a", href=True)
        if link is not None:
            antes, depois = _docx_texto_antes_depois_do_link(p_tag, link)
            r_id = part.relate_to(link["href"], RT.HYPERLINK, is_external=True)
            corpo = (
                run_texto(antes)
                + f'<w:hyperlink r:id="{r_id}">'
                + f'<w:r><w:rPr><w:rFonts {fonte_attrs}/><w:color w:val="2B5FA3"/>'
                + f'<w:u w:val="single"/><w:sz w:val="{tamanho_tw}"/></w:rPr>'
                + f'<w:t xml:space="preserve">{sax.escape(link.get_text())}</w:t></w:r></w:hyperlink>'
                + run_texto(depois)
            )
        else:
            corpo = run_texto(p_tag.get_text())
        partes_xml.append(
            f'<w:footnote w:id="{id_int}"><w:p>'
            '<w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts {fonte_attrs}/><w:sz w:val="{tamanho_tw}"/>'
            '<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
            f'<w:r><w:rPr><w:rFonts {fonte_attrs}/><w:sz w:val="{tamanho_tw}"/></w:rPr>'
            '<w:t xml:space="preserve"> </w:t></w:r>'
            f'{corpo}</w:p></w:footnote>'
        )
    partes_xml.append("</w:footnotes>")
    part._blob = "".join(partes_xml).encode("utf-8")

    document.part.relate_to(part, _DOCX_FOOTNOTES_REL_TYPE)


def _docx_inserir_referencia_nota(paragraph, footnote_id):
    """Insere, no paragrafo docx, um <w:footnoteReference w:id="N"/> --
    python-docx nao expoe isso na API de alto nivel (Run nao tem um metodo
    pronto pra nota de rodape), entao o elemento e montado em XML cru e
    anexado direto no <w:p> do paragrafo."""
    from docx.oxml import parse_xml

    tamanho_tw = int(_DOCX_FN_SIZE_PT * 2)
    xml = (
        f'<w:r xmlns:w="{_DOCX_W_NS}"><w:rPr><w:rFonts w:ascii="{_DOCX_BODY_FONT}" '
        f'w:hAnsi="{_DOCX_BODY_FONT}"/><w:sz w:val="{tamanho_tw}"/>'
        '<w:vertAlign w:val="superscript"/></w:rPr>'
        f'<w:footnoteReference w:id="{footnote_id}"/></w:r>'
    )
    paragraph._p.append(parse_xml(xml))


def render_docx(html_content: str) -> bytes:
    """Gera a petição em .docx a partir do MESMO HTML ja preenchido/editado
    na tela (igual o /gerar-pdf recebe) -- texto, imagens e timbrado viram
    paragrafos/imagens nativos do Word, totalmente editaveis (inclusive
    reposicionar imagem, ajustar quebra de pagina etc. direto no Word, sem
    precisar voltar pro navegador)."""
    if Pt is None:
        raise RuntimeError(
            "A biblioteca python-docx não está instalada neste servidor. Rode: "
            "pip install python-docx (veja requirements.txt)."
        )
    from docx import Document

    soup = BeautifulSoup(html_content, "html.parser")
    toolbar = soup.find("div", class_="toolbar")
    if toolbar is not None:
        toolbar.decompose()

    main = soup.find("main", class_="petition") or soup.find("main")
    if main is None:
        raise ValueError('Modelo sem <main class="petition"> -- não é possível gerar o Word.')
    for nota_interna in main.find_all("sup", class_="note"):
        nota_interna.decompose()

    # Referencias -- viram notas de rodape DE VERDADE do Word (ver bloco
    # acima), nao mais paragrafos no fim do corpo: o Word entao recalcula
    # sozinho em qual pagina cada uma cai, exatamente o que se pediu ("as
    # referencias continuam no fim da ultima pagina, nao no rodape das
    # paginas em que sao citadas" -- so acontecia porque o Word nao tinha
    # nenhum motivo pra tratar aquele texto como nota de rodape de verdade).
    notas_ids = {}
    notas = []
    endnotes = main.find("div", class_="endnotes")
    if endnotes is not None:
        # extract() (nao decompose()) em CADA <p> antes de tirar a div do
        # ar -- decompose() destroi recursivamente todo o conteudo interno
        # dos filhos tambem, entao decompor a div INTEIRA de uma vez
        # apagaria o texto desses mesmos <p> que acabamos de guardar em
        # `notas`, e cada nota de rodape sairia vazia (so o numero, sem
        # texto nem link).
        for p_tag in list(endnotes.find_all("p", class_="fn", id=True)):
            m = re.search(r"\d+", p_tag["id"])
            if not m:
                continue
            id_int = int(m.group())
            p_tag.extract()
            notas.append((id_int, p_tag))
            notas_ids[f"nota{id_int}"] = id_int
        endnotes.decompose()
        notas.sort(key=lambda t: t[0])

    thead_img = soup.select_one("thead img")
    tfoot_img = soup.select_one("tfoot img")

    doc = Document()
    if notas:
        _docx_criar_parte_notas(doc, notas)
    estilo = doc.styles["Normal"]
    estilo.font.name = _DOCX_BODY_FONT
    estilo.font.size = Pt(_DOCX_BODY_SIZE_PT)
    estilo.paragraph_format.line_spacing = 1.15
    estilo.paragraph_format.space_before = Pt(0)
    estilo.paragraph_format.space_after = Pt(0)

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)
    # top/bottom margin e header/footer_distance sao recalculados abaixo, na
    # altura real do timbrado (ver _docx_set_brand_image) -- um valor fixo
    # aqui ficava ora apertado (imagem maior que a reserva, invadindo o
    # corpo do texto) ora com sobra de espaco em branco, dependendo do
    # timbrado de cada arquivo.
    section.top_margin = Cm(3.0)
    section.bottom_margin = Cm(2.6)
    # distancia ZERO da borda: as faixas do timbrado sangram ate o topo/base da
    # pagina (como no PDF e no navegador); 0,3 cm deixava uma tira branca
    # acima da faixa de cima e abaixo da faixa de baixo.
    section.header_distance = Cm(0)
    section.footer_distance = Cm(0)

    altura_header = _docx_set_brand_image(
        section.header, thead_img, section.page_width, section.left_margin, section.right_margin
    )
    altura_footer = _docx_set_brand_image(
        section.footer, tfoot_img, section.page_width, section.left_margin, section.right_margin
    )
    if altura_header:
        section.top_margin = Emu(int(altura_header) + int(Cm(0.6)))  # mesma folga do PDF (~0,6 cm)
    if altura_footer:
        section.bottom_margin = Emu(int(altura_footer) + int(Cm(0.3)))

    largura_conteudo = section.page_width - section.left_margin - section.right_margin
    largura_cropada = int(largura_conteudo * 0.6)
    largura_full_page = int(largura_conteudo * 0.95)
    largura_coluna = int(largura_conteudo * 0.46)  # duas colunas + respiro entre elas

    for filho in main.children:
        _docx_render_block(doc, filho, largura_cropada, largura_full_page, notas_ids)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# Quando um campo nao e encontrado, o span NAO fica intocado com o texto de
# exemplo do modelo (isso ja causou petição real com "REGIONAL DA LAPA" --
# um foro plausivel mas errado, porque o campo tinha ficado sem preencher e
# ninguem percebeu que aquilo era so o texto de exemplo do modelo). Em vez
# disso, o span vira um placeholder visivelmente "em branco" (mesmo estilo
# tracejado/cinza dos campos .blank do modelo), com uma dica do que fazer.
_BLANK_HINTS = {
    "comarca_foro": (
        "[FORO A DEFINIR — cliente na Capital/SP: consulte o CEP em "
        "https://www.tjsp.jus.br/app/CompetenciaTerritorial]"
    ),
    "gratuidade_documentos": "[listar os documentos juntados para a gratuidade]",
    "gratuidade_renda_mensal": "[renda mensal — ver planilha de despesas]",
    "gratuidade_percentual_comprometido": "[% comprometido — ver planilha de despesas]",
    "gratuidade_saldo_residual": "[saldo residual — ver planilha de despesas]",
    "cliente_idade": "[idade — ver RG/CNH/certidão de nascimento]",
    "nome_plano_autogestao": "[nome do plano — ver carteirinha]",
}
_BLANK_HINT_PADRAO = "[dado não encontrado nos documentos — preencher manualmente]"

_NUMERAIS_ROMANOS = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii"]

# O prompt pede pra IA nao numerar os itens (a numeracao e nossa), mas na
# pratica o laudo de origem costuma ja ter cada item numerado/pontuado (ex:
# "1- Dermolipectomia...", "(i)Mamoplastia...", ". Gluteoplastia...") e a IA
# as vezes copia esse prefixo junto -- daí "(i) (i)Dermolipectomia" (numeral
# nosso + numeral copiado) ou "(iv) . Dermolipectomia" (numeral nosso +
# pontuacao solta). Tira qualquer marcador desse tipo do INICIO do item antes
# de aplicar nossa propria numeracao.
_MARCADOR_ITEM_RE = re.compile(
    r"^(?:\(\s*(?:[ivxIVX]{1,4}|\d{1,2})\s*\)[\.\-:]?\s*"  # (i) / (I) / (1) + opcional . - :
    r"|\d{1,2}[\.\-:\)]\s*"                                 # 1- / 1. / 1) / 1:
    r"|[\.\-:;]+\s*)"                                       # pontuacao solta no inicio
)


def _limpar_item_procedimento(item):
    item = (item or "").strip()
    anterior = None
    while anterior != item:
        anterior = item
        item = _MARCADOR_ITEM_RE.sub("", item, count=1).strip()
    return item


def _sem_acento_minusculo(texto):
    return _normalize_text(texto or "").lower()


_PROCEDIMENTO_GENERICO_RE = re.compile(
    r"^(demais|outros|todos os|cirurgias? (plasticas? )?reparadoras?|procedimentos? (cirurgicos? )?reparadores?)\b"
)


def _remover_procedimentos_repetidos(itens):
    """Tira da lista de procedimentos (a) itens idênticos, (b) itens
    contidos em outro mais completo ("Mastopexia" x "Mastopexia com prótese")
    e (c) frases genéricas que só repetem os específicos ("Cirurgia
    reparadora em região de abdome e mamas") -- problema visto na petição
    gerada: o laudo traz essa frase geral e ela virava um procedimento
    repetido. A ordem original é mantida."""
    limpos = [i for i in itens if i]
    if len(limpos) < 2:
        return limpos
    norm = [re.sub(r"\s+", " ", _sem_acento_minusculo(i)).strip(" .;") for i in limpos]
    manter = []
    for idx, (item, n) in enumerate(zip(limpos, norm)):
        if _PROCEDIMENTO_GENERICO_RE.match(n):
            continue
        repetido = False
        for j, outro in enumerate(norm):
            if j == idx:
                continue
            if n == outro and j < idx:
                repetido = True  # idêntico a um anterior
            elif n != outro and len(n) >= 6 and n in outro:
                repetido = True  # contido num item mais completo
        if not repetido:
            manter.append(item)
    return manter or limpos


def _formatar_procedimentos(lista):
    """procedimentos_lista vem da IA como array (um item por procedimento,
    sem numeracao) -- aqui vira o texto corrido numerado em algarismos
    romanos que o modelo de peticao usa, ex: "(i) X; (ii) Y; (iii) Z."."""
    if not lista:
        return None
    itens = []
    lista = _remover_procedimentos_repetidos([_limpar_item_procedimento(i) for i in lista])
    for idx, item in enumerate(lista):
        item = _limpar_item_procedimento(item)
        if not item:
            continue
        numeral = _NUMERAIS_ROMANOS[idx] if idx < len(_NUMERAIS_ROMANOS) else str(idx + 1)
        itens.append(f"({numeral}) {item}")
    if not itens:
        return None
    return "; ".join(itens) + "."


def _insert_fatos_lista(soup, itens):
    """Insere a narrativa cronologica dos fatos como uma sequencia dinamica
    de paragrafos dentro do container [data-field-list="fatos_lista"] --
    quantos itens fatos_lista tiver, tantos paragrafos aparecem (sem o teto
    fixo de 3 paragrafos que existia antes e forcava resumir o historico).
    Devolve True se preencheu, False se removeu o container (sem fatos)."""
    container = soup.select_one('[data-field-list="fatos_lista"]')
    if container is None:
        return False
    itens = [t.strip() for t in (itens or []) if t and t.strip()]
    if not itens:
        container.decompose()
        return False
    container.clear()
    for texto in itens:
        p = soup.new_tag("p")
        p["class"] = "fill"
        p["contenteditable"] = "true"
        p.string = texto
        container.append(p)
    return True


def _formatar_lista_documentos(lista):
    """gratuidade_documentos_lista vem da IA como array (um tipo de \
documento por item) -- aqui vira prosa corrida em portugues, ex: \
"declaração de pobreza, CTPS e holerite"."""
    itens = [t.strip() for t in (lista or []) if t and t.strip()]
    if not itens:
        return None
    if len(itens) == 1:
        return itens[0]
    return ", ".join(itens[:-1]) + " e " + itens[-1]


# O modelo da peticao e todo no feminino ("A Requerente", "brasileira"), mas o
# texto que a IA redige as vezes sai "o Requerente"/"do Requerente" (cliente
# com nome ou documento que sugere outro genero). A peticao tem que usar UM
# termo so, do comeco ao fim: aqui tudo vira feminino. Pra mudar o termo unico
# no futuro, e so trocar este mapa (e o "Requerente" no modelo HTML).
_REQUERENTE_ARTIGO_FEMININO = {"o": "a", "do": "da", "ao": "à", "pelo": "pela", "no": "na", "num": "numa"}
_REQUERENTE_MASCULINO_RE = re.compile(
    r"\b(" + "|".join(_REQUERENTE_ARTIGO_FEMININO) + r")(\s+)(Requerente)\b", re.IGNORECASE
)


def _requerente_para_feminino(texto):
    def troca(m):
        artigo = m.group(1)
        novo = _REQUERENTE_ARTIGO_FEMININO[artigo.lower()]
        if artigo[0].isupper():
            novo = novo[0].upper() + novo[1:]
        return f"{novo}{m.group(2)}{m.group(3)}"

    return _REQUERENTE_MASCULINO_RE.sub(troca, texto)


def _normalizar_requerente(valor):
    """Aplica _requerente_para_feminino em todo texto de `valor` (str, lista ou dict)."""
    if isinstance(valor, str):
        return _requerente_para_feminino(valor)
    if isinstance(valor, list):
        return [_normalizar_requerente(v) for v in valor]
    if isinstance(valor, dict):
        return {k: _normalizar_requerente(v) for k, v in valor.items()}
    return valor


def _inserir_aviso_leitura(soup, nomes):
    """Faixa de aviso no painel de edicao (nao sai impressa, nem no PDF/Word)
    listando os arquivos que a IA nao conseguiu ler -- sem isso, os campos
    desses documentos aparecem como "dado nao encontrado" e parece que a
    informacao nao existe neles."""
    toolbar = soup.find("div", class_="toolbar")
    if toolbar is None:
        return
    aviso = soup.new_tag("div")
    aviso["style"] = (
        "background:#fff3cd;color:#7a4b00;border:1px solid #e0b252;border-radius:4px;"
        "padding:8px 12px;margin:8px 0;font-size:13px;"
    )
    aviso.string = (
        "⚠ Não foi possível ler estes arquivos (serviço de IA indisponível ou sobrecarregado): "
        + "; ".join(nomes)
        + ". Os campos que dependem deles ficaram em branco — gere a petição novamente."
    )
    h1 = toolbar.find("h1")
    if h1 is not None:
        h1.insert_after(aviso)
    else:
        toolbar.insert(0, aviso)


def fill_template(template_path: Path, output_path: Path, data: dict, files=None):
    data = _normalizar_requerente(data)
    with open(template_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")
    if data.get("_arquivos_nao_lidos"):
        _inserir_aviso_leitura(soup, data["_arquivos_nao_lidos"])

    field_values = {
        "comarca_foro": resolve_comarca_foro(data),
        "email_requerente": data.get("cliente_email"),
        "cliente_idade": data.get("cliente_idade"),
        "requerida_nome": _nome_requerida(data.get("operadora_nome")),
        "requerida_cnpj": data.get("operadora_cnpj"),
        "requerida_logradouro": _logradouro_requerida(data.get("operadora_logradouro")),
        "requerida_numero": data.get("operadora_numero"),
        "requerida_bairro": _so_primeira_maiuscula(data.get("operadora_bairro")),
        "requerida_cidade": _so_primeira_maiuscula(data.get("operadora_cidade")),
        "requerida_uf": data.get("operadora_uf"),
        "requerida_cep": data.get("operadora_cep"),
        "requerida_email": (data.get("operadora_email") or "").strip().lower() or data.get("operadora_email"),
        "carteirinha_numero": data.get("carteirinha_numero"),
        "nome_plano_autogestao": data.get("plano_nome_autogestao"),
        "peso_perdido": data.get("peso_perdido_kg"),
        "comorbidades_1": _sem_frases_repetidas(data.get("comorbidades_fisicas_1")),
        "comorbidades_2": _sem_frases_repetidas(data.get("comorbidades_fisicas_2")),
        "comorbidades_psicologicas": _sem_frases_repetidas(data.get("comorbidades_psicologicas")),
        "outros_laudos": data.get("outros_laudos_paragrafo"),
        "lipedema_1": data.get("lipedema_paragrafo_1"),
        "lipedema_2": data.get("lipedema_paragrafo_2"),
        "medico_nome_crm": data.get("medico_nome_crm"),
        "procedimentos": _formatar_procedimentos(data.get("procedimentos_lista")),
        "psicologa_nome_crp": data.get("psicologa_nome_crp"),
        "danos_psicologicos": _sem_frases_repetidas(data.get("danos_psicologicos_paragrafo")),
        "danos_morais_laudo_1": _sem_frases_repetidas(data.get("danos_morais_laudo_1")),
        "danos_morais_laudo_2": _sem_frases_repetidas(data.get("danos_morais_laudo_2")),
        "danos_morais_relacao": data.get("danos_morais_relacao"),
        "gratuidade_documentos": _formatar_lista_documentos(data.get("gratuidade_documentos_lista")),
        "gratuidade_renda_mensal": data.get("gratuidade_renda_mensal"),
        "gratuidade_percentual_comprometido": data.get("gratuidade_percentual_comprometido"),
        "gratuidade_saldo_residual": data.get("gratuidade_saldo_residual"),
        "data_atual": data_atual_extenso(),
    }

    filled, skipped = [], []

    # requerida_complemento fica FORA do field_values genérico de propósito:
    # a maioria das operadoras não tem complemento (sala/andar/bloco), e isso
    # é normal -- não é um dado "não encontrado" que mereça o placeholder
    # cinza padrão. Igual ao cliente_endereco_complemento (ver
    # build_qualificacao_partes), o valor já sai com a vírgula embutida e o
    # span some sozinho (fica vazio) quando não há complemento.
    complemento_operadora = (data.get("operadora_complemento") or "").strip()
    for span in soup.select('[data-field="requerida_complemento"]'):
        set_field_text(span, f", {complemento_operadora}" if complemento_operadora else "")

    nome_cliente_raw = data.get("cliente_nome_completo")
    nome, resto_qualificacao = build_qualificacao_partes(data)
    qual_spans = soup.select('[data-field="qualificacao_requerente"]')
    if not nome_cliente_raw:
        skipped.append("qualificacao_requerente")
    else:
        for span in qual_spans:
            span.clear()
            strong = soup.new_tag("strong")
            strong.string = f"{nome.upper()} (Requerente),"
            span.append(strong)
            span.append(" " + resto_qualificacao)
        filled.append("qualificacao_requerente")

    for field_name, value in field_values.items():
        spans = soup.select(f'[data-field="{field_name}"]')
        if field_name == "outros_laudos":
            # opcional: sem outros laudos na pasta, o parágrafo inteiro sai
            if not (value or "").strip():
                for span in spans:
                    alvo = span.find_parent("p") or span
                    alvo.decompose()
                continue
            partes = [t.strip() for t in re.split(r"\n\s*\n", value.strip()) if t.strip()]
            for span in spans:
                span["class"] = ["fill"]
                set_field_text(span, partes[0])
                pai = span.find_parent("p")
                for extra in partes[1:]:
                    novo = soup.new_tag("p")
                    sp = soup.new_tag("span")
                    sp["class"] = ["fill"]
                    sp["contenteditable"] = "true"
                    sp.string = extra
                    novo.append(sp)
                    (pai or span).insert_after(novo)
            filled.append(field_name)
            continue
        if not value:
            skipped.append(field_name)
            hint = _BLANK_HINTS.get(field_name, _BLANK_HINT_PADRAO)
            for span in spans:
                span["class"] = ["blank"]
                set_field_text(span, hint)
            continue
        for span in spans:
            if "blank" in span.get("class", []):
                span["class"] = ["fill"]
            set_field_text(span, value)
        filled.append(field_name)

    # "com sede na Rua <logradouro>": se o logradouro já traz o tipo (Avenida,
    # Alameda, Rodovia...), o "Rua " fixo do modelo sai ("Rua Avenida Paulista").
    for span in soup.select('[data-field="requerida_logradouro"]'):
        if _TIPOS_LOGRADOURO_RE.match(span.get_text().strip()):
            anterior = span.previous_sibling
            if isinstance(anterior, NavigableString) and str(anterior).endswith("Rua "):
                anterior.replace_with(str(anterior)[: -len("Rua ")])

    checkbox_map = {
        "cond-gratuidade": data.get("tem_declaracao_gratuidade"),
        "cond-negativa": (
            (not data["recebeu_negativa_formal"])
            if data.get("recebeu_negativa_formal") is not None else None
        ),
        "cond-lipedema": data.get("menciona_lipedema"),
    }
    for cb_id, checked in checkbox_map.items():
        if checked is None:
            continue
        cb = soup.find("input", id=cb_id)
        if cb is None:
            continue
        if checked:
            cb["checked"] = ""
        elif cb.has_attr("checked"):
            del cb["checked"]

    title_tag = soup.find("title")
    nome_cliente = data.get("cliente_nome_completo")
    if title_tag and nome_cliente:
        title_tag.string = f"Petição Inicial - {nome_cliente}"

    photo_filled, photo_skipped = _insert_doc_photos(soup, data, files)
    filled += photo_filled
    skipped += photo_skipped

    # cond-planilha so fica marcado se a foto da planilha realmente entrou
    # (nao so porque a IA disse um nome de arquivo) -- assim o paragrafo
    # "a Requerente junta planilha demonstrativa..." nunca aparece sem a
    # imagem correspondente de fato anexada.
    cb_planilha = soup.find("input", id="cond-planilha")
    if cb_planilha is not None:
        if "gratuidade_planilha" in photo_filled:
            cb_planilha["checked"] = ""
        elif cb_planilha.has_attr("checked"):
            del cb_planilha["checked"]

    if data.get("fatos_ordem_fixa"):
        # agente de fatos: ordem = numeração dos documentos, sem reordenar por data
        fatos = [i["texto"] for i in data.get("fatos_lista") or [] if isinstance(i, dict) and i.get("texto")]
    else:
        fatos = _ordenar_fatos(data.get("fatos_lista"))
    (filled if _insert_fatos_lista(soup, fatos) else skipped).append("fatos_lista")

    output_path.write_text(str(soup), encoding="utf-8")
    return filled, skipped


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def unique_output_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    n = 2
    while True:
        candidate = path.with_name(f"{stem} ({n}){suffix}")
        if not candidate.exists():
            return candidate
        n += 1


def main():
    parser = argparse.ArgumentParser(description="Preenche a petição inicial a partir da pasta de documentos de um cliente.")
    parser.add_argument("pasta", help="Caminho da pasta com os documentos do cliente")
    parser.add_argument("--output", help="Caminho do HTML de saída (padrão: dentro da pasta do cliente)")
    parser.add_argument("--template", default=str(DEFAULT_TEMPLATE), help="Caminho do modelo HTML base")
    parser.add_argument("--model", default=DEFAULT_MODEL, help=f"Modelo da API (padrão: {DEFAULT_MODEL})")
    parser.add_argument("--dry-run", action="store_true", help="Só mostra os lotes que seriam enviados, sem chamar a API")
    args = parser.parse_args()

    folder = Path(args.pasta).resolve()
    if not folder.is_dir():
        print(f"Pasta não encontrada: {folder}")
        sys.exit(1)

    template_path = Path(args.template).resolve()
    if not template_path.is_file():
        print(f"Modelo não encontrado: {template_path}")
        sys.exit(1)

    files = find_documents(folder)
    if not files:
        print(f"Nenhum PDF/PNG/JPG encontrado em {folder}")
        sys.exit(1)

    print(f"Encontrados {len(files)} documentos em {folder}:")
    for f in files:
        marca = ""
        if f.suffix.lower() == ".pdf" and _pdf_como_markdown(f) is not None:
            marca = "  [vai como markdown — texto digital, não como imagem]"
        print(f"  - {f.relative_to(folder)} ({f.stat().st_size / 1024:.0f} KB){marca}")

    batches = make_batches(files)
    print(f"\nSerão enviados {len(batches)} lote(s) para o modelo {args.model}:")
    for i, batch in enumerate(batches, 1):
        total_kb = sum(f.stat().st_size for f in batch) / 1024
        print(f"  Lote {i}: {len(batch)} arquivo(s), ~{total_kb:.0f} KB -> {[f.name for f in batch]}")

    if args.dry_run:
        print("\n(--dry-run: nenhuma chamada de API foi feita)")
        return

    try:
        client = make_client()
    except Exception as e:
        print(f"Erro ao criar cliente da API: {e}")
        sys.exit(1)
    if provider() != "anthropic":
        print(f"\nProvedor de leitura: {provider()} (no lugar da Anthropic).")

    print()
    all_results = processar_lotes(client, args.model, batches)

    data, conflicts = merge_results(all_results)
    completar_dados_operadora(client, args.model, files, data)
    import agente_fatos
    agente_fatos.aplicar_agente_fatos(client, args.model, files, data)

    output_path = Path(args.output).resolve() if args.output else folder / f"Petição Inicial - {folder.name}.html"
    output_path = unique_output_path(output_path)

    filled, skipped = fill_template(template_path, output_path, data, files=files)

    print("\n" + "=" * 70)
    print(f"Petição gerada em: {output_path}")
    print("=" * 70)
    print(f"\nCampos preenchidos ({len(filled)}): {', '.join(filled)}")
    if skipped:
        print(f"\nCampos NÃO encontrados nos documentos ({len(skipped)}) — revisar manualmente:")
        for s in skipped:
            print(f"  - {s}")
    if data.get("_arquivos_nao_lidos"):
        print(f"\n⚠ ARQUIVOS NÃO LIDOS (API indisponível) — gere de novo: {', '.join(data['_arquivos_nao_lidos'])}")
    if conflicts:
        print(f"\n⚠ DIVERGÊNCIAS entre documentos — confirme manualmente:")
        for k, vals in conflicts.items():
            print(f"  - {k}: {vals}")
    if data.get("observacoes_divergencias"):
        print(f"\nObservações da IA: {data['observacoes_divergencias']}")
    print(
        "\nLembrete: Comarca/Foro e nº da Vara NÃO são preenchidos automaticamente "
        "(dependem de decisão jurídica) — ajuste manualmente no arquivo gerado."
    )
    print("Abra o HTML no navegador, revise os campos amarelos e os checkboxes do topo antes de imprimir/protocolar.")


if __name__ == "__main__":
    main()
