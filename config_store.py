"""Configurações salvas pela tela "Configurações" (hoje: a chave do Gemini).

Onde guarda: no Redis (REDIS_URL) quando existe -- na VPS (docker-compose) e no
Vercel com banco --, senão num arquivo local `config_local.json` (só no
computador; fora do Git). No Vercel sem banco não há onde guardar (disco
efêmero): a tela avisa e vale a variável de ambiente.

O valor salvo aqui TEM PRIORIDADE sobre a variável de ambiente, para dar para
trocar a chave sem mexer no servidor.
"""

import json
import os
import threading
import time
from pathlib import Path

CHAVE_REDIS = "sistema_iniciais:config"
_ARQUIVO = Path(__file__).resolve().parent / "config_local.json"
_TRAVA = threading.Lock()
_CACHE = {}  # nome -> (valor, instante)
_CACHE_S = 10.0
_cliente_redis = None


class ConfigIndisponivel(Exception):
    pass


def _url_redis():
    url = (os.environ.get("REDIS_URL") or os.environ.get("KV_URL") or "").strip()
    return url if url.startswith(("redis://", "rediss://")) else ""


def nome_backend():
    """"banco", "arquivo" ou None (sem onde guardar)."""
    if _url_redis():
        return "banco"
    if os.environ.get("VERCEL"):
        return None
    return "arquivo"


def _redis():
    global _cliente_redis
    if _cliente_redis is None:
        try:
            import redis
        except ImportError as e:
            raise ConfigIndisponivel("pacote 'redis' não instalado neste servidor") from e
        _cliente_redis = redis.Redis.from_url(
            _url_redis(), decode_responses=True, socket_connect_timeout=5, socket_timeout=5
        )
    return _cliente_redis


def _ler_tudo():
    backend = nome_backend()
    if backend == "banco":
        try:
            return dict(_redis().hgetall(CHAVE_REDIS))
        except Exception as e:  # noqa: BLE001 - qualquer falha do banco
            raise ConfigIndisponivel(f"banco inacessível ({type(e).__name__})") from e
    if backend == "arquivo":
        try:
            return json.loads(_ARQUIVO.read_text(encoding="utf-8"))
        except FileNotFoundError:
            return {}
        except (OSError, ValueError) as e:
            raise ConfigIndisponivel(f"não consegui ler config_local.json ({type(e).__name__})") from e
    return {}


def obter(nome):
    """Valor salvo (str) ou None. Nunca levanta: se o armazenamento falhar,
    devolve None e o sistema usa a variável de ambiente."""
    agora = time.monotonic()
    with _TRAVA:
        item = _CACHE.get(nome)
        if item and agora - item[1] < _CACHE_S:
            return item[0]
    try:
        valor = _ler_tudo().get(nome) or None
    except ConfigIndisponivel:
        return None
    with _TRAVA:
        _CACHE[nome] = (valor, agora)
    return valor


def salvar(nome, valor):
    backend = nome_backend()
    if backend is None:
        raise ConfigIndisponivel("este servidor não tem onde guardar a configuração (veja DEPLOY.md)")
    try:
        if backend == "banco":
            _redis().hset(CHAVE_REDIS, nome, valor)
        else:
            with _TRAVA:
                dados = _ler_tudo()
                dados[nome] = valor
                tmp = _ARQUIVO.with_suffix(".tmp")
                tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
                os.replace(tmp, _ARQUIVO)
    except ConfigIndisponivel:
        raise
    except Exception as e:  # noqa: BLE001
        raise ConfigIndisponivel(f"não consegui gravar ({type(e).__name__})") from e
    with _TRAVA:
        _CACHE.pop(nome, None)


def remover(nome):
    backend = nome_backend()
    try:
        if backend == "banco":
            _redis().hdel(CHAVE_REDIS, nome)
        elif backend == "arquivo":
            with _TRAVA:
                dados = _ler_tudo()
                if dados.pop(nome, None) is not None:
                    tmp = _ARQUIVO.with_suffix(".tmp")
                    tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
                    os.replace(tmp, _ARQUIVO)
    except Exception as e:  # noqa: BLE001
        raise ConfigIndisponivel(f"não consegui remover ({type(e).__name__})") from e
    with _TRAVA:
        _CACHE.pop(nome, None)
