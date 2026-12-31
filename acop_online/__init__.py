"""Integração opcional com o painel. Cada aplicação mantém sua própria sessão."""
import os
from urllib.parse import urlsplit

from flask import Flask
from werkzeug.wrappers import Response


def create_app():
    from .custo import install

    app = Flask(__name__, template_folder=".", static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
    install(app)
    return app


def configurado():
    url = os.getenv("SUPABASE_URL", "").strip()
    chave = os.getenv("SUPABASE_SECRET_KEY", "").strip()
    senha = os.getenv("ADMIN_TOKEN", "").strip()
    segredo = os.getenv("CUSTO_SESSION_SECRET", "").strip()
    try:
        destino = urlsplit(url)
        origem_valida = (
            destino.scheme == "https" and destino.hostname and not destino.username
            and not destino.query and not destino.fragment
        )
    except ValueError:
        return False
    return bool(
        origem_valida and chave and senha
        and os.getenv("CUSTO_LOCAL", "").strip().lower() in ("", "0", "false")
        and len(segredo) >= 32 and segredo not in (senha, chave)
    )


def integrar(painel):
    """Monta /custo uma única vez na inicialização, sem consultar o banco."""
    if os.getenv("CUSTO_ATIVO", "").strip().lower() not in ("1", "true"):
        return

    privado = None
    if configurado():
        try:
            privado = create_app()
        except Exception as erro:
            painel.logger.error("Falha ao iniciar o Custo (%s).", type(erro).__name__)
    else:
        painel.logger.warning("Custo desabilitado por configuração incompleta.")

    publico = painel.wsgi_app
    painel.config["CUSTO_DISPONIVEL"] = privado is not None

    def distribuir(environ, start_response):
        path = environ.get("PATH_INFO", "")
        if path != "/custo" and not path.startswith("/custo/"):
            return publico(environ, start_response)
        if privado is None:
            return Response("Custo indisponível.", status=503)(environ, start_response)
        return privado(environ, start_response)

    painel.wsgi_app = distribuir
