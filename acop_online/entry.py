"""Mantém o painel original no comando gunicorn acop_online.entry:app."""
import os
from app import app as painel
from werkzeug.wrappers import Response
from . import create_app


def configurado():
    return (
        os.getenv("CUSTO_LOCAL") != "1"
        and os.getenv("SUPABASE_URL", "").startswith("https://")
        and bool(os.getenv("SUPABASE_SECRET_KEY", "").strip())
        and bool(os.getenv("ADMIN_TOKEN", "").strip())
        and len(os.getenv("CUSTO_SESSION_SECRET", "").strip()) >= 32
        and os.getenv("CUSTO_SESSION_SECRET") not in (
            os.getenv("ADMIN_TOKEN"), os.getenv("SUPABASE_SECRET_KEY")
        )
    )


# O painel continua acessível mesmo com o módulo desativado.
ativo = os.getenv("CUSTO_ATIVO", "").lower() in ("true", "1")
privado = create_app() if ativo and configurado() else None


@painel.after_request
def link_custo(res):
    from flask import request
    if (privado and request.path == "/" and request.method == "GET"
        and res.status_code == 200 and res.mimetype == "text/html"
        and not res.is_streamed and not res.headers.get("Content-Encoding")):
        html = res.get_data(as_text=True)
        marker = '<a id="downloadLink"'
        if marker in html and 'href="/custo/"' not in html:
            res.set_data(html.replace(
                marker, '<a href="/custo/" class="secondary">Custo Online</a> '+marker, 1
            ))
    return res


def app(environ, start_response):
    path = environ.get("PATH_INFO", "")
    if path == "/custo" or path.startswith("/custo/"):
        if privado is None:
            status = 503 if ativo else 404
            return Response("Custo indisponível.", status=status)(environ, start_response)
        return privado(environ, start_response)
    return painel(environ, start_response)
