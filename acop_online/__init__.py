"""Ponto de entrada privado para o módulo do Custo no serviço atual."""
from flask import Flask
from .custo import install


def create_app():
    app = Flask(__name__, template_folder=".", static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
    install(app)
    return app
