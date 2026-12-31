"""Área autenticada. As aprovações não gravam no histórico do painel público."""

import os, hmac, secrets
from datetime import datetime, timedelta, timezone
from pathlib import Path
from collections import deque
from time import monotonic
from threading import Lock
import logging
from tempfile import TemporaryDirectory
from io import BytesIO
from flask import Blueprint, session, request, send_file, render_template, redirect
from werkzeug.exceptions import HTTPException
from km_processor import merge_source, write_report_from_payload
from detailed_report import detailed_report
from .model import MissingTransporta, check, period, parse, proposal, totals
from .store import Store, Conflict
from .report import dashboard, export


def now():
    return datetime.now(timezone(timedelta(hours=-4))).isoformat(timespec="seconds")


def install(app):
    store = Store()
    bp = Blueprint("cv", __name__, url_prefix="/custo")
    token = os.getenv("ADMIN_TOKEN", "").strip()
    app.secret_key = os.getenv("CUSTO_SESSION_SECRET") or secrets.token_hex(32)
    app.config.update(
        SESSION_COOKIE_NAME="acop_custo",
        SESSION_COOKIE_PATH="/custo",
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SECURE=not store.local,
        PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
    )

    attempts = deque()
    attempts_lock = Lock()

    @bp.before_request
    def auth():
        if request.method == "POST" and request.headers.get("X-Custo") != "1":
            return {"error": "Requisição inválida."}, 403
        if request.endpoint in ("cv.home", "cv.login"):
            return
        if not session.get("actor"):
            if request.endpoint == "cv.panel":
                return redirect("/custo/")
            return {"error": "Entre para acessar o Custo."}, 401

    @bp.after_request
    def secure(r):
        r.headers["Cache-Control"] = "no-store"
        r.headers["X-Frame-Options"] = "DENY"
        r.headers["X-Content-Type-Options"] = "nosniff"
        return r

    @bp.errorhandler(Exception)
    def failure(err):
        if isinstance(err, Conflict):
            return {
                "error": "A versão mudou. Atualize a página antes de continuar."
            }, 409
        if isinstance(err, ValueError):
            return {"error": str(err)[:350]}, 400
        if isinstance(err, HTTPException):
            return {"error": "Verifique a solicitação e o limite de 25 MB."}, err.code
        app.logger.error(
            "Falha no Custo em %s • %s", request.endpoint, type(err).__name__
        )
        return {
            "error": "Não foi possível concluir. Confira a conexão, a configuração e a tabela custo_meses."
        }, 503

    @bp.get("/")
    def home():
        return send_file(Path(__file__).with_name("custo.html"))

    @bp.post("/login")
    def login():
        if not token or (not store.local and not os.getenv("CUSTO_SESSION_SECRET")):
            return {
                "error": "Configure ADMIN_TOKEN e CUSTO_SESSION_SECRET no servidor."
            }, 503
        p = request.get_json()
        if not isinstance(p, dict):
            return {"error": "Informe nome e senha."}, 400
        with attempts_lock:
            current_time = monotonic()
            while attempts and current_time - attempts[0] >= 60:
                attempts.popleft()
            if len(attempts) >= 20:
                return {"error": "Aguarde um minuto antes de tentar novamente."}, 429
        if not hmac.compare_digest(str(p.get("password", "")).encode(), token.encode()):
            with attempts_lock:
                attempts.append(monotonic())
            return {"error": "Senha inválida."}, 403
        who = str(p.get("user", "")).strip()
        check(2 <= len(who) <= 60, "Informe o seu nome.")
        session.clear()
        session.permanent = True
        session["actor"] = who
        return {"ok": True}

    @bp.post("/logout")
    def logout():
        session.clear()
        return {"ok": True}

    def get(m):
        period(m)
        return store.get(m)

    def check_table(timeout=(5, 20)):
        if not store.local:
            result = store.call(
                "GET", {"select": "mes,rev,aprovado,corpo", "limit": "0"},
                timeout=timeout,
            )
            if result != []:
                raise RuntimeError("Resposta inesperada ao verificar a tabela.")

    @bp.get("/verificar")
    def verify_database():
        check_table()
        return {"ok": True, "banco": "local" if store.local else "supabase"}

    def check_at_boot():
        log = logging.getLogger("gunicorn.error")
        try:
            check_table(timeout=(2, 3))
        except Exception as error:
            log.warning("ACOP custo_meses leitura falhou (%s)", type(error).__name__)
        else:
            log.info("ACOP custo_meses leitura OK (limit=0)")

    @bp.get("/state")
    def current():
        months = store.months()
        m = request.args.get("mes") or next(iter(months), "")
        s = get(m) if m else dict(rev=0, data=None, pending=None, log=[])
        base = s["data"]
        if base:
            base["daily"] = totals(base["rows"], base["start"], base["end"])
        if s["pending"]:
            s["pending"] = s["pending"]["summary"]
        return dict(s, month=m, months=months, user=session["actor"], local=store.local)

    def stage(m, s, base, summary):
        if s["pending"]:
            raise Conflict()
        summary.update(actor=session["actor"], at=now())
        s["pending"] = dict(summary=summary, base=base)
        store.save(m, s)
        return {"month": m}

    @bp.post("/import")
    def ingest():
        f = request.files.get("file")
        check(
            f and f.filename.lower().endswith((".xlsx", ".xlsm")),
            "Envie uma planilha .xlsx ou .xlsm.",
        )
        try:
            m, base = parse(
                f.stream,
                int(request.form.get("a") or 0),
                int(request.form.get("b") or 0),
                manual={
                    k[4:]: v for k, v in request.form.items() if k.startswith("trp_")
                },
            )
        except MissingTransporta as exc:
            return {"error": str(exc), "missing": exc.rows}, 422
        except ValueError:
            raise
        except Exception as e:
            raise ValueError(
                "Excel inválido. Recalcule e salve o arquivo antes da importação."
            ) from e
        s = get(m)
        old = s["data"]
        a, b = base["start"], base["end"]
        check(
            not old or (a <= old["start"] and b >= old["end"]),
            "O período não cobre toda a base aprovada. Envie a competência completa para evitar perda de dias.",
        )
        msg = (
            "Ao aprovar, toda a programação anterior deste mês será substituída."
            if old
            else "Primeira importação da competência."
        )
        return stage(
            m,
            s,
            base,
            dict(
                kind="import",
                label=f.filename[:160],
                note=msg,
                detail=f"{len(base['rows'])} registros • dias {a:02} a {b:02} • {base['ignored']} marcações fora da vigência excluídas",
                warnings=base["warnings"],
                days=list(range(a, b + 1)),
                before=totals(old["rows"], a, b) if old else [],
                after=totals(base["rows"], a, b),
            ),
        )

    def version():
        p = request.get_json()
        m = p.get("month", "")
        s = get(m)
        if s["rev"] != p.get("rev"):
            raise Conflict()
        return m, s, p

    @bp.post("/change")
    def change():
        m, s, p = version()
        check(s["data"], "Primeiro aprove a importação.")
        rows, summary = proposal(s["data"], p)
        return stage(m, s, dict(s["data"], rows=rows), summary)

    @bp.post("/decision")
    def decide():
        m, s, p = version()
        pending = s["pending"]
        check(pending and type(p.get("approve")) == bool, "Não há uma decisão válida.")
        stamp = now()
        if p["approve"]:
            s["data"] = dict(pending["base"], approved=stamp)
        summary = pending["summary"]
        s["log"].insert(
            0, dict(summary, approved=p["approve"], by=session["actor"], when=stamp)
        )
        s["pending"] = None
        store.save(m, s)
        return {"month": m}

    @bp.get("/excel")
    def excel():
        m = request.args.get("mes", "")
        s = get(m)
        draft = request.args.get("draft") == "1"
        base = (s["pending"] or {}).get("base") if draft else s["data"]
        check(base, "Nenhuma programação disponível.")
        a = int(request.args.get("a") or base["start"])
        b = int(request.args.get("b") or base["end"])
        return send_file(
            export(m, base, a, b),
            as_attachment=True,
            download_name=("PREVIA_" if draft else "")
            + f"Custo_{m}_{a:02}_a_{b:02}.xlsx",
        )

    @bp.get("/painel")
    def panel():
        return render_template("index.html", google_sheets_enabled=False, custo=True)

    @bp.get("/api/periodos")
    def months():
        return {
            "periodos": [
                dict(ano=period(m)[0], mes=period(m)[1])
                for m in store.months(approved=True)
            ]
        }

    def approved():
        y = int(request.args.get("ano", "0"))
        m = int(request.args.get("mes", "0"))
        key = f"{y}-{m:02}"
        base = get(key)["data"]
        check(base, "Escolha um mês aprovado.")
        result = merge_source(
            {}, dashboard(key, base), "custo_variavel", "Custo aprovado"
        )
        result.pop("originals", None)
        result["updated_at"] = result["sources"]["custo_variavel"]["updated_at"] = base[
            "approved"
        ]
        return dict(result, ready=True, periodo={"ano": y, "mes": m})

    @bp.get("/api/dashboard")
    def panel_data():
        return approved()

    @bp.get("/baixar-planilha")
    def panel_download():
        payload = approved()
        if request.args.get("resumo") == "detalhado":
            buf, name = detailed_report(
                payload, request.args.get("dia", ""), "custo_variavel"
            )
        else:
            name = "KM x Dia.xlsx"
            with TemporaryDirectory() as tmp:
                dest = Path(tmp) / name
                write_report_from_payload(payload, dest)
                buf = BytesIO(dest.read_bytes())
        return send_file(buf, download_name=name, as_attachment=True)

    app.register_blueprint(bp)
    # Com preload, conclua a consulta antes do fork para não herdar locks de importação.
    if not store.local and os.getenv("RENDER"):
        check_at_boot()
