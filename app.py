"""Aplicação web: histórico mensal, painel e download do KM X DIA."""
from __future__ import annotations

import io
from copy import deepcopy
import hmac
import json
import os
from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile

from flask import Flask, jsonify, render_template, request, send_file
import requests

from km_processor import merge_source, apply_non_operated, build_report, build_report_from_file, line_efficiency, line_values, write_report_from_payload
from supabase_history import SupabaseHistory
from detailed_report import detailed_report
from acop_online import integrar

app = Flask(__name__, template_folder=".")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
OUTPUT_DIR = Path("data")
REPORT = OUTPUT_DIR / "KM X DIA.xlsx"
DATA = OUTPUT_DIR / "dashboard.json"
SHEET_ID = os.environ.get("GOOGLE_SHEET_ID", "")
ADMIN_TOKEN = os.environ.get("ADMIN_TOKEN", "")
HISTORY = SupabaseHistory(os.environ.get("SUPABASE_URL", ""), os.environ.get("SUPABASE_SECRET_KEY", ""))
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}


@app.get("/")
def index():
    return render_template("index.html", google_sheets_enabled=bool(SHEET_ID))


def month_from_payload(payload: dict) -> tuple[int, int]:
    periods = set()
    for item in payload.get("daily", []):
        value = datetime.fromisoformat(item["data"])
        periods.add((value.year, value.month))
    if not periods:
        raise ValueError("Não foi possível identificar o mês pelas datas da planilha.")
    if len(periods) != 1:
        raise ValueError("A planilha deve conter datas de apenas um mês.")
    return periods.pop()


def normalized_payload(row: dict) -> dict:
    payload = row.get("dados_dashboard") or {}
    payload["periodo"] = {"ano": row["ano"], "mes": row["mes"]}
    payload["update_info"] = {"updated_at":row["atualizado_em"],"source_name":row["nome_arquivo"],"source_type":"supabase"}
    return payload


@app.get("/api/periodos")
def periods():
    if not HISTORY.enabled:
        return jsonify({"error": "Supabase não configurado no Render."}), 500
    try:
        return jsonify({"periodos": HISTORY.list_periods()})
    except Exception as error:
        app.logger.exception("Falha ao listar períodos")
        return jsonify({"error": str(error)}), 500


@app.get("/api/dashboard")
def dashboard():
    try:
        if HISTORY.enabled:
            year = request.args.get("ano", type=int)
            month = request.args.get("mes", type=int)
            row = HISTORY.get_month(year, month) if year and month else HISTORY.latest()
            if not row:
                return jsonify({"ready": False, "message": "Ainda não há um mês salvo no histórico."})
            payload = normalized_payload(row)
            # The first comparable date of a month may need a reference from the
            # previous month (for example, 01/11 compared with the prior Sunday).
            current_year, current_month = int(row["ano"]), int(row["mes"])
            previous_year, previous_month = (current_year - 1, 12) if current_month == 1 else (current_year, current_month - 1)
            payload["previous_line_daily_by_source"] = {}
            try:
                previous_row = HISTORY.get_month(previous_year, previous_month)
                if previous_row:
                    previous_payload = previous_row.get("dados_dashboard") or {}
                    previous_sources = previous_payload.get("sources") or {
                        previous_payload.get("source_type", "custo_variavel"): previous_payload
                    }
                    payload["previous_line_daily_by_source"] = {
                        key: source.get("line_daily", [])
                        for key, source in previous_sources.items()
                        if "line_daily" in source
                    }
            except Exception:
                app.logger.warning("Falha ao carregar linhas do mês anterior para comparação", exc_info=True)
            if not authorized():
                payload.pop("originals", None)
            return jsonify({"ready": True, **payload})
        if not DATA.exists():
            return jsonify({"ready": False, "message": "Ainda não há uma atualização processada."})
        payload = json.loads(DATA.read_text(encoding="utf-8"))
        if not authorized():
            payload.pop("originals", None)
        return jsonify({"ready": True, **payload})
    except Exception as error:
        app.logger.exception("Falha ao carregar o painel")
        return jsonify({"error": f"Falha ao carregar o histórico: {error}"}), 500


def authorized() -> bool:
    supplied = request.headers.get("X-Admin-Token", "").strip()
    expected = ADMIN_TOKEN.strip()
    return bool(expected and supplied) and hmac.compare_digest(supplied, expected)


@app.post("/api/admin/autenticar")
def authenticate_admin():
    if not ADMIN_TOKEN.strip():
        return jsonify({"error": "Configure ADMIN_TOKEN nas variáveis de ambiente do Render."}), 503
    if not authorized():
        return jsonify({"error": "Senha administrativa incorreta."}), 401
    return jsonify({"ok": True})


def save_local(payload: dict, temporary_report: Path) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile("w", encoding="utf-8", dir=OUTPUT_DIR, delete=False) as handle:
        json.dump(payload, handle, ensure_ascii=False)
        temporary_json = Path(handle.name)
    temporary_report.replace(REPORT)
    temporary_json.replace(DATA)


@app.post("/api/atualizar")
def update():
    if not authorized():
        return jsonify({"error": "Acesso não autorizado."}), 401
    if not HISTORY.enabled:
        return jsonify({"error": "Configure SUPABASE_URL e SUPABASE_SECRET_KEY no Render."}), 500
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(suffix=".xlsx", dir=OUTPUT_DIR, delete=False) as handle:
        temporary_report = Path(handle.name)
    temporary_upload = None
    try:
        start_raw = request.form.get("data_inicial")
        end_raw = request.form.get("data_final")
        mode = request.form.get("modo", "programado")
        upload = request.files.get("planilha")
        non_operated_upload = request.files.get("km_nao_realizada")
        if start_raw and end_raw:
            start = datetime.fromisoformat(start_raw).date()
            end = datetime.fromisoformat(end_raw).date()
        else:
            body = request.get_json(silent=True) or {}
            start_raw = body.get("data_inicial")
            end_raw = body.get("data_final")
            if not start_raw or not end_raw:
                return jsonify({"error": "Escolha a data inicial e a data final."}), 400
            start = datetime.fromisoformat(start_raw).date()
            end = datetime.fromisoformat(end_raw).date()
        if start.year != end.year or start.month != end.month:
            return jsonify({"error": "Para salvar no histórico, escolha datas do mesmo mês."}), 400
        if start > end:
            raise ValueError("A data inicial não pode ser maior que a final.")
        if mode not in {"programado", "quilometragem", "nao_realizada"}:
            raise ValueError("Tipo de atualização inválido.")
        source_type = "quilometragem" if mode == "quilometragem" else "custo_variavel"
        year, month = start.year, start.month

        if mode == "nao_realizada":
            if not non_operated_upload or not non_operated_upload.filename:
                return jsonify({"error": "Selecione a planilha de KM Não Realizada."}), 400
            extension = Path(non_operated_upload.filename).suffix.casefold()
            if extension not in ALLOWED_EXTENSIONS:
                return jsonify({"error": "Envie a planilha de KM Não Realizada no formato .xlsx ou .xlsm."}), 400
            row = HISTORY.get_month(year, month)
            if not row:
                return jsonify({"error": "Atualize primeiro a planilha PROGRAMADO deste mês."}), 400
            container = deepcopy(row.get("dados_dashboard") or {})
            payload = container.get("sources", {}).get("custo_variavel") if container.get("sources") else container
            if not payload:
                raise ValueError("Atualize primeiro o Custo Variável deste mês.")
            previous = payload.get("parameters") or {}
            if previous.get("bm1") != start.isoformat() or previous.get("bn1") != end.isoformat():
                return jsonify({"error": "Use o mesmo período já salvo na leitura PROGRAMADO."}), 400
            with NamedTemporaryFile("wb", suffix=extension, dir=OUTPUT_DIR, delete=False) as handle:
                temporary_upload = Path(handle.name)
                non_operated_upload.save(handle)
            if not temporary_upload.stat().st_size:
                return jsonify({"error": "O arquivo de KM Não Realizada está vazio."}), 400
            apply_non_operated(payload, temporary_upload, start, end)
            if container.get("sources"):
                container["sources"]["custo_variavel"] = payload
                payload = {**payload, "sources": container["sources"], "primary_source": "custo_variavel", "originals": container.get("originals", {})}
            write_report_from_payload(payload, temporary_report)
            source_name = Path(non_operated_upload.filename).name
        elif upload and upload.filename:
            extension = Path(upload.filename).suffix.casefold()
            if extension not in ALLOWED_EXTENSIONS:
                return jsonify({"error": "Envie a planilha PROGRAMADO no formato .xlsx ou .xlsm."}), 400
            with NamedTemporaryFile("wb", suffix=extension, dir=OUTPUT_DIR, delete=False) as handle:
                temporary_upload = Path(handle.name)
                upload.save(handle)
            if not temporary_upload.stat().st_size:
                return jsonify({"error": "O arquivo enviado está vazio."}), 400
            fresh = build_report_from_file(temporary_upload, temporary_report, start, end, source_type=source_type)
            old = HISTORY.get_month(year, month)
            source_name = Path(upload.filename).name
            payload = merge_source(old.get("dados_dashboard") if old else {}, fresh, source_type, source_name)
            write_report_from_payload(payload, temporary_report)
        else:
            if not SHEET_ID:
                return jsonify({"error": "Envie uma planilha PROGRAMADO."}), 400
            payload = build_report(SHEET_ID, temporary_report, start, end)
            source_name = "Google Sheets"
            old = HISTORY.get_month(year, month)
            payload = merge_source(old.get("dados_dashboard") if old else {}, payload, "custo_variavel", source_name)
            write_report_from_payload(payload, temporary_report)
        if temporary_upload:
            original_type = "nao_realizada" if mode == "nao_realizada" else source_type
            original = HISTORY.save_original(year, month, original_type, source_name, temporary_upload, start, end)
            payload.setdefault("originals", {})[original_type] = original
        else:
            # A new Google Sheets reading has no uploaded Excel original attached.
            payload.setdefault("originals", {}).pop("custo_variavel", None)
        calculated_year, calculated_month = month_from_payload(payload)
        if (calculated_year, calculated_month) != (year, month):
            return jsonify({"error": "As datas do período não correspondem às datas presentes na PROGRAMADO."}), 400
        saved = HISTORY.save_month(year, month, source_name, temporary_report, payload)
        payload["periodo"] = {"ano": year, "mes": month}
        payload["update_info"] = {"updated_at":saved["atualizado_em"],"source_name":source_name,"source_type":"supabase"}
        save_local(payload, temporary_report)
        return jsonify({"ok":True,"message":"Mês salvo no histórico com sucesso.","periodo":payload["periodo"]})
    except ValueError as error:
        return jsonify({"error": str(error)}), 400
    except Exception as error:
        app.logger.exception("Falha ao processar a planilha KM X DIA")
        return jsonify({"error": f"Falha ao processar a planilha: {error}"}), 500
    finally:
        temporary_report.unlink(missing_ok=True)
        if temporary_upload:
            temporary_upload.unlink(missing_ok=True)


def original_context(values):
    source = values.get("fonte", "")
    if source not in {"custo_variavel", "quilometragem", "nao_realizada"}:
        raise ValueError("Selecione uma fonte válida.")
    year, month = int(values.get("ano", 0)), int(values.get("mes", 0))
    if not 1 <= month <= 12 or not 1900 <= year <= 2200:
        raise ValueError("Selecione um mês válido.")
    row = HISTORY.get_month(year, month)
    payload = deepcopy((row or {}).get("dados_dashboard") or {})
    original = payload.get("originals", {}).get(source)
    if not original:
        raise ValueError("Este mês ainda não possui o original desta fonte. Envie a planilha uma vez.")
    return year, month, source, payload, original


@app.get("/api/original")
def download_original():
    if not authorized():
        return jsonify({"error": "Acesso não autorizado."}), 401
    try:
        _, _, _, _, original = original_context(request.args)
        content = HISTORY.download(original["path"])
        response = send_file(io.BytesIO(content), as_attachment=True, download_name=original["filename"])
        response.headers["Cache-Control"] = "no-store"
        return response
    except (ValueError, TypeError) as error:
        return jsonify({"error": str(error)}), 400
    except Exception:
        app.logger.exception("Falha ao baixar original")
        return jsonify({"error": "Não foi possível baixar o original. Confira os logs do servidor."}), 500


@app.post("/api/reprocessar")
def reprocess_original():
    if not authorized():
        return jsonify({"error": "Acesso não autorizado."}), 401
    temporary_report = None
    try:
        year, month, source, previous, original = original_context(request.get_json(silent=True) or {})
        start = datetime.fromisoformat(original["data_inicial"]).date()
        end = datetime.fromisoformat(original["data_final"]).date()
        if start > end or (start.year, start.month) != (year, month) or (end.year, end.month) != (year, month):
            raise ValueError("O período do original não corresponde ao mês selecionado.")
        content = io.BytesIO(HISTORY.download(original["path"]))
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(suffix=".xlsx", dir=OUTPUT_DIR, delete=False) as handle:
            temporary_report = Path(handle.name)
        if source == "nao_realizada":
            sources = previous.get("sources", {})
            primary = sources.get("custo_variavel") if sources else previous
            if not primary or primary.get("parameters") != {"bm1": start.isoformat(), "bn1": end.isoformat()}:
                raise ValueError("O período do Custo Variável deve ser igual ao do original de KM Não Realizada.")
            apply_non_operated(primary, content, start, end)
            payload = {**primary, "sources": sources, "originals": previous.get("originals", {})} if sources else primary
        else:
            fresh = build_report_from_file(content, temporary_report, start, end, source_type=source)
            payload = merge_source(previous, fresh, source, original["filename"])
        payload["originals"][source]["reprocessed_at"] = datetime.now().astimezone().isoformat()
        write_report_from_payload(payload, temporary_report)
        saved = HISTORY.save_month(year, month, original["filename"], temporary_report, payload)
        payload["periodo"] = {"ano": year, "mes": month}
        payload["update_info"] = {"updated_at": saved["atualizado_em"], "source_name": original["filename"], "source_type": "supabase"}
        save_local(payload, temporary_report)
        return jsonify({"ok": True, "periodo": payload["periodo"], "message": "Arquivo salvo reprocessado com sucesso."})
    except (ValueError, TypeError) as error:
        return jsonify({"error": str(error)}), 400
    except Exception:
        app.logger.exception("Falha ao reprocessar original")
        return jsonify({"error": "Não foi possível reprocessar o original. Os dados anteriores foram preservados se a gravação não foi concluída. Confira os logs."}), 500
    finally:
        if temporary_report:
            temporary_report.unlink(missing_ok=True)


def remove_storage_objects(paths: list[str]) -> int:
    paths = list(dict.fromkeys(path.strip("/") for path in paths if path))
    if not paths:
        return 0
    response = requests.delete(
        f"{HISTORY.url}/storage/v1/object/relatorios-km",
        headers=HISTORY.headers(**{"Content-Type": "application/json"}),
        data=json.dumps({"prefixes": paths}),
        timeout=60,
    )
    HISTORY.check(response)
    return len(paths)


def list_month_storage_objects(prefix: str) -> list[str]:
    """Lista arquivos sob um prefixo do Storage, incluindo subpastas."""
    pending = [prefix.strip("/") + "/"]
    files = []
    visited = set()
    while pending:
        current = pending.pop()
        if current in visited:
            continue
        visited.add(current)
        response = requests.post(
            f"{HISTORY.url}/storage/v1/object/list/relatorios-km",
            headers=HISTORY.headers(**{"Content-Type": "application/json"}),
            data=json.dumps({"prefix": current, "limit": 1000, "offset": 0}),
            timeout=60,
        )
        entries = HISTORY.check(response).json()
        for entry in entries:
            name = str(entry.get("name") or "").strip("/")
            if not name:
                continue
            path = current + name
            if entry.get("id") is None:
                pending.append(path + "/")
            else:
                files.append(path)
    return files


def dashboard_sources(payload: dict) -> dict:
    """Obtém as fontes salvas, adaptando meses anteriores ao formato multi-fonte."""
    sources = deepcopy(payload.get("sources") or {})
    if not sources and payload.get("daily"):
        source_type = payload.get("source_type", "custo_variavel")
        excluded = {"sources", "periodo", "ready", "originals", "update_info", "primary_source"}
        sources[source_type] = {key: deepcopy(value) for key, value in payload.items() if key not in excluded}
    return sources


@app.post("/api/excluir")
def delete_saved():
    if not authorized():
        return jsonify({"error": "Acesso não autorizado."}), 401
    if not HISTORY.enabled:
        return jsonify({"error": "Configure o Supabase no Render para excluir arquivos."}), 500
    body = request.get_json(silent=True) or {}
    action = str(body.get("acao") or "")
    source = str(body.get("fonte") or "")
    try:
        year, month = int(body.get("ano", 0)), int(body.get("mes", 0))
        if not 1900 <= year <= 2200 or not 1 <= month <= 12:
            raise ValueError("Selecione um mês válido.")
        if body.get("confirmacao") != f"EXCLUIR {year:04d}-{month:02d}":
            return jsonify({"error": "Confirmação de exclusão inválida."}), 400
        if action not in {"original", "fonte", "mes", "limpar"}:
            raise ValueError("Ação de exclusão inválida.")
        if action in {"original", "fonte"} and source not in {"custo_variavel", "quilometragem", "nao_realizada"}:
            raise ValueError("Selecione uma fonte válida.")

        row = HISTORY.get_month(year, month)
        if not row:
            return jsonify({"error": "O mês selecionado não foi encontrado."}), 404
        current_version = row.get("atualizado_em")
        requested_version = body.get("versao")
        if requested_version and requested_version != current_version:
            return jsonify({"error": "Os dados do mês mudaram desde que a página foi carregada. Atualize o painel e tente novamente."}), 409

        payload = deepcopy(row.get("dados_dashboard") or {})
        originals = deepcopy(payload.get("originals") or {})
        month_files = [row.get("caminho_arquivo", "")]

        if action == "limpar":
            keep = {path.strip("/") for path in month_files if path}
            keep.update(str(item.get("path", "")).strip("/") for item in originals.values() if item.get("path"))
            prefix = f"{year}/{month:02d}"
            stale = [path for path in list_month_storage_objects(prefix) if path not in keep]
            removed = remove_storage_objects(stale)
            return jsonify({"ok": True, "arquivos_excluidos": removed})

        if action == "mes":
            month_files.extend(str(item.get("path", "")) for item in originals.values() if item.get("path"))
            removed = remove_storage_objects(month_files)
            response = requests.delete(
                f"{HISTORY.url}/rest/v1/relatorios_mensais",
                headers=HISTORY.headers(**{"Prefer": "return=representation"}),
                params={"ano": f"eq.{year}", "mes": f"eq.{month}"},
                timeout=30,
            )
            HISTORY.check(response)
            return jsonify({"ok": True, "arquivos_excluidos": removed})

        if action == "original":
            original = originals.get(source)
            if not original:
                raise ValueError("Este mês não possui um original armazenado para essa fonte.")
            payload["originals"] = {key: value for key, value in originals.items() if key != source}
            remove_paths = [str(original.get("path", ""))]
        else:
            sources = dashboard_sources(payload)
            remove_paths = []
            if source == "nao_realizada":
                primary = sources.get("custo_variavel") if sources else payload
                if not primary or not primary.get("has_non_operated_data"):
                    raise ValueError("Não há resultados de KM Não Realizada para excluir neste mês.")
                primary["line_non_operated"] = []
                primary["line_non_operated_trips"] = []
                primary["non_operated_summary"] = []
                primary["has_non_operated_data"] = False
                primary["lines"] = line_efficiency(line_values(primary.get("line_programmed")), {}, {})
                if sources:
                    sources["custo_variavel"] = primary
                else:
                    payload = primary
            else:
                if source not in sources:
                    raise ValueError("Esta fonte não está salva no mês selecionado.")
                sources.pop(source)
                if source == "custo_variavel":
                    original_nr = originals.pop("nao_realizada", None)
                    if original_nr and original_nr.get("path"):
                        remove_paths.append(str(original_nr["path"]))
            original = originals.pop(source, None)
            if original and original.get("path"):
                remove_paths.append(str(original["path"]))
            payload["originals"] = originals
            if sources:
                primary_key = "custo_variavel" if "custo_variavel" in sources else next(iter(sources))
                payload = {**deepcopy(sources[primary_key]), "sources": sources, "primary_source": primary_key, "originals": originals}
            elif action == "fonte" and source != "nao_realizada":
                month_files.extend(str(item.get("path", "")) for item in originals.values() if item.get("path"))
                month_files.extend(remove_paths)
                removed = remove_storage_objects(month_files)
                response = requests.delete(
                    f"{HISTORY.url}/rest/v1/relatorios_mensais",
                    headers=HISTORY.headers(**{"Prefer": "return=representation"}),
                    params={"ano": f"eq.{year}", "mes": f"eq.{month}"},
                    timeout=30,
                )
                HISTORY.check(response)
                return jsonify({"ok": True, "arquivos_excluidos": removed})

        temporary_report = None
        try:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            with NamedTemporaryFile(suffix=".xlsx", dir=OUTPUT_DIR, delete=False) as handle:
                temporary_report = Path(handle.name)
            write_report_from_payload(payload, temporary_report)
            HISTORY.save_month(year, month, row.get("nome_arquivo", "KM X DIA.xlsx"), temporary_report, payload)
            removed = remove_storage_objects(remove_paths)
        finally:
            if temporary_report:
                temporary_report.unlink(missing_ok=True)
        return jsonify({"ok": True, "arquivos_excluidos": removed, "dados_atualizados": True})
    except (ValueError, TypeError) as error:
        return jsonify({"error": str(error)}), 400
    except Exception as error:
        app.logger.exception("Falha ao excluir dados do Painel KM")
        return jsonify({"error": f"Não foi possível concluir a exclusão: {error}"}), 500


@app.errorhandler(413)
def file_too_large(_error):
    return jsonify({"error": "A planilha excede o limite de 25 MB."}), 413


@app.get("/baixar-planilha")
def download():
    try:
        detailed = request.args.get("resumo") == "detalhado"
        day = request.args.get("dia", "")
        source = request.args.get("fonte", "")
        if detailed:
            try:
                selected = datetime.strptime(day, "%Y-%m-%d").date()
            except ValueError:
                return jsonify({"error": "Escolha um dia válido para o resumo detalhado."}), 400
            year = request.args.get("ano", type=int)
            month = request.args.get("mes", type=int)
            if (year is not None and year != selected.year) or (month is not None and month != selected.month):
                return jsonify({"error": "O dia escolhido deve pertencer ao mês selecionado."}), 400
            if HISTORY.enabled:
                row = HISTORY.get_month(selected.year, selected.month)
                if not row:
                    return jsonify({"error": "O período selecionado não foi encontrado."}), 404
                payload = row.get("dados_dashboard") or {}
            elif DATA.exists():
                payload = json.loads(DATA.read_text(encoding="utf-8"))
            else:
                return jsonify({"error": "Atualize a base antes de baixar o resumo detalhado."}), 404
            try:
                content, filename = detailed_report(payload, day, source)
            except ValueError as error:
                return jsonify({"error": str(error)}), 400
            return send_file(content, as_attachment=True, download_name=filename,
                             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if HISTORY.enabled:
            year = request.args.get("ano", type=int)
            month = request.args.get("mes", type=int)
            row = HISTORY.get_month(year, month) if year and month else HISTORY.latest()
            if not row:
                return jsonify({"error": "O período selecionado não foi encontrado."}), 404
            content = HISTORY.download(row["caminho_arquivo"])
            return send_file(io.BytesIO(content), as_attachment=True, download_name=f"KM X DIA {row['mes']:02d}-{row['ano']}.xlsx")
        if not REPORT.exists():
            return jsonify({"error": "Atualize a base antes de baixar a planilha."}), 404
        return send_file(REPORT, as_attachment=True, download_name="KM X DIA.xlsx")
    except Exception as error:
        app.logger.exception("Falha ao baixar relatório")
        return jsonify({"error": f"Falha ao baixar o relatório: {error}"}), 500


# O servidor mantém a mesma entrada no Render, inclusive com o Custo desativado.
integrar(app)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
