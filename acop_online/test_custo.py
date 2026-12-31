"""Testes independentes de planilhas particulares e de credenciais reais."""

import unittest, tempfile, os
from io import BytesIO
from pathlib import Path
from unittest.mock import patch, Mock
from flask import Flask
from acop_online.custo import install
from acop_online.custo.store import Store, Conflict
from acop_online.custo.report import export
from acop_online.custo.model import parse, totals

MONTH = "2026-12"


def example():
    r = dict(
        id=3,
        empresa="Coroado",
        linha="001",
        nome="Teste",
        cat="C",
        ext="Convencional",
        cal="UUUUSSD" + "-" * 24,
        v=[1, 3, 2, 1, 18, 10, 7, 10.50, 3.25],
        sc="",
        pe="",
        obs="",
        trp=False,
        bol=[None] * 3,
    )
    return export(MONTH, dict(start=1, end=7, rows=[r]), 1, 7)


class Custo(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.env = patch.dict(
            os.environ,
            dict(
                CUSTO_LOCAL="1",
                CUSTO_SQLITE=str(Path(tmp.name) / "db"),
                ADMIN_TOKEN="teste",
            ),
        )
        self.env.start()
        self.addCleanup(self.env.stop)
        app = Flask(__name__)
        install(app)
        self.c = app.test_client()
        self.h = {"X-Custo": "1"}
        self.assertEqual(self.c.get("/custo/state").status_code, 401)
        self.assertEqual(self.c.post("/custo/login", json={}).status_code, 403)
        self.post("login", {"user": "Operação", "password": "teste"})

    def post(self, path, p, status=200):
        res = self.c.post("/custo/" + path, headers=self.h, json=p)
        self.assertEqual(res.status_code, status, res.data[:180])
        return res.get_json()

    def state(self):
        return self.c.get("/custo/state").get_json()

    def submit(self):
        res = self.c.post(
            "/custo/import", headers=self.h, data={"file": (example(), "custo.xlsx")}
        )
        self.assertEqual(res.status_code, 200, res.data[:150])

    def decide(self, rev, value=True, status=200):
        self.post("decision", dict(month=MONTH, rev=rev, approve=value), status)

    def transporta(self, day_km=None, period_km=None, monthly=None):
        from openpyxl import load_workbook

        w = load_workbook(example())
        s = w["PROGRAMADO"]
        s.delete_rows(4)
        s.move_range("A3:BZ3", rows=235)
        s["D238"] = "Transporta Coroado"
        s["G238"] = "TRP"
        for col, v in zip("JKLMNOPQR", [0, 0, 0, 0, 1, 0, 0, 0, 0]):
            s[col + "238"] = v
        s["V238"] = period_km
        s["BM1"] = 5
        s["BN1"] = 7
        s["BJ238"] = 0
        t = w.create_sheet("TIPO")
        t["P17"] = "Transporta Coroado"
        t["S17"] = day_km
        t["Q17"] = monthly
        w["REFERENCIA COLUNA DATA"]["H33"] = 21
        buf = BytesIO()
        w.save(buf)
        buf.seek(0)
        return buf

    def test_use_daily_or_monthly(self):
        for buf in [
            self.transporta(10.25, 0),
            self.transporta(None, None, 215.25),
            self.transporta(10.25, None, 215.25),
        ]:
            m, b = parse(buf, 1, 7)
            self.assertEqual(b["rows"][0]["id"], 238)
            self.assertAlmostEqual(sum(d["o"] for d in totals(b["rows"], 1, 7)), 41.0)
            self.assertEqual(len(b["warnings"]), 1)
            out = parse(export(m, b, 1, 7))[1]
            self.assertEqual(totals(b["rows"], 1, 7), totals(out["rows"], 1, 7))
        b = parse(self.transporta(0, 0, 0), 1, 7)[1]
        self.assertEqual(b["rows"][0]["v"][7], 0)

    def test_missing_rate_does_not_save(self):
        def put(value=None):
            body = dict(a="1", b="7", file=(self.transporta(), "teste.xlsx"))
            if value is not None:
                body["trp_238"] = value
            return self.c.post("/custo/import", headers=self.h, data=body)

        res = put()
        self.assertEqual(res.status_code, 422)
        self.assertEqual(res.json["missing"][0]["id"], 238)
        self.assertIsNone(self.state()["pending"])
        self.assertEqual(put("-1").status_code, 400)
        self.assertEqual(put("10,25").status_code, 200)
        self.assertIsNone(self.state()["data"])
        self.assertEqual(self.state()["pending"]["after"][0]["o"], 10.25)
        self.assertEqual(self.state()["pending"]["after"][4]["o"], 0)

    def test_workflow(self):
        self.submit()
        self.assertIsNone(self.state()["data"])
        self.assertFalse(self.c.get("/custo/api/periodos").get_json()["periodos"])
        self.decide(1)
        self.decide(1, False, 409)
        self.post(
            "change",
            dict(
                month=MONTH,
                kind="edit",
                id=3,
                a=2,
                b=6,
                rev=2,
                tipo="U",
                v=[3, 19, 10.5, 3.25, 1],
                note="Teste",
            ),
        )
        self.assertEqual(self.state()["data"]["daily"][1]["t"], 18)
        self.decide(3)
        daily = self.state()["data"]["daily"]
        self.assertEqual([x["t"] for x in daily], [18, 19, 19, 19, 10, 10, 7])
        self.assertEqual([x["u"] for x in daily], [1, 1, 1, 1, 0, 0, 0])
        self.post(
            "change",
            dict(
                month=MONTH, kind="calendar", a=2, b=2, rev=4, tipo="D", note="Feriado"
            ),
        )
        self.decide(5, False)
        self.assertEqual(self.state()["data"]["daily"], daily)
        buf = self.c.get("/custo/excel?mes=2026-12&a=2&b=5")
        obj = parse(BytesIO(buf.data))[1]
        self.assertEqual(totals(obj["rows"], 2, 5), daily[1:5])
        for url in (
            "api/dashboard?ano=2026&mes=12",
            "baixar-planilha?ano=2026&mes=12",
            "baixar-planilha?ano=2026&mes=12&resumo=detalhado&dia=2026-12-02",
        ):
            res = self.c.get("/custo/" + url)
            self.assertEqual(res.status_code, 200, res.data[:200])
        self.post("logout", {})
        self.assertEqual(self.c.get("/custo/state").status_code, 401)

    def test_remote_contract(self):
        with patch.dict(
            os.environ,
            dict(
                CUSTO_LOCAL="0",
                SUPABASE_URL="https://example.invalid",
                SUPABASE_SECRET_KEY="sb_secret_example",
            ),
        ), patch("acop_online.custo.store.requests.request") as remote:
            db = Store()
            res = Mock(status_code=200)
            remote.return_value = res
            res.json.return_value = []
            s = db.get(MONTH)
            db.save(MONTH, s)
            row = remote.call_args.kwargs["json"]
            self.assertFalse(row["aprovado"])
            res.json.return_value = [row]
            self.assertEqual(db.get(MONTH)["rev"], 1)
            res.json.return_value = []
            with self.assertRaises(Conflict):
                db.save(MONTH, s)
            self.assertEqual(remote.call_args.kwargs["params"]["rev"], "eq.1")

    def test_first_rejection(self):
        self.submit()
        self.decide(1, False)
        self.assertIsNone(self.state()["data"])
        self.submit()
        self.decide(3)
        self.assertTrue(self.state()["data"])


class IntegracaoPainel(unittest.TestCase):
    """Exercita o app real com banco e histórico simulados, sem rede."""

    def setUp(self):
        self.env = patch.dict(os.environ, {
            "CUSTO_ATIVO": "1",
            "ADMIN_TOKEN": "teste",
            "CUSTO_SESSION_SECRET": "x" * 40,
            "SUPABASE_URL": "https://example.invalid",
            "SUPABASE_SECRET_KEY": "sb_secret_example",
        }, clear=True)
        self.env.start()
        self.addCleanup(self.env.stop)
        self.remote = self.enterContext(patch("acop_online.custo.store.requests.request"))
        self.remote.return_value = Mock(status_code=200)
        self.remote.return_value.json.return_value = []

    def iniciar(self):
        from runpy import run_module
        modulo = run_module("app", run_name="app")
        self.historico = modulo["HISTORY"]
        self.cliente = modulo["app"].test_client()
        return self.cliente

    def entrar(self):
        resposta = self.cliente.post(
            "/custo/login", headers={"X-Custo": "1"},
            json={"user": "Operação", "password": "teste"},
            base_url="https://localhost",
        )
        self.assertEqual(resposta.status_code, 200)
        for atributo in ("Path=/custo", "HttpOnly", "Secure", "SameSite=Lax"):
            self.assertIn(atributo, resposta.headers["Set-Cookie"])

    def checar_painel(self, status):
        c = self.iniciar()
        base = c.get("/")
        self.assertEqual(base.status_code, 200)
        self.assertNotIn(b'href="/custo/"', base.data)
        self.assertIn(b'href="/baixar-planilha"', base.data)
        for path in ("/custo", "/custo/", "/custo/state"):
            self.assertEqual(c.get(path).status_code, status)
        self.remote.assert_not_called()
        return base.data

    def test_desativado_por_padrao(self):
        del os.environ["CUSTO_ATIVO"]
        original = self.checar_painel(404)
        os.environ["CUSTO_ATIVO"] = "0"
        self.assertEqual(self.checar_painel(404), original)

    def test_configuracao_incompleta(self):
        for key, valor in [
            ("CUSTO_LOCAL", "1"), ("CUSTO_SESSION_SECRET", "curto"),
            ("SUPABASE_SECRET_KEY", ""), ("ADMIN_TOKEN", " "),
            ("SUPABASE_URL", "http://example.invalid"),
            ("ADMIN_TOKEN", os.environ["CUSTO_SESSION_SECRET"]),
        ]:
            with self.subTest(key=key), patch.dict(os.environ, {key: valor}):
                with self.assertLogs("app", level="WARNING"):
                    self.checar_painel(503)

    def test_falha_na_inicializacao_isolada(self):
        with patch("acop_online.create_app", side_effect=ImportError("simulado")):
            with self.assertLogs("app", level="ERROR"):
                self.checar_painel(503)

    def test_rotas_e_ativacao(self):
        c = self.iniciar()
        self.assertEqual(c.get("/").data.count(b'href="/custo/"'), 1)
        self.assertEqual(c.get("/custos").status_code, 404)
        with c.get("/custo/") as tela:
            self.assertEqual(tela.status_code, 200)
            self.assertEqual(tela.headers["Cache-Control"], "no-store")
        for path in ("state", "api/periodos", "api/dashboard", "excel",
                     "verificar", "baixar-planilha"):
            self.assertEqual(c.get("/custo/" + path).status_code, 401)
        self.assertEqual(c.get("/custo/painel").status_code, 302)
        self.remote.assert_not_called()
        self.entrar()
        self.assertEqual(c.get("/custo/verificar").json, {"ok": True, "banco": "supabase"})
        self.remote.assert_called_once()
        chamada = self.remote.call_args
        self.assertEqual(chamada.args, ("GET", "https://example.invalid/rest/v1/custo_meses"))
        self.assertEqual(chamada.kwargs["params"]["limit"], "0")
        self.assertFalse(chamada.kwargs["allow_redirects"])
        self.assertNotIn("Authorization", chamada.kwargs["headers"])
        self.assertEqual(c.post("/api/admin/autenticar").status_code, 401)

    def test_historico_e_download_separados(self):
        c = self.iniciar()
        self.entrar()
        with patch.object(self.historico, "list_periods", return_value=[{"mes": 11}]):
            self.assertEqual(c.get("/api/periodos").json["periodos"], [{"mes": 11}])
            self.assertEqual(c.get("/custo/api/periodos").json["periodos"], [])
        self.assertEqual(self.remote.call_args.kwargs["params"]["aprovado"], "eq.true")
        with patch.object(self.historico, "latest", return_value={
            "ano": 2026, "mes": 11, "caminho_arquivo": "simulado.xlsx",
        }), patch.object(self.historico, "download", return_value=b"publico") as download:
            self.assertEqual(c.get("/baixar-planilha").data, b"publico")
            self.assertEqual(c.get("/custo/baixar-planilha?ano=2026&mes=11").status_code, 400)
            download.assert_called_once_with("simulado.xlsx")
        privado = c.get("/custo/painel")
        self.assertIn(b"Custo aprovado", privado.data)
        self.assertNotIn(b'href="/baixar-planilha"', privado.data)
        self.assertNotIn(b"/api/excluir", privado.data)
        self.assertNotIn(b"/api/atualizar", privado.data)
        self.assertNotIn(b"Custo aprovado", c.get("/").data)

    def test_aprovacao_persiste_apos_reinicio(self):
        registros = {}

        def banco(method, url, *, params, json, **kwargs):
            self.assertEqual(url, "https://example.invalid/rest/v1/custo_meses")
            if method == "POST":
                registros[json["mes"]] = json.copy()
            elif method == "PATCH":
                self.assertEqual(params["rev"], "eq." + str(registros[MONTH]["rev"]))
                registros[MONTH].update(json)
            else:
                self.assertEqual(method, "GET")
            linhas = [r for r in registros.values()
                      if "aprovado" not in params or r["aprovado"]]
            resultado = Mock(status_code=200)
            resultado.json.return_value = linhas
            return resultado

        self.remote.side_effect = banco
        c = self.iniciar()
        self.entrar()
        h = {"X-Custo": "1"}
        res = c.post("/custo/import", headers=h, data={"file": (example(), "custo.xlsx")})
        self.assertEqual(res.status_code, 200)
        self.assertFalse(registros[MONTH]["aprovado"])
        self.assertEqual(c.get("/custo/api/periodos").json["periodos"], [])
        res = c.post("/custo/decision", headers=h, json=dict(month=MONTH, rev=1, approve=True))
        self.assertEqual(res.status_code, 200)
        self.assertTrue(registros[MONTH]["aprovado"])
        c = self.iniciar()
        self.assertEqual(c.get("/custo/state").status_code, 401)
        self.entrar()
        self.assertEqual(c.get("/custo/state").json["data"]["daily"][0]["t"], 18)
        self.assertTrue(c.get("/custo/api/dashboard?ano=2026&mes=12").json["ready"])
        buf = c.get("/custo/excel?mes=2026-12")
        self.assertEqual(parse(BytesIO(buf.data))[0], MONTH)

    def test_verificacao_render_somente_leitura(self):
        with patch.dict(os.environ, {"RENDER": "true"}):
            with self.assertLogs("gunicorn.error", level="INFO") as log:
                self.iniciar()
            self.assertIn("leitura OK", log.output[0])
            self.remote.assert_called_once()
            self.assertEqual(self.remote.call_args.args[0], "GET")
            self.assertEqual(self.remote.call_args.kwargs["params"]["limit"], "0")
            self.assertEqual(self.remote.call_args.kwargs["timeout"], (2, 3))

    def test_falha_na_sondagem_nao_impede_historico(self):
        with patch.dict(os.environ, {"RENDER": "true"}):
            self.remote.side_effect = TimeoutError("dado confidencial")
            with self.assertLogs("gunicorn.error", level="WARNING") as log:
                c = self.iniciar()
            self.assertNotIn("dado confidencial", log.output[0])
            with patch.object(self.historico, "list_periods", return_value=[{"mes": 12}]):
                self.assertEqual(c.get("/api/periodos").json, {"periodos": [{"mes": 12}]})
            self.assertEqual(c.get("/").status_code, 200)
            self.assertEqual(c.get("/custo/verificar").status_code, 401)

    def test_indisponibilidade_do_banco(self):
        c = self.iniciar()
        self.entrar()
        for code in (302, 403, 500):
            self.remote.return_value.status_code = code
            with self.assertLogs("acop_online", level="ERROR"):
                resposta = c.get("/custo/verificar")
            self.assertEqual(resposta.status_code, 503)
            self.assertNotIn(b"sb_secret_example", resposta.data)
            self.assertEqual(c.get("/").status_code, 200)


if __name__ == "__main__":
    unittest.main()
