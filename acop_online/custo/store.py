"""Mesma gravação condicional por versão em SQLite local e Supabase REST."""

import base64, json, os, sqlite3, zlib
from pathlib import Path
import requests


class Conflict(Exception):
    pass


class Store:
    def __init__(self):
        self.url = os.getenv("SUPABASE_URL", "").strip().rstrip("/")
        self.key = os.getenv("SUPABASE_SECRET_KEY", "").strip()
        self.local = os.getenv("CUSTO_LOCAL") == "1"
        self.db = Path(os.getenv("CUSTO_SQLITE", "data/custo.sqlite3"))
        if self.local:
            self.db.parent.mkdir(parents=True, exist_ok=True)
            with sqlite3.connect(self.db) as c:
                c.execute(
                    "CREATE TABLE IF NOT EXISTS custo_meses (mes TEXT PRIMARY KEY, rev INTEGER NOT NULL, corpo TEXT NOT NULL)"
                )

    def call(self, method, params, row=None, *, timeout=(5, 20)):
        if not self.url.startswith("https://") or not self.key:
            raise RuntimeError("Configuração ausente")
        headers = {"apikey": self.key, "Prefer": "return=representation"}
        if not self.key.startswith("sb_secret_"):
            headers["Authorization"] = "Bearer " + self.key
        res = requests.request(
            method,
            self.url + "/rest/v1/custo_meses",
            params=params,
            headers=headers,
            json=row,
            timeout=timeout,
            allow_redirects=False,
        )
        if res.status_code == 409:
            raise Conflict()
        if not 200 <= res.status_code < 300:
            raise RuntimeError("Resposta inesperada do banco de dados.")
        return res.json()

    def months(self, approved=False):
        if self.local:
            with sqlite3.connect(self.db) as c:
                return [
                    r[0]
                    for r in c.execute("SELECT mes FROM custo_meses ORDER BY mes DESC")
                    if not approved or self.get(r[0])["data"]
                ]
        params = {"select": "mes", "order": "mes.desc"}
        if approved:
            params["aprovado"] = "eq.true"
        return [r["mes"] for r in self.call("GET", params)]

    def get(self, month):
        if self.local:
            with sqlite3.connect(self.db) as c:
                c.row_factory = sqlite3.Row
                rows = c.execute(
                    "SELECT rev,corpo FROM custo_meses WHERE mes=?", (month,)
                ).fetchall()
        else:
            rows = self.call("GET", {"select": "rev,corpo", "mes": "eq." + month})
        if not rows:
            return {"rev": 0, "data": None, "pending": None, "log": []}
        r = rows[0]
        return dict(
            json.loads(zlib.decompress(base64.b64decode(r["corpo"]))), rev=r["rev"]
        )

    def save(self, month, state):
        rev = state["rev"]
        body = base64.b64encode(
            zlib.compress(
                json.dumps(
                    state, ensure_ascii=False, allow_nan=False, separators=(",", ":")
                ).encode(),
                6,
            )
        ).decode()
        if self.local:
            try:
                with sqlite3.connect(self.db) as c:
                    if rev:
                        if not c.execute(
                            "UPDATE custo_meses SET rev=?,corpo=? WHERE mes=? AND rev=?",
                            (rev + 1, body, month, rev),
                        ).rowcount:
                            raise Conflict()
                    else:
                        c.execute(
                            "INSERT INTO custo_meses VALUES (?,1,?)", (month, body)
                        )
            except sqlite3.IntegrityError:
                raise Conflict() from None
        else:
            row = {"rev": rev + 1, "corpo": body, "aprovado": bool(state["data"])}
            if not rev:
                self.call("POST", {"select": "rev"}, dict(row, mes=month))
            elif not self.call(
                "PATCH",
                {"mes": "eq." + month, "rev": "eq." + str(rev), "select": "rev"},
                row,
            ):
                raise Conflict()
        state["rev"] = rev + 1
