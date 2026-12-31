"""Uma linha de origem e uma máscara por vigência. U, S, D ou - (inativa)."""

from calendar import monthrange
from datetime import date
from math import isfinite
from zipfile import ZipFile
from collections import Counter
from openpyxl import load_workbook
from km_processor import company_name, to_date, is_transporta, COMPANIES


def check(ok, message):
    if not ok:
        raise ValueError(message)


def period(value):
    y, m = map(int, value.split("-"))
    check(
        2000 <= y <= 2100 and 1 <= m <= 12 and value == f"{y:04}-{m:02}",
        "Competência inválida.",
    )
    return y, m, monthrange(y, m)[1]


def number(x, whole=False):
    if x is None or x == "":
        return 0
    check(
        isinstance(x, (int, float))
        and not isinstance(x, bool)
        and isfinite(x)
        and 0 <= x <= 1000000,
        "Número inválido.",
    )
    check(not whole or int(x) == x, "Quantidade fracionada.")
    return int(x) if whole else round(x, 6)


class MissingTransporta(ValueError):
    def __init__(self, missing):
        self.rows = missing
        super().__init__(
            "Falta a quilometragem diária de Transporta. Confira a aba TIPO ou informe os valores abaixo para gerar a prévia."
        )


def ref_number(x):
    """Mantém zero explícito distinto de uma fórmula vazia ou em erro."""
    if x is None or x == "":
        return None
    try:
        return number(x)
    except ValueError:
        return None


def transporta_table(book):
    from km_processor import company_key
    from collections import defaultdict

    tabs = {t.strip().upper(): t for t in book.sheetnames}
    refs = defaultdict(list)
    if "TIPO" not in tabs:
        return refs
    count = None
    ref = tabs.get("REFERENCIA COLUNA DATA")
    if ref:
        count = ref_number(book[ref]["H33"].value)
        if not count or count > 31 or int(count) != count:
            count = None
    for i, row in enumerate(
        book[tabs["TIPO"]].iter_rows(
            min_row=2, max_row=500, min_col=16, max_col=19, values_only=True
        ),
        2,
    ):
        name, monthly, _, daily = row
        if not is_transporta(str(name or "")):
            continue
        key = company_key(name)
        month_km = ref_number(monthly)
        day_km = ref_number(daily)
        if month_km is not None and count:
            refs[key].append((month_km / count, f"TIPO!Q{i} ÷ H33"))
        if day_km is not None:
            refs[key].append((day_km, f"TIPO!S{i}"))
    return refs


def transporta_rate(r, i, line, company, refs, days, trips, manual, missing, alerts):
    """Devolve km por viagem útil, sem misturar o período de origem com o escolhido."""
    from km_processor import company_key

    key = company_key(line)
    choices = refs.get(key, []) if key == company_key("Transporta " + company) else []
    total = ref_number(r[21])
    cached_days = ref_number(r[61])
    usable = days and (cached_days is None or days == cached_days)
    rate = ref_number(r[16])
    prefix = f"{company} • Transporta • registro {i}"
    if usable and total and total > 0:
        daily = total / days
        if any(abs(km - daily) > 0.005 for km, _ in choices):
            alerts.append(
                f"{prefix} • A coluna V diverge de TIPO. Mantido V{i} dividido por {days} dia(s) útil(eis). Confira antes de aprovar."
            )
        return daily / trips

    if rate:
        choices = [(rate * trips, f"PROGRAMADO!Q{i} × viagens úteis")] + choices
    if choices and max(x for x, _ in choices) - min(x for x, _ in choices) <= 0.005:
        daily, source = choices[0]
    else:
        entry = (manual or {}).get(str(i))
        if entry in (None, ""):
            reason = (
                "Referências divergentes" if choices else "Sem referência calculada"
            )
            missing.append(dict(id=i, company=company, line=line, reason=reason))
            return 0  # O lote incompleto nunca é salvo nem enviado para aprovação.
        try:
            daily = number(float(str(entry).strip().replace(",", ".")))
        except (ValueError, TypeError):
            raise ValueError("Confira os km de Transporta por dia útil.") from None
        source = "valor informado manualmente"
    text = f"{daily:.6f}".rstrip("0").rstrip(".").replace(".", ",")
    alerts.append(
        f"{prefix} • {text} km por dia útil com base em {source}. Confira antes de aprovar."
    )
    return daily / trips


def parse(file, start=0, end=0, manual=None):
    with ZipFile(file) as z:
        check(
            len(z.infolist()) < 1500
            and sum(a.file_size for a in z.infolist()) < 120_000_000,
            "Planilha descompactada muito grande.",
        )
    file.seek(0)
    book = load_workbook(file, read_only=True, data_only=True, keep_links=False)
    try:
        check(
            "PROGRAMADO" in book.sheetnames,
            "Selecione um arquivo Excel com a aba PROGRAMADO.",
        )
        sheet = book["PROGRAMADO"]
        check(
            (sheet.max_row or 0) <= 50000,
            "Aba muito extensa. Remova as linhas vazias excedentes.",
        )
        it = sheet.iter_rows(max_col=78, values_only=True)
        top, h = next(it), next(it)
        first = to_date(h[30])
        check(
            first
            and first.day == 1
            and str(h[3]).strip().upper() == "LINHA"
            and str(h[12]).strip().upper() == "DOM"
            and str(h[15]).strip().upper() == "DOM",
            "Modelo incompatível. Confira D2, M2, P2 e o calendário a partir de AE2.",
        )
        month = first.strftime("%Y-%m")
        y, m, n = period(month)
        check(
            all(to_date(h[29 + d]) == date(y, m, d) for d in range(1, n + 1)),
            "O calendário da linha 2 não cobre a competência.",
        )
        x, y0 = top[64:66]
        valid = (
            all(
                isinstance(k, (int, float)) and int(k) == k and 1 <= k <= n
                for k in (x, y0)
            )
            and x <= y0
        )
        left, right = (int(x), int(y0)) if valid else (1, n)
        if not start and not end:
            check(
                valid or (x is None and y0 is None),
                "Confira BM1 e BN1 ou digite os dois dias.",
            )
            start, end = left, right
        check(1 <= start <= end <= n, "Informe os dias inicial e final do mesmo mês.")
        refs = transporta_table(book)
        missing = []
        rows = []
        alerts = []
        ignored = 0
        for i, r in enumerate(it, 3):
            if str(r[2] or "").strip().upper().startswith("TOTAL"):
                break
            if not any(r[:5]):
                continue
            check(i <= 50000, "Aba muito extensa.")
            try:
                company = company_name(r[2])
                check(company in COMPANIES.values(), "Empresa desconhecida.")
                line = str(r[3] or "").strip()
                if isinstance(r[3], int):
                    line = line.zfill(3)
                check(
                    line
                    and line[0].isalnum()
                    and not any(k in line + str(r[6]) for k in "<>")
                    and r[6],
                    "Linha ou categoria ausente ou inválida.",
                )
                a, b = map(to_date, r[:2])
                check(a and b and a <= b, "Vigência inválida.")
                cal = ["-"] * n
                for d in range(start, end + 1):
                    s = str(r[29 + d] or "").strip().upper()
                    check(s in ("", "U", "S", "D"), f"Código inválido no dia {d}.")
                    if not s:
                        continue
                    if not a <= date(y, m, d) <= b:
                        alerts.append(
                            f"{company} {line} • registro {i}, dia {d:02} fora da vigência, ignorado."
                        )
                        ignored += 1
                    else:
                        cal[d - 1] = s
                if not any(c != "-" for c in cal):
                    continue
                absent = []
                trp = is_transporta(line)
                data = [
                    (
                        number(r[j], j < 16)
                        if j != 16 or not trp
                        else (ref_number(r[j]) or 0)
                    )
                    for j in range(9, 18)
                ]
                if trp and data[4]:
                    days = sum(
                        str(c or "").strip().upper() == "U"
                        for c in r[29 + left : 30 + right]
                    )
                    if "U" in cal:
                        data[7] = transporta_rate(
                            r,
                            i,
                            line,
                            company,
                            refs,
                            days,
                            data[4],
                            manual,
                            missing,
                            alerts,
                        )
                    elif not data[7]:
                        absent = []
                        data[7] = transporta_rate(
                            r, i, line, company, refs, days, data[4], None, absent, []
                        )
                        if absent:
                            data[7] = 0

                if "U" in cal and data[0] > data[1]:
                    alerts.append(
                        f"{company} {line} • registro {i}, TU acima da frota útil. Conferir origem."
                    )
                if (
                    not trp
                    and any(data[4 + k] and c in cal for k, c in enumerate("USD"))
                    and not data[7]
                ):
                    alerts.append(
                        f"{company} {line} • registro {i}, viagens com KM operacional zero."
                    )
                rows.append(
                    dict(
                        id=i,
                        empresa=company,
                        linha=line,
                        nome=str(r[4] or ""),
                        obs=str(r[5] or ""),
                        cat=str(r[6]),
                        ext=str(r[71] or r[6]),
                        sc=str(r[7] or ""),
                        pe=str(r[8] or ""),
                        cal="".join(cal),
                        v=data,
                        trp=trp,
                        trp_missing=bool(absent),
                        factor=r[29] if isinstance(r[29], (float, int)) else None,
                        mixed=str(r[66] or ""),
                        bol=list(r[74:77]),
                    )
                )
            except ValueError as exc:
                raise ValueError(f"PROGRAMADO, linha {i} do Excel • {exc}") from None
        if missing:
            raise MissingTransporta(missing)
        check(
            rows and len(rows) <= 4500,
            "Nenhuma programação encontrada ou mais de 4.500 registros. Confira as datas e recalcule o arquivo no Excel antes de salvá-lo.",
        )
        for d in range(start, end + 1):
            check(
                any(r["cal"][d - 1] != "-" for r in rows),
                f"Sem programação no dia {d}. Confira o período selecionado ou recalcule o Excel.",
            )
        if (start, end) == (left, right):
            alerts.extend(reconcile(book, rows, start, end))
        return month, dict(
            rows=rows, start=start, end=end, warnings=alerts, ignored=ignored
        )
    finally:
        book.close()


def values(r, d):
    t = r["cal"][d - 1]
    if t == "-":
        return None
    j = "USD".index(t)
    v = r["v"]
    return [v[1 + j], v[4 + j], v[7], v[8], v[0] if j == 0 else 0]


def totals(rows, a, b):
    out = []
    for d in range(a, b + 1):
        z = [0] * 5
        types = Counter()
        for r in rows:
            q = values(r, d)
            if q is None:
                continue
            f, t, o, m, u = q
            types[r["cal"][d - 1]] += 1
            z[0] += f
            z[1] += t
            z[2] += t * o
            z[3] += f * m
            z[4] += u
        out.append(
            dict(
                d=d,
                f=z[0],
                t=z[1],
                o=round(z[2], 2),
                m=round(z[3], 2),
                u=z[4],
                tipo="M" if len(types) > 1 else next(iter(types), "-"),
            )
        )
    return out


def clipped(r, cal):
    first = next(i for i, c in enumerate(cal) if c != "-")
    last = max(i for i, c in enumerate(cal) if c != "-")
    return first + 1, last + 1


def proposal(base, p):
    a, b = p.get("a"), p.get("b")
    check(
        type(a) == type(b) == int and base["start"] <= a <= b <= base["end"],
        "Vigência fora do período importado.",
    )
    note = str(p.get("note") or "").strip()
    check(2 <= len(note) <= 220, "Informe o motivo com 2 a 220 caracteres.")
    kind = p.get("kind")
    check(kind in ("edit", "calendar"), "Operação desconhecida.")
    days = set(range(a, b + 1))
    rows = base["rows"]
    if kind == "calendar":
        target = p.get("tipo")
        check(target in ("U", "S", "D") and a == b, "Escolha um dia e seu tipo.")
        affected = [r for r in rows if r["cal"][a - 1] not in ("-", target)]
        check(affected, "O dia já utiliza esse tipo.")
        if target == "U":
            check(
                not any(
                    r["trp"] and r["v"][4] and not r["v"][7] and r.get("trp_missing")
                    for r in affected
                ),
                "Reimporte o Custo com referência útil de Transporta antes de mudar esse dia.",
            )
        changes = {
            r["id"]: dict(r, cal=r["cal"][: a - 1] + target + r["cal"][a:])
            for r in affected
        }
        after = [changes.get(r["id"], r) for r in rows]
        label = "Calendário • " + dict(U="Útil", S="Sábado", D="Domingo")[target]
        detail = f"{len(changes)} registros ativos passarão ao tipo escolhido, inclusive exceções. A composição de linhas permanece a mesma."
    else:
        r = next((r for r in rows if r["id"] == p.get("id")), None)
        check(r and not r["trp"], "Registro indisponível para edição.")
        t = p.get("tipo")
        check(t in ("U", "S", "D"), "Tipo de dia incorreto.")
        days = {d for d in days if r["cal"][d - 1] == t}
        check(days, "Essa vigência não contém o tipo selecionado.")
        q = p.get("v")
        check(
            isinstance(q, list)
            and len(q) == 5
            and all(type(v) in (float, int) for v in q),
            "Informe os cinco valores.",
        )
        q = [number(v, i in (0, 1, 4)) for i, v in enumerate(q)]
        check(
            q[4] <= q[0] and (t == "U" or not q[4]),
            "TU maior que a frota ou fora de dia útil.",
        )
        before = values(r, min(days))
        check(q != before, "Nenhum valor mudou.")
        j = "USD".index(t)
        v = r["v"][:]
        v[j + 1], v[j + 4], v[7], v[8] = q[:4]
        if t == "U":
            v[0] = q[4]
        # Mantém as datas adjacentes e os tipos de dia não selecionados.
        parts = []
        last = None
        for d in range(1, len(r["cal"]) + 1):
            state = d in days
            if state != last:
                parts.append(["-"] * len(r["cal"]))
                last = state
            parts[-1][d - 1] = r["cal"][d - 1]
        new = []
        uid = max(item["id"] for item in rows)
        for part in parts:
            if not any(c != "-" for c in part):
                continue
            flag = clipped(r, part)[0] in days
            uid += 1
            new.append(
                dict(
                    r,
                    id=uid,
                    cal="".join(part),
                    v=v if flag else r["v"],
                    obs=note if flag else r["obs"],
                )
            )
        k = rows.index(r)
        after = rows[:k] + new + rows[k + 1 :]
        check(len(after) <= 4500, "Competência com excesso de desdobramentos.")
        label = f"{r['empresa']} • {r['linha']} • {r['cat']}"
        detail = f"Registro {r['id']} · " + dict(U="Útil", S="Sábado", D="Domingo")[t]
    return after, dict(
        kind=kind,
        label=label,
        note=note,
        detail=detail,
        days=sorted(days),
        before=totals(rows, a, b),
        after=totals(after, a, b),
        lineBefore=before if kind == "edit" else None,
        lineAfter=q if kind == "edit" else None,
    )


def reconcile(book, rows, a, b):
    """Compara o resumo salvo com o último dia integral de cada tipo."""
    tab = next(
        (book[k] for k in book.sheetnames if k.strip().upper() == "RESUMO IMMU"), None
    )
    if tab is None:
        return []
    data = list(tab.iter_rows(min_row=3, max_row=12, max_col=11, values_only=True))
    if not data or str(data[0][0]).strip().upper() != "EMPRESA":
        return []
    samples = {x["tipo"]: x["d"] for x in totals(rows, a, b)}
    alerts = []

    def label(x):
        return f"{x:,.2f}".replace(",", " ").replace(".", ",").removesuffix(",00")

    for rec in data[1:]:
        c = company_name(rec[0])
        if c not in COMPANIES.values():
            continue
        subset = [r for r in rows if r["empresa"] == c]
        ts = {x["d"]: x for x in totals(subset, a, b)}
        for i, (key, t) in enumerate(zip("uffftttom", "UUSDUSD--"), 1):
            if type(rec[i]) not in (float, int):
                continue
            if t == "-":
                result = sum(it[key] for it in ts.values())
                title = {"o": "KM operacional", "m": "KM morta"}[key]
            else:
                if t not in samples:
                    continue
                d = samples[t]
                result = ts[d][key]
                title = (
                    dict(f="Frota", u="T.U.", t="Viagens")[key]
                    + " de "
                    + dict(U="útil", S="sábado", D="domingo")[t]
                    + f" (dia {d:02})"
                )
            if abs(result - rec[i]) > 0.005:
                alerts.append(
                    f"{c} • {title} • RESUMO IMMU tem {label(rec[i])} e PROGRAMADO soma {label(result)}. Prevalece PROGRAMADO."
                )
    return alerts
