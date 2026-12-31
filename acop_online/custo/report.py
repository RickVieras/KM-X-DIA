"""Exportação operacional no esquema A:BZ da aba PROGRAMADO."""

from io import BytesIO
from datetime import datetime
from collections import defaultdict
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_col_to_name as col
from .model import period, check, values, clipped, totals
from km_processor import calculate_programmed, line_items, line_efficiency


def selection(month, base, a, b):
    y, m, n = period(month)
    check(
        base and base["start"] <= a <= b <= base["end"],
        "Escolha datas da programação aprovada.",
    )
    for r in base["rows"]:
        mask = "-" * (a - 1) + r["cal"][a - 1 : b] + "-" * (n - b)
        if mask.strip("-"):
            yield dict(r, cal=mask)


def export(month, base, a, b):
    y, m, n = period(month)
    dt = lambda d: datetime(y, m, d)
    rs = list(selection(month, base, a, b))
    check(rs, "Não há programação para exportar.")
    buf = BytesIO()
    wb = Workbook(
        buf,
        {
            "constant_memory": True,
            "strings_to_formulas": False,
            "strings_to_urls": False,
        },
    )
    p = wb.add_worksheet("PROGRAMADO")
    s = wb.add_worksheet("RESUMO IMMU ")
    ref = wb.add_worksheet("REFERENCIA COLUNA DATA")
    ref.hide()

    def fmt(**kw):
        return wb.add_format(dict(font_name="Calibri", font_size=10, **kw))

    head = fmt(
        bg_color="#D9E2F3",
        bold=True,
        border=1,
        align="center",
        valign="vcenter",
        text_wrap=True,
    )
    band = fmt(
        bg_color="#163C5D",
        font_color="white",
        bold=True,
        align="center",
        valign="vcenter",
    )
    num = fmt(num_format="#,##0.00")
    bold = fmt(bg_color="#D9E2F3", bold=True, top=1, num_format="#,##0.00")
    tot = fmt(bg_color="#D9E2F3", bold=True, top=1, num_format="#,##0")
    day = fmt(num_format="dd/mm", align="center")
    types = {
        k: fmt(bg_color=color, align="center")
        for k, color in zip("USD", ["#EDF6F7", "#C9E4FF", "#FFE4D5"])
    }
    p.freeze_panes(2, 4)
    p.hide_gridlines(2)
    p.set_zoom(85)
    p.set_landscape()
    p.fit_to_pages(1, 0)
    p.set_column("A:B", 10)
    p.set_column("C:C", 18)
    p.set_column("D:D", 15)
    p.set_column("E:F", 42, None, {"hidden": True})
    p.set_column("G:P", 10)
    p.set_column("Q:AA", 15)
    p.set_column("AB:AD", 15, None, {"hidden": True})
    p.set_column("AE:BI", 8)
    p.set_column("BJ:BZ", 14)
    p.set_row(0, 22)
    p.set_row(1, 34)
    for rng, name in [
        ("D1:G1", "Programação operacional"),
        ("K1:M1", "Frota"),
        ("N1:P1", "Viagem"),
        ("Q1:R1", "KM"),
        ("S1:U1", "KM Normal"),
        ("W1:Y1", "KM Morta"),
    ]:
        p.merge_range(rng, name, band)
    for dest, src, x in [("BJ1", "BM1", a), ("BK1", "BN1", b)]:
        p.write_formula(
            dest,
            "=VLOOKUP(" + src + ",'REFERENCIA COLUNA DATA'!A2:B32,2,FALSE)",
            head,
            col(x + 29),
        )
    p.write_row("BM1", [a, b], head)
    p.data_validation(
        "BM1:BN1",
        {"validate": "integer", "criteria": "between", "minimum": a, "maximum": b},
    )
    labels = [
        "Início",
        "Fim",
        "GARAGEM",
        "Linha",
        "Descrição",
        "Observações",
        "Categoria",
        "Sem Cobrador",
        "Porta Esquerda",
        "TU",
        "Útil",
        "Sáb",
        "Dom",
        "Útil ",
        "Sáb ",
        "Dom ",
        "Oper",
        " Morta",
        "Útil ",
        "Sáb ",
        "Dom ",
        "KM Período",
        "Morta Útil",
        "Morta Sáb",
        "Morta Dom",
        "Morta Período",
        "KM Total Período",
        "Sub",
        "TIPO/EMPRE",
        "TIPO",
    ]
    p.write_row("A2", labels, head)
    for d in range(1, 32):
        j = d + 29
        if not a <= d <= b:
            p.set_column(j, j, 8, None, {"hidden": True})
        p.write(0, j, d, band)
        if d <= n:
            p.write_datetime(1, j, dt(d), day)
        ref.write_row(d, 0, [d, col(j)])
    p.write_row(
        "BJ2",
        [
            "Útil",
            "Sáb",
            "Dom",
            "Total",
            "Aux",
            "FROTA MISTA",
            "SEXTAS",
            "LINHAC",
            "DIA28",
            "FROTA CERTA",
            "Cat. Extens",
            "Empresa",
            "Viagens",
            "Bolsão U",
            "Bolsão S",
            "Bolsão D",
            "P.F",
        ],
        head,
    )
    daily = totals(rs, a, b)
    samples = {item["tipo"]: item["d"] for item in daily}
    groups = defaultdict(lambda: [0] * 10)
    sums = defaultdict(float)
    ids = {
        "São Pedro": 3,
        "Integração": 4,
        "Via Verde": 5,
        "Coroado": 6,
        "Global": 7,
        "Líder": 9,
        "Vega": 10,
    }
    for i, r in enumerate(rs, 3):
        l, h = clipped(r, r["cal"])
        v = r["v"]
        mask = r["cal"]
        p.write_datetime(i - 1, 0, dt(l), day)
        p.write_datetime(i - 1, 1, dt(h), day)
        corp = r["empresa"].upper().replace("LÍDER", "LIDER")
        p.write_row(
            i - 1,
            2,
            [corp, r["linha"], r["nome"], r["obs"], r["cat"], r["sc"], r["pe"]] + v,
        )
        counts = [mask.count(c) for c in "USD"]
        rates = [v[4 + j] * v[7] for j in range(3)]
        dead = [v[1 + j] * v[8] for j in range(3)]
        op = sum(k * x for k, x in zip(counts, rates))
        mort = sum(k * x for k, x in zip(counts, dead))

        def formula(c, e, x, style=num):
            p.write_formula(
                c + str(i), "=" + e.replace("@", str(i)), style, round(x, 7)
            )
            sums[c] += x

        for j in range(3):
            formula("STU"[j], "NOP"[j] + "@*Q@", rates[j])
        formula("V", "S@*BJ@+T@*BK@+U@*BL@", op)
        for j in range(3):
            formula("WXY"[j], "KLM"[j] + "@*R@", dead[j])
        formula("Z", "W@*BJ@+X@*BK@+Y@*BL@", mort)
        formula("AA", "V@+Z@", mort + op)
        code = ids.get(r["empresa"])
        p.write_row(
            i - 1,
            27,
            [
                r["linha"].split(".")[0] + "-" + str(code),
                r["cat"] + corp,
                r.get("factor"),
            ],
        )
        for j, t in enumerate(mask):
            if t != "-":
                p.write(i - 1, j + 30, t, types[t])
        for j, t in enumerate("USD"):
            formula(
                ["BJ", "BK", "BL"][j],
                f'=COUNTIF(INDEX(AE@:BI@,1,$BM$1):INDEX(AE@:BI@,1,$BN$1),"{t}")'.lstrip(
                    "="
                ),
                counts[j],
                None,
            )
        formula("BM", "SUM(BJ@:BL@)", sum(counts), None)
        formula("BN", "SUBTOTAL(3,AB@)", 1, None)
        p.write_row(
            i - 1,
            66,
            [
                r.get("mixed"),
                None,
                r["linha"][: 4 if r["linha"].startswith("A") else 3],
                None,
                (values(r, a) or [0])[0],
                r["ext"],
                code,
            ],
        )
        formula(
            "BV",
            "N@*BJ@+O@*BK@+P@*BL@",
            sum(v[4 + j] * counts[j] for j in range(3)),
            None,
        )
        p.write_row(i - 1, 74, r["bol"] + [code])
        for j, c in enumerate("JKLMNOPQR"):
            sums[c] += v[j]
        g = groups[corp]
        for j, k in enumerate("UUSDUSD"):
            if k in samples and mask[samples[k] - 1] == k:
                g[j] += v[j]
        for j, x in enumerate([op, mort, op + mort], 7):
            g[j] += x
    end = len(rs) + 2
    p.autofilter(1, 0, end - 1, 77)
    p.write_row(end, 0, [dt(a), dt(b)], day)
    p.write(end, 2, "TOTAL", tot)
    for j in range(9, 27):
        c = col(j)
        p.write_formula(
            end,
            j,
            f"=SUBTOTAL(9,{c}3:{c}{end})",
            tot if j < 16 else bold,
            round(sums[c], 5),
        )
    s.hide_gridlines(2)
    s.set_column("A:A", 20)
    s.set_column("B:H", 13)
    s.set_column("I:K", 19)
    s.set_row(1, 28)
    s.set_row(2, 34)
    s.set_landscape()
    s.fit_to_pages(1, 1)
    s.write(0, 0, dt(a), day)
    s.write(0, 1, dt(b), day)
    s.merge_range("A2:K2", "RESUMO OPERACIONAL", band)
    s.write_row(
        "A3",
        [
            "EMPRESA",
            "FROTA TU",
            "FROTA ÚTIL",
            "FROTA SÁBADO",
            "FROTA DOMINGO",
            "VIAGENS ÚTIL",
            "VIAGENS SÁBADO",
            "VIAGENS DOMINGO",
            "KM OPERACIONAL",
            "TOTAL KM MORTA",
            "TOTAL KM",
        ],
        head,
    )

    def span(c):
        return f"PROGRAMADO!${c}$3:${c}${end}"

    for i, (corp, vals) in enumerate(sorted(groups.items()), 4):
        s.write(i - 1, 0, corp)
        for j, c in enumerate(["J", "K", "L", "M", "N", "O", "P", "V", "Z", "AA"]):
            if j < 7 and "UUSDUSD"[j] not in samples:
                continue
            cond = (
                ","
                + span(col(29 + samples["UUSDUSD"[j]]))
                + ',"'
                + ("UUSDUSD"[j])
                + '"'
                if j < 7
                else ""
            )
            s.write_formula(
                i - 1,
                j + 1,
                f'=SUMIFS({span(c)},{span("C")},$A{i}{cond})',
                num if j >= 7 else None,
                round(vals[j], 6),
            )
    i = len(groups) + 4
    s.write(i - 1, 0, "Total Geral", tot)
    for j in range(10):
        if j < 7 and "UUSDUSD"[j] not in samples:
            continue
        k = col(j + 1)
        s.write_formula(
            i - 1,
            j + 1,
            f"=SUM({k}4:{k}{i-1})",
            bold if j >= 7 else tot,
            round(sum(g[j] for g in groups.values()), 6),
        )
    msg = "   |   ".join(
        label + " " + (dt(samples[k]).strftime("%d/%m") if k in samples else "—")
        for k, label in zip("USD", ["Útil", "Sábado", "Domingo"])
    )
    s.merge_range(
        i + 1, 0, i + 1, 10, "Frota e viagens por data de referência   •   " + msg, head
    )
    s.merge_range(
        i + 2,
        0,
        i + 2,
        10,
        "Último dia integral de cada tipo. KM de todo o período, inclusive dias mistos. Consulte TOTAIS DIÁRIOS.",
        head,
    )
    ds = wb.add_worksheet("TOTAIS DIÁRIOS")
    ds.freeze_panes(1, 2)
    ds.set_column("A:H", 18)
    ds.set_row(0, 28)
    ds.write_row(
        0,
        0,
        [
            "Data",
            "Programação",
            "Frota",
            "T.U.",
            "Viagens",
            "KM operacional",
            "KM morta",
            "KM total",
        ],
        band,
    )
    for j, item in enumerate(daily, 1):
        ds.write(j, 0, dt(item["d"]), day)
        ds.write(j, 1, dict(U="Útil", S="Sábado", D="Domingo", M="Mista")[item["tipo"]])
        ds.write_row(j, 2, [item["f"], item["u"], item["t"]])
        ds.write_row(j, 5, [item["o"], item["m"], item["o"] + item["m"]], num)
    ds.merge_range(
        len(daily) + 2,
        0,
        len(daily) + 2,
        7,
        "Fotografia da programação no momento da exportação",
        head,
    )
    s.set_row(i + 1, 24)
    wb.close()
    buf.seek(0)
    return buf


class Matrix:
    def __init__(self, month, base):
        y, m, n = period(month)
        self.header = (
            [None] * 30
            + [datetime(y, m, d) for d in range(1, n + 1)]
            + [None] * (31 - n)
        )
        self.rows = base["rows"]

    def iter_rows(self, min_row, **kw):
        if min_row == 2:
            yield self.header
            return
        for r in self.rows:
            z = [None] * 61
            z[2] = r["empresa"]
            z[3] = r["linha"]
            z[6] = r["cat"]
            z[9:18] = r["v"]
            z[30 : 30 + len(r["cal"])] = list(r["cal"])
            if r["trp"]:
                z[21] = sum(
                    (q[1] * q[2] if (q := values(r, d)) else 0)
                    for d in range(1, len(r["cal"]) + 1)
                )
            yield z


def dashboard(month, base):
    y, m, _ = period(month)
    a = datetime(y, m, base["start"]).date()
    b = datetime(y, m, base["end"]).date()
    companies, daily, byco, lines, byline = calculate_programmed(
        Matrix(month, base), a, b
    )
    return dict(
        source_type="custo_variavel",
        companies=companies,
        daily=daily,
        company_daily=byco,
        line_daily=byline,
        line_programmed=line_items(lines),
        line_non_operated=[],
        non_operated_summary=[],
        lines=line_efficiency(lines, {}),
        has_non_operated_data=False,
        parameters={"bm1": a.isoformat(), "bn1": b.isoformat()},
        source_name="Custo Online aprovado",
    )
