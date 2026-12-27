#!/usr/bin/env python3
"""Hace sin modelo todo lo mecánico de un extracto y deja solo las dudas.

    extracto.py preparar <extracto.csv|xlsx> --cuenta revolut-viboras --desde 25/10/2026
    extracto.py decidir '<json>'          # respuestas a las dudas (D1…) y excluidos (E1…)
    extracto.py aprender <revision.xlsx>  # guarda como reglas lo corregido en el Excel

Todo lo personal vive en skills-data/ y revisiones/, fuera de git.
El histórico se lee de la hoja (script_url en skills-data/config.json o
GASTOS_URL, y la clave en GASTOS_CLAVE) o, si no, de skills-data/historico-gastos.csv.
"""

import argparse
import collections
import csv
import json
import os
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from generate_xlsx import build_workbook
from send_to_sheets import COLUMNS_TO_SEND

HEADER = ["Year", "Month"] + COLUMNS_TO_SEND
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
EDITABLES = ["Category", "Subcategory", "Common", "Quien se beneficia", "Income/expense"]

# Cabeceras de cada banco, por orden de preferencia (ya normalizadas).
COLUMNAS = {
    "fecha": ["fecha de inicio", "started date", "fecha operacion", "fecha", "date", "f valor", "fecha valor"],
    "importe": ["importe", "amount", "importe eur", "cantidad"],
    "cargo": ["cargo", "cargos", "debe"],
    "abono": ["abono", "abonos", "haber"],
    "concepto": ["concepto", "descripcion", "description", "movimiento", "beneficiario"],
    "detalle": ["movimiento", "observaciones"],
    "comision": ["comision", "fee"],
    "estado": ["state", "estado"],
    "tipo": ["tipo", "type"],
}
NO_LIQUIDADO = {"pendiente", "pending", "revertido", "reverted", "rechazado", "declined", "failed"}
# Dinero que solo cambia de sitio. Los Bizum nunca entran aquí.
INTERNO = re.compile(r"recarga|top up|apple pay|google pay|hucha|bolsillo|savings|vault|pocket|"
                     r"cuenta conjunta|cristina vibora|traspaso")
RUIDO = set("compra pago en con tarjeta de del la el los las a al recibo adeudo sl sa slu "
            "www com es pos tpv operacion comercio".split())
GENERICOS = {"", "bizum", "transferencia", "cajero", "retirada efectivo"}


def norm(texto) -> str:
    sin_tildes = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^a-z0-9]+", " ", sin_tildes.lower()).split())


def clave_comercio(concepto) -> str:
    return " ".join(p for p in norm(concepto).split() if p not in RUIDO and not any(c.isdigit() for c in p))


def importe(valor) -> float:
    if isinstance(valor, (int, float)):
        return round(float(valor), 2)
    t = re.sub(r"[^\d,.\-]", "", str(valor).replace("\u2212", "-"))
    if not t:
        return 0.0
    # El separador que aparece el último es el decimal.
    if t.rfind(",") > t.rfind("."):
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", "")
    return round(float(t), 2)


def fecha(valor) -> date:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    t = str(valor).strip()
    if re.match(r"\d{4}-\d\d-\d\dT.*(Z|[+-]\d\d:?\d\d)$", t):
        # La hoja serializa en UTC: medianoche en Madrid es el día anterior.
        return datetime.fromisoformat(t.replace("Z", "+00:00")).astimezone(ZoneInfo("Europe/Madrid")).date()
    for formato, largo in (("%Y-%m-%d", 10), ("%d/%m/%Y", 10), ("%d-%m-%Y", 10), ("%d/%m/%y", 8)):
        try:
            return datetime.strptime(t[:largo], formato).date()
        except ValueError:
            pass
    raise ValueError(f"fecha no reconocida: {valor!r}")


def leer_tabla(ruta: Path) -> list[list]:
    if ruta.suffix.lower() in (".xlsx", ".xlsm"):
        return [list(f) for f in load_workbook(ruta, data_only=True).active.iter_rows(values_only=True)]
    if ruta.suffix.lower() == ".xls":
        raise ValueError("formato .xls antiguo: expórtalo como CSV o .xlsx")
    datos = ruta.read_bytes()
    try:
        texto = datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = datos.decode("latin-1")
    muestra = texto[:4000]
    separador = max(";,\t", key=muestra.count)
    return list(csv.reader(texto.splitlines(), delimiter=separador))


def leer_extracto(ruta: Path) -> list[dict]:
    tabla = leer_tabla(ruta)
    for inicio, fila in enumerate(tabla[:30]):
        nombres = [norm(c or "") for c in fila]
        col = {k: next((nombres.index(n) for n in v if n in nombres), None) for k, v in COLUMNAS.items()}
        if col["fecha"] is not None and col["concepto"] is not None and (
                col["importe"] is not None or col["cargo"] is not None):
            break
    else:
        raise ValueError("no reconozco las columnas (fecha, concepto, importe) de este extracto")

    movimientos = []
    for fila in tabla[inicio + 1:]:
        def celda(k):
            i = col[k]
            return "" if i is None or i >= len(fila) or fila[i] is None else fila[i]
        if not celda("fecha"):
            continue
        if col["importe"] is not None:
            total = importe(celda("importe"))
        else:
            total = importe(celda("abono")) - abs(importe(celda("cargo")))
        total = round(total - abs(importe(celda("comision"))), 2)
        concepto = str(celda("concepto") or celda("detalle")).strip()
        if total:
            movimientos.append({"fecha": fecha(celda("fecha")), "importe": total, "concepto": concepto,
                                "estado": norm(celda("estado")), "tipo": norm(celda("tipo"))})
    return movimientos


def leer_historico(datos: Path, ruta: str | None) -> tuple[list[dict], str]:
    config = datos / "config.json"
    url = os.environ.get("GASTOS_URL") or (
        json.loads(config.read_text(encoding="utf-8")).get("script_url") if config.exists() else None)
    clave = os.environ.get("GASTOS_CLAVE", "").strip()
    aviso = ""
    if not ruta and url and clave:
        try:
            import requests
            r = requests.get(url, params={"action": "read", "clave": clave}, timeout=60).json()
            if r.get("status") != "ok" or not r.get("data"):
                raise ValueError(f"respuesta {r.get('status')!r}")
            filas = [{"Date": fecha(g["date"]), "Paid by": g.get("paidBy", ""),
                      "Income/expense": g.get("type", ""), "Amount": importe(g.get("amount", 0)),
                      "Category": g.get("category", ""), "Subcategory": str(g.get("subcategory", "")),
                      "Common": g.get("common", ""), "Quien se beneficia": g.get("beneficiarios", "")}
                     for g in r["data"] if g.get("date")]
            return filas, "la hoja"
        except Exception as e:  # el error de requests lleva la clave en la URL
            aviso = f" (no pude leer la hoja: {str(e).replace(clave, '***')})"
    csv_path = Path(ruta) if ruta else datos / "historico-gastos.csv"
    if not csv_path.exists():
        raise ValueError(f"no hay histórico: ni hoja ni {csv_path}{aviso}")
    filas = []
    with csv_path.open(newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            if r.get("Date"):
                filas.append({**{c: r.get(c, "") for c in COLUMNS_TO_SEND},
                              "Date": fecha(r["Date"]), "Amount": importe(r["Amount"])})
    return filas, csv_path.name + aviso


def mayoria(filas, columna):
    valores = collections.Counter(f[columna] for f in filas if f[columna])
    if not valores:
        return "", 0.0
    valor, veces = valores.most_common(1)[0]
    return valor, veces / sum(valores.values())


class Precedentes:
    def __init__(self, historico):
        self.indice = collections.defaultdict(list)
        for f in sorted(historico, key=lambda f: f["Date"]):
            k = clave_comercio(f["Subcategory"])
            if len(k) >= 3:
                self.indice[k].append(f)

    def buscar(self, comercio, ingreso):
        """Mismo nombre; si no, el nombre conocido más largo contenido en él (o al revés)."""
        palabras = set(comercio.split())
        def del_signo(k):
            return [f for f in self.indice.get(k, []) if (f["Amount"] > 0) == ingreso]
        if del_signo(comercio):
            return del_signo(comercio), True
        dentro = [k for k in self.indice if palabras and set(k.split()) <= palabras and del_signo(k)]
        if dentro:
            return del_signo(max(dentro, key=len)), True
        fuera = [f for k in self.indice if palabras and palabras <= set(k.split()) for f in del_signo(k)]
        return sorted(fuera, key=lambda f: f["Date"]), False


def clasificar(mov, pagador, precedentes, reglas):
    comercio = clave_comercio(mov["concepto"])
    ingreso = mov["importe"] > 0
    previas, directo = precedentes.buscar(comercio, ingreso)
    recientes = previas[-12:]
    propias = [f for f in recientes if f["Paid by"] == pagador] or recientes
    categoria, acuerdo = mayoria(recientes, "Category")
    comun, acuerdo_comun = mayoria(propias, "Common")
    quien, acuerdo_quien = mayoria(propias, "Quien se beneficia")
    fila = {
        "Category": categoria or ("Bizum" if "bizum" in comercio else ""),
        "Subcategory": (mayoria(recientes, "Subcategory")[0] if directo and recientes else mov["concepto"]),
        "Common": comun or "No", "Quien se beneficia": quien or pagador,
        "Income/expense": "Ingreso" if ingreso else "Gasto",
    }
    seguro = directo and len(recientes) >= 2 and acuerdo >= 0.8 and comercio not in GENERICOS
    # En cuentas personales el reparto también tiene que estar claro.
    if pagador != "Cuenta conjunta" and min(acuerdo_comun, acuerdo_quien) < 0.8:
        seguro = False
    if "bizum" in comercio or "cajero" in norm(mov["concepto"] + " " + mov["tipo"]):
        seguro = False
    regla = reglas.get(comercio)
    if regla:
        fila.update(regla)
        seguro = True
    if pagador == "Cuenta conjunta":
        fila.update({"Common": "Sí", "Quien se beneficia": "Marin;Viboras"})
    return fila, seguro, comercio


def cargar_json(ruta: Path, defecto):
    return json.loads(ruta.read_text(encoding="utf-8")) if ruta.exists() else defecto


def guardar_json(ruta: Path, valor):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(valor, ensure_ascii=False, indent=1), encoding="utf-8")


def fila_excel(m, pagador):
    d = date.fromisoformat(m["fecha"])
    filas = {"Year": str(d.year), "Month": MESES[d.month - 1], "Date": d.strftime("%d/%m/%Y"),
             "Paid by": pagador, "Amount": f"{m['importe']:.2f}".replace(".", ","), **m["fila"]}
    if not m["seguro"]:
        fijas = pagador == "Cuenta conjunta"
        filas["low_confidence_fields"] = ["Category"]
        filas["guess_fields"] = [] if fijas else ["Common", "Quien se beneficia"]
    return filas


def escribir_excel(estado, datos):
    filas = [fila_excel(m, estado["pagador"]) for m in estado["movimientos"] if not m.get("excluido")]
    salida = Path(estado["excel"])
    salida.parent.mkdir(parents=True, exist_ok=True)
    build_workbook(HEADER, filas).save(salida)
    estado["excel_mtime"] = salida.stat().st_mtime_ns
    guardar_json(datos / "pendiente.json", estado)


def resumen(estado):
    activos = [m for m in estado["movimientos"] if not m.get("excluido")]
    dudas = collections.defaultdict(list)
    for m in activos:
        if not m["seguro"]:
            dudas[m["duda"]].append(m)
    total = sum(m["importe"] for m in activos)
    print(f"{len(activos)} filas ({total:.2f} €), {len(activos) - sum(map(len, dudas.values()))} "
          f"resueltas solas. Excel: {estado['excel']}")
    if dudas:
        print(f"\nDUDAS ({len(dudas)}): id | concepto | veces, fechas, total | propuesta (Category, Common, Quien)")
        for k, ms in sorted(dudas.items(), key=lambda kv: int(kv[0][1:])):
            f = ms[0]["fila"]
            fechas = sorted(m["fecha"][5:] for m in ms)
            print(f"{k} | {ms[0]['concepto']} | {len(ms)}x {fechas[0]}..{fechas[-1]} "
                  f"{sum(m['importe'] for m in ms):.2f} | {f['Category'] or '?'}, {f['Common']}, "
                  f"{f['Quien se beneficia']}")
    fuera = [m for m in estado["movimientos"] if m.get("excluido")]
    if fuera:
        print(f"\nEXCLUIDOS ({len(fuera)}):")
        for m in fuera:
            print(f"{m['id']} | {m['fecha']} | {m['importe']:.2f} | {m['concepto']} | {m['excluido']}")


def preparar(args, datos):
    conjunta, marin = "conjunta" in args.cuenta.lower(), "marin" in args.cuenta.lower()
    pagador = "Cuenta conjunta" if conjunta else "Marin" if marin else "Viboras"
    desde = fecha(args.desde)
    movimientos = sorted((m for m in leer_extracto(Path(args.extracto)) if m["fecha"] > desde),
                         key=lambda m: m["fecha"])
    if not movimientos:
        print(f"No hay movimientos posteriores al {desde:%d/%m/%Y}.")
        return
    historico, origen = leer_historico(datos, args.historico)
    precedentes = Precedentes(historico)
    reglas = cargar_json(datos / "reglas.json", {})
    en_hoja = collections.Counter((f["Date"], f["Paid by"], round(f["Amount"] * 100)) for f in historico)
    viajes = []
    for v in args.viaje:
        nombre, ini, fin = v.split(":")
        viajes.append((nombre, fecha(ini), fecha(fin)))

    registro = cargar_json(datos / "ultimas-importaciones.json", {})
    previo = registro.get(args.cuenta, {}).get("last_reviewed_through")
    print(f"Histórico: {len(historico)} filas de {origen}.")
    if previo and desde < date.fromisoformat(previo):
        print(f"AVISO: ya preparé {args.cuenta} hasta {previo}; lo que ya esté en la hoja se excluye.")

    salida = []
    dudas = {}
    excluidos = 0
    for m in movimientos:
        fila, seguro, comercio = clasificar(m, pagador, precedentes, reglas)
        motivo = None
        k = (m["fecha"], pagador, round(m["importe"] * 100))
        texto = norm(m["concepto"])
        if m["estado"] in NO_LIQUIDADO:
            motivo = "sin liquidar"
        elif en_hoja[k]:
            en_hoja[k] -= 1
            motivo = "ya en la hoja"
        elif "bizum" not in texto and INTERNO.search(texto + " " + m["tipo"]):
            motivo = "movimiento interno"
        elif reglas.get(comercio, {}).get("excluir"):
            motivo = "regla tuya"
        fila.pop("excluir", None)
        for nombre, ini, fin in viajes:
            fijo = seguro and fila["Category"] in ("Casa", "Suscripciones")
            if ini <= m["fecha"] <= fin and m["importe"] < 0 and not fijo:
                fila.update({"Category": "Viaje", "Subcategory": f"{nombre} {m['concepto']}"})
                seguro = True
        item = {"fecha": m["fecha"].isoformat(), "importe": m["importe"], "concepto": m["concepto"],
                "comercio": comercio, "fila": fila, "seguro": seguro}
        if motivo:
            excluidos += 1
            item.update({"excluido": motivo, "id": f"E{excluidos}"})
        elif not seguro:
            # Un comercio repetido es una sola pregunta; los genéricos, una por movimiento.
            unico = comercio if comercio not in GENERICOS and "bizum" not in comercio else len(salida)
            item["duda"] = dudas.setdefault((unico, m["importe"] > 0), f"D{len(dudas) + 1}")
        salida.append(item)

    excel = args.salida or datos.parent / "revisiones" / f"gastos_revision_{args.cuenta}_{date.today()}.xlsx"
    estado = {"cuenta": args.cuenta, "pagador": pagador, "excel": str(excel), "movimientos": salida}
    escribir_excel(estado, datos)
    registro[args.cuenta] = {"last_reviewed_through": movimientos[-1]["fecha"].isoformat()}
    guardar_json(datos / "ultimas-importaciones.json", registro)
    resumen(estado)


def recordar(reglas, comercio, cambios):
    if comercio not in GENERICOS and "bizum" not in comercio:
        reglas.setdefault(comercio, {}).update(cambios)


def decidir(args, datos):
    estado = cargar_json(datos / "pendiente.json", None)
    if not estado:
        raise ValueError("no hay nada preparado")
    excel = Path(estado["excel"])
    if excel.exists() and excel.stat().st_mtime_ns != estado["excel_mtime"]:
        raise ValueError("el Excel se ha editado a mano: no lo sobrescribo; corrige ahí lo que falte")
    reglas = cargar_json(datos / "reglas.json", {})
    for ident, cambios in json.loads(args.json).items():
        afectados = [m for m in estado["movimientos"] if ident in (m.get("duda"), m.get("id"))]
        if not afectados:
            raise ValueError(f"no existe {ident}")
        desconocidos = set(cambios) - set(EDITABLES) - {"excluir", "incluir", "ok"}
        if desconocidos:
            raise ValueError(f"{ident}: campos no válidos {sorted(desconocidos)}")
        campos = {c: v for c, v in cambios.items() if c in EDITABLES}
        for m in afectados:
            m["fila"].update(campos)
            if cambios.get("excluir"):
                m["excluido"], m["id"] = "lo has pedido", ident
                continue
            if cambios.get("incluir"):
                m.pop("excluido", None)
            if not m["fila"]["Category"]:
                raise ValueError(f"{ident}: falta Category")
            m["seguro"] = True
            # Se recuerda la categoría y el reparto; la descripción solo si la cambiaste.
            aprendido = {c: m["fila"][c] for c in ("Category", "Common", "Quien se beneficia")}
            if "Subcategory" in campos:
                aprendido["Subcategory"] = campos["Subcategory"]
            if estado["pagador"] == "Cuenta conjunta":
                aprendido = {c: v for c, v in aprendido.items() if c not in ("Common", "Quien se beneficia")}
            recordar(reglas, m["comercio"], aprendido)
    escribir_excel(estado, datos)
    guardar_json(datos / "reglas.json", reglas)
    resumen(estado)


def aprender(args, datos):
    estado = cargar_json(datos / "pendiente.json", None)
    if not estado:
        raise ValueError("no hay nada preparado")
    hoja = load_workbook(args.excel, data_only=True).active
    cabecera = [c.value for c in hoja[1]]
    propuestos = collections.defaultdict(list)
    for m in estado["movimientos"]:
        if not m.get("excluido"):
            propuestos[(date.fromisoformat(m["fecha"]), round(m["importe"] * 100))].append(m)
    reglas = cargar_json(datos / "reglas.json", {})
    cambiadas = 0
    for valores in hoja.iter_rows(min_row=2, values_only=True):
        r = dict(zip(cabecera, valores))
        if not r.get("Date"):
            continue
        candidatos = propuestos.get((fecha(r["Date"]), round(importe(r["Amount"]) * 100)))
        if not candidatos:
            continue
        m = candidatos.pop(0)
        cambios = {c: str(r[c]).strip() for c in EDITABLES[:4] if r.get(c) and str(r[c]).strip() != m["fila"][c]}
        if cambios:
            cambiadas += 1
            recordar(reglas, m["comercio"], cambios)
    guardar_json(datos / "reglas.json", reglas)
    print(f"Aprendido de {cambiadas} filas corregidas.")


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--datos", type=Path, default=Path(__file__).resolve().parents[4] / "skills-data")
    sub = p.add_subparsers(dest="orden", required=True)
    pre = sub.add_parser("preparar")
    pre.add_argument("extracto")
    pre.add_argument("--cuenta", required=True)
    pre.add_argument("--desde", required=True, help="solo movimientos posteriores a DD/MM/AAAA")
    pre.add_argument("--viaje", action="append", default=[], help="Nombre:DD/MM/AAAA:DD/MM/AAAA")
    pre.add_argument("--historico", help="usar este CSV en vez de leer la hoja")
    pre.add_argument("--salida", type=Path)
    sub.add_parser("decidir").add_argument("json")
    sub.add_parser("aprender").add_argument("excel", type=Path)
    args = p.parse_args()
    try:
        {"preparar": preparar, "decidir": decidir, "aprender": aprender}[args.orden](args, args.datos)
    except (ValueError, OSError) as e:
        print(f"ERROR: {e}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
