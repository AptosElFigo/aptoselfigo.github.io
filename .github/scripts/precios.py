"""Genera web/precios.json a partir de la hoja «Precios El Figo».

La hoja se publica en Google Sheets como documento completo en formato Excel
(Archivo › Compartir › Publicar en la web › Documento completo › Microsoft Excel
(.xlsx)) y su enlace se guarda en el secreto del repositorio PRECIOS_HOJA.
Para pruebas también acepta la ruta de un .xlsx como argumento.

Lee tres pestañas por el nombre de sus columnas:
  Precios  desde | hasta | figo1 | figo2 | minimo | temporada   («hasta» = última noche)
  Reglas   temporada | noches | descuento
  Ajustes  clave | valor   (descuento_directo, limpieza_figo1, limpieza_figo2)

Si falta el enlace, o la hoja tiene errores, deja precios.json como estaba.
"""
import datetime as dt
import io
import json
import os
import sys
import unicodedata
import urllib.request
import zipfile

from openpyxl import load_workbook

RAIZ = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
SALIDA = os.path.join(RAIZ, "web", "precios.json")

errores, avisos = [], []


def clave(texto):
    """'Súper Alta ' -> 'super alta' (sin tildes, minúsculas, espacios simples)."""
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return " ".join(t.lower().replace("-", " ").split())


def numero(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("€", "").replace("%", "").replace("\xa0", "").replace(" ", "").strip()
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 30000 < v < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))  # número de serie de Excel
    if isinstance(v, str):
        s = v.strip()
        for f in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                return dt.datetime.strptime(s, f).date()
            except ValueError:
                pass
    return None


def entero(x):
    return int(x) if x is not None and float(x).is_integer() else x


def filas(libro, nombre, columnas):
    hojas = {clave(h): h for h in libro.sheetnames}
    if clave(nombre) not in hojas:
        errores.append(f"No encuentro la pestaña «{nombre}».")
        return
    ws = libro[hojas[clave(nombre)]]
    it = ws.iter_rows(values_only=True)
    cab = [clave(c) if c is not None else "" for c in next(it, [])]
    faltan = [c for c in columnas if c not in cab]
    if faltan:
        errores.append(f"En «{nombre}» faltan las columnas: {', '.join(faltan)}.")
        return
    idx = {c: cab.index(c) for c in columnas}
    for n, fila in enumerate(it, start=2):
        valores = {c: (fila[i] if i < len(fila) else None) for c, i in idx.items()}
        if all(v is None or str(v).strip() == "" for v in valores.values()):
            continue
        yield n, valores


def leer(libro):
    # Reglas: descuentos por duración de cada temporada
    reglas = {}
    for n, f in filas(libro, "Reglas", ["temporada", "noches", "descuento"]):
        t, noches, pct = f["temporada"], numero(f["noches"]), numero(f["descuento"])
        if not t or noches is None or pct is None:
            errores.append(f"Reglas, fila {n}: falta la temporada, las noches o el descuento.")
            continue
        if not (1 <= noches <= 365) or not (0 <= pct < 100):
            errores.append(f"Reglas, fila {n}: noches o descuento fuera de rango ({f['noches']}, {f['descuento']}).")
            continue
        reglas.setdefault(clave(t), {})[int(noches)] = max(pct, reglas.get(clave(t), {}).get(int(noches), 0))

    # Ajustes
    ajustes = {}
    for n, f in filas(libro, "Ajustes", ["clave", "valor"]):
        if f["clave"]:
            ajustes[clave(f["clave"]).replace(" ", "_")] = numero(f["valor"])
    directo = ajustes.get("descuento_directo")
    if directo is None or not (0 <= directo < 50):
        errores.append("Ajustes: descuento_directo tiene que ser un número entre 0 y 50.")
        directo = 0
    limpieza = {}
    for k in ("figo1", "figo2"):
        v = ajustes.get("limpieza_" + k) or 0
        if v < 0:
            errores.append(f"Ajustes: limpieza_{k} no puede ser negativa.")
        limpieza[k] = entero(round(v, 2))

    # Precios: tramos de fechas
    tramos = []
    usadas = set()
    for n, f in filas(libro, "Precios", ["desde", "hasta", "figo1", "figo2", "minimo", "temporada"]):
        a, b = fecha(f["desde"]), fecha(f["hasta"])
        p1, p2, mini = numero(f["figo1"]), numero(f["figo2"]), numero(f["minimo"])
        temp = str(f["temporada"] or "").strip()
        if not a or not b:
            errores.append(f"Precios, fila {n}: fecha «desde» o «hasta» vacía o mal escrita.")
            continue
        if b < a:
            errores.append(f"Precios, fila {n}: «hasta» es anterior a «desde».")
            continue
        if not p1 or not p2 or p1 <= 0 or p2 <= 0:
            errores.append(f"Precios, fila {n}: falta el precio de figo1 o figo2.")
            continue
        if not temp:
            errores.append(f"Precios, fila {n}: falta la temporada.")
            continue
        if clave(temp) not in reglas:
            avisos.append(f"Precios, fila {n}: la temporada «{temp}» no tiene descuentos en Reglas (se cobra sin descuento).")
        usadas.add(clave(temp))
        dto = sorted(reglas.get(clave(temp), {}).items())
        tramos.append({
            "desde": a.isoformat(), "hasta": b.isoformat(),
            "figo1": entero(round(p1, 2)), "figo2": entero(round(p2, 2)),
            "minimo": int(mini) if mini and mini >= 1 else 1,
            "temporada": temp,
            "dto": [[k, entero(v)] for k, v in dto],
        })
    tramos.sort(key=lambda t: t["desde"])
    if not tramos:
        errores.append("La pestaña Precios no tiene ningún tramo.")
    for x, y in zip(tramos, tramos[1:]):
        fin = dt.date.fromisoformat(x["hasta"])
        ini = dt.date.fromisoformat(y["desde"])
        if ini <= fin:
            errores.append(f"Precios: el tramo que empieza el {y['desde']} se solapa con el anterior.")
        elif ini > fin + dt.timedelta(days=1):
            avisos.append(f"Precios: no hay precio entre el {x['hasta']} y el {y['desde']} (la web dirá «consultar precio»).")
    for t in sorted(set(reglas) - usadas):
        avisos.append(f"Reglas: la temporada «{t}» no aparece en Precios.")

    return {"descuento_directo": entero(round(directo, 2)), "limpieza": limpieza, "tramos": tramos}


def abrir(origen):
    if origen.startswith("http"):
        req = urllib.request.Request(origen, headers={"User-Agent": "Mozilla/5.0 (precios Apartamentos El Figo)"})
        with urllib.request.urlopen(req, timeout=60) as r:
            datos = r.read()
    else:
        with open(origen, "rb") as fh:
            datos = fh.read()
    if not zipfile.is_zipfile(io.BytesIO(datos)):
        raise SystemExit("El enlace no devuelve un archivo Excel. Publica el documento completo en formato "
                         "«Microsoft Excel (.xlsx)» y guarda ese enlace en PRECIOS_HOJA.")
    return load_workbook(io.BytesIO(datos), data_only=True, read_only=True)


def main():
    origen = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("PRECIOS_HOJA", "").strip()
    if not origen:
        print("PRECIOS_HOJA no está configurado: se deja precios.json como está.")
        return 0
    datos = leer(abrir(origen))
    for a in avisos:
        print("::warning::" + a)
    if errores:
        for e in errores:
            print("::error::" + e)
        print("La hoja tiene errores: no se cambia precios.json.")
        return 1
    j = lambda x: json.dumps(x, ensure_ascii=False)
    nuevo = ("{\n"
             f' "descuento_directo": {j(datos["descuento_directo"])},\n'
             f' "limpieza": {j(datos["limpieza"])},\n'
             ' "tramos": [\n  ' + ",\n  ".join(j(t) for t in datos["tramos"]) + "\n ]\n}\n")
    viejo = open(SALIDA, encoding="utf-8").read() if os.path.exists(SALIDA) else ""
    if nuevo != viejo:
        with open(SALIDA, "w", encoding="utf-8") as fh:
            fh.write(nuevo)
        print(f"precios.json actualizado: {len(datos['tramos'])} tramos.")
    else:
        print("Sin cambios en los precios.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
