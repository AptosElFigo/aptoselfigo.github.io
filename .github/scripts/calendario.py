"""Actualiza web/calendario.json con las noches ocupadas de El Figo 1 y El Figo 2.

Lee los enlaces de exportación de calendario (iCal) desde secretos del repositorio:
ICAL_FIGO1 e ICAL_FIGO2 (Airbnb) e ICAL_FIGO1_BOOKING e ICAL_FIGO2_BOOKING (Booking).
Hacen falta los de Booking porque Airbnb no incluye en su exportación lo que importa
de Booking. Cada secreto puede llevar uno o varios enlaces, uno por línea.

Solo se guardan fechas: nada de nombres, teléfonos ni enlaces de reservas.
"""
import datetime as dt
import json
import os
import re
import sys
import urllib.request

RAIZ = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
SALIDA = os.path.join(RAIZ, "web", "calendario.json")
APARTAMENTOS = {"figo1": ["ICAL_FIGO1", "ICAL_FIGO1_BOOKING"], "figo2": ["ICAL_FIGO2", "ICAL_FIGO2_BOOKING"]}
MESES_VISTA = 18


def descargar(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (calendario Apartamentos El Figo)"})
    with urllib.request.urlopen(req, timeout=40) as r:
        return r.read().decode("utf-8", "replace")


def fecha(valor):
    return dt.date(int(valor[0:4]), int(valor[4:6]), int(valor[6:8]))


def rangos_ical(texto):
    texto = re.sub(r"\r?\n[ \t]", "", texto)  # despliega líneas partidas
    rangos = []
    for ev in re.findall(r"BEGIN:VEVENT(.*?)END:VEVENT", texto, re.S):
        ini = re.search(r"^DTSTART[^:\n]*:(\d{8})", ev, re.M)
        fin = re.search(r"^DTEND[^:\n]*:(\d{8})", ev, re.M)
        if not ini:
            continue
        a = fecha(ini.group(1))
        b = fecha(fin.group(1)) if fin else a + dt.timedelta(days=1)
        if b > a:
            rangos.append((a, b))
    return rangos


def fusionar(rangos, hoy, limite):
    out = []
    for a, b in sorted(rangos):
        a, b = max(a, hoy), min(b, limite)
        if b <= a:
            continue
        if out and a <= out[-1][1]:
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return [[a.isoformat(), b.isoformat()] for a, b in out]


def main():
    try:
        with open(SALIDA, encoding="utf-8") as f:
            previo = json.load(f)
    except (OSError, ValueError):
        previo = {}

    hoy = dt.date.today()
    limite = hoy + dt.timedelta(days=31 * MESES_VISTA)
    datos = {
        "comprobado": previo.get("comprobado"),
        "conectado": dict(previo.get("conectado") or {}),
        "ocupado": dict(previo.get("ocupado") or {}),
    }
    alguno = False
    fallos = 0

    for clave, secretos in APARTAMENTOS.items():
        urls = [u.strip() for s in secretos for u in os.environ.get(s, "").split() if u.strip().startswith("http")]
        if not urls:
            print(f"{clave}: sin enlaces en los secretos {', '.join(secretos)}; se deja como estaba")
            datos["conectado"].setdefault(clave, False)
            datos["ocupado"].setdefault(clave, [])
            continue
        rangos, ok = [], True
        for i, url in enumerate(urls, 1):
            try:
                rangos += rangos_ical(descargar(url))
            except Exception as e:  # noqa: BLE001
                ok = False
                fallos += 1
                print(f"{clave}: no se pudo leer el enlace {i} ({type(e).__name__})")
        if ok:
            datos["ocupado"][clave] = fusionar(rangos, hoy, limite)
            datos["conectado"][clave] = True
            alguno = True
            print(f"{clave}: {len(urls)} calendario(s) leído(s), {len(datos['ocupado'][clave])} periodos ocupados")

    if alguno:
        datos["comprobado"] = hoy.isoformat()
    with open(SALIDA, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)
        f.write("\n")
    if fallos:
        sys.exit(1)


if __name__ == "__main__":
    main()
