"""Servidor MCP (STDIO) que conecta Claude con Autodesk Civil 3D vía COM.

Reglas:
- Nada de print() a stdout: rompe el protocolo MCP. Logs a stderr y a civil3d_mcp.log.
- Todo acceso COM ocurre en un único hilo dedicado.
- AutoCAD rechaza llamadas COM mientras está ocupado (RPC_E_CALL_REJECTED); se reintentan.
- Unidades: las del dibujo (los textos suponen metros).
"""
import asyncio
import logging
import math
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client
from fastmcp import FastMCP

LOG_PATH = Path(__file__).with_name("civil3d_mcp.log")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.StreamHandler(sys.stderr), logging.FileHandler(LOG_PATH, encoding="utf-8")],
)
log = logging.getLogger("civil3d_mcp")

PROGID_LAND = "AeccXUiLand.AeccApplication.13.9"   # Civil 3D 2027
PROGID_PIPE = "AeccXUiPipe.AeccPipeApplication.13.9"
OCUPADO = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER

mcp = FastMCP(
    "civil3d",
    instructions=(
        "Herramientas para leer el dibujo activo de Autodesk Civil 3D: superficies, alineamientos, "
        "perfiles de terreno, redes de tubería y volúmenes. Unidades del dibujo (metros)."
    ),
)

# ---------------------------------------------------------------- conexión COM

_com = ThreadPoolExecutor(max_workers=1, thread_name_prefix="civil3d-com",
                          initializer=pythoncom.CoInitialize)


def R(f, intentos=60):
    """Ejecuta f() reintentando mientras AutoCAD esté ocupado."""
    for _ in range(intentos):
        try:
            return f()
        except AttributeError:
            time.sleep(0.25)          # con enlace dinámico, una llamada rechazada llega así
        except pywintypes.com_error as e:
            if e.hresult in OCUPADO:
                time.sleep(0.25)
            else:
                raise
    return f()


def _acad():
    return R(lambda: win32com.client.GetActiveObject("AutoCAD.Application"))


def _docs():
    """(documento AutoCAD, documento Civil land, documento Civil pipe) del dibujo activo."""
    acad = _acad()
    if R(lambda: acad.Documents.Count) == 0:
        raise RuntimeError("Civil 3D está abierto pero no hay ningún dibujo abierto.")
    doc = R(lambda: acad.ActiveDocument)
    land = R(lambda: acad.GetInterfaceObject(PROGID_LAND).ActiveDocument)
    pipe = R(lambda: acad.GetInterfaceObject(PROGID_PIPE).ActiveDocument)
    return doc, land, pipe


async def _en_com(fn, *args):
    def envoltura():
        try:
            return fn(*args)
        except pywintypes.com_error as e:
            log.exception("Error COM en %s", fn.__name__)
            detalle = e.excepinfo[2] if e.excepinfo and e.excepinfo[2] else e.strerror
            raise RuntimeError(f"Error COM de Civil 3D: {detalle}") from e
    return await asyncio.wrap_future(_com.submit(envoltura))


def _items(col):
    n = R(lambda: col.Count)
    return [R(lambda i=i: col.Item(i)) for i in range(n)]


def _por_nombre(col, nombre, tipo):
    objs = _items(col)
    for o in objs:
        if R(lambda o=o: o.Name) == nombre:
            return o
    raise ValueError(f"No existe {tipo} '{nombre}'. Disponibles: " + ", ".join(R(lambda o=o: o.Name) for o in objs))


def _alineamientos(land):
    als = _items(land.AlignmentsSiteless)
    for sitio in _items(land.Sites):
        als += _items(R(lambda s=sitio: s.Alignments))
    return als


def _tabla(encabezados, filas, fmt="{:>11.3f}"):
    ancho0 = max([len(encabezados[0])] + [len(str(f[0])) for f in filas])
    cab = f"{encabezados[0]:<{ancho0}}" + "".join(f"{h:>12}" for h in encabezados[1:])
    def celda(v):
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            return f"{str(v):>11}"
        return f"{v:>11d}" if isinstance(v, int) else fmt.format(v)
    cuerpo = [f"{str(f[0]):<{ancho0}}" + "".join(" " + celda(v) for v in f[1:]) for f in filas]
    return "\n".join([cab, "-" * len(cab), *cuerpo])


# ---------------------------------------------------------------- herramientas

def _info_dibujo():
    doc, land, pipe = _docs()
    acad = _acad()
    abiertos = [R(lambda i=i: acad.Documents.Item(i).Name) for i in range(R(lambda: acad.Documents.Count))]
    sup = _items(land.Surfaces)
    als = _alineamientos(land)
    redes = _items(pipe.PipeNetworks)
    lineas = [
        f"Dibujo activo: {R(lambda: doc.FullName)}",
        f"Dibujos abiertos: {', '.join(abiertos)}",
        f"Superficies: {len(sup)} → " + ", ".join(R(lambda s=s: s.Name) for s in sup),
        f"Alineamientos: {len(als)} → " + ", ".join(R(lambda a=a: a.Name) for a in als),
        f"Puntos COGO: {R(lambda: land.Points.Count)}",
        f"Redes de tubería (gravedad): {len(redes)}",
    ]
    for r in redes:
        lineas.append(f"  {R(lambda r=r: r.Name)}: {R(lambda r=r: r.Pipes.Count)} tubos, "
                      f"{R(lambda r=r: r.Structures.Count)} estructuras")
    lineas.append(f"Objetos en espacio modelo: {R(lambda: doc.ModelSpace.Count)}; capas: {R(lambda: doc.Layers.Count)}")
    return "\n".join(lineas)


@mcp.tool
async def info_dibujo() -> str:
    """Resumen del dibujo activo de Civil 3D: superficies, alineamientos, puntos COGO y redes de
    tubería, además de los dibujos abiertos."""
    return await _en_com(_info_dibujo)


def _datos_superficie(s):
    st = R(lambda: s.Statistics)
    g = lambda a: R(lambda: getattr(st, a))
    return {"nombre": R(lambda: s.Name), "zmin": g("MinElevation"), "zmax": g("MaxElevation"),
            "zmed": g("MeanElevation"), "a2d": g("Area2d"), "a3d": g("Area3d"),
            "puntos": g("NumberOfPoints"), "tri": g("NumberOfTriangles"),
            "pend_media": g("MeanGrade"), "pend_max": g("MaxGrade"),
            "xmin": g("MinX"), "ymin": g("MinY"), "xmax": g("MaxX"), "ymax": g("MaxY")}


def _superficies(nombre):
    _, land, _ = _docs()
    objs = [_por_nombre(land.Surfaces, nombre, "la superficie")] if nombre else _items(land.Surfaces)
    bloques = []
    for s in objs:
        try:
            d = _datos_superficie(s)
        except Exception as e:
            bloques.append(f"{R(lambda s=s: s.Name)}: sin estadísticas ({e})")
            continue
        bloques.append(
            f"{d['nombre']}\n"
            f"  Cotas: mín {d['zmin']:.3f} · máx {d['zmax']:.3f} · media {d['zmed']:.3f} m "
            f"(desnivel {d['zmax'] - d['zmin']:.2f} m)\n"
            f"  Área: {d['a2d']:.1f} m² en planta ({d['a2d'] / 1e4:.3f} ha), {d['a3d']:.1f} m² real\n"
            f"  Pendiente: media {d['pend_media'] * 100:.1f} %, máx {d['pend_max'] * 100:.1f} %\n"
            f"  TIN: {d['puntos']} puntos, {d['tri']} triángulos\n"
            f"  Extensión: X {d['xmin']:.2f}–{d['xmax']:.2f}, Y {d['ymin']:.2f}–{d['ymax']:.2f}")
    return "\n\n".join(bloques)


@mcp.tool
async def superficies(nombre: str | None = None) -> str:
    """Estadísticas de las superficies (todas o una por nombre): cotas mínima/máxima/media, área en
    planta y real, pendiente media y máxima, número de puntos/triángulos y extensión."""
    return await _en_com(_superficies, nombre)


def _elevacion(superficie, x, y):
    _, land, _ = _docs()
    s = _por_nombre(land.Surfaces, superficie, "la superficie")
    try:
        z = R(lambda: s.FindElevationAtXY(x, y))
    except pywintypes.com_error:
        return f"El punto ({x:.3f}, {y:.3f}) está fuera de la superficie '{superficie}'."
    return f"Cota de '{superficie}' en ({x:.3f}, {y:.3f}): {z:.3f} m"


@mcp.tool
async def elevacion_en_punto(superficie: str, x: float, y: float) -> str:
    """Cota de una superficie en la coordenada (x, y) del dibujo."""
    return await _en_com(_elevacion, superficie, x, y)


def _alineamientos_tool():
    _, land, _ = _docs()
    filas = []
    for a in _alineamientos(land):
        filas.append((R(lambda a=a: a.Name), R(lambda a=a: a.StartingStation), R(lambda a=a: a.EndingStation),
                      R(lambda a=a: a.Length), R(lambda a=a: a.Profiles.Count)))
    return "Alineamientos\n" + _tabla(["Nombre", "PK inicio", "PK fin", "Longitud m", "Perfiles"],
                                      filas, fmt="{:>11.2f}")


@mcp.tool
async def alineamientos() -> str:
    """Lista los alineamientos (con y sin emplazamiento): estación inicial y final, longitud y
    número de perfiles."""
    return await _en_com(_alineamientos_tool)


def _datos_perfil(alineamiento, superficie, paso):
    _, land, _ = _docs()
    a = _por_nombre_lista(_alineamientos(land), alineamiento, "el alineamiento")
    s = _por_nombre(land.Surfaces, superficie, "la superficie")
    ini, fin = R(lambda: a.StartingStation), R(lambda: a.EndingStation)
    if fin - ini < 1e-6:
        raise ValueError(f"El alineamiento '{alineamiento}' tiene longitud 0: no se puede sacar su perfil.")
    n = max(1, int(math.floor((fin - ini) / paso)))
    estaciones = [ini + k * paso for k in range(n + 1)]
    if estaciones[-1] < fin - 1e-6:
        estaciones.append(fin)
    filas = []
    for pk in estaciones:
        e, nn = R(lambda pk=pk: a.PointLocation(pk, 0.0))
        try:
            z = R(lambda: s.FindElevationAtXY(e, nn))
        except pywintypes.com_error:
            z = None
        filas.append((pk, e, nn, z))
    return a, s, filas


def _por_nombre_lista(objs, nombre, tipo):
    for o in objs:
        if R(lambda o=o: o.Name) == nombre:
            return o
    raise ValueError(f"No existe {tipo} '{nombre}'. Disponibles: " + ", ".join(R(lambda o=o: o.Name) for o in objs))


def _pk(v):
    return f"{int(v // 1000)}+{v % 1000:06.2f}"


def _perfil_terreno(alineamiento, superficie, paso):
    a, s, filas = _datos_perfil(alineamiento, superficie, paso)
    validas = [f for f in filas if f[3] is not None]
    tabla = _tabla(["PK", "Este", "Norte", "Cota m"],
                   [(_pk(pk), e, n, z if z is not None else "fuera") for pk, e, n, z in filas])
    if not validas:
        return f"El alineamiento '{alineamiento}' no pasa sobre la superficie '{superficie}'."
    zmin = min(validas, key=lambda f: f[3]); zmax = max(validas, key=lambda f: f[3])
    pend = (validas[-1][3] - validas[0][3]) / (validas[-1][0] - validas[0][0]) * 100 if len(validas) > 1 else 0
    return (f"Perfil de terreno: '{alineamiento}' sobre '{superficie}', cada {paso:g} m\n{tabla}\n\n"
            f"Cota mínima {zmin[3]:.3f} m en PK {_pk(zmin[0])} · máxima {zmax[3]:.3f} m en PK {_pk(zmax[0])}\n"
            f"Pendiente media inicio→fin: {pend:+.2f} %")


@mcp.tool
async def perfil_terreno(alineamiento: str, superficie: str, paso: float = 10.0) -> str:
    """Perfil longitudinal del terreno: cota de la superficie a lo largo del eje del alineamiento,
    cada `paso` metros, con coordenadas, cotas extremas y pendiente media."""
    return await _en_com(_perfil_terreno, alineamiento, superficie, paso)


def _datos_red(red):
    _, _, pipe = _docs()
    nets = [_por_nombre(pipe.PipeNetworks, red, "la red")] if red else _items(pipe.PipeNetworks)
    salida = []
    for net in nets:
        tubos = []
        for p in _items(R(lambda net=net: net.Pipes)):
            di = R(lambda p=p: p.InnerDiameterOrWidth)
            z0 = R(lambda p=p: p.PointAtParam(0.0))[2]; z1 = R(lambda p=p: p.PointAtParam(1.0))[2]
            ini = R(lambda p=p: p.StartStructure); fin = R(lambda p=p: p.EndStructure)
            tubos.append({
                "nombre": R(lambda p=p: p.Name), "tamano": R(lambda p=p: p.PartSizeName),
                "de": R(lambda ini=ini: ini.Name) if ini else "-", "a": R(lambda fin=fin: fin.Name) if fin else "-",
                "L": R(lambda p=p: p.Length2D), "S": R(lambda p=p: p.Slope) * 100, "D": di * 1000,
                "batea_ini": z0 - di / 2, "batea_fin": z1 - di / 2,
                "rec_min": R(lambda p=p: p.MinimumCover), "rec_max": R(lambda p=p: p.MaximumCover)})
        estructuras = []
        for e in _items(R(lambda net=net: net.Structures)):
            pos = R(lambda e=e: e.Position)
            estructuras.append({
                "nombre": R(lambda e=e: e.Name), "tapa": R(lambda e=e: e.RimElevation),
                "fondo": R(lambda e=e: e.SumpElevation), "h": R(lambda e=e: e.StructureHeight),
                "tubos": int(R(lambda e=e: e.ConnectedPipesCount)),
                "x": R(lambda: pos.X), "y": R(lambda: pos.Y)})
        salida.append((R(lambda net=net: net.Name), tubos, estructuras))
    return salida


def _red_tuberias(red, rec_min, pend_min, diam_min):
    bloques = []
    for nombre, tubos, estructuras in _datos_red(red):
        t = _tabla(["Tubo", "De", "A", "L m", "D mm", "S %", "Batea ini", "Batea fin", "Rec mín", "Rec máx"],
                   [(x["nombre"], x["de"], x["a"], x["L"], x["D"], x["S"], x["batea_ini"], x["batea_fin"],
                     x["rec_min"], x["rec_max"]) for x in tubos])
        e = _tabla(["Estructura", "Tapa", "Fondo", "Altura m", "Tubos"],
                   [(x["nombre"], x["tapa"], x["fondo"], x["h"], x["tubos"]) for x in estructuras])
        avisos = []
        for x in tubos:
            if x["rec_min"] < rec_min:
                avisos.append(f"  {x['nombre']}: recubrimiento {x['rec_min']:.2f} m < {rec_min:g} m")
            if abs(x["S"]) < pend_min:
                avisos.append(f"  {x['nombre']}: pendiente {x['S']:.2f} % < {pend_min:g} %")
            if diam_min and x["D"] < diam_min - 0.5:
                avisos.append(f"  {x['nombre']}: diámetro {x['D']:.0f} mm < {diam_min:g} mm")
            for lado in ("de", "a"):
                if x[lado] == "-":
                    avisos.append(f"  {x['nombre']}: extremo {'inicial' if lado == 'de' else 'final'} "
                                  "sin conectar a ninguna estructura")
        largo = sum(x["L"] for x in tubos)
        criterio = f"recubrimiento ≥ {rec_min:g} m, pendiente ≥ {pend_min:g} %"
        criterio += f", diámetro ≥ {diam_min:g} mm" if diam_min else ""
        bloques.append(
            f"Red '{nombre}': {len(tubos)} tubos ({largo:.1f} m), {len(estructuras)} estructuras\n\n"
            f"{t}\n\n{e}\n\nRevisión ({criterio}, conectividad): "
            + ("\n" + "\n".join(avisos) if avisos else "todo cumple ✓"))
    return "\n\n".join(bloques)


@mcp.tool
async def red_tuberias(red: str | None = None, recubrimiento_min: float = 0.90,
                       pendiente_min: float = 0.50, diametro_min_mm: float = 0) -> str:
    """Tubos y estructuras de las redes por gravedad (todas o una): longitud, diámetro, pendiente,
    cotas de batea, recubrimientos, tapas y fondos de pozos. Marca tubos con recubrimiento, pendiente
    o diámetro por debajo de los mínimos indicados (m, %, mm; diámetro 0 = no revisar) y tubos con
    extremos sin conectar."""
    return await _en_com(_red_tuberias, red, recubrimiento_min, pendiente_min, diametro_min_mm)


def _volumen(base, comparacion, paso):
    _, land, _ = _docs()
    sb = _por_nombre(land.Surfaces, base, "la superficie")
    sc = _por_nombre(land.Surfaces, comparacion, "la superficie")
    db, dc = _datos_superficie(sb), _datos_superficie(sc)
    x0, x1 = max(db["xmin"], dc["xmin"]), min(db["xmax"], dc["xmax"])
    y0, y1 = max(db["ymin"], dc["ymin"]), min(db["ymax"], dc["ymax"])
    if x0 >= x1 or y0 >= y1:
        return "Las superficies no se superponen en planta."
    nx, ny = int((x1 - x0) / paso), int((y1 - y0) / paso)
    if nx * ny > 250_000:
        raise ValueError(f"Malla de {nx * ny} celdas: usa un paso mayor (por ejemplo {paso * 2:g} m).")
    corte = relleno = 0.0
    celdas = 0
    for i in range(nx):
        for j in range(ny):
            x, y = x0 + (i + 0.5) * paso, y0 + (j + 0.5) * paso
            try:
                zb = sb.FindElevationAtXY(x, y); zc = sc.FindElevationAtXY(x, y)
            except pywintypes.com_error:
                continue
            dz = (zc - zb) * paso * paso
            celdas += 1
            if dz > 0:
                relleno += dz
            else:
                corte -= dz
    return (f"Volumen '{comparacion}' respecto a '{base}' (malla {paso:g} m, {celdas} celdas con datos, "
            f"{celdas * paso * paso:.0f} m²)\n"
            f"  Corte:   {corte:,.1f} m³\n  Relleno: {relleno:,.1f} m³\n  Neto:    {relleno - corte:+,.1f} m³ "
            f"({'relleno' if relleno > corte else 'corte'})\n"
            "Nota: método de malla (prismas); su precisión mejora con un paso menor.")


@mcp.tool
async def volumen_entre_superficies(base: str, comparacion: str, paso: float = 2.0) -> str:
    """Corte y relleno entre dos superficies (p. ej. terreno natural = base, diseño = comparación)
    por el método de malla con celdas de `paso` m. Solo lee: no crea objetos en el dibujo."""
    return await _en_com(_volumen, base, comparacion, paso)


def _exportar_excel(ruta, superficie_perfil, paso):
    from datetime import datetime

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    doc, land, _ = _docs()
    wb = Workbook(); wb.remove(wb.active)
    negrita, relleno = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="305496")

    def hoja(titulo, enc, filas):
        ws = wb.create_sheet(titulo[:31]); ws.append(enc)
        for c in ws[1]:
            c.font, c.fill = negrita, relleno
        for f in filas:
            ws.append(list(f))
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 14
        ws.freeze_panes = "A2"

    sup = [_datos_superficie(s) for s in _items(land.Surfaces)]
    hoja("Superficies", ["Nombre", "Cota mín", "Cota máx", "Cota media", "Área 2D m²", "Área 3D m²",
                         "Pend. media %", "Pend. máx %", "Puntos", "Triángulos"],
         [(d["nombre"], d["zmin"], d["zmax"], d["zmed"], d["a2d"], d["a3d"], d["pend_media"] * 100,
           d["pend_max"] * 100, d["puntos"], d["tri"]) for d in sup])
    als = _alineamientos(land)
    hoja("Alineamientos", ["Nombre", "PK inicio", "PK fin", "Longitud m", "Perfiles"],
         [(R(lambda a=a: a.Name), R(lambda a=a: a.StartingStation), R(lambda a=a: a.EndingStation),
           R(lambda a=a: a.Length), R(lambda a=a: a.Profiles.Count)) for a in als])
    for nombre, tubos, estructuras in _datos_red(None):
        hoja(f"Tubos {nombre}", ["Tubo", "Tamaño", "De", "A", "L m", "D mm", "S %", "Batea ini", "Batea fin",
                                 "Rec mín", "Rec máx"],
             [(x["nombre"], x["tamano"], x["de"], x["a"], x["L"], x["D"], x["S"], x["batea_ini"],
               x["batea_fin"], x["rec_min"], x["rec_max"]) for x in tubos])
        hoja(f"Pozos {nombre}", ["Estructura", "X", "Y", "Tapa", "Fondo", "Altura m", "Tubos"],
             [(x["nombre"], x["x"], x["y"], x["tapa"], x["fondo"], x["h"], x["tubos"]) for x in estructuras])
    omitidos = []
    if superficie_perfil:
        for a in als:
            nom = R(lambda a=a: a.Name)
            try:
                _, _, filas = _datos_perfil(nom, superficie_perfil, paso)
            except ValueError as e:
                omitidos.append(f"{nom} ({e})")
                continue
            except pywintypes.com_error as e:
                motivo = e.excepinfo[2] if e.excepinfo and e.excepinfo[2] else e.strerror
                omitidos.append(f"{nom} (Civil 3D: {motivo})")
                continue
            hoja(f"Perfil {nom}", ["PK", "Este", "Norte", f"Cota {superficie_perfil}"], filas)
    destino = Path(ruta) if ruta else Path(__file__).with_name(
        f"civil3d_{Path(R(lambda: doc.Name)).stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if not destino.is_absolute():
        destino = Path(__file__).parent / destino
    try:
        wb.save(destino.with_suffix(".xlsx"))
    except PermissionError:
        raise RuntimeError(f"No se pudo escribir {destino}: ¿está abierto en Excel?") from None
    nota = ("\nPerfiles omitidos: " + "; ".join(omitidos)) if omitidos else ""
    return f"Archivo guardado: {destino.with_suffix('.xlsx')}\nHojas: {', '.join(wb.sheetnames)}{nota}"


@mcp.tool
async def exportar_excel(ruta: str | None = None, superficie_perfil: str | None = None,
                         paso: float = 10.0) -> str:
    """Exporta a .xlsx las superficies, alineamientos y redes de tubería del dibujo activo. Si se
    indica `superficie_perfil`, agrega el perfil de terreno de cada alineamiento cada `paso` m."""
    return await _en_com(_exportar_excel, ruta, superficie_perfil, paso)


if __name__ == "__main__":
    log.info("Iniciando servidor MCP de Civil 3D (stdio)")
    mcp.run(show_banner=False)
