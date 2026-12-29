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
        "Herramientas para leer y modificar el dibujo activo de Autodesk Civil 3D: superficies, "
        "alineamientos, perfiles, redes de tubería, textos y volúmenes. Unidades del dibujo (metros). "
        "Antes del primer cambio usa info_dibujo para comprobar cuál es el dibujo activo y "
        "guardar_dibujo para dejar un respaldo. Después de cambiar tubos, revisa con buscar_textos "
        "los cuadros y rótulos escritos a mano, que no se actualizan solos."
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
    por el método de malla con celdas de `paso` m. No crea objetos en el dibujo."""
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


# ---------------------------------------------------------------- herramientas que modifican

CAMBIA = {"readOnlyHint": False, "destructiveHint": False}
BORRA = {"readOnlyHint": False, "destructiveHint": True}
# No se permiten desde aquí: cierran el programa, tocan la seguridad, cargan código o se traban por COM
PROHIBIDOS = {"QUIT", "EXIT", "CLOSE", "CLOSEALL", "NETLOAD", "APPLOAD", "ARX", "SCRIPT", "SHELL", "SH", "START",
              "SECURELOAD", "TRUSTEDPATHS", "SECURITYOPTIONS", "SETVAR", "VBARUN", "VBALOAD", "VBASTMT",
              "PLOT", "PUBLISH", "EXPORTPDF", "-PLOT", "-PUBLISH", "-EXPORT", "WBLOCK", "-WBLOCK", "SAVEAS"}


def _v(*n):
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x) for x in n])


def _libre(doc):
    if R(lambda: doc.GetVariable("CMDACTIVE")):
        raise RuntimeError("Hay un comando abierto en Civil 3D. Termínelo o presione Esc y vuelva a intentar.")


def _modificar(fn, *args):
    """Ejecuta fn(doc, land, pipe, *args) como un solo paso de deshacer y dice en qué dibujo quedó."""
    doc, land, pipe = _docs()
    _libre(doc)
    R(lambda: doc.StartUndoMark())
    try:
        texto = fn(doc, land, pipe, *args)
    except ValueError:
        raise                         # dato equivocado: no se llegó a cambiar nada
    except Exception as e:
        raise RuntimeError(f"{_motivo(e)} Puede haber quedado un cambio a medias: revise o use deshacer.") from e
    finally:
        R(lambda: doc.EndUndoMark())
    return f"{texto}\nDibujo: {R(lambda: doc.Name)} (sin guardar)."


def _motivo(e):
    if isinstance(e, pywintypes.com_error):
        return f"Civil 3D no aceptó el cambio: {(e.excepinfo and e.excepinfo[2]) or e.strerror}."
    return str(e)


def _red(pipe, nombre):
    return _por_nombre(pipe.PipeNetworks, nombre, "la red")


def _bateas(t):
    r = R(lambda: t.InnerDiameterOrWidth) / 2
    return R(lambda: t.PointAtParam(0.0))[2] - r, R(lambda: t.PointAtParam(1.0))[2] - r


def _fijar_bateas(t, ini, fin):
    a, b = list(R(lambda: t.PointAtParam(0.0))), list(R(lambda: t.PointAtParam(1.0)))
    r = R(lambda: t.InnerDiameterOrWidth) / 2
    if ini is not None:
        a[2] = ini + r
    if fin is not None:
        b[2] = fin + r
    R(lambda: t.SetStartAndEndPoints(_v(*a), _v(*b)))


def _guardar(respaldo):
    from datetime import datetime
    import shutil
    doc, _, _ = _docs()
    _libre(doc)
    ruta = Path(R(lambda: doc.FullName))
    if not ruta.is_absolute():
        raise RuntimeError("El dibujo todavía no tiene archivo. Guárdelo una vez desde Civil 3D.")
    nota = ""
    if respaldo:
        carpeta = ruta.parent / "Respaldos"
        carpeta.mkdir(exist_ok=True)
        copia = carpeta / f"{ruta.stem} - {datetime.now():%Y-%m-%d %H%M%S}{ruta.suffix}"
        shutil.copy2(ruta, copia)
        nota = f"\nRespaldo de la versión anterior: {copia}"
    R(lambda: doc.Save())
    return f"Dibujo guardado: {ruta}{nota}"


@mcp.tool(annotations=CAMBIA)
async def guardar_dibujo(respaldo: bool = True) -> str:
    """Guarda el dibujo activo. Con respaldo=True copia antes la versión que está en disco a la
    subcarpeta Respaldos. Úsala antes de empezar a modificar y al terminar."""
    return await _en_com(_guardar, respaldo)


def _deshacer():
    doc, _, _ = _docs()
    _libre(doc)
    R(lambda: doc.SendCommand("_.U "))
    _esperar(doc, 30)
    return f"Se deshizo el último paso en {R(lambda: doc.Name)}."


@mcp.tool(annotations=BORRA)
async def deshacer() -> str:
    """Deshace el último paso del dibujo activo, igual que Ctrl+Z. Ojo: si la persona hizo algo
    después, se deshace eso."""
    return await _en_com(_deshacer)


def _modificar_tubo(doc, land, pipe, red, tubo, diametro_mm, batea_ini, batea_fin, nuevo_nombre):
    t = _por_nombre(R(lambda: _red(pipe, red).Pipes), tubo, "el tubo")
    def estado():
        z0, z1 = _bateas(t)
        return (f"{R(lambda: t.PartSizeName)}, Ø int. {R(lambda: t.InnerDiameterOrWidth) * 1000:.0f} mm, "
                f"batea {z0:.3f} → {z1:.3f}")
    antes = estado()
    z0, z1 = _bateas(t)
    if diametro_mm is not None:
        familia = R(lambda: t.PartFamily.GUID)
        try:
            R(lambda: t.ResizeByInnerDiaOrWidth(familia, float(diametro_mm), False))
        except pywintypes.com_error:
            raise ValueError(f"El catálogo no tiene {diametro_mm:g} mm en la familia de ese tubo. "
                             "Revise los tamaños con catalogo_piezas.") from None
        real = R(lambda: t.InnerDiameterOrWidth) * 1000
        if abs(real - diametro_mm) > 1:
            raise RuntimeError(f"El catálogo no tiene {diametro_mm:g} mm en esa familia; quedó en {real:.0f} mm.")
    _fijar_bateas(t, z0 if batea_ini is None else batea_ini, z1 if batea_fin is None else batea_fin)
    if nuevo_nombre:
        t.Name = nuevo_nombre
    return f"Tubo {tubo}\n  Antes: {antes}\n  Ahora: {estado()}" + (f"\n  Nombre: {nuevo_nombre}" if nuevo_nombre else "")


@mcp.tool(annotations=CAMBIA)
async def modificar_tubo(red: str, tubo: str, diametro_mm: float | None = None, batea_inicio: float | None = None,
                         batea_fin: float | None = None, nuevo_nombre: str | None = None) -> str:
    """Cambia un tubo: diámetro interior en mm (de la misma familia del catálogo), cotas de batea
    (fondo interior) en cada extremo y nombre. Lo que no se indica queda igual."""
    return await _en_com(_modificar, _modificar_tubo, red, tubo, diametro_mm, batea_inicio, batea_fin, nuevo_nombre)


def _modificar_estructura(doc, land, pipe, red, estructura, tapa, fondo, nuevo_nombre):
    e = _por_nombre(R(lambda: _red(pipe, red).Structures), estructura, "la estructura")
    estado = lambda: f"tapa {R(lambda: e.RimElevation):.3f}, fondo {R(lambda: e.SumpElevation):.3f}"
    antes = estado()
    if tapa is not None:
        z = R(lambda: e.SumpElevation)
        e.AutomaticRimSurfaceAdjustment = False
        e.RimElevation = float(tapa)
        if fondo is None:
            fondo = z
    if fondo is not None:
        e.ControlSumpBy = 1           # por cota; si está por profundidad, Civil ignora el fondo
        e.SumpElevation = float(fondo)
    if nuevo_nombre:
        e.Name = nuevo_nombre
    return f"Estructura {estructura}\n  Antes: {antes}\n  Ahora: {estado()}" + (
        f"\n  Nombre: {nuevo_nombre}" if nuevo_nombre else "")


@mcp.tool(annotations=CAMBIA)
async def modificar_estructura(red: str, estructura: str, tapa: float | None = None, fondo: float | None = None,
                               nuevo_nombre: str | None = None) -> str:
    """Cambia la cota de tapa, la cota de fondo o el nombre de un pozo, caja o tragante."""
    return await _en_com(_modificar, _modificar_estructura, red, estructura, tapa, fondo, nuevo_nombre)


def _catalogo(lista):
    _, _, pipe = _docs()
    listas = _items(R(lambda: pipe.Settings.PartLists))
    if not lista:
        return "Listas de piezas: " + ", ".join(R(lambda x=x: x.Name) for x in listas)
    pl = _por_nombre_lista(listas, lista, "la lista de piezas")
    return "\n".join(f"{R(lambda f=f: f.Name)}: " + " | ".join(R(lambda z=z: z.Name) for z in _items(R(lambda f=f: f.SizeFilters)))
                     for f in _items(pl))


@mcp.tool(annotations={"readOnlyHint": True})
async def catalogo_piezas(lista: str | None = None) -> str:
    """Listas de piezas del dibujo; con el nombre de una, sus familias y tamaños. Úsala antes de
    crear tubos o estructuras."""
    return await _en_com(_catalogo, lista)


def _pieza(pipe, lista, familia, tamano):
    pl = _por_nombre_lista(_items(R(lambda: pipe.Settings.PartLists)), lista, "la lista de piezas")
    f = _por_nombre_lista(_items(pl), familia, "la familia")
    return R(lambda: f.GUID), _por_nombre_lista(_items(R(lambda: f.SizeFilters)), tamano, "el tamaño")


def _existe(col, nombre):
    return any(R(lambda o=o: o.Name) == nombre for o in _items(col))


def _crear_estructura(doc, land, pipe, red, nombre, x, y, tapa, fondo, lista, familia, tamano):
    guid, tam = _pieza(pipe, lista, familia, tamano)
    redes = R(lambda: pipe.PipeNetworks)
    net = _red(pipe, red) if _existe(redes, red) else R(lambda: redes.Add(red))
    if _existe(R(lambda: net.Structures), nombre):
        raise ValueError(f"Ya existe la estructura '{nombre}'.")
    e = R(lambda: net.Structures.Add(guid, tam, _v(x, y, tapa), 0.0))
    e.Name = nombre
    e.AutomaticRimSurfaceAdjustment = False
    e.RimElevation = float(tapa)
    e.ControlSumpBy = 1
    e.SumpElevation = float(fondo)
    return (f"Estructura {nombre} creada en la red '{red}': tapa {R(lambda: e.RimElevation):.3f}, "
            f"fondo {R(lambda: e.SumpElevation):.3f}.")


@mcp.tool(annotations=CAMBIA)
async def crear_estructura(red: str, nombre: str, x: float, y: float, tapa: float, fondo: float,
                           lista: str, familia: str, tamano: str) -> str:
    """Crea un pozo, caja o tragante en una red por gravedad; si la red no existe, la crea. Lista,
    familia y tamaño se escriben tal como los da catalogo_piezas."""
    return await _en_com(_modificar, _crear_estructura, red, nombre, x, y, tapa, fondo, lista, familia, tamano)


def _crear_tubo(doc, land, pipe, red, nombre, de, a, batea_ini, batea_fin, lista, familia, tamano):
    guid, tam = _pieza(pipe, lista, familia, tamano)
    net = _red(pipe, red)
    if _existe(R(lambda: net.Pipes), nombre):
        raise ValueError(f"Ya existe el tubo '{nombre}'.")
    ex = [_por_nombre(R(lambda: net.Structures), n, "la estructura") for n in (de, a)]
    pos = [R(lambda e=e: e.Position) for e in ex]
    xy = [(R(lambda p=p: p.X), R(lambda p=p: p.Y)) for p in pos]
    t = R(lambda: net.Pipes.Add(guid, tam, _v(*xy[0], batea_ini), _v(*xy[1], batea_fin)))
    t.Name = nombre
    for lado, e in enumerate(ex):
        R(lambda: t.ConnectToStructure(lado, e))
    _fijar_bateas(t, batea_ini, batea_fin)
    z0, z1 = _bateas(t)
    return (f"Tubo {nombre} creado de {de} a {a}: {R(lambda: t.PartSizeName)}, {R(lambda: t.Length2D):.2f} m, "
            f"batea {z0:.3f} → {z1:.3f}.")


@mcp.tool(annotations=CAMBIA)
async def crear_tubo(red: str, nombre: str, de: str, a: str, batea_inicio: float, batea_fin: float,
                     lista: str, familia: str, tamano: str) -> str:
    """Crea un tubo conectado entre dos estructuras de la misma red, con sus cotas de batea. Lista,
    familia y tamaño se escriben tal como los da catalogo_piezas."""
    return await _en_com(_modificar, _crear_tubo, red, nombre, de, a, batea_inicio, batea_fin, lista, familia, tamano)


def _eliminar_pieza(doc, land, pipe, red, tipo, nombre):
    if tipo not in ("tubo", "estructura"):
        raise ValueError("tipo debe ser 'tubo' o 'estructura'.")
    net = _red(pipe, red)
    o = _por_nombre(R(lambda: net.Pipes if tipo == "tubo" else net.Structures), nombre, f"el objeto ({tipo})")
    if tipo == "estructura" and int(R(lambda: o.ConnectedPipesCount)):
        raise ValueError(f"'{nombre}' tiene tubos conectados. Elimine o cambie primero esos tubos.")
    R(lambda: o.Delete())
    return f"Eliminado: {tipo} {nombre} de la red '{red}'."


@mcp.tool(annotations=BORRA)
async def eliminar_pieza(red: str, tipo: str, nombre: str) -> str:
    """Elimina un tubo o una estructura (tipo: 'tubo' o 'estructura'). Confirma antes con la persona."""
    return await _en_com(_modificar, _eliminar_pieza, red, tipo, nombre)


def _capa(doc, nombre):
    R(lambda: doc.Layers.Add(nombre))
    return nombre


def _crear_polilinea(doc, land, pipe, puntos, capa, cerrada):
    if len(puntos) < 2 or any(len(p) != 2 for p in puntos):
        raise ValueError("puntos debe ser una lista de al menos dos pares [x, y].")
    o = R(lambda: doc.ModelSpace.AddLightWeightPolyline(_v(*[c for p in puntos for c in p])))
    o.Layer = _capa(doc, capa)
    o.Closed = cerrada
    return f"Polilínea creada (id {R(lambda: o.Handle)}), longitud {R(lambda: o.Length):.2f}."


@mcp.tool(annotations=CAMBIA)
async def crear_polilinea(puntos: list[list[float]], capa: str = "0", cerrada: bool = False) -> str:
    """Dibuja una polilínea en el espacio modelo con puntos [[x, y], ...]. Devuelve su id."""
    return await _en_com(_modificar, _crear_polilinea, puntos, capa, cerrada)


def _crear_texto(doc, land, pipe, texto, x, y, altura, capa):
    o = R(lambda: doc.ModelSpace.AddMText(_v(x, y, 0), 0.0, texto))
    o.Height = altura
    o.Layer = _capa(doc, capa)
    return f"Texto creado (id {R(lambda: o.Handle)})."


@mcp.tool(annotations=CAMBIA)
async def crear_texto(texto: str, x: float, y: float, altura: float = 1.0, capa: str = "0") -> str:
    """Escribe un texto en el espacio modelo."""
    return await _en_com(_modificar, _crear_texto, texto, x, y, altura, capa)


def _buscar_textos(contiene, maximo):
    doc, _, _ = _docs()
    filas, t0 = [], time.time()
    corto = False
    for lay in _items(R(lambda: doc.Layouts)):
        nombre = R(lambda: lay.Name)
        for o in R(lambda: lay.Block):
            if time.time() - t0 > 120 or len(filas) >= maximo:
                corto = True
                break
            try:
                if o.ObjectName in ("AcDbText", "AcDbMText") and contiene.lower() in o.TextString.lower():
                    filas.append(f"{o.Handle} [{nombre}] {o.TextString!r}")
            except (AttributeError, pywintypes.com_error):
                continue
        if corto:
            break
    return (f"{len(filas)} textos con '{contiene}'" + (" (búsqueda incompleta: use un texto más preciso)" if corto else "")
            + ":\n" + "\n".join(filas))


@mcp.tool(annotations={"readOnlyHint": True})
async def buscar_textos(contiene: str, maximo: int = 100) -> str:
    """Busca textos escritos a mano en el modelo y las láminas, y da su id para cambiar_texto. No
    revisa tablas, bloques ni etiquetas de Civil. En dibujos grandes puede tardar un par de minutos."""
    return await _en_com(_buscar_textos, contiene, maximo)


def _cambiar_texto(doc, land, pipe, id_, texto):
    o = R(lambda: doc.HandleToObject(id_))
    if R(lambda: o.ObjectName) not in ("AcDbText", "AcDbMText"):
        raise ValueError(f"El objeto {id_} no es un texto.")
    antes = R(lambda: o.TextString)
    o.TextString = texto
    return f"Texto {id_}\n  Antes: {antes}\n  Ahora: {R(lambda: o.TextString)}"


@mcp.tool(annotations=CAMBIA)
async def cambiar_texto(id: str, texto: str) -> str:
    """Cambia un texto por su id (lo da buscar_textos)."""
    return await _en_com(_modificar, _cambiar_texto, id, texto)


def _estilo(col, nombre, tipo):
    nombres = [R(lambda s=s: s.Name) for s in _items(col)]
    if nombre is None and nombres:
        return nombres[0]
    if nombre not in nombres:
        raise ValueError(f"No existe {tipo} '{nombre}'. Disponibles: " + ", ".join(nombres))
    return nombre


def _crear_alineamiento(doc, land, pipe, nombre, puntos, capa, estilo, etiquetas):
    if any(R(lambda a=a: a.Name) == nombre for a in _alineamientos(land)):
        raise ValueError(f"Ya existe el alineamiento '{nombre}'.")
    if len(puntos) < 2 or any(len(p) != 2 for p in puntos):
        raise ValueError("puntos debe ser una lista de al menos dos pares [x, y].")
    es = _estilo(R(lambda: land.AlignmentStyles), estilo, "el estilo de alineamiento")
    et = _estilo(R(lambda: land.AlignmentLabelStyleSets), etiquetas, "el juego de etiquetas")
    pl = R(lambda: doc.ModelSpace.AddLightWeightPolyline(_v(*[c for p in puntos for c in p])))
    _capa(doc, capa)
    a = R(lambda: land.AlignmentsSiteless.AddFromPolyline(nombre, capa, pl.ObjectID, es, et, False, True))
    return f"Alineamiento {nombre} creado: {R(lambda: a.Length):.2f} m, estilo '{es}'."


@mcp.tool(annotations=CAMBIA)
async def crear_alineamiento(nombre: str, puntos: list[list[float]], capa: str = "0",
                             estilo: str | None = None, etiquetas: str | None = None) -> str:
    """Crea un alineamiento recto entre puntos [[x, y], ...]. Sin estilo usa el primero del dibujo."""
    return await _en_com(_modificar, _crear_alineamiento, nombre, puntos, capa, estilo, etiquetas)


def _crear_perfil(doc, land, pipe, alineamiento, superficie, x, y, capa, estilo_perfil, estilo_vista, bandas):
    al = _por_nombre_lista(_alineamientos(land), alineamiento, "el alineamiento")
    _por_nombre(land.Surfaces, superficie, "la superficie")
    ep = _estilo(R(lambda: land.LandProfileStyles), estilo_perfil, "el estilo de perfil")
    ev = _estilo(R(lambda: land.ProfileViewStyles), estilo_vista, "el estilo de vista")
    eb = _estilo(R(lambda: land.ProfileViewBandStyleSets), bandas, "el juego de bandas")
    _capa(doc, capa)
    nombre = f"{alineamiento} - {superficie}"
    ini, fin = R(lambda: al.StartingStation), R(lambda: al.EndingStation)
    if not _existe(R(lambda: al.Profiles), nombre):
        R(lambda: al.Profiles.AddFromSurface(nombre, 1, ep, superficie, ini, fin, capa))
    vista = f"PERFIL {alineamiento}"
    if _existe(R(lambda: al.ProfileViews), vista):
        raise ValueError(f"Ya existe la vista '{vista}'.")
    v = R(lambda: al.ProfileViews.Add(vista, capa, _v(x, y, 0), ev, eb))
    return (f"Perfil '{nombre}' y vista '{vista}' creados en ({x:.2f}, {y:.2f}), cotas "
            f"{R(lambda: v.ElevationMin):.2f} a {R(lambda: v.ElevationMax):.2f}.")


@mcp.tool(annotations=CAMBIA)
async def crear_perfil(alineamiento: str, superficie: str, x: float, y: float, capa: str = "0",
                       estilo_perfil: str | None = None, estilo_vista: str | None = None,
                       bandas: str | None = None) -> str:
    """Crea el perfil de terreno de un alineamiento y dibuja su vista de perfil en (x, y). Sin
    estilos usa los primeros del dibujo."""
    return await _en_com(_modificar, _crear_perfil, alineamiento, superficie, x, y, capa,
                         estilo_perfil, estilo_vista, bandas)


def _cotas_vista(doc, land, pipe, vista, minimo, maximo):
    if minimo >= maximo:
        raise ValueError("La cota mínima debe ser menor que la máxima.")
    for al in _alineamientos(land):
        for v in _items(R(lambda: al.ProfileViews)):
            if R(lambda: v.Name) != vista:
                continue
            antes = R(lambda: v.ElevationMin), R(lambda: v.ElevationMax)
            pk = (R(lambda: al.StartingStation) + R(lambda: al.EndingStation)) / 2
            ref = max(minimo, antes[0])
            y0 = R(lambda: v.FindXYAtStationAndElevation(pk, ref, 0, 0))[1]
            # En 2027 esta propiedad se escribe al revés de como se lee: se prueba hasta quedar fija
            for valor in (False, True):
                if not R(lambda: v.ElevationLocked):
                    v.ElevationLocked = valor
            # Primero el extremo que ensancha; el otro después
            orden = [("ElevationMin", minimo), ("ElevationMax", maximo)]
            if minimo > antes[1]:
                orden.reverse()
            for _ in range(2):
                for campo, valor in orden:
                    try:
                        setattr(v, campo, float(valor))
                    except pywintypes.com_error:
                        pass
            ahora = R(lambda: v.ElevationMin), R(lambda: v.ElevationMax)
            # El contenido se corre al cambiar el mínimo: se regresa a su sitio en la lámina
            y1 = R(lambda: v.FindXYAtStationAndElevation(pk, ref, 0, 0))[1]
            if abs(y1 - y0) > 1e-6:
                R(lambda: v.Move(_v(0, 0, 0), _v(0, y0 - y1, 0)))
            if abs(ahora[0] - minimo) > 0.01 or abs(ahora[1] - maximo) > 0.01:
                raise RuntimeError(f"Civil 3D dejó la vista en {ahora[0]:.2f} a {ahora[1]:.2f}.")
            return f"Vista '{vista}': de {antes[0]:.2f}–{antes[1]:.2f} a {ahora[0]:.2f}–{ahora[1]:.2f}, sin moverse de lugar."
    raise ValueError(f"No existe la vista de perfil '{vista}'.")


@mcp.tool(annotations=CAMBIA)
async def cotas_vista_perfil(vista: str, minimo: float, maximo: float) -> str:
    """Cambia las cotas mínima y máxima de una vista de perfil y conserva su lugar en la lámina."""
    return await _en_com(_modificar, _cotas_vista, vista, minimo, maximo)


def _esperar(doc, segundos):
    fin = time.time() + segundos
    time.sleep(0.5)
    while time.time() < fin:
        if not R(lambda: doc.GetVariable("CMDACTIVE")):
            return True
        time.sleep(0.5)
    return False


def _comando(comando, espera):
    doc, _, _ = _docs()
    _libre(doc)
    limpio = comando.strip()
    if "(" in limpio or ")" in limpio or ";" in limpio or "\n" in limpio or "\x1b" in limpio:
        raise ValueError("Solo un comando por vez, en una línea y sin LISP.")
    if not limpio:
        raise ValueError("Falta el comando.")
    if any(p.lstrip("'_.").upper() in PROHIBIDOS for p in limpio.split()):
        raise ValueError("Ese comando no se permite desde el conector: hágalo usted en Civil 3D.")
    R(lambda: doc.SendCommand(limpio + " "))
    if _esperar(doc, min(max(espera, 1), 300)):
        return f"Comando terminado en {R(lambda: doc.Name)}: {limpio}"
    return f"Civil 3D sigue en el comando y puede estar esperando un dato: {limpio}"


@mcp.tool(annotations=BORRA)
async def ejecutar_comando(comando: str, espera: float = 60) -> str:
    """Escribe un comando de AutoCAD o Civil 3D en una línea, con sus respuestas separadas por
    espacios (p. ej. '_.ZOOM _E'). Úsalo solo si no hay otra herramienta. No admite LISP ni comandos
    que cierran, imprimen, cargan código o cambian la seguridad."""
    return await _en_com(_comando, comando, espera)


if __name__ == "__main__":
    log.info("Iniciando servidor MCP de Civil 3D (stdio)")
    mcp.run(show_banner=False)
