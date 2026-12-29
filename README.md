# Conector MCP para Autodesk Civil 3D

Permite que Claude lea el dibujo abierto en Civil 3D: superficies, alineamientos, perfiles de terreno, redes de tubería y volúmenes.

*MCP server that lets Claude read the active Autodesk Civil 3D 2027 drawing over COM (surfaces, alignments, ground profiles, gravity pipe networks, cut/fill). Read-only. Tool names and output are in Spanish.*

**Solo lee: no modifica el dibujo.** Probado con Civil 3D 2027 y Python 3.12 en Windows 11.

## Instalación

1. Instale Python 3.12: `winget install -e --id Python.Python.3.12 --scope user`
2. Descargue esta carpeta y abra `INSTALAR.bat`.
3. Abra su dibujo en Civil 3D.
4. Abra la carpeta en Claude Code, acepte el conector `civil3d` y pregunte: «¿Qué dibujo tengo abierto en Civil 3D?»

Si mueve la carpeta, vuelva a abrir `INSTALAR.bat`.

## Herramientas

| Herramienta | Qué hace |
|---|---|
| `info_dibujo` | Resumen del dibujo activo |
| `superficies` | Cotas, áreas, pendientes y extensión |
| `elevacion_en_punto` | Cota de una superficie en una coordenada |
| `alineamientos` | Estaciones, longitud y número de perfiles |
| `perfil_terreno` | Cota del terreno a lo largo de un alineamiento |
| `red_tuberias` | Tubos y estructuras; marca recubrimiento, pendiente o diámetro bajo el mínimo y extremos sin conectar |
| `volumen_entre_superficies` | Corte y relleno por malla |
| `exportar_excel` | Superficies, alineamientos y redes a un archivo .xlsx |

Para probar sin Claude: `.venv\Scripts\python.exe probar.py info_dibujo`

## Límites

- Los textos suponen que el dibujo está en metros.
- El volumen es aproximado, por malla. Para cantidades de obra use el cálculo de Civil 3D.
- Los mínimos de `red_tuberias` son valores de partida: ponga los de su norma.
- Para otra versión de Civil 3D cambie el `13.9` de los identificadores al inicio de `civil3d_mcp.py`. No se ha probado en otras.
- Lo que Claude lee del dibujo se envía a Claude. Téngalo en cuenta con proyectos confidenciales.

## Complemento opcional

`complemento/` tiene el código C# de tres comandos para lo que COM no permite. El conector no lo necesita, y **estos comandos sí modifican el dibujo**: trabaje con un respaldo.

- `NAVIER_SA_LEER` y `NAVIER_SA_ESCRIBIR`: parámetros de subensamblajes.
- `NAVIER_SV_ALTURA`: baja la cota mínima de vistas de sección.

Se compila con el SDK de .NET 10 (`dotnet build -c Release`) y se carga con `NETLOAD`. La petición y la respuesta van en archivos JSON de `%TEMP%`; el formato está en el código.

## Licencia

MIT. Proyecto independiente, sin relación con Autodesk ni Anthropic. Civil 3D y AutoCAD son marcas de Autodesk, Inc.
