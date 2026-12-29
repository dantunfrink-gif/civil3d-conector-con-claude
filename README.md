# Civil 3D: conector con Claude

Permite que Claude lea **y modifique** el dibujo abierto en Autodesk Civil 3D: superficies, alineamientos, perfiles, redes de tubería, textos y volúmenes.

*MCP server that lets Claude read and edit the active Autodesk Civil 3D 2027 drawing over COM (surfaces, alignments, profiles, gravity pipe networks, text, cut/fill). Tool names and output are in Spanish.*

Probado con Civil 3D 2027 y Python 3.12 en Windows 11.

> **Cuidado: puede cambiar y borrar cosas del dibujo que esté activo.** Pida primero un respaldo (`guardar_dibujo`), pruebe en una copia y revise el resultado antes de usarlo en obra. Cada cambio se deshace con Ctrl+Z.

## Instalación

1. Instale Python 3.12: `winget install -e --id Python.Python.3.12 --scope user`
2. Descargue esta carpeta y abra `INSTALAR.bat`.
3. Abra su dibujo en Civil 3D.
4. Abra la carpeta en Claude Code, acepte el conector `civil3d` y pregunte: «¿Qué dibujo tengo abierto en Civil 3D?»

Si mueve la carpeta, vuelva a abrir `INSTALAR.bat`.

## Herramientas

### Para leer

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

### Para modificar

| Herramienta | Qué hace |
|---|---|
| `guardar_dibujo` | Guarda y deja una copia de la versión anterior en `Respaldos` |
| `deshacer` | Deshace el último paso |
| `modificar_tubo` | Diámetro, cotas de batea y nombre |
| `modificar_estructura` | Tapa, fondo y nombre de pozos, cajas y tragantes |
| `catalogo_piezas` | Familias y tamaños disponibles en el dibujo |
| `crear_estructura`, `crear_tubo` | Agregan piezas a una red; si la red no existe, la crean |
| `eliminar_pieza` | Elimina un tubo o una estructura |
| `crear_alineamiento` | Alineamiento recto entre puntos |
| `crear_perfil` | Perfil de terreno y su vista |
| `cotas_vista_perfil` | Cotas mínima y máxima de una vista de perfil |
| `buscar_textos`, `cambiar_texto`, `crear_texto` | Rótulos y cuadros escritos a mano |
| `crear_polilinea` | Dibuja una polilínea |
| `ejecutar_comando` | Un comando de Civil 3D. No admite LISP, imprimir, cargar programas ni cambiar la seguridad |

Para probar sin Claude: `.venv\Scripts\python.exe probar.py info_dibujo`

## Límites

- Trabaja sobre el dibujo activo. Si cambia de dibujo, los cambios van al nuevo.
- No modifica superficies, corredores ni secciones.
- Los cuadros y rótulos escritos a mano no se actualizan solos al cambiar un tubo.
- Los textos suponen que el dibujo está en metros.
- El volumen es aproximado, por malla. Para cantidades de obra use el cálculo de Civil 3D.
- Los mínimos de `red_tuberias` son valores de partida: ponga los de su norma.
- Para otra versión de Civil 3D cambie el `13.9` de los identificadores al inicio de `civil3d_mcp.py`. No se ha probado en otras.
- Lo que Claude lee del dibujo se envía a Claude. Téngalo en cuenta con proyectos confidenciales.

## Complemento opcional

`complemento/` tiene el código C# de tres comandos para lo que COM no permite. El conector no lo necesita, y **dos de sus comandos modifican el dibujo**: trabaje con un respaldo.

- `NAVIER_SA_LEER` y `NAVIER_SA_ESCRIBIR`: parámetros de subensamblajes.
- `NAVIER_SV_ALTURA`: baja la cota mínima de vistas de sección.

Se compila con el SDK de .NET 10 (`dotnet build -c Release`) y se carga con `NETLOAD`. La petición y la respuesta van en archivos JSON de `%TEMP%`; el formato está en el código.

## Licencia

MIT. Proyecto independiente, sin relación con Autodesk ni Anthropic. Civil 3D y AutoCAD son marcas de Autodesk, Inc.
