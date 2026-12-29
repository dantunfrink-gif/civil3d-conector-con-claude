// Comando para ajustar la altura de vistas de sección (la API COM la expone solo de lectura).
// Petición en %TEMP%\navier_c3d_req.json: {"nombres": ["0+00.00 (392)", ...], "bajar": 0.6}
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Runtime;
using Autodesk.Civil.DatabaseServices;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Core.Application;

namespace NavierC3D
{
    public class VistasSeccion
    {
        static string Req => Path.Combine(Path.GetTempPath(), "navier_c3d_req.json");
        static string Res => Path.Combine(Path.GetTempPath(), "navier_c3d_res.json");

        [CommandMethod("NAVIER_SV_ALTURA")]
        public void Altura()
        {
            var salida = new List<string>();
            try
            {
                var req = JsonDocument.Parse(File.ReadAllText(Req)).RootElement;
                var nombres = req.GetProperty("nombres").EnumerateArray().Select(x => x.GetString()).ToHashSet();
                double bajar = req.GetProperty("bajar").GetDouble();
                var doc = AcApp.DocumentManager.MdiActiveDocument;
                using (doc.LockDocument())
                using (var tr = doc.Database.TransactionManager.StartTransaction())
                {
                    var ms = (BlockTableRecord)tr.GetObject(SymbolUtilityServices.GetBlockModelSpaceId(doc.Database), OpenMode.ForRead);
                    foreach (ObjectId id in ms)
                    {
                        if (!id.ObjectClass.Name.Contains("GraphCrossSection") && !id.ObjectClass.IsDerivedFrom(RXObject.GetClass(typeof(SectionView))))
                            continue;
                        var sv = tr.GetObject(id, OpenMode.ForRead) as SectionView;
                        if (sv == null || !nombres.Contains(sv.Name)) continue;
                        sv.UpgradeOpen();
                        double min0 = sv.ElevationMin, max0 = sv.ElevationMax;
                        sv.IsElevationRangeAutomatic = false;
                        sv.ElevationMax = max0;
                        sv.ElevationMin = min0 - bajar;
                        salida.Add($"{sv.Name}: {min0:F2}-{max0:F2} -> {sv.ElevationMin:F2}-{sv.ElevationMax:F2}");
                    }
                    tr.Commit();
                }
                File.WriteAllText(Res, JsonSerializer.Serialize(new { ok = true, vistas = salida }));
            }
            catch (System.Exception e)
            {
                File.WriteAllText(Res, JsonSerializer.Serialize(new { ok = false, error = e.Message, vistas = salida }));
            }
        }
    }
}
