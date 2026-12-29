// Comandos opcionales de Civil 3D para lo que la API COM no expone
// (parámetros de subensamblajes .NET como Channel).
// Protocolo: el guion escribe la petición en %TEMP%\navier_c3d_req.json, ejecuta el comando y
// lee la respuesta de %TEMP%\navier_c3d_res.json.
using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Runtime;
using Autodesk.Civil.ApplicationServices;
using Autodesk.Civil.DatabaseServices;
using Autodesk.Civil.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Core.Application;

[assembly: CommandClass(typeof(NavierC3D.Comandos))]

namespace NavierC3D
{
    public class Comandos
    {
        static string Req => Path.Combine(Path.GetTempPath(), "navier_c3d_req.json");
        static string Res => Path.Combine(Path.GetTempPath(), "navier_c3d_res.json");

        static void Responder(object o) =>
            File.WriteAllText(Res, JsonSerializer.Serialize(o, new JsonSerializerOptions { WriteIndented = true }));

        static Subassembly Buscar(Transaction tr, string nombre, string ensamblaje)
        {
            var civ = CivilApplication.ActiveDocument;
            var nombres = new List<string>();
            foreach (ObjectId id in civ.SubassemblyCollection)
            {
                var sa = (Subassembly)tr.GetObject(id, OpenMode.ForRead);
                string asm = "";
                try { if (!sa.AssemblyId.IsNull) asm = ((Assembly)tr.GetObject(sa.AssemblyId, OpenMode.ForRead)).Name; } catch { }
                nombres.Add($"{sa.Name} [{asm}]");
                if (sa.Name == nombre && (string.IsNullOrEmpty(ensamblaje) || asm == ensamblaje)) return sa;
            }
            throw new System.Exception($"No existe el subensamblaje '{nombre}'" +
                (string.IsNullOrEmpty(ensamblaje) ? "" : $" en '{ensamblaje}'") + ". Disponibles: " + string.Join(", ", nombres));
        }

        static List<Dictionary<string, object>> Parametros(Subassembly sa)
        {
            var l = new List<Dictionary<string, object>>();
            foreach (ParamDouble p in sa.ParamsDouble)
                l.Add(new() { ["tipo"] = "double", ["key"] = p.Key, ["nombre"] = p.DisplayName, ["valor"] = p.Value });
            foreach (ParamLong p in sa.ParamsLong)
                l.Add(new() { ["tipo"] = "long", ["key"] = p.Key, ["nombre"] = p.DisplayName, ["valor"] = p.Value });
            foreach (ParamString p in sa.ParamsString)
                l.Add(new() { ["tipo"] = "string", ["key"] = p.Key, ["nombre"] = p.DisplayName, ["valor"] = p.Value });
            foreach (ParamBool p in sa.ParamsBool)
                l.Add(new() { ["tipo"] = "bool", ["key"] = p.Key, ["nombre"] = p.DisplayName, ["valor"] = p.Value });
            return l;
        }

        [CommandMethod("NAVIER_SA_LEER")]
        public void Leer()
        {
            try
            {
                var req = JsonDocument.Parse(File.ReadAllText(Req)).RootElement;
                string nombre = req.GetProperty("subensamblaje").GetString();
                string asm = req.TryGetProperty("ensamblaje", out var a) ? a.GetString() : null;
                var db = AcApp.DocumentManager.MdiActiveDocument.Database;
                using var tr = db.TransactionManager.StartTransaction();
                var sa = Buscar(tr, nombre, asm);
                Responder(new { ok = true, subensamblaje = sa.Name, clase = sa.GeometryGenerator?.ToString(), parametros = Parametros(sa) });
                tr.Commit();
            }
            catch (System.Exception e) { Responder(new { ok = false, error = e.Message }); }
        }

        [CommandMethod("NAVIER_SA_ESCRIBIR")]
        public void Escribir()
        {
            try
            {
                var req = JsonDocument.Parse(File.ReadAllText(Req)).RootElement;
                string nombre = req.GetProperty("subensamblaje").GetString();
                string asm = req.TryGetProperty("ensamblaje", out var a) ? a.GetString() : null;
                var doc = AcApp.DocumentManager.MdiActiveDocument;
                var cambios = new List<string>();
                using (doc.LockDocument())
                using (var tr = doc.Database.TransactionManager.StartTransaction())
                {
                    var sa = Buscar(tr, nombre, asm);
                    sa.UpgradeOpen();
                    foreach (var kv in req.GetProperty("valores").EnumerateObject())
                    {
                        bool hecho = false;
                        foreach (ParamDouble p in sa.ParamsDouble)
                            if (p.Key == kv.Name) { var antes = p.Value; p.Value = kv.Value.GetDouble(); cambios.Add($"{p.DisplayName} ({p.Key}): {antes} -> {p.Value}"); hecho = true; }
                        foreach (ParamLong p in sa.ParamsLong)
                            if (!hecho && p.Key == kv.Name) { var antes = p.Value; p.Value = kv.Value.GetInt32(); cambios.Add($"{p.DisplayName} ({p.Key}): {antes} -> {p.Value}"); hecho = true; }
                        if (!hecho) throw new System.Exception($"El parámetro '{kv.Name}' no existe o no es numérico.");
                    }
                    tr.Commit();
                }
                // Reconstruir corredores para que tomen la nueva sección
                int corredores = 0;
                if (req.TryGetProperty("reconstruir", out var rb) && rb.GetBoolean())
                {
                    using (doc.LockDocument())
                    using (var tr = doc.Database.TransactionManager.StartTransaction())
                    {
                        foreach (ObjectId id in CivilApplication.ActiveDocument.CorridorCollection)
                        {
                            var c = (Corridor)tr.GetObject(id, OpenMode.ForWrite);
                            c.Rebuild(); corredores++;
                        }
                        tr.Commit();
                    }
                }
                using (var tr = doc.Database.TransactionManager.StartTransaction())
                {
                    var sa = Buscar(tr, nombre, asm);
                    Responder(new { ok = true, cambios, corredores_reconstruidos = corredores, parametros = Parametros(sa) });
                    tr.Commit();
                }
            }
            catch (System.Exception e) { Responder(new { ok = false, error = e.Message }); }
        }
    }
}
