using System.ComponentModel;
using System.Text.Json.Nodes;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class TaskTools
{
    [McpServerTool(Name = "tasks_list"), Description("Lista tareas del proyecto activo en formato compacto. Filtros: all, summary, leaves, critical, milestones, late (no terminadas con fin antes de la fecha de estado), incomplete. Paginado con offset/limit.")]
    public static string List(string filter = "all", [Description("Nivel de esquema máximo (0 = todos)")] int maxLevel = 0,
        [Description("Texto a buscar en el nombre")] string search = "", int offset = 0, int limit = 300,
        [Description("Incluir holguras, real, línea base, restricciones, trabajo y notas")] bool full = false) => Sta.Run(() =>
    {
        var p = Pj.Proj;
        var status = Pj.Date(p.StatusDate) ?? DateTime.Today;
        var res = new List<object>(); int total = 0;
        foreach (var t in Pj.Tasks((object)p))
        {
            if (maxLevel > 0 && (int)t.OutlineLevel > maxLevel) continue;
            bool sum = t.Summary;
            bool ok = filter switch
            {
                "summary" => sum,
                "leaves" => !sum,
                "critical" => (bool)t.Critical && !sum,
                "milestones" => (bool)t.Milestone,
                "late" => !sum && Convert.ToInt32(t.PercentComplete) < 100 && Pj.Date(t.Finish) < status,
                "incomplete" => !sum && Convert.ToInt32(t.PercentComplete) < 100,
                _ => true,
            };
            if (!ok) continue;
            if (search != "" && !((string)t.Name).Contains(search, StringComparison.OrdinalIgnoreCase)) continue;
            total++;
            if (total <= offset || res.Count >= limit) continue;
            res.Add(Pj.TaskInfo(p, t, full));
        }
        return new { total, devueltas = res.Count, offset, tareas = res };
    });

    [McpServerTool(Name = "task_get"), Description("Detalle completo de una tarea, con predecesoras, sucesoras y asignaciones.")]
    public static string Get(int id) => Sta.Run(() =>
    {
        var p = Pj.Proj; var t = Pj.TaskById(p, id);
        var succ = new List<string>();
        foreach (var d in t.TaskDependencies) if ((int)d.From.ID == id) succ.Add($"{(int)d.To.ID}{Pj.LinkType((int)d.Type)}");
        var asg = new List<object>();
        foreach (var a in t.Assignments) asg.Add(new { recurso = (string)a.ResourceName, unidades = Convert.ToDouble(a.Units), trabajo_h = Math.Round(Convert.ToDouble(a.Work) / 60, 1) });
        return new { tarea = Pj.TaskInfo(p, t, true), sucesoras = succ, asignaciones = asg };
    });

    [McpServerTool(Name = "tasks_upsert"), Description(
        "Crea o modifica tareas en lote (una sola recalculación). items = arreglo JSON. Cada item: " +
        "{id?: número para modificar (si falta, crea al final o antes de 'before'), before?: id antes del cual insertar, nombre, nivel (esquema 1..n), " +
        "duracion_d, inicio (yyyy-MM-dd, fija restricción 'no comenzar antes de'), fin, hito (bool), avance (0-100), " +
        "pred: '3FS+2;5SS' (reemplaza predecesoras; FS/SS/FF/SF o FC/CC/FF/CF, desfase en días), recursos: 'Ing. Geotecnia[50%];Cuadrilla A', notas, texto1, edt_manual}.")]
    public static string Upsert([Description("Arreglo JSON de tareas")] string items) => Sta.Run(() =>
    {
        var arr = Json.Parse(items) as JsonArray ?? throw new Exception("items debe ser un arreglo JSON.");
        var p = Pj.Proj;
        return Pj.Bulk(() =>
        {
            var ids = new List<int>();
            var pending = new List<(dynamic t, JsonObject o)>();
            foreach (var n in arr)
            {
                var o = n!.AsObject();
                dynamic t;
                if (o["id"] != null) t = Pj.TaskById(p, (int)o["id"]!);
                else if (o["before"] != null) t = p.Tasks.Add((string?)o["nombre"] ?? "Tarea", (int)o["before"]!);
                else t = p.Tasks.Add((string?)o["nombre"] ?? "Tarea");
                if (o["id"] == null) { try { t.Manual = false; t.Estimated = false; } catch { } }
                ApplyFields(p, t, o);
                pending.Add((t, o));
                ids.Add((int)t.ID);
            }
            // vínculos después de crear todas las tareas
            foreach (var (t, o) in pending)
                if (o["pred"] != null) SetPreds(p, t, (string)o["pred"]!);
            return new { ok = true, ids };
        });
    });

    internal static void ApplyFields(dynamic p, dynamic t, JsonObject o)
    {
        if (o["nombre"] != null) t.Name = (string)o["nombre"]!;
        if (o["nivel"] != null) t.OutlineLevel = (int)o["nivel"]!;
        if (o["hito"] != null && (bool)o["hito"]!) { t.Duration = 0; t.Milestone = true; }
        if (o["inicio"] != null) t.Start = Pj.StartOf(p, (string)o["inicio"]!);
        if (o["duracion_d"] != null) t.Duration = Math.Round((double)o["duracion_d"]! * Pj.MinPerDay(p));
        if (o["fin"] != null && o["duracion_d"] == null) t.Finish = Pj.FinishOf(p, (string)o["fin"]!);
        if (o["recursos"] != null) t.ResourceNames = ((string)o["recursos"]!).Replace(";", ListSep());
        if (o["notas"] != null) t.Notes = (string)o["notas"]!;
        if (o["texto1"] != null) t.Text1 = (string)o["texto1"]!;
        if (o["avance"] != null) t.PercentComplete = (int)o["avance"]!;
    }

    internal static string ListSep() => System.Globalization.CultureInfo.CurrentCulture.TextInfo.ListSeparator;

    internal static void SetPreds(dynamic p, dynamic t, string spec)
    {
        // borrar predecesoras actuales
        var del = new List<dynamic>();
        foreach (var d in t.TaskDependencies) if ((int)d.To.ID == (int)t.ID) del.Add(d);
        foreach (var d in del) d.Delete();
        foreach (var part in spec.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var m = System.Text.RegularExpressions.Regex.Match(part, @"^(\d+)\s*([A-Za-z]{2})?\s*([+-]\s*\d+(?:[.,]\d+)?)?\s*(d|días|dias)?$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (!m.Success) throw new Exception($"Predecesora no válida: '{part}' (ej. 3FS+2)");
            var from = Pj.TaskById(p, int.Parse(m.Groups[1].Value));
            int type = Pj.ParseLinkType(m.Groups[2].Success ? m.Groups[2].Value : "FS");
            double lag = m.Groups[3].Success ? double.Parse(m.Groups[3].Value.Replace(" ", "").Replace(',', '.'), System.Globalization.CultureInfo.InvariantCulture) : 0;
            Pj.Link(t, from, type, Math.Round(lag * Pj.MinPerDay(p)));
        }
    }

    [McpServerTool(Name = "tasks_delete"), Description("Elimina tareas por Id (lista separada por comas). Se borran de mayor a menor Id.")]
    public static string Delete(string ids) => Sta.Run(() =>
    {
        var p = Pj.Proj;
        var list = ids.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(s => int.Parse(s.Trim())).OrderByDescending(x => x).ToList();
        return Pj.Bulk(() => { foreach (var i in list) Pj.TaskById(p, i).Delete(); return new { ok = true, borradas = list.Count }; });
    });

    [McpServerTool(Name = "links_set"), Description("Crea vínculos en lote. links = JSON [{de, a, tipo:'FS|SS|FF|SF', desfase_d}]. Con replace=true borra antes las predecesoras de cada tarea destino.")]
    public static string Links(string links, bool replace = false) => Sta.Run(() =>
    {
        var arr = Json.Parse(links) as JsonArray ?? throw new Exception("links debe ser arreglo JSON.");
        var p = Pj.Proj;
        return Pj.Bulk(() =>
        {
            if (replace)
                foreach (var to in arr.Select(n => (int)n!["a"]!).Distinct())
                {
                    var t = Pj.TaskById(p, to); var del = new List<dynamic>();
                    foreach (var d in t.TaskDependencies) if ((int)d.To.ID == to) del.Add(d);
                    foreach (var d in del) d.Delete();
                }
            int n = 0;
            foreach (var l in arr)
            {
                var to = Pj.TaskById(p, (int)l!["a"]!); var from = Pj.TaskById(p, (int)l["de"]!);
                double lag = l["desfase_d"] != null ? (double)l["desfase_d"]! : 0;
                Pj.Link(to, from, Pj.ParseLinkType((string?)l["tipo"]), Math.Round(lag * Pj.MinPerDay(p)));
                n++;
            }
            return new { ok = true, vinculos = n };
        });
    });

    [McpServerTool(Name = "resources_list"), Description("Lista los recursos: nombre, tipo, grupo (especialidad), unidades máx., tasa, trabajo y si está sobreasignado.")]
    public static string Resources() => Sta.Run(() =>
    {
        var p = Pj.Proj; var res = new List<object>();
        foreach (var r in p.Resources)
        {
            if (r == null) continue;
            res.Add(new
            {
                id = (int)r.ID, nombre = (string)r.Name, tipo = Convert.ToInt32(r.Type) switch { 0 => "trabajo", 1 => "material", _ => "costo" },
                grupo = (string)r.Group, max_unidades = Convert.ToDouble(r.MaxUnits), tasa = Convert.ToString(r.StandardRate),
                trabajo_h = Math.Round(Convert.ToDouble(r.Work) / 60, 1), sobreasignado = (bool)r.Overallocated ? (bool?)true : null,
            });
        }
        return new { recursos = res };
    });

    [McpServerTool(Name = "resources_upsert"), Description("Crea o actualiza recursos en lote. items = JSON [{nombre, tipo:'trabajo|material|costo', grupo, max_unidades (1 = 100%), tasa (por hora), iniciales, etiqueta_material}].")]
    public static string ResourcesUpsert(string items) => Sta.Run(() =>
    {
        var arr = Json.Parse(items) as JsonArray ?? throw new Exception("items debe ser arreglo JSON.");
        var p = Pj.Proj;
        return Pj.Bulk(() => { int n = 0; foreach (var o in arr) { UpsertResource(p, o!.AsObject()); n++; } return new { ok = true, recursos = n }; });
    });

    internal static dynamic UpsertResource(dynamic p, JsonObject o)
    {
        string name = (string)o["nombre"]!;
        dynamic? r = null;
        foreach (var x in p.Resources) if (x != null && string.Equals((string)x.Name, name, StringComparison.OrdinalIgnoreCase)) { r = x; break; }
        r ??= p.Resources.Add(name);
        if (o["tipo"] != null) r.Type = ((string)o["tipo"]!) switch { "material" => 1, "costo" => 2, _ => 0 };
        if (o["grupo"] != null) r.Group = (string)o["grupo"]!;
        if (o["max_unidades"] != null && Convert.ToInt32(r.Type) == 0) r.MaxUnits = (double)o["max_unidades"]!;
        if (o["tasa"] != null) r.StandardRate = (double)o["tasa"]!;
        if (o["iniciales"] != null) r.Initials = (string)o["iniciales"]!;
        if (o["etiqueta_material"] != null && Convert.ToInt32(r.Type) == 1) r.MaterialLabel = (string)o["etiqueta_material"]!;
        return r;
    }

    [McpServerTool(Name = "assign"), Description("Asigna recursos a tareas en lote. items = JSON [{tarea: id, recurso: nombre, unidades: 1 = 100% (o cantidad si es material), reemplazar: bool}]. Crea el recurso si no existe.")]
    public static string Assign(string items) => Sta.Run(() =>
    {
        var arr = Json.Parse(items) as JsonArray ?? throw new Exception("items debe ser arreglo JSON.");
        var p = Pj.Proj;
        return Pj.Bulk(() =>
        {
            int n = 0;
            foreach (var o in arr)
            {
                var t = Pj.TaskById(p, (int)o!["tarea"]!);
                if (o["reemplazar"] != null && (bool)o["reemplazar"]!) { var del = new List<dynamic>(); foreach (var a in t.Assignments) del.Add(a); foreach (var a in del) a.Delete(); }
                var r = UpsertResource(p, new JsonObject { ["nombre"] = (string)o["recurso"]! });
                double u = o["unidades"] != null ? (double)o["unidades"]! : 1;
                t.Assignments.Add(TaskID: (int)t.ID, ResourceID: (int)r.ID, Units: u);
                n++;
            }
            return new { ok = true, asignaciones = n };
        });
    });
}
