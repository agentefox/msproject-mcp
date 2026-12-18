using System.ComponentModel;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class ProjectTools
{
    [McpServerTool(Name = "project_status"), Description("Estado de MS Project: proyectos abiertos, proyecto activo, fechas, fecha de estado y número de tareas. Úsalo primero.")]
    public static string Status() => Sta.Run(() =>
    {
        var app = Pj.App;
        var list = new List<object>();
        foreach (var p in app.Projects)
            list.Add(new { nombre = (string)p.Name, ruta = (string)p.FullName });
        object? act = null;
        if ((int)app.Projects.Count > 0)
        {
            var p = app.ActiveProject;
            act = new
            {
                nombre = (string)p.Name, ruta = (string)p.FullName, titulo = (string)p.Title,
                inicio = Pj.Ds(p.ProjectStart), fin = Pj.Ds(p.ProjectFinish), fecha_estado = Pj.Ds(p.StatusDate),
                tareas = (int)p.Tasks.Count, recursos = (int)p.Resources.Count,
                horas_dia = (double)p.HoursPerDay, calendario = (string)p.Calendar.Name,
                con_linea_base = Pj.Tasks((object)p).Any(t => Pj.Date(t.BaselineStart) != null),
            };
        }
        return new { version = (string)app.Version, abiertos = list, activo = act };
    });

    [McpServerTool(Name = "project_open"), Description("Abre un archivo .mpp (o .xml/.xlsx compatible) y lo deja activo. Si ya está abierto, solo lo activa.")]
    public static string Open([Description("Ruta completa del archivo")] string path, [Description("Abrir solo lectura")] bool readOnly = false) => Sta.Run(() =>
    {
        var app = Pj.App;
        foreach (var p in app.Projects)
            if (string.Equals((string)p.FullName, path, StringComparison.OrdinalIgnoreCase)) { p.Activate(); return new { ok = true, ya_abierto = true, nombre = (string)p.Name }; }
        if (!File.Exists(path)) throw new Exception("No existe: " + path);
        app.FileOpenEx(Name: path, ReadOnly: readOnly);
        var a = app.ActiveProject;
        return new { ok = true, nombre = (string)a.Name, tareas = (int)a.Tasks.Count, inicio = Pj.Ds(a.ProjectStart), fin = Pj.Ds(a.ProjectFinish) };
    });

    [McpServerTool(Name = "project_activate"), Description("Activa uno de los proyectos abiertos por su nombre.")]
    public static string Activate(string name) => Sta.Run(() =>
    {
        foreach (var p in Pj.App.Projects)
            if (string.Equals((string)p.Name, name, StringComparison.OrdinalIgnoreCase)) { p.Activate(); return new { ok = true }; }
        throw new Exception("No está abierto: " + name);
    });

    [McpServerTool(Name = "project_new"), Description("Crea un proyecto en blanco con fecha de inicio, título y, opcionalmente, semana laboral de 6 días (lun-sáb) y horas por día.")]
    public static string New([Description("Fecha de inicio yyyy-MM-dd")] string start, [Description("Título")] string title = "",
        [Description("lun-vie | lun-sab | 7dias (días calendario)")] string calendar = "lun-vie",
        [Description("Feriados yyyy-MM-dd separados por coma")] string holidays = "") => Sta.Run(() =>
    {
        var app = Pj.App;
        var p = app.Projects.Add();
        p.ProjectStart = Pj.ParseDate(start);
        if (title != "") p.Title = title;
        Calendar(p, calendar, holidays);
        return new { ok = true, nombre = (string)p.Name, inicio = Pj.Ds(p.ProjectStart) };
    });

    internal static void Calendar(dynamic p, string mode, string holidays)
    {
        var cal = p.Calendar;
        var days = mode switch { "lun-sab" => new[] { 7 }, "7dias" => new[] { 7, 1 }, _ => Array.Empty<int>() }; // 1=domingo ... 7=sábado
        foreach (var i in days)
        {
            var wd = cal.WeekDays[i];
            wd.Working = true;
            var mon = cal.WeekDays[2]; // mismos turnos que el lunes
            wd.Shift1.Start = mon.Shift1.Start; wd.Shift1.Finish = mon.Shift1.Finish;
            try { if (Convert.ToString(mon.Shift2.Start) != "") { wd.Shift2.Start = mon.Shift2.Start; wd.Shift2.Finish = mon.Shift2.Finish; } } catch { }
        }
        foreach (var h in holidays.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var d = Pj.ParseDate(h);
            try { cal.Exceptions.Add(Type: 1, Start: d, Finish: d, Name: "Feriado " + h); } catch { }
        }
    }

    [McpServerTool(Name = "project_save"), Description("Guarda el proyecto activo. Si el archivo existe, hace antes una copia .bak con fecha y hora. Con path, guarda como (.mpp, .xml, .xlsx).")]
    public static string Save([Description("Ruta para 'Guardar como' (opcional)")] string path = "", [Description("Hacer copia de respaldo")] bool backup = true) => Sta.Run(() =>
    {
        var app = Pj.App; var p = Pj.Proj;
        string target = path != "" ? path : (string)p.FullName;
        if (path == "" && !File.Exists(target)) throw new Exception("El proyecto aún no tiene archivo: indica path para guardarlo.");
        string bak = "";
        if (backup && File.Exists(target)) bak = Pj.Backup(target);
        if (path == "" && File.Exists((string)p.FullName)) app.FileSave();
        else
        {
            var ext = Path.GetExtension(target).ToLowerInvariant();
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            if (File.Exists(target)) File.Delete(target);
            if (ext == ".xml") app.FileSaveAs(Name: target, FormatID: "MSProject.XML");
            else if (ext == ".xlsx") app.FileSaveAs(Name: target, FormatID: "MSProject.ACE");
            else app.FileSaveAs(Name: target);
        }
        return new { ok = true, guardado = target, respaldo = bak == "" ? null : bak };
    });

    [McpServerTool(Name = "project_close"), Description("Cierra el proyecto activo. Por defecto NO guarda cambios.")]
    public static string Close([Description("Guardar antes de cerrar")] bool save = false) => Sta.Run(() =>
    {
        var p = Pj.Proj; string n = p.Name;
        if (save && File.Exists((string)p.FullName)) Pj.Backup((string)p.FullName);
        Pj.App.FileCloseEx(Save: save ? 1 : 0);
        return new { ok = true, cerrado = n };
    });

    [McpServerTool(Name = "project_info_set"), Description("Cambia datos del proyecto: título, empresa, director, fecha de inicio, fecha de estado.")]
    public static string InfoSet(string title = "", string company = "", string manager = "", string start = "", string statusDate = "") => Sta.Run(() =>
    {
        var p = Pj.Proj;
        if (title != "") p.Title = title;
        if (company != "") p.Company = company;
        if (manager != "") p.Manager = manager;
        if (start != "") p.ProjectStart = Pj.ParseDate(start);
        if (statusDate != "") p.StatusDate = Pj.ParseDate(statusDate);
        return new { ok = true };
    });
}
