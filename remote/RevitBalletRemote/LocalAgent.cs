using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using RevitBallet.Core.Remote;

namespace RevitBalletRemote
{
    /// <summary>
    /// Talks to the Revit Ballet agents on THIS machine directly (HTTPS on 127.0.0.1, the token from %APPDATA%\revit-ballet\runtime\network\token),
    /// without starting PowerShell, so a hotkey opens the picker at once. Every call is bounded: a Revit that does not answer is reported, never waited for.
    /// Only loopback is ever contacted, so the agent's self-signed certificate is accepted for 127.0.0.1 and nothing else.
    /// </summary>
    internal static class LocalAgent
    {
        public const int PortFrom = 23717, PortTo = 23817;
        private const int CallMs = 4000;

        static LocalAgent()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var previous = ServicePointManager.ServerCertificateValidationCallback;
            ServicePointManager.ServerCertificateValidationCallback = (sender, cert, chain, errors) =>
            {
                var req = sender as HttpWebRequest;
                if (req != null && req.RequestUri.IsLoopback) return true;
                return previous != null ? previous(sender, cert, chain, errors) : errors == System.Net.Security.SslPolicyErrors.None;
            };
        }

        public sealed class Instance
        {
            public int Port, Pid, Year;
            public string State = "", Dialog, Theme;
            public string Label { get { return "local · " + Year + " · " + Pid; } }
        }

        private static string Token()
        {
            try { return File.ReadAllText(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet", "runtime", "network", "token")).Trim(); }
            catch (Exception) { return null; }
        }

        /// <summary>Every Revit with an agent on this machine (the ports Windows reports as listening, asked in parallel). Null error text = none found is not an error.</summary>
        public static List<Instance> Discover(out string problem)
        {
            problem = null;
            string token = Token();
            if (token == null) { problem = "no agent token yet: Revit Ballet has not run on this machine"; return new List<Instance>(); }
            var tasks = Native.ListeningPorts(PortFrom, PortTo).Select(port => Task.Run(() =>
            {
                try
                {
                    var i = Get(port, "/v1/info", token);
                    if (i == null || i["revit"] == null) return null;
                    var dlg = i["ui"] == null ? null : i["ui"]["modalDialog"] as JObject;
                    return new Instance
                    {
                        Port = port, Pid = (int?)i["session"]?["pid"] ?? 0, Year = (int?)i["revit"]["year"] ?? 0,
                        State = (string)i["ui"]?["state"] ?? "", Dialog = dlg == null ? null : (string)dlg["title"], Theme = (string)i["ui"]?["theme"]
                    };
                }
                catch (Exception) { return null; }
            })).ToArray();
            Task.WaitAll(tasks);
            return tasks.Select(t => t.Result).Where(x => x != null).OrderBy(x => x.Port).ToList();
        }

        public static JObject Get(int port, string path, string token = null)
        {
            return Call(port, "GET", path, null, token);
        }

        public static JObject Post(int port, string path, JObject body, string token = null)
        {
            return Call(port, "POST", path, body == null ? "{}" : body.ToString(Newtonsoft.Json.Formatting.None), token);
        }

        private static JObject Call(int port, string method, string path, string body, string token)
        {
            token = token ?? Token();
            if (token == null) throw new InvalidOperationException("no agent token");
            var req = (HttpWebRequest)WebRequest.Create("https://127.0.0.1:" + port + path);
            req.Method = method; req.Timeout = CallMs; req.ReadWriteTimeout = CallMs; req.Proxy = null;
            req.Headers["X-Auth-Token"] = token;
            if (body != null)
            {
                var bytes = new UTF8Encoding(false).GetBytes(body);
                req.ContentType = "application/json"; req.ContentLength = bytes.Length;
                using (var s = req.GetRequestStream()) s.Write(bytes, 0, bytes.Length);
            }
            try
            {
                using (var resp = (HttpWebResponse)req.GetResponse())
                using (var rd = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) return JObject.Parse(rd.ReadToEnd());
            }
            catch (WebException ex) when (ex.Response != null)
            {
                // the agent answers errors with a JSON body: hand it to the caller like any other answer
                using (var rd = new StreamReader(ex.Response.GetResponseStream(), Encoding.UTF8)) { try { return JObject.Parse(rd.ReadToEnd()); } catch (Exception) { throw ex; } }
            }
        }

        // ------------------------------------------------------------------ rows

        /// <summary>The add-in commands of one instance.</summary>
        public static List<RemoteRow> AddinRows(Instance inst)
        {
            return Rows(inst, "/v1/commands", "addin", c => new[] { (string)c["displayName"] ?? (string)c["name"], (string)c["name"], (string)c["input"] ?? "", (string)c["output"] ?? "" });
        }

        /// <summary>Revit's own commands (PostableCommand) of one instance.</summary>
        public static List<RemoteRow> RevitRows(Instance inst)
        {
            return Rows(inst, "/v1/postable", "revit", c => new[] { Humanize((string)c["name"]), (string)c["name"], "", "" });
        }

        private static List<RemoteRow> Rows(Instance inst, string path, string kind, Func<JToken, string[]> pick)
        {
            var o = Get(inst.Port, path);
            var list = o == null ? null : o["commands"] as JArray;
            if (list == null)
            {
                string why = o == null ? "no answer" : (string)o["error"]?["message"] ?? "no command list";
                throw new InvalidOperationException(why.IndexOf("no such endpoint", StringComparison.OrdinalIgnoreCase) >= 0 ? "this Revit runs an older Revit Ballet: reinstall it" : why);
            }
            var rows = new List<RemoteRow>();
            foreach (var c in list)
            {
                var f = pick(c);
                if (string.IsNullOrEmpty(f[1])) continue;
                string state = string.IsNullOrEmpty(inst.Dialog) ? inst.State : "dialog: " + inst.Dialog;
                var row = new RemoteRow { Id = "local|" + inst.Port + "|" + kind + "|" + f[1], Preview = f[0], Target = "local", Port = inst.Port, Command = f[1] };
                row.Fields[RemoteRows.FieldCommand] = f[0]; row.Fields[RemoteRows.FieldClass] = f[1];
                row.Fields[RemoteRows.FieldInput] = f[2]; row.Fields[RemoteRows.FieldOutput] = f[3];
                row.Fields[RemoteRows.FieldTarget] = "local"; row.Fields[RemoteRows.FieldInstance] = inst.Label;
                row.Fields[RemoteRows.FieldYear] = inst.Year.ToString(); row.Fields[RemoteRows.FieldPid] = inst.Pid.ToString(); row.Fields[RemoteRows.FieldState] = state;
                row.Fields["kind"] = kind;
                row.Fields["haystack"] = (f[0] + " " + f[1] + " local " + inst.Year).ToLowerInvariant();
                rows.Add(row);
            }
            return rows;
        }

        /// <summary>"WallJoin" / "Align_Edges" -> "Wall Join" / "Align Edges".</summary>
        public static string Humanize(string name)
        {
            if (string.IsNullOrEmpty(name)) return name;
            var sb = new StringBuilder();
            for (int i = 0; i < name.Length; i++)
            {
                char ch = name[i];
                if (ch == '_') { sb.Append(' '); continue; }
                if (i > 0 && char.IsUpper(ch) && (char.IsLower(name[i - 1]) || (i + 1 < name.Length && char.IsLower(name[i + 1]) && char.IsUpper(name[i - 1])))) sb.Append(' ');
                sb.Append(ch);
            }
            return sb.ToString();
        }

        // ------------------------------------------------------------------ invoking

        /// <summary>Submits the command and returns the job id at once (wait 0): the picker never blocks on Revit.</summary>
        public static JObject Submit(RemoteRow row)
        {
            string kind = row.Fields.ContainsKey("kind") ? (string)row.Fields["kind"] : "addin";
            string path = (kind == "revit" ? "/v1/postable/" : "/v1/commands/") + Uri.EscapeDataString(row.Command) + "/invoke";
            return Post(row.Port, path, new JObject { ["wait"] = 0 });
        }

        public static JObject Job(int port, string id) { return Get(port, "/v1/jobs/" + Uri.EscapeDataString(id)); }
    }
}
