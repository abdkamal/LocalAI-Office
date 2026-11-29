// Midad.exe - starts Midad's local service without a window and stops it when it is no longer needed.
//
// Nothing of Midad runs at Windows start-up or sign-in. The service is started
//   - by the small Office add-in in Starter.cs, when Word, Excel or PowerPoint opens, or
//   - on demand, from the "Midad" entry in the Start menu,
// and this program ends it again shortly after the last Office application was closed and nobody is
// using the chat page any more.
//
//   Midad.exe start   make sure the service runs, watch it, stop it when idle (default)
//   Midad.exe open    the same, and open the chat / self-check page in the browser
//   Midad.exe stop    stop the service now
//
// Plain C# 5 for the .NET Framework 4.5+ that ships with every Windows 10 and 11. No dependencies.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Sockets;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading;

[assembly: AssemblyTitle("Midad")]
[assembly: AssemblyDescription("Starts and stops Midad's local service")]
[assembly: AssemblyProduct("Midad")]
[assembly: AssemblyCompany("Phenix")]
[assembly: AssemblyCopyright("(c) Phenix. MIT licence.")]
[assembly: AssemblyVersion("1.0.0.0")]

namespace Midad
{
    internal static class Program
    {
        const string MutexName = "Local\\Midad-service";
        const string StopEventName = "Local\\Midad-service-stop";
        static readonly string[] OfficeApps = { "WINWORD", "EXCEL", "POWERPNT" };
        static TimeSpan Tick = TimeSpan.FromSeconds(15);
        static TimeSpan OfficeGrace = TimeSpan.FromMinutes(2);     // after the last Office window closed
        static TimeSpan IdleGrace = TimeSpan.FromMinutes(5);       // after the last request to the service

        static string appDir, dataDir, logFile;

        [STAThread]
        static int Main(string[] args)
        {
            string verb = args.Length > 0 ? args[0].ToLowerInvariant() : "start";
            appDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\', '/');
            dataDir = Path.Combine(Path.GetDirectoryName(appDir), "data");
            logFile = Path.Combine(dataDir, "logs", "service.log");
            try { Directory.CreateDirectory(Path.GetDirectoryName(logFile)); } catch { }

            if (verb == "stop") return Stop();

            // Tests shorten the waiting times:  Midad.exe start --idle 20
            int secs = 0;
            int at = Array.IndexOf(args, "--idle");
            if (at >= 0 && at + 1 < args.Length) int.TryParse(args[at + 1], out secs);
            if (secs > 0)
            {
                OfficeGrace = IdleGrace = TimeSpan.FromSeconds(secs);
                Tick = TimeSpan.FromSeconds(Math.Max(1, Math.Min(15, secs / 4)));
            }

            bool mine;
            using (var mutex = new Mutex(true, MutexName, out mine))
            {
                if (!mine)
                {
                    // Already running for this user. "open" still has to show the page.
                    if (verb == "open") OpenPage();
                    return 0;
                }
                try
                {
                    if (verb == "open") new Thread(OpenPage) { IsBackground = true }.Start();
                    return Supervise();
                }
                catch (Exception e) { Log("ERROR " + e); return 1; }
                finally { try { mutex.ReleaseMutex(); } catch { } }
            }
        }

        // ------------------------------------------------------------------ the service
        static Process StartNode()
        {
            var psi = new ProcessStartInfo
            {
                FileName = Path.Combine(appDir, "runtime", "node.exe"),
                // Quoted: the folder is under the user profile, whose name may contain spaces.
                Arguments = "\"" + Path.Combine(appDir, "server.js") + "\" --data \"" + dataDir + "\" --quiet",
                WorkingDirectory = appDir,
                UseShellExecute = false,
                CreateNoWindow = true
            };
            return Process.Start(psi);
        }

        static int Supervise()
        {
            using (var stop = new EventWaitHandle(false, EventResetMode.ManualReset, StopEventName))
            {
                var restarts = new List<DateTime>();
                DateTime started = DateTime.UtcNow, lastOffice = DateTime.UtcNow;
                Process node = StartNode();
                Log("service started (pid " + node.Id + ")");
                while (true)
                {
                    if (stop.WaitOne(Tick)) { Kill(node); Log("service stopped on request"); return 0; }

                    if (node.HasExited)
                    {
                        int code = node.ExitCode;
                        // 2 = certificate missing or unreadable, 3 = port taken: starting again cannot help.
                        if (code == 2 || code == 3) { Log("service ended with code " + code + " (see server.log) - run Setup again to repair"); return code; }
                        DateTime now = DateTime.UtcNow;
                        restarts.Add(now);
                        restarts.RemoveAll(t => (now - t).TotalMinutes > 10);
                        if (restarts.Count > 5) { Log("service ended 6 times in 10 minutes - giving up; run Setup again to repair"); return 1; }
                        Log("service ended (code " + code + ") - starting it again");
                        Thread.Sleep(TimeSpan.FromSeconds(Math.Min(30, 2 * restarts.Count)));
                        node = StartNode();
                        continue;
                    }

                    if (OfficeIsRunning()) { lastOffice = DateTime.UtcNow; continue; }
                    DateTime lastUse = LastActivity(started);
                    if (DateTime.UtcNow - lastOffice > OfficeGrace && DateTime.UtcNow - lastUse > IdleGrace)
                    {
                        Kill(node);
                        Log("no Office application and no activity - service stopped");
                        return 0;
                    }
                }
            }
        }

        static bool OfficeIsRunning()
        {
            foreach (string name in OfficeApps)
            {
                Process[] list = Process.GetProcessesByName(name);
                bool any = list.Length > 0;
                foreach (Process p in list) p.Dispose();
                if (any) return true;
            }
            return false;
        }

        // The service touches data\activity whenever the pane or the chat page talks to it.
        static DateTime LastActivity(DateTime fallback)
        {
            try
            {
                string f = Path.Combine(dataDir, "activity");
                if (File.Exists(f)) { DateTime t = File.GetLastWriteTimeUtc(f); return t > fallback ? t : fallback; }
            }
            catch { }
            return fallback;
        }

        static void Kill(Process p)
        {
            try { if (!p.HasExited) { p.Kill(); p.WaitForExit(5000); } } catch { }
        }

        static int Stop()
        {
            EventWaitHandle stop;
            if (EventWaitHandle.TryOpenExisting(StopEventName, out stop))
            {
                stop.Set();
                stop.Dispose();
                // wait until the running copy has let go
                for (int i = 0; i < 50; i++)
                {
                    Mutex m;
                    if (!Mutex.TryOpenExisting(MutexName, out m)) break;
                    m.Dispose();
                    Thread.Sleep(100);
                }
            }
            // Belt and braces: a service process left behind by a copy that was killed.
            string node = Path.Combine(appDir, "runtime", "node.exe");
            foreach (Process p in Process.GetProcessesByName("node"))
            {
                try { if (string.Equals(p.MainModule.FileName, node, StringComparison.OrdinalIgnoreCase)) { p.Kill(); p.WaitForExit(5000); } }
                catch { }
                finally { p.Dispose(); }
            }
            return 0;
        }

        // ------------------------------------------------------------------ the chat / self-check page
        static int Port()
        {
            try
            {
                string json = File.ReadAllText(Path.Combine(dataDir, "config.json"));
                Match m = Regex.Match(json, "\"port\"\\s*:\\s*(\\d+)");
                if (m.Success) return int.Parse(m.Groups[1].Value);
            }
            catch { }
            return 3443;
        }

        static void OpenPage()
        {
            int port = Port();
            for (int i = 0; i < 60; i++)            // up to 15 s for the service to listen
            {
                try { using (var c = new TcpClient()) { c.Connect("127.0.0.1", port); break; } }
                catch { Thread.Sleep(250); }
            }
            try { Process.Start(new ProcessStartInfo("https://localhost:" + port + "/") { UseShellExecute = true }); }
            catch (Exception e) { Log("cannot open the browser: " + e.Message); }
        }

        static void Log(string message)
        {
            try
            {
                var info = new FileInfo(logFile);
                if (info.Exists && info.Length > 512 * 1024) File.Delete(logFile);
                File.AppendAllText(logFile, DateTime.UtcNow.ToString("s") + "Z " + message + Environment.NewLine);
            }
            catch { }
        }
    }
}
