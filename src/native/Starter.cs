// Midad.Starter.dll - a tiny Office add-in whose only job is to start Midad's local service when Word,
// Excel or PowerPoint opens, so that nothing of Midad has to run at Windows start-up or sign-in.
//
// It is registered for the current user only (HKEY_CURRENT_USER, no administrator rights) as a COM add-in.
// It does not read or touch documents, shows no user interface and holds no reference to the application.
// The service is started through the user's own "Midad" task in Windows Task Scheduler, so Office itself
// does not create a child process (security products in companies often forbid that); if the task is
// missing, Midad.exe is started directly.
//
// Plain C# 5 for the .NET Framework 4.5+ that ships with every Windows 10 and 11. No dependencies.
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;

[assembly: AssemblyTitle("Midad starter")]
[assembly: AssemblyProduct("Midad")]
[assembly: AssemblyCompany("Phenix")]
[assembly: AssemblyCopyright("(c) Phenix. MIT licence.")]
[assembly: AssemblyVersion("1.0.0.0")]          // fixed: the registration names this version
[assembly: ComVisible(false)]

namespace Midad
{
    // The standard interface every Office COM add-in implements (declared here to avoid a dependency).
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)]
        void OnDisconnection([In] int removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)]
        void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)]
        void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)]
        void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("7C0B2E4D-5A1F-4E8B-9C36-2F1D8A6B4E90"), ProgId("Midad.Starter"), ClassInterface(ClassInterfaceType.None)]
    public sealed class Starter : IDTExtensibility2
    {
        const string MutexName = "Local\\Midad-service";

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            // Never delay or disturb Office: do the work on another thread and swallow every error.
            try { ThreadPool.QueueUserWorkItem(delegate { StartService(); }); } catch { }
        }
        public void OnDisconnection(int removeMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        /// <summary>Starts the service unless it is running. Returns how: "running", "task", "direct" or "failed".</summary>
        public static string StartService()
        {
            try
            {
                Mutex m;
                if (Mutex.TryOpenExisting(MutexName, out m)) { m.Dispose(); return "running"; }
            }
            catch { }
            if (RunTask()) return "task";
            try
            {
                string dir = Path.GetDirectoryName(new Uri(typeof(Starter).Assembly.CodeBase).LocalPath);
                Process.Start(new ProcessStartInfo(Path.Combine(dir, "Midad.exe"), "start") { UseShellExecute = false, CreateNoWindow = true });
                return "direct";
            }
            catch { return "failed"; }
        }

        // The task is created by Setup, has no trigger and only ever runs when asked to, here or from the Start menu.
        static bool RunTask()
        {
            object service = null;
            try
            {
                Type type = Type.GetTypeFromProgID("Schedule.Service");
                if (type == null) return false;
                service = Activator.CreateInstance(type);
                const BindingFlags call = BindingFlags.InvokeMethod;
                type.InvokeMember("Connect", call, null, service, new object[0]);
                object folder = type.InvokeMember("GetFolder", call, null, service, new object[] { "\\" });
                object task = folder.GetType().InvokeMember("GetTask", call, null, folder, new object[] { "Midad (" + Environment.UserName + ")" });
                task.GetType().InvokeMember("Run", call, null, task, new object[] { null });
                return true;
            }
            catch { return false; }
            finally { if (service != null) { try { Marshal.ReleaseComObject(service); } catch { } } }
        }
    }
}
