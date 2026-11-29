# Stands in for the person at the keyboard in the automated Windows test: when Windows shows its own
# question about adding ("Security Warning") or removing ("Root Certificate Store") a trusted certificate,
# this presses "Yes". It is a TEST helper only: Midad itself never answers that question for the user.
#   answer-yes.ps1 -Seconds 120        runs for that long, printing each window it answered
param([int]$Seconds = 120)
Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class MidadTestWin {
    public delegate bool EnumProc(IntPtr hwnd, IntPtr lparam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lparam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lparam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hwnd, StringBuilder text, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr hwnd, StringBuilder text, int max);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr wparam, IntPtr lparam);
    static string Text(IntPtr h) { var s = new StringBuilder(512); GetWindowText(h, s, 512); return s.ToString(); }
    static string Class(IntPtr h) { var s = new StringBuilder(128); GetClassName(h, s, 128); return s.ToString(); }
    // Presses "Yes" in every visible certificate question; returns the titles of the windows it answered.
    public static string AnswerYes() {
        var done = new StringBuilder();
        EnumWindows(delegate (IntPtr top, IntPtr l) {
            if (!IsWindowVisible(top) || Class(top) != "#32770") return true;
            string title = Text(top);
            if (title != "Security Warning" && title != "Root Certificate Store") return true;
            EnumChildWindows(top, delegate (IntPtr child, IntPtr l2) {
                string t = Text(child).Replace("&", "");
                if (Class(child) == "Button" && t == "Yes") { PostMessage(child, 0x00F5, IntPtr.Zero, IntPtr.Zero); done.Append(title + ";"); return false; }
                return true;
            }, IntPtr.Zero);
            return true;
        }, IntPtr.Zero);
        return done.ToString();
    }
}
"@
$until = (Get-Date).AddSeconds($Seconds)
while ((Get-Date) -lt $until) {
    $answered = [MidadTestWin]::AnswerYes()
    if ($answered) { Write-Output ("answered: " + $answered); Start-Sleep -Milliseconds 1500 }
    Start-Sleep -Milliseconds 300
}
