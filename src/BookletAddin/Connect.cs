using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace BookletAddin
{
    // ממשקי COM מוגדרים כאן ישירות, כדי שלא יהיה צורך ב-PIA של Office.
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object Application, int ConnectMode,
                          [MarshalAs(UnmanagedType.IDispatch)] object AddInInst, [MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnDisconnection(int RemoveMode, [MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    [ComVisible(true)]
    [Guid(Connect.ClsId)]
    [ProgId(Connect.ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        public const string ClsId = "6E5B0C1A-4B7D-4C55-9D3A-2F0B6D8A1E47";
        public const string ProgIdName = "BookletPrint.Connect";

        private object _app;

        static Connect()
        {
            // התוסף נטען מתיקיית ההתקנה ולא מתיקיית וורד: מוודאים שהספריות שלצידו נמצאות.
            AppDomain.CurrentDomain.AssemblyResolve += (s, a) =>
            {
                try
                {
                    var file = new AssemblyName(a.Name).Name + ".dll";
                    var path = Path.Combine(BaseDir, file);
                    return File.Exists(path) ? Assembly.LoadFrom(path) : null;
                }
                catch { return null; }
            };
        }

        public static string BaseDir
        {
            get { return Path.GetDirectoryName(typeof(Connect).Assembly.Location); }
        }

        // ---- IDTExtensibility2 ----
        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom)
        {
            _app = Application;
            Log.Info("OnConnection OK. Base=" + BaseDir);
        }
        public void OnDisconnection(int RemoveMode, ref Array custom) { _app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        // ---- IRibbonExtensibility ----
        public string GetCustomUI(string ribbonId)
        {
            Log.Info("GetCustomUI called: " + ribbonId);
            // הכפתור בתפריט "קובץ" (Backstage), מיד אחרי "הדפסה".
            return
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <backstage>
    <button id=""BookletPrintButton""
            label=""הדפס חוברת""
            insertAfterMso=""TabPrint""
            imageMso=""PrintPreviewAndPrint""
            isDefinitive=""true""
            onAction=""OnBookletClick""/>
  </backstage>
</customUI>";
        }

        // נקרא מ-Word בלחיצה על הכפתור
        public void OnBookletClick(object control)
        {
            try { BookletCommand.Run(_app); }
            catch (Exception ex)
            {
                Log.Write(ex);
                MessageBox.Show("אירעה שגיאה בהכנת החוברת:\n" + ex.Message, "הדפס חוברת",
                    MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1,
                    MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
            }
        }
    }

    internal static class Log
    {
        public static void Info(string msg)
        {
            try
            {
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BookletPrint");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "log.txt"), DateTime.Now.ToString("s") + "  " + msg + Environment.NewLine);
            }
            catch { }
        }

        public static void Write(Exception ex)
        {
            try
            {
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BookletPrint");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "log.txt"), DateTime.Now.ToString("s") + "  " + ex + Environment.NewLine);
            }
            catch { }
        }
    }
}
