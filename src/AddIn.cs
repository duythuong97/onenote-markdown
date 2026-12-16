using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace OneNoteMarkdown
{
    // Declared here so the build does not depend on Extensibility.dll or office.dll.
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInstance,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)]
        void OnDisconnection(int removeMode, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)]
        void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)]
        void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)]
        void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("6F4B8E0C-3D2A-4C1E-9B57-2A8D1E5F7C31"), ProgId("OneNoteMarkdown.AddIn"),
     ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class AddIn : IDTExtensibility2, IRibbonExtensibility
    {
        readonly object gate = new object();
        Control ui;
        ToolForm form;
        NavPanel nav;

        public void OnConnection(object application, int connectMode, object addInInstance, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { if (NavPanel.Wanted) Post(OpenNav); }
        public void OnDisconnection(int removeMode, ref Array custom) { Shutdown(); }
        public void OnBeginShutdown(ref Array custom) { Shutdown(); }

        public string GetCustomUI(string ribbonId)
        {
            return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs>" +
                "<tab id='onmTab' label='Markdown'><group id='onmGroup' label='Markdown'>" +
                Button("onmPreview", "Mở và xem trước", "FilePrintPreview", "Preview") +
                Button("onmFile", "Publish file", "FileOpen", "PublishFile") +
                Button("onmFolder", "Publish thư mục", "FileSaveAs", "PublishFolder") +
                Button("onmUpdate", "Cập nhật trang", "Refresh", "UpdatePage") +
                Button("onmNav", "Ẩn/hiện mục lục", "TableOfContentsGallery", "ShowNav") +
                Button("onmExport", "Export ra .md", "FileSave", "ExportPage") +
                "</group></tab></tabs></ribbon></customUI>";
        }

        static string Button(string id, string label, string image, string action)
        {
            return "<button id='" + id + "' label='" + label + "' size='large' imageMso='" + image + "' onAction='" + action + "'/>";
        }

        // Ribbon callbacks, looked up by name through IDispatch.
        public void Preview(object control) { Tool(delegate(ToolForm f) { f.OpenFile(); }); }
        public void PublishFile(object control) { Tool(delegate(ToolForm f) { f.PublishFile(); }); }
        public void PublishFolder(object control) { Tool(delegate(ToolForm f) { f.PublishFolder(); }); }
        public void UpdatePage(object control) { Tool(delegate(ToolForm f) { f.UpdatePage(); }); }
        public void ExportPage(object control) { Tool(delegate(ToolForm f) { f.ExportPage(); }); }

        public void ShowNav(object control)
        {
            Post(delegate
            {
                bool open = nav != null && !nav.IsDisposed;
                NavPanel.Remember(!open);
                if (open) nav.Close();
                else OpenNav();
            });
        }

        void OpenNav()
        {
            if (nav == null || nav.IsDisposed) nav = new NavPanel();
            nav.Show();
        }

        void Tool(Action<ToolForm> action)
        {
            Post(delegate
            {
                if (form == null || form.IsDisposed) form = new ToolForm();
                form.Show();
                form.Activate();
                action(form);
            });
        }

        // All windows live on one STA thread: file dialogs need it and OneNote stays responsive.
        void Post(Action action)
        {
            lock (gate)
            {
                if (ui == null)
                {
                    ManualResetEvent ready = new ManualResetEvent(false);
                    Thread thread = new Thread(delegate()
                    {
                        Application.EnableVisualStyles();
                        ui = new Control();
                        IntPtr handle = ui.Handle;
                        ready.Set();
                        Application.Run();
                    });
                    thread.SetApartmentState(ApartmentState.STA);
                    thread.IsBackground = true;
                    thread.Start();
                    ready.WaitOne(10000);
                }
                ui.BeginInvoke((MethodInvoker)delegate { action(); });
            }
        }

        void Shutdown()
        {
            if (ui == null) return;
            ui.BeginInvoke((MethodInvoker)delegate
            {
                if (nav != null) nav.Close();
                if (form != null) form.Close();
            });
        }
    }
}
