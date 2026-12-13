using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Extensibility;
using Microsoft.Office.Core;
using System.Windows.Forms;
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]
[assembly: AssemblyProduct("SlideWeb")]
[assembly: ComVisible(false)]
namespace Panoburg {
    [ComVisible(true), Guid("C84E1A25-7699-4727-9AB8-2A10A2B2F43A"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICommands {
        [DispId(1)] void AddSlide(IRibbonControl control);
    }
    [ComVisible(true), Guid("BEE86CB0-672C-42C5-A45C-3F6CE58FD430"), ProgId("Panoburg.PowerPoint"),
     ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(ICommands))]
    public sealed class Addin : IDTExtensibility2, IRibbonExtensibility, ICommands {
        internal static readonly string Folder = Path.GetDirectoryName(typeof(Addin).Assembly.Location);
        private dynamic app;
        private LocalHost host;
        public string GetCustomUI(string ribbonID) {
            return File.ReadAllText(Path.Combine(Folder,"ribbon.xml"));
        }
        public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array args) {
            app = application;
            try { Start(); } catch (Exception e) { LocalHost.Log(e); }
        }
        void Start() {
            if (host != null) return;
            var server = new LocalHost();
            server.Start();
            host = server;
        }
        public void AddSlide(IRibbonControl control) {
            try {
                Start();
                Insert(app, control.Id);
            } catch(Exception e) {
                LocalHost.Log(e);
                MessageBox.Show("Slayt eklenemedi. Düzenlenebilir bir sunum açın.\n\n" + e.Message,
                    "SlideWeb", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        internal static void Insert(dynamic application, string mode) {
            if (mode!="heritage" && mode!="web" && mode!="maps" && mode!="photo" && mode!="html" && mode!="video") throw new ArgumentException("Bilinmeyen içerik türü.");
            dynamic presentation = application.ActivePresentation;
            dynamic slides = presentation.Slides;
            dynamic window = application.ActiveWindow;
            int index = slides.Count;
            if (index > 0) {
                try { index = window.View.Slide.SlideIndex; }
                catch { try { index = window.Selection.SlideRange[1].SlideIndex; } catch { } }
            }
            string template = Path.Combine(Folder,mode+".pptx");
            int count = slides.InsertFromFile(template,index,1,1);
            if (count != 1) throw new InvalidOperationException("PowerPoint şablonu içe aktaramadı.");
            dynamic slide = slides[index+1];
            try {
                dynamic frame = slide.Shapes[1];
                frame.LockAspectRatio = 0;
                frame.Left = 0f; frame.Top = 0f;
                frame.Width = presentation.PageSetup.SlideWidth;
                frame.Height = presentation.PageSetup.SlideHeight;
                window.View.GotoSlide(index+1);
            } catch (Exception e) { LocalHost.Log(e); }
        }
        void Stop() { if (host != null) { host.Dispose(); host=null; } }
        public void OnDisconnection(ext_DisconnectMode mode, ref Array args) { Stop(); app=null; }
        public void OnBeginShutdown(ref Array args) { Stop(); }
        public void OnStartupComplete(ref Array args) {}
        public void OnAddInsUpdate(ref Array args) {}
    }
}
