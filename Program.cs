// shield: Program.cs (full rebuilt, cleaned, error-free version with VBIDE injection + late-bound macro run)
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Interop.Visio;
using VisioApp = Microsoft.Office.Interop.Visio.Application;
using VBIDE;

namespace VisioAutomation
{
    public class Program
    {
        [STAThread]
        public static void Main(string[] args)
        {
            string title = null;

            if (args != null && args.Length > 0)
            {
                title = args[0];
                if (title != null) title = title.Trim();
                if (title != null && title.Length == 0) title = null;
            }

            string vbaText;
            try
            {
                vbaText = Clipboard.GetText();
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Unable to read clipboard text. " + ex.Message);
                return;
            }

            if (vbaText == null) vbaText = "";
            vbaText = vbaText.Trim();

            if (vbaText.Length == 0)
            {
                Console.WriteLine("ERROR: Clipboard is empty. Copy your VBA Visio script to the clipboard and try again.");
                return;
            }

            VisioApp app;
            try
            {
                app = GetOrCreateVisio();
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Unable to start/connect to Visio. " + ex.Message);
                return;
            }

            app.Visible = true;

            Document doc;
            try
            {
                if (app.Documents != null && app.Documents.Count > 0)
                {
                    doc = app.ActiveDocument;
                }
                else
                {
                    if (title == null)
                    {
                        Console.WriteLine("ERROR: No Visio document is open, and no title argument was provided to create a new one.");
                        return;
                    }

                    doc = app.Documents.Add("");
                    try
                    {
                        doc.Title = title;
                    }
                    catch
                    {
                        // shield: Some Visio/interop setups may not allow setting Title; ignore and continue.
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Unable to get/create a Visio document. " + ex.Message);
                return;
            }

            try
            {
                RunVbaFromClipboard(doc, vbaText);
                Console.WriteLine("Done. VBA executed. Visio left open.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Failed executing VBA. " + ex.Message);
                return;
            }
        }

        private static VisioApp GetOrCreateVisio()
        {
            try
            {
                return (VisioApp)Marshal.GetActiveObject("Visio.Application");
            }
            catch
            {
                return new VisioApp();
            }
        }

        private static void RunVbaFromClipboard(Document doc, string vbaText)
        {
            // shield: Adds/overwrites a standard module named "ClipboardModule" and runs Sub Main.
            var vbProject = (VBProject)doc.VBProject;

            VBComponent module = null;

            foreach (VBComponent c in vbProject.VBComponents)
            {
                if (string.Equals(c.Name, "ClipboardModule", StringComparison.OrdinalIgnoreCase))
                {
                    module = c;
                    break;
                }
            }

            if (module == null)
            {
                module = vbProject.VBComponents.Add(vbext_ComponentType.vbext_ct_StdModule);
                module.Name = "ClipboardModule";
            }

            var code = module.CodeModule;

            int existingLines = code.CountOfLines;
            if (existingLines > 0)
            {
                code.DeleteLines(1, existingLines);
            }

            code.AddFromString(vbaText);

            // shield: Late-bound COM invoke for compatibility across Visio interop versions.
            InvokeCom(doc.Application, "Run", "ClipboardModule.Main");
        }

        private static void InvokeCom(object comObject, string methodName, params object[] args)
        {
            comObject.GetType().InvokeMember(
                methodName,
                System.Reflection.BindingFlags.InvokeMethod,
                null,
                comObject,
                args);
        }
    }
}

