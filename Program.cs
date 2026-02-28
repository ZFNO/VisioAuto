using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Interop.Visio;
using VisioApp = Microsoft.Office.Interop.Visio.Application;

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

            string scriptText;
            try
            {
                scriptText = Clipboard.GetText();
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Unable to read clipboard text. " + ex.Message);
                return;
            }

            if (scriptText == null) scriptText = "";
            scriptText = scriptText.Trim();

            if (scriptText.Length == 0)
            {
                Console.WriteLine("ERROR: Clipboard is empty. Copy your Visio chart script to the clipboard and try again.");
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

            Document doc = null;
            Page page = null;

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

                page = app.ActivePage ?? (doc.Pages.Count > 0 ? doc.Pages[1] : doc.Pages.Add());
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Unable to get/create document/page. " + ex.Message);
                return;
            }

            Document stencil = null;
            try
            {
                stencil = app.Documents.OpenEx(
                    "BASFLO_U.VSSX",
                    (short)(VisOpenSaveArgs.visOpenDocked | VisOpenSaveArgs.visOpenRO));
            }
            catch
            {
                // shield: Fallback to the built-in "Basic Flowchart Shapes" stencil if BASFLO_U.VSSX isn't found.
                try
                {
                    stencil = app.Documents.AddEx(
                        "Basic Flowchart Shapes.vssx",
                        VisMeasurementSystem.visMSUS,
                        (short)VisOpenSaveArgs.visOpenDocked);
                }
                catch (Exception ex2)
                {
                    Console.WriteLine("ERROR: Could not open a Basic Flowchart stencil. " + ex2.Message);
                    return;
                }
            }

            Master startEndMaster;
            Master processMaster;
            object dynamicConnector;

            try
            {
                startEndMaster = stencil.Masters["Start/End"];
                processMaster = stencil.Masters["Process"];
                dynamicConnector = app.ConnectorToolDataObject;
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Could not access required masters/connectors. " + ex.Message);
                return;
            }

            try
            {
                BuildFromClipboardScript(page, scriptText, startEndMaster, processMaster, dynamicConnector);
                Console.WriteLine("Done. Chart created in the active document. Visio left open.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: Failed while building the chart. " + ex.Message);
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

        private static void BuildFromClipboardScript(
            Page page,
            string scriptText,
            Master startEndMaster,
            Master processMaster,
            object dynamicConnector)
        {
            var lines = scriptText.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');

            double startX = 2.0;
            double startY = 10.0;
            double colStep = 4.0;
            double rowStep = 2.0;

            double x = startX;

            foreach (var raw in lines)
            {
                var line = raw.Trim();
                if (line.Length == 0) continue;

                var tokens = ParseChain(line);
                if (tokens.Count == 0) continue;

                double y = startY;
                Shape prev = null;

                foreach (var label in tokens)
                {
                    Master masterToUse = processMaster;

                    if (IsStartOrEnd(label))
                        masterToUse = startEndMaster;

                    Shape shape = page.Drop(masterToUse, x, y);
                    shape.Text = label;

                    if (prev != null)
                    {
                        Shape connector = page.Drop(dynamicConnector, 0, 0);
                        connector.CellsU["BeginX"].GlueTo(prev.CellsU["PinX"]);
                        connector.CellsU["EndX"].GlueTo(shape.CellsU["PinX"]);
                    }

                    prev = shape;
                    y -= rowStep;
                }

                x += colStep;
            }
        }

        private static List<string> ParseChain(string line)
        {
            var parts = line.Split(new[] { "->" }, StringSplitOptions.RemoveEmptyEntries);
            var tokens = new List<string>();

            foreach (var p in parts)
            {
                var t = p.Trim();
                if (t.Length > 0) tokens.Add(t);
            }

            return tokens;
        }

        private static bool IsStartOrEnd(string label)
        {
            var v = label.Trim().ToLowerInvariant();
            return v == "start" || v == "end";
        }
    }
}
