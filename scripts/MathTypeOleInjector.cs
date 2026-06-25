using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Windows.Forms;
using ComIDataObject = System.Runtime.InteropServices.ComTypes.IDataObject;
using Word = Microsoft.Office.Interop.Word;

namespace MathTypeOleInjector
{
    [ComImport]
    [Guid("00000112-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleObject
    {
        [PreserveSig]
        int SetClientSite(IntPtr pClientSite);
        [PreserveSig]
        int GetClientSite(out IntPtr ppClientSite);
        [PreserveSig]
        int SetHostNames([MarshalAs(UnmanagedType.LPWStr)] string szContainerApp, [MarshalAs(UnmanagedType.LPWStr)] string szContainerObj);
        [PreserveSig]
        int Close(uint dwSaveOption);
        [PreserveSig]
        int SetMoniker(uint dwWhichMoniker, IntPtr pmk);
        [PreserveSig]
        int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk);
        [PreserveSig]
        int InitFromData(ComIDataObject pDataObject, int fCreation, uint dwReserved);
        [PreserveSig]
        int GetClipboardData(uint dwReserved, out ComIDataObject ppDataObject);
        [PreserveSig]
        int DoVerb(int iVerb, IntPtr lpmsg, IntPtr pActiveSite, int lindex, IntPtr hwndParent, IntPtr lprcPosRect);
        [PreserveSig]
        int EnumVerbs(out IntPtr ppEnumOleVerb);
        [PreserveSig]
        int Update();
        [PreserveSig]
        int IsUpToDate();
        [PreserveSig]
        int GetUserClassID(out Guid pClsid);
        [PreserveSig]
        int GetUserType(uint dwFormOfType, [MarshalAs(UnmanagedType.LPWStr)] out string pszUserType);
        [PreserveSig]
        int SetExtent(uint dwDrawAspect, IntPtr psizel);
        [PreserveSig]
        int GetExtent(uint dwDrawAspect, IntPtr psizel);
        [PreserveSig]
        int Advise(IntPtr pAdvSink, out uint pdwConnection);
        [PreserveSig]
        int Unadvise(uint dwConnection);
        [PreserveSig]
        int EnumAdvise(out IntPtr ppenumAdvise);
        [PreserveSig]
        int GetMiscStatus(uint dwAspect, out uint pdwStatus);
        [PreserveSig]
        int SetColorScheme(IntPtr pLogpal);
    }

    internal static class Program
    {
        private const uint GMEM_MOVEABLE = 0x0002;
        private const uint GMEM_ZEROINIT = 0x0040;
        private const uint OLECLOSE_SAVEIFDIRTY = 0;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GlobalUnlock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalFree(IntPtr hMem);

        private static int Main(string[] args)
        {
            try
            {
                var options = ParseArgs(args);
                if (options.ContainsKey("--create-docx") && options.ContainsKey("--input-file"))
                {
                    string outputPath = Path.GetFullPath(options["--create-docx"]);
                    EnsureDocxExtension(outputPath, "Output");
                    string inputPath = Path.GetFullPath(options["--input-file"]);
                    string format = options.ContainsKey("--format") ? options["--format"] : "MathML";
                    string formula = File.ReadAllText(inputPath, Encoding.UTF8);
                    CreateSmokeDocument(outputPath, formula, NormalizeFormatName(format));
                    Console.WriteLine("{\"ok\":true,\"mode\":\"create-docx\",\"output\":\"" + EscapeJson(outputPath) + "\"}");
                    return 0;
                }
                if (options.ContainsKey("--replace-docx") && options.ContainsKey("--output-docx") && options.ContainsKey("--formulas-file"))
                {
                    string inputDocx = Path.GetFullPath(options["--replace-docx"]);
                    string outputDocx = Path.GetFullPath(options["--output-docx"]);
                    EnsureDocxExtension(inputDocx, "Input");
                    EnsureDocxExtension(outputDocx, "Output");
                    if (String.Equals(inputDocx, outputDocx, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidOperationException("Output DOCX must not overwrite the input DOCX.");
                    }
                    string formulasFile = Path.GetFullPath(options["--formulas-file"]);
                    string inlineFile = options.ContainsKey("--inline-file") ? Path.GetFullPath(options["--inline-file"]) : null;
                    ReplaceResult result = ReplaceFormulasInDocument(inputDocx, outputDocx, formulasFile, inlineFile);
                    Console.WriteLine(
                        "{\"ok\":true,\"mode\":\"replace-docx\",\"replaced\":" + result.Total +
                        ",\"formulaReplaced\":" + result.FormulaReplaced +
                        ",\"inlineReplaced\":" + result.InlineReplaced +
                        ",\"output\":\"" + EscapeJson(outputDocx) + "\"}"
                    );
                    return 0;
                }
                else
                {
                    Console.Error.WriteLine(
                        "Usage: MathTypeOleInjector.exe --create-docx <output.docx> --input-file <formula.txt> [--format MathML|TeX]\n" +
                        "   or: MathTypeOleInjector.exe --replace-docx <input.docx> --output-docx <output.docx> --formulas-file <formulas.tsv> [--inline-file <inline.tsv>]"
                    );
                    return 2;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.ToString());
                return 1;
            }
        }

        private static System.Collections.Generic.Dictionary<string, string> ParseArgs(string[] args)
        {
            var result = new System.Collections.Generic.Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < args.Length; i++)
            {
                string key = args[i];
                if (!key.StartsWith("--", StringComparison.Ordinal))
                {
                    continue;
                }
                if (i + 1 < args.Length && !args[i + 1].StartsWith("--", StringComparison.Ordinal))
                {
                    result[key] = args[++i];
                }
                else
                {
                    result[key] = "true";
                }
            }
            return result;
        }

        private static string NormalizeFormatName(string format)
        {
            if (format.Equals("tex", StringComparison.OrdinalIgnoreCase) ||
                format.Equals("latex", StringComparison.OrdinalIgnoreCase))
            {
                return "TeX Input Language";
            }
            if (format.Equals("amslatex", StringComparison.OrdinalIgnoreCase) ||
                format.Equals("ams-tex", StringComparison.OrdinalIgnoreCase) ||
                format.Equals("amstex", StringComparison.OrdinalIgnoreCase))
            {
                return "AMS-LaTeX";
            }
            if (format.Equals("mathml", StringComparison.OrdinalIgnoreCase) ||
                format.Equals("mml", StringComparison.OrdinalIgnoreCase))
            {
                return "MathML";
            }
            return format;
        }

        private static void EnsureDocxExtension(string path, string label)
        {
            string extension = Path.GetExtension(path);
            if (!extension.Equals(".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException(label + " file must be a .docx file. Macro-enabled formats are not accepted.");
            }
        }

        private sealed class FormulaInstruction
        {
            public int Index { get; set; }
            public string FormatName { get; set; }
            public string Formula { get; set; }
        }

        private sealed class InlineInstruction
        {
            public string TargetText { get; set; }
            public string FormatName { get; set; }
            public string Formula { get; set; }
        }

        private sealed class ReplaceResult
        {
            public int FormulaReplaced { get; set; }
            public int InlineReplaced { get; set; }

            public int Total
            {
                get { return FormulaReplaced + InlineReplaced; }
            }
        }

        private static List<FormulaInstruction> ReadFormulaInstructions(string formulasFile)
        {
            var instructions = new List<FormulaInstruction>();
            foreach (string rawLine in File.ReadAllLines(formulasFile, Encoding.UTF8))
            {
                string line = rawLine.Trim();
                if (line.Length == 0 || line.StartsWith("#", StringComparison.Ordinal))
                {
                    continue;
                }
                string[] parts = line.Split(new[] { '\t' }, 3);
                if (parts.Length != 3)
                {
                    throw new InvalidDataException("Formula instruction must be: index<TAB>format<TAB>base64-utf8.");
                }
                byte[] formulaBytes = Convert.FromBase64String(parts[2]);
                instructions.Add(
                    new FormulaInstruction
                    {
                        Index = int.Parse(parts[0]),
                        FormatName = NormalizeFormatName(parts[1]),
                        Formula = Encoding.UTF8.GetString(formulaBytes)
                    }
                );
            }
            return instructions.OrderByDescending(current => current.Index).ToList();
        }

        private static List<InlineInstruction> ReadInlineInstructions(string inlineFile)
        {
            var instructions = new List<InlineInstruction>();
            if (String.IsNullOrWhiteSpace(inlineFile))
            {
                return instructions;
            }
            foreach (string rawLine in File.ReadAllLines(inlineFile, Encoding.UTF8))
            {
                string line = rawLine.Trim();
                if (line.Length == 0 || line.StartsWith("#", StringComparison.Ordinal))
                {
                    continue;
                }
                string[] parts = line.Split(new[] { '\t' }, 3);
                if (parts.Length != 3)
                {
                    throw new InvalidDataException("Inline instruction must be: target-text<TAB>format<TAB>base64-utf8.");
                }
                byte[] formulaBytes = Convert.FromBase64String(parts[2]);
                instructions.Add(
                    new InlineInstruction
                    {
                        TargetText = parts[0],
                        FormatName = NormalizeFormatName(parts[1]),
                        Formula = Encoding.UTF8.GetString(formulaBytes)
                    }
                );
            }
            return instructions;
        }

        private static ReplaceResult ReplaceFormulasInDocument(string inputDocx, string outputDocx, string formulasFile, string inlineFile)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputDocx));
            File.Copy(inputDocx, outputDocx, true);
            List<FormulaInstruction> instructions = ReadFormulaInstructions(formulasFile);
            List<InlineInstruction> inlineInstructions = ReadInlineInstructions(inlineFile);
            ReplaceResult result = new ReplaceResult();

            Word.Application app = null;
            Word.Document doc = null;
            try
            {
                app = new Word.Application();
                app.Visible = false;
                app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                doc = app.Documents.Open(FileName: outputDocx, ReadOnly: false, Visible: false);
                int equationCount = doc.OMaths.Count;
                foreach (FormulaInstruction instruction in instructions)
                {
                    if (instruction.Index < 0 || instruction.Index >= equationCount)
                    {
                        throw new IndexOutOfRangeException(
                            "Formula index " + instruction.Index + " is outside OMath count " + equationCount + "."
                        );
                    }
                    Word.OMath equation = doc.OMaths[instruction.Index + 1];
                    Word.Range equationRange = equation.Range;
                    int start = equationRange.Start;
                    equationRange.Delete();
                    Word.Range insertionRange = doc.Range(start, start);
                    Word.InlineShape shape = doc.InlineShapes.AddOLEObject(
                        ClassType: "Equation.DSMT4",
                        FileName: "",
                        LinkToFile: false,
                        DisplayAsIcon: false,
                        Range: insertionRange
                    );
                    ApplyFormula(shape, instruction.Formula, instruction.FormatName);
                    result.FormulaReplaced++;
                    Marshal.FinalReleaseComObject(shape);
                    Marshal.FinalReleaseComObject(insertionRange);
                    Marshal.FinalReleaseComObject(equationRange);
                    Marshal.FinalReleaseComObject(equation);
                }
                foreach (InlineInstruction instruction in inlineInstructions)
                {
                    result.InlineReplaced += ReplaceInlineText(doc, instruction);
                }
                doc.Save();
                return result;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    Marshal.FinalReleaseComObject(doc);
                }
                if (app != null)
                {
                    try { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    Marshal.FinalReleaseComObject(app);
                }
            }
        }

        private static int ReplaceInlineText(Word.Document doc, InlineInstruction instruction)
        {
            if (instruction == null || String.IsNullOrEmpty(instruction.TargetText))
            {
                return 0;
            }

            int replaced = 0;
            Word.Range searchRange = null;
            Word.Find find = null;
            try
            {
                searchRange = doc.Content;
                while (true)
                {
                    find = searchRange.Find;
                    find.ClearFormatting();
                    find.Text = instruction.TargetText;
                    find.Forward = true;
                    find.Wrap = Word.WdFindWrap.wdFindStop;
                    find.Format = false;
                    find.MatchCase = true;
                    find.MatchWholeWord = false;
                    find.MatchWildcards = false;

                    if (!find.Execute())
                    {
                        break;
                    }

                    int start = searchRange.Start;
                    searchRange.Delete();
                    Word.Range insertionRange = doc.Range(start, start);
                    Word.InlineShape shape = doc.InlineShapes.AddOLEObject(
                        ClassType: "Equation.DSMT4",
                        FileName: "",
                        LinkToFile: false,
                        DisplayAsIcon: false,
                        Range: insertionRange
                    );
                    ApplyFormula(shape, instruction.Formula, instruction.FormatName);
                    replaced++;

                    Word.Range shapeRange = shape.Range;
                    Word.Range contentRange = doc.Content;
                    int nextStart = shapeRange.End;
                    int contentEnd = contentRange.End;
                    Marshal.FinalReleaseComObject(contentRange);
                    Marshal.FinalReleaseComObject(shapeRange);
                    Marshal.FinalReleaseComObject(shape);
                    Marshal.FinalReleaseComObject(insertionRange);
                    Marshal.FinalReleaseComObject(find);
                    find = null;

                    if (nextStart >= contentEnd)
                    {
                        break;
                    }
                    searchRange.SetRange(nextStart, contentEnd);
                }
                return replaced;
            }
            finally
            {
                if (find != null)
                {
                    Marshal.FinalReleaseComObject(find);
                }
                if (searchRange != null)
                {
                    Marshal.FinalReleaseComObject(searchRange);
                }
            }
        }

        private static void CreateSmokeDocument(string outputPath, string formula, string formatName)
        {
            Word.Application app = null;
            Word.Document doc = null;
            try
            {
                app = new Word.Application();
                app.Visible = false;
                app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                doc = app.Documents.Add();
                Word.Range range = doc.Range(0, 0);
                Word.InlineShape shape = doc.InlineShapes.AddOLEObject(
                    ClassType: "Equation.DSMT4",
                    FileName: "",
                    LinkToFile: false,
                    DisplayAsIcon: false,
                    Range: range
                );

                ApplyFormula(shape, formula, formatName);
                object fileName = outputPath;
                object fileFormat = Word.WdSaveFormat.wdFormatXMLDocument;
                doc.SaveAs2(ref fileName, ref fileFormat);
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    Marshal.FinalReleaseComObject(doc);
                }
                if (app != null)
                {
                    try { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                    Marshal.FinalReleaseComObject(app);
                }
            }
        }

        private static void ApplyFormula(Word.InlineShape shape, string formula, string formatName)
        {
            Word.OLEFormat oleFormat = shape.OLEFormat;
            try
            {
                oleFormat.DoVerb(2);
                object rawOleObject = oleFormat.Object;
                ComIDataObject dataObject = rawOleObject as ComIDataObject;
                IOleObject oleObject = rawOleObject as IOleObject;
                if (dataObject == null)
                {
                    throw new InvalidOperationException("Equation.DSMT4 did not expose IDataObject.");
                }

                SetUnicodeData(dataObject, formatName, formula);
                if (oleObject != null)
                {
                    int hr = oleObject.Close(OLECLOSE_SAVEIFDIRTY);
                    if (hr < 0)
                    {
                        Marshal.ThrowExceptionForHR(hr);
                    }
                }
            }
            finally
            {
                if (oleFormat != null)
                {
                    Marshal.FinalReleaseComObject(oleFormat);
                }
            }
        }

        private static void SetUnicodeData(ComIDataObject dataObject, string formatName, string value)
        {
            byte[] bytes = Encoding.Unicode.GetBytes(value + "\0");
            IntPtr hGlobal = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, (UIntPtr)bytes.Length);
            if (hGlobal == IntPtr.Zero)
            {
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "GlobalAlloc failed.");
            }

            bool ownershipTransferred = false;
            try
            {
                IntPtr ptr = GlobalLock(hGlobal);
                if (ptr == IntPtr.Zero)
                {
                    throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "GlobalLock failed.");
                }
                try
                {
                    Marshal.Copy(bytes, 0, ptr, bytes.Length);
                }
                finally
                {
                    GlobalUnlock(hGlobal);
                }

                FORMATETC format = new FORMATETC
                {
                    cfFormat = (short)DataFormats.GetFormat(formatName).Id,
                    dwAspect = DVASPECT.DVASPECT_CONTENT,
                    lindex = -1,
                    ptd = IntPtr.Zero,
                    tymed = TYMED.TYMED_HGLOBAL
                };
                STGMEDIUM medium = new STGMEDIUM
                {
                    tymed = TYMED.TYMED_HGLOBAL,
                    unionmember = hGlobal,
                    pUnkForRelease = null
                };
                dataObject.SetData(ref format, ref medium, true);
                ownershipTransferred = true;
            }
            finally
            {
                if (!ownershipTransferred)
                {
                    GlobalFree(hGlobal);
                }
            }
        }

        private static string EscapeJson(string value)
        {
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }
}
