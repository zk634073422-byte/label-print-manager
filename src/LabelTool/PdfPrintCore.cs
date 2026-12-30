using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfiumViewer;

namespace LabelTool
{
    public class PdfLayout
    {
        public float PaperW = 106f;
        public float PaperH = 40f;
        public float LabelW = 50f;
        public float LabelH = 38f;
        public float GapX = 3f;
        public float GapY = 3f;
        public float MarginLeft = 1f;
        public float MarginTop = 1f;
        public float OffsetX = 0f;
        public float OffsetY = 0f;
        public float Scale = 100f;
        public int ScaleMode = 0; // 0 = fit inside label cell, 1 = percentage
        public int Cols = 2;
        public int Rows = 1;
        public int Rotation = 0;
        public int Dpi = 150;
        public int RangeMode = 0;
        public int RangeFrom = 1;
        public int RangeTo = 1;
        public int StartPage = 1;
        public int SkipSlots = 0;
        public int Copies = 1;
        public bool Alternate = false;
        public string Groups = "";
        public string Printer = "";
        public string PdfPath = "";
    }

    public class PdfSheetSlot
    {
        public int SourcePage;
        public int Column;
        public int Row;
    }

    public class PdfSheetPlan
    {
        public List<PdfSheetSlot> Slots = new List<PdfSheetSlot>();
        public string GroupName = "";
    }

    public class PdfPlan
    {
        public List<PdfSheetPlan> Sheets = new List<PdfSheetPlan>();
        public int SourcePages;
        public int GroupCount;
        public int SkipSlots;
    }

    public static class PdfPlanBuilder
    {
        private class Group
        {
            public string Name;
            public List<int> Pages = new List<int>();
        }

        public static PdfPlan Build(int pageCount, PdfLayout layout, string groupsText)
        {
            PdfPlan plan = new PdfPlan();
            if (pageCount <= 0 || layout == null) return plan;
            int start = Math.Max(1, Math.Min(pageCount, layout.StartPage <= 0 ? 1 : layout.StartPage));
            plan.SkipSlots = Math.Max(0, layout.SkipSlots);
            plan.SourcePages = pageCount - start + 1;
            List<Group> groups = new List<Group>();
            bool[] used = new bool[pageCount + 1];
            string text = groupsText ?? "";
            if (text.Trim().Length > 0)
            {
                string[] lines = text.Replace(";", "\n").Replace("；", "\n").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                int gi = 0;
                for (int li = 0; li < lines.Length; li++)
                {
                    string line = lines[li].Trim();
                    if (line.Length == 0) continue;
                    gi++;
                    string name = Localization.Format("pdf.group_default", gi);
                    string rangePart = line;
                    int sep = line.IndexOf(':');
                    if (sep < 0) sep = line.IndexOf('=');
                    if (sep < 0) sep = line.IndexOf('：');
                    if (sep >= 0)
                    {
                        string n = line.Substring(0, sep).Trim();
                        if (n.Length > 0) name = n;
                        rangePart = line.Substring(sep + 1).Trim();
                    }
                    Group g = new Group();
                    g.Name = name;
                    string[] parts = rangePart.Split(new char[] { ',', '，' }, StringSplitOptions.RemoveEmptyEntries);
                    for (int pi = 0; pi < parts.Length; pi++)
                    {
                        string part = parts[pi].Trim();
                        if (part.Length == 0) continue;
                        int a, b;
                        int dash = part.IndexOf('-');
                        if (dash < 0)
                        {
                            if (!int.TryParse(part, out a)) continue;
                            b = a;
                        }
                        else
                        {
                            if (!int.TryParse(part.Substring(0, dash).Trim(), out a)) continue;
                            if (!int.TryParse(part.Substring(dash + 1).Trim(), out b)) continue;
                        }
                        if (a > b) { int t = a; a = b; b = t; }
                        if (a < start) a = start;
                        if (b > pageCount) b = pageCount;
                        for (int p = a; p <= b; p++)
                        {
                            if (p < start || p > pageCount || used[p]) continue;
                            used[p] = true;
                            g.Pages.Add(p);
                        }
                    }
                    if (g.Pages.Count > 0) groups.Add(g);
                }
                Group other = new Group();
                other.Name = Localization.T("pdf.group_other");
                for (int p = start; p <= pageCount; p++)
                {
                    if (!used[p]) other.Pages.Add(p);
                }
                if (other.Pages.Count > 0) groups.Add(other);
            }
            else
            {
                Group g = new Group();
                g.Name = Localization.T("pdf.group_all");
                for (int p = start; p <= pageCount; p++) g.Pages.Add(p);
                groups.Add(g);
            }
            plan.GroupCount = groups.Count;
            int cols = Math.Max(1, layout.Cols);
            int rows = Math.Max(1, layout.Rows);
            int per = cols * rows;
            bool firstGroup = true;
            for (int gi = 0; gi < groups.Count; gi++)
            {
                Group g = groups[gi];
                PdfSheetPlan sheet = new PdfSheetPlan();
                sheet.GroupName = g.Name;
                plan.Sheets.Add(sheet);
                int pos = firstGroup ? Math.Max(0, layout.SkipSlots) : 0;
                while (pos >= per)
                {
                    sheet = new PdfSheetPlan();
                    sheet.GroupName = g.Name;
                    plan.Sheets.Add(sheet);
                    pos -= per;
                }
                for (int pi = 0; pi < g.Pages.Count; pi++)
                {
                    if (pos >= per)
                    {
                        sheet = new PdfSheetPlan();
                        sheet.GroupName = g.Name;
                        plan.Sheets.Add(sheet);
                        pos = 0;
                    }
                    int row = pos / cols;
                    int idx = pos % cols;
                    int col = (layout.Alternate && (row % 2 == 1)) ? (cols - 1 - idx) : idx;
                    PdfSheetSlot slot = new PdfSheetSlot();
                    slot.SourcePage = g.Pages[pi];
                    slot.Column = col;
                    slot.Row = row;
                    sheet.Slots.Add(slot);
                    pos++;
                }
                firstGroup = false;
            }
            return plan;
        }

        public static int[] SelectSheets(PdfPlan plan, int rangeMode, int currentSheet, int from, int to)
        {
            List<int> list = new List<int>();
            if (plan == null || plan.Sheets.Count == 0) return list.ToArray();
            int total = plan.Sheets.Count;
            if (rangeMode == 1)
            {
                int i = Math.Max(1, Math.Min(total, currentSheet));
                list.Add(i - 1);
            }
            else if (rangeMode == 2)
            {
                int a = Math.Max(1, Math.Min(total, Math.Min(from, to)));
                int b = Math.Max(1, Math.Min(total, Math.Max(from, to)));
                for (int i = a; i <= b; i++) list.Add(i - 1);
            }
            else
            {
                for (int i = 0; i < total; i++) list.Add(i);
            }
            return list.ToArray();
        }
    }

    public static class PdfImposeRenderer
    {
        public static Bitmap RenderSheet(PdfiumViewer.PdfDocument pdf, PdfLayout layout, PdfPlan plan, int sheetIndex, float dpi)
        {
            int wpx = Math.Max(1, (int)Math.Round(layout.PaperW / 25.4f * dpi));
            int hpx = Math.Max(1, (int)Math.Round(layout.PaperH / 25.4f * dpi));
            Bitmap bmp = new Bitmap(wpx, hpx, PixelFormat.Format24bppRgb);
            bmp.SetResolution(dpi, dpi);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                // The preview shows the paper as light grey and every label cell
                // as white, so the operator can see exactly where each label sits
                // and how wide the gaps are.  Printing never uses this bitmap: it
                // goes through the vector PDF exporter instead.
                g.Clear(Color.FromArgb(0xF6, 0xF6, 0xF6));
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.SmoothingMode = SmoothingMode.HighQuality;
                float cellW = layout.LabelW / 25.4f * dpi;
                float cellH = layout.LabelH / 25.4f * dpi;
                int cols = Math.Max(1, layout.Cols);
                int rows = Math.Max(1, layout.Rows);
                RectangleF[] cells = new RectangleF[cols * rows];
                bool[] filled = new bool[cols * rows];
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        float cx = (layout.MarginLeft + layout.OffsetX + c * (layout.LabelW + layout.GapX)) / 25.4f * dpi;
                        float cy = (layout.MarginTop + layout.OffsetY + r * (layout.LabelH + layout.GapY)) / 25.4f * dpi;
                        cells[r * cols + c] = new RectangleF(cx, cy, cellW, cellH);
                    }
                }
                PdfSheetPlan sheet = (plan == null || sheetIndex < 0 || sheetIndex >= plan.Sheets.Count)
                    ? new PdfSheetPlan()
                    : plan.Sheets[sheetIndex];
                for (int i = 0; i < sheet.Slots.Count; i++)
                {
                    PdfSheetSlot s0 = sheet.Slots[i];
                    int idx0 = s0.Row * cols + s0.Column;
                    if (idx0 >= 0 && idx0 < filled.Length) filled[idx0] = true;
                }
                using (SolidBrush white = new SolidBrush(Color.White))
                {
                    for (int i = 0; i < cells.Length; i++)
                    {
                        // Only slots that really carry a label become white; an
                        // unused slot keeps the paper colour, so the operator can
                        // see how many positions are still free on this sheet.
                        if (!filled[i]) continue;
                        g.FillRectangle(white, cells[i]);
                    }
                }
                // No outlines are drawn: the paper is a very light grey and each
                // occupied label cell stays plain white, so the edges come from
                // the colour difference alone.
                if (plan == null || sheetIndex < 0 || sheetIndex >= plan.Sheets.Count) return bmp;
                for (int i = 0; i < sheet.Slots.Count; i++)
                {
                    PdfSheetSlot slot = sheet.Slots[i];
                    int page = slot.SourcePage - 1;
                    if (page < 0 || page >= pdf.PageCount) continue;
                    float sx = (layout.MarginLeft + layout.OffsetX + slot.Column * (layout.LabelW + layout.GapX)) / 25.4f * dpi;
                    float sy = (layout.MarginTop + layout.OffsetY + slot.Row * (layout.LabelH + layout.GapY)) / 25.4f * dpi;
                    float sw = cellW;
                    float sh = cellH;
                    SizeF ps = pdf.PageSizes[page];
                    int rw = Math.Max(1, (int)Math.Round(ps.Width / 72f * dpi));
                    int rh = Math.Max(1, (int)Math.Round(ps.Height / 72f * dpi));
                    Image img = null;
                    Bitmap rotated = null;
                    try
                    {
                        img = pdf.Render(page, rw, rh, dpi, dpi, PdfRenderFlags.ForPrinting | PdfRenderFlags.Annotations);
                        if (img == null) continue;
                        int rot = ((layout.Rotation % 360) + 360) % 360;
                        Image drawImg = img;
                        if (rot != 0)
                        {
                            rotated = RotateBitmap(img, rot);
                            drawImg = rotated;
                        }
                        float factor;
                        if (layout.ScaleMode == 1)
                        {
                            factor = layout.Scale <= 0 ? 1f : layout.Scale / 100f;
                        }
                        else
                        {
                            int rotNow = ((layout.Rotation % 360) + 360) % 360;
                            float drawW = (rotNow == 90 || rotNow == 270) ? drawImg.Height : drawImg.Width;
                            float drawH = (rotNow == 90 || rotNow == 270) ? drawImg.Width : drawImg.Height;
                            factor = Math.Min(sw / Math.Max(1f, drawW), sh / Math.Max(1f, drawH));
                        }
                        float dw = (drawImg.Width / dpi * 25.4f) * factor / 25.4f * dpi;
                        float dh = (drawImg.Height / dpi * 25.4f) * factor / 25.4f * dpi;
                        float dx = sx + (sw - dw) / 2f;
                        float dy = sy + (sh - dh) / 2f;
                        GraphicsState state = g.Save();
                        g.SetClip(new RectangleF(sx, sy, sw, sh));
                        g.DrawImage(drawImg, dx, dy, dw, dh);
                        g.Restore(state);
                    }
                    finally
                    {
                        if (rotated != null) rotated.Dispose();
                        if (img != null) img.Dispose();
                    }
                }
            }
            return bmp;
        }

        private static Bitmap RotateBitmap(Image src, int angle)
        {
            int w = src.Width, h = src.Height;
            bool swap = angle == 90 || angle == 270;
            Bitmap dst = new Bitmap(swap ? h : w, swap ? w : h, PixelFormat.Format24bppRgb);
            dst.SetResolution(src.HorizontalResolution, src.VerticalResolution);
            using (Graphics g = Graphics.FromImage(dst))
            {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.TranslateTransform(dst.Width / 2f, dst.Height / 2f);
                g.RotateTransform(angle);
                g.TranslateTransform(-w / 2f, -h / 2f);
                g.DrawImage(src, 0f, 0f, w, h);
            }
            return dst;
        }
    }

    public static class PdfImposeExporter
    {
        public static void Export(string sourcePdf, PdfLayout layout, PdfPlan plan, int[] sheetIndices, string outputPdf)
        {
            // PDFsharp's XPdfForm imports each source page as a Form XObject.
            // DrawImage of that form writes vector text/curves into the output
            // PDF; the source page is never converted to a bitmap.
            using (PdfSharp.Pdf.PdfDocument outDoc = new PdfSharp.Pdf.PdfDocument())
            {
                outDoc.Info.Title = "PDF Imposition";
                XPdfForm form = XPdfForm.FromFile(sourcePdf);
                try
                {
                    for (int si = 0; si < sheetIndices.Length; si++)
                    {
                        int sheetIndex = sheetIndices[si];
                        if (plan == null || sheetIndex < 0 || sheetIndex >= plan.Sheets.Count) continue;
                        PdfPage outPage = outDoc.AddPage();
                        outPage.Width = XUnit.FromMillimeter(layout.PaperW);
                        outPage.Height = XUnit.FromMillimeter(layout.PaperH);
                        using (XGraphics gfx = XGraphics.FromPdfPage(outPage))
                        {
                            PdfSheetPlan sheet = plan.Sheets[sheetIndex];
                            for (int i = 0; i < sheet.Slots.Count; i++)
                            {
                                PdfSheetSlot slot = sheet.Slots[i];
                                int page = slot.SourcePage;
                                if (page < 1 || page > form.PageCount) continue;
                                form.PageNumber = page;
                                float cellXmm = layout.MarginLeft + layout.OffsetX + slot.Column * (layout.LabelW + layout.GapX);
                                float cellYmm = layout.MarginTop + layout.OffsetY + slot.Row * (layout.LabelH + layout.GapY);
                                double cellX = cellXmm * 72.0 / 25.4;
                                double cellY = cellYmm * 72.0 / 25.4;
                                double cellW = layout.LabelW * 72.0 / 25.4;
                                double cellH = layout.LabelH * 72.0 / 25.4;
                                double srcW = form.PointWidth;
                                double srcH = form.PointHeight;
                                if (srcW <= 0 || srcH <= 0) continue;
                                bool swap = IsSwap(layout.Rotation);
                                double fitW = swap ? srcH : srcW;
                                double fitH = swap ? srcW : srcH;
                                double factor;
                                if (layout.ScaleMode == 1)
                                {
                                    factor = layout.Scale <= 0 ? 1.0 : layout.Scale / 100.0;
                                }
                                else
                                {
                                    factor = Math.Min(cellW / Math.Max(1.0, fitW), cellH / Math.Max(1.0, fitH));
                                }
                                double drawW = srcW * factor;
                                double drawH = srcH * factor;
                                XGraphicsState state = gfx.Save();
                                gfx.IntersectClip(new XRect(cellX, cellY, cellW, cellH));
                                gfx.TranslateTransform(cellX + cellW / 2.0, cellY + cellH / 2.0);
                                if (layout.Rotation != 0) gfx.RotateTransform(layout.Rotation);
                                gfx.DrawImage(form, -drawW / 2.0, -drawH / 2.0, drawW, drawH);
                                gfx.Restore(state);
                            }
                        }
                    }
                }
                finally
                {
                    try { form.Dispose(); } catch { }
                }
                outDoc.Save(outputPdf);
            }
        }

        private static bool IsSwap(int rotation)
        {
            int r = ((rotation % 360) + 360) % 360;
            return r == 90 || r == 270;
        }

    }

    /// <summary>
    /// Prints the imposed vector PDF through an installed PDF viewer that
    /// supports command line printing.  No bitmap is created for the printer;
    /// the PDF reader keeps the page content vector and the printer driver
    /// rasterizes at its native resolution.
    /// </summary>
    public static class PdfPrintLauncher
    {
        public static string FindViewer(out string kind)
        {
            kind = "";
            string[] names = new string[] { "Acrobat.exe", "AcroRd32.exe", "FoxitPDFReader.exe", "FoxitReader.exe", "SumatraPDF.exe" };
            foreach (string name in names)
            {
                string path = FindAppPath(name);
                if (path.Length > 0) { kind = name; return path; }
            }
            string[] roots = new string[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
            };
            string[] relatives = new string[]
            {
                @"Adobe\Acrobat 11.0\Acrobat\Acrobat.exe",
                @"Adobe\Acrobat 11.0\Acrobat\AcroRd32.exe",
                @"Adobe\Acrobat DC\Acrobat\Acrobat.exe",
                @"Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
                @"Adobe\Acrobat Reader\Reader\AcroRd32.exe",
                @"Foxit Software\Foxit PDF Reader\FoxitPDFReader.exe",
                @"Foxit Software\Foxit Reader\FoxitReader.exe",
                @"SumatraPDF\SumatraPDF.exe"
            };
            foreach (string root in roots)
            {
                if (string.IsNullOrEmpty(root)) continue;
                foreach (string rel in relatives)
                {
                    string p = Path.Combine(root, rel);
                    if (File.Exists(p)) { kind = Path.GetFileName(p); return p; }
                }
            }
            return "";
        }

        private static string FindAppPath(string exeName)
        {
            string[] keys = new string[]
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" + exeName,
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\" + exeName
            };
            foreach (string key in keys)
            {
                try
                {
                    using (RegistryKey k = Registry.LocalMachine.OpenSubKey(key))
                    {
                        if (k != null)
                        {
                            string v = Convert.ToString(k.GetValue(""));
                            v = (v ?? "").Trim().Trim('"');
                            if (v.Length > 0 && File.Exists(v)) return v;
                        }
                    }
                }
                catch { }
            }
            return "";
        }

        public static bool Print(string pdfPath, string printer, out string error)
        {
            error = "";
            if (string.IsNullOrEmpty(pdfPath) || !File.Exists(pdfPath)) { error = "PDF file missing"; return false; }
            if (string.IsNullOrEmpty(printer)) { error = "Printer is empty"; return false; }
            string kind;
            string exe = FindViewer(out kind);
            if (exe.Length == 0)
            {
                error = Localization.T("pdf.no_pdf_viewer");
                return false;
            }
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = exe;
                if (string.Equals(kind, "SumatraPDF.exe", StringComparison.OrdinalIgnoreCase))
                {
                    psi.Arguments = "-print-to \"" + printer + "\" -silent -exit-when-done \"" + pdfPath + "\"";
                }
                else
                {
                    psi.Arguments = "/t \"" + pdfPath + "\" \"" + printer + "\"";
                }
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                using (System.Diagnostics.Process process = System.Diagnostics.Process.Start(psi))
                {
                    if (process == null) { error = Localization.T("pdf.print_process_failed"); return false; }
                    if (!process.WaitForExit(240000))
                    {
                        error = Localization.T("pdf.print_timeout");
                        return false;
                    }
                    if (process.ExitCode != 0)
                    {
                        error = Localization.Format("pdf.print_process_failed_code", process.ExitCode);
                        return false;
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }

    public static class PdfPrinterProperties
    {
        [DllImport("winspool.drv", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern bool OpenPrinter(string pPrinterName, out IntPtr phPrinter, IntPtr pDefault);

        [DllImport("winspool.drv", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern bool ClosePrinter(IntPtr hPrinter);

        [DllImport("winspool.drv", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern int DocumentProperties(IntPtr hwnd, IntPtr hPrinter, string pDeviceName,
            IntPtr pDevModeOutput, IntPtr pDevModeInput, int fMode);

        public static void Show(IntPtr owner, string printerName)
        {
            if (string.IsNullOrEmpty(printerName)) return;
            IntPtr hPrinter;
            if (!OpenPrinter(printerName, out hPrinter, IntPtr.Zero))
                throw new Win32Exception(Marshal.GetLastWin32Error());
            try
            {
                int size = DocumentProperties(IntPtr.Zero, hPrinter, printerName, IntPtr.Zero, IntPtr.Zero, 0);
                if (size <= 0) throw new Win32Exception(Marshal.GetLastWin32Error());
                IntPtr mem = Marshal.AllocHGlobal(size);
                try
                {
                    const int DM_OUT_BUFFER = 2;
                    const int DM_IN_PROMPT = 4;
                    const int DM_IN_BUFFER = 8;
                    int r = DocumentProperties(IntPtr.Zero, hPrinter, printerName, mem, IntPtr.Zero, DM_OUT_BUFFER);
                    if (r < 0) throw new Win32Exception(Marshal.GetLastWin32Error());
                    r = DocumentProperties(owner, hPrinter, printerName, mem, mem, DM_IN_PROMPT | DM_IN_BUFFER | DM_OUT_BUFFER);
                    if (r < 0) throw new Win32Exception(Marshal.GetLastWin32Error());
                }
                finally { Marshal.FreeHGlobal(mem); }
            }
            finally { ClosePrinter(hPrinter); }
        }
    }
}
