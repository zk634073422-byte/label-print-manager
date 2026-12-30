using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace LabelTool
{
    /// <summary>
    /// Writes the current BarTender-rendered preview as a single-page PDF.
    /// The PDF embeds the already rendered image (it never touches the source
    /// template or Excel file), which makes this suitable as a "test / proof"
    /// export for review or e-mailing.
    /// </summary>
    public static class PdfImageWriter
    {
        public static void Save(Image image, string outputPath, string templatePath)
        {
            if (image == null) throw new ArgumentNullException("image");
            byte[] jpegBytes;
            using (MemoryStream ms = new MemoryStream())
            {
                ImageCodecInfo codec = FindJpegCodec();
                if (codec != null)
                {
                    using (EncoderParameters ep = new EncoderParameters(1))
                    using (EncoderParameter quality = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 90L))
                    {
                        ep.Param[0] = quality;
                        image.Save(ms, codec, ep);
                    }
                }
                else
                {
                    image.Save(ms, ImageFormat.Jpeg);
                }
                jpegBytes = ms.ToArray();
            }

            double pageW, pageH;
            ComputePageSize(image, templatePath, out pageW, out pageH);
            NumberFormatInfo nf = NumberFormatInfo.InvariantInfo;
            string pw = pageW.ToString("0.###", nf);
            string ph = pageH.ToString("0.###", nf);
            string content = "q\n" + pw + " 0 0 " + ph + " 0 0 cm\n/Im0 Do\nQ\n";

            using (MemoryStream pdf = new MemoryStream())
            {
                List<long> offsets = new List<long>();
                WriteAscii(pdf, "%PDF-1.4\n");
                pdf.Write(new byte[] { 0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A }, 0, 6);
                StartObject(pdf, offsets);
                WriteAscii(pdf, "<< /Type /Catalog /Pages 2 0 R >>\n");
                EndObject(pdf);
                StartObject(pdf, offsets);
                WriteAscii(pdf, "<< /Type /Pages /Kids [3 0 R] /Count 1 >>\n");
                EndObject(pdf);
                StartObject(pdf, offsets);
                WriteAscii(pdf, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + pw + " " + ph + "] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>\n");
                EndObject(pdf);
                StartObject(pdf, offsets);
                WriteAscii(pdf, "<< /Type /XObject /Subtype /Image /Width " + image.Width.ToString(nf) +
                               " /Height " + image.Height.ToString(nf) +
                               " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length " +
                               jpegBytes.Length.ToString(nf) + " >>\nstream\n");
                pdf.Write(jpegBytes, 0, jpegBytes.Length);
                WriteAscii(pdf, "\nendstream\n");
                EndObject(pdf);
                byte[] contentBytes = Encoding.ASCII.GetBytes(content);
                StartObject(pdf, offsets);
                WriteAscii(pdf, "<< /Length " + contentBytes.Length.ToString(nf) + " >>\nstream\n");
                pdf.Write(contentBytes, 0, contentBytes.Length);
                WriteAscii(pdf, "endstream\n");
                EndObject(pdf);
                long xref = pdf.Position;
                WriteAscii(pdf, "xref\n0 " + (offsets.Count + 1).ToString(nf) + "\n");
                WriteAscii(pdf, "0000000000 65535 f \n");
                for (int i = 0; i < offsets.Count; i++)
                    WriteAscii(pdf, offsets[i].ToString("0000000000", nf) + " 00000 n \n");
                WriteAscii(pdf, "trailer\n<< /Size " + (offsets.Count + 1).ToString(nf) +
                               " /Root 1 0 R >>\nstartxref\n" + xref.ToString(nf) + "\n%%EOF\n");
                string dir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                File.WriteAllBytes(outputPath, pdf.ToArray());
            }
        }

        private static void ComputePageSize(Image image, string templatePath, out double pageW, out double pageH)
        {
            double mmW = 0, mmH = 0;
            string name = Path.GetFileNameWithoutExtension(templatePath ?? "");
            Match m = Regex.Match(name, @"(?<!\d)(\d{2,4})\s*[xX×]\s*(\d{2,4})(?!\d)");
            if (m.Success)
            {
                double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out mmW);
                double.TryParse(m.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out mmH);
            }
            if (mmW > 0 && mmH > 0)
            {
                double wpt = mmW * 72.0 / 25.4;
                double hpt = mmH * 72.0 / 25.4;
                if (image.Width >= image.Height)
                {
                    pageW = Math.Max(wpt, hpt);
                    pageH = Math.Min(wpt, hpt);
                }
                else
                {
                    pageW = Math.Min(wpt, hpt);
                    pageH = Math.Max(wpt, hpt);
                }
                return;
            }
            // No parseable size in the template name: use a comfortably sized
            // page with the same aspect ratio as the rendered label.
            double aspect = image.Width / (double)Math.Max(1, image.Height);
            if (aspect >= 1) { pageW = 720; pageH = 720 / aspect; }
            else { pageH = 720; pageW = 720 * aspect; }
        }

        private static ImageCodecInfo FindJpegCodec()
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
            for (int i = 0; i < codecs.Length; i++)
                if (codecs[i].FormatID == ImageFormat.Jpeg.Guid) return codecs[i];
            return null;
        }

        private static void WriteAscii(Stream s, string text)
        {
            byte[] b = Encoding.ASCII.GetBytes(text);
            s.Write(b, 0, b.Length);
        }

        private static void StartObject(Stream s, List<long> offsets)
        {
            offsets.Add(s.Position);
            WriteAscii(s, (offsets.Count).ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
        }

        private static void EndObject(Stream s)
        {
            WriteAscii(s, "endobj\n");
        }
    }
}
