using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;

namespace LabelTool
{
    public static class SchemeThumbnailService
    {
        /// <summary>
        /// Renders the first data row of an already-validated scheme to a cached
        /// PNG under Config\Thumbnails.  No original Excel/template file is ever
        /// written, and the preview is purely a derived cache.
        /// </summary>
        public static bool Generate(SchemeRecord scheme, AppSettings settings, SchemeValidationResult validation, out string error)
        {
            error = "";
            if (scheme == null || settings == null) { error = "配置为空"; return false; }
            if (validation == null) validation = SchemeService.Validate(scheme, settings);
            if (!ManagerStore.IsNormalStatus(validation.Status))
            {
                error = validation.Reason ?? "方案状态异常";
                return false;
            }
            if (validation.Data == null || validation.Data.Rows.Count == 0)
            {
                error = "没有可渲染的数据行";
                return false;
            }
            string temp = Path.Combine(AppPaths.TmpDir, "thumb_" + scheme.Id + "_" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                Directory.CreateDirectory(AppPaths.TmpDir);
                Directory.CreateDirectory(ManagerStore.ThumbnailsDir);
                RowData row = validation.Data.Rows[0];
                List<TemplateField> fields = new List<TemplateField>();
                Dictionary<string, string> map = settings.GetMapping(settings.TemplatePath);
                for (int i = 0; i < validation.TemplateFields.Count; i++)
                {
                    TemplateField tf = validation.TemplateFields[i];
                    string col;
                    if (!map.TryGetValue(tf.Name, out col) || string.IsNullOrEmpty(col)) continue;
                    int ci = -1;
                    for (int c = 0; c < validation.Data.Columns.Length; c++)
                        if (string.Equals(validation.Data.Columns[c], col, StringComparison.OrdinalIgnoreCase)) { ci = c; break; }
                    if (ci < 0) continue;
                    TemplateField nf = new TemplateField();
                    nf.Name = tf.Name;
                    nf.Value = (row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
                    fields.Add(nf);
                }
                SchemeAutomation.Preview(settings.TemplatePath, settings.PrinterName ?? "", fields, temp);
                if (!File.Exists(temp)) { error = "BarTender 没有生成缩略图"; return false; }
                Bitmap small;
                using (FileStream fs = new FileStream(temp, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (Image img = Image.FromStream(fs))
                {
                    int maxW = 600, maxH = 300;
                    double scale = Math.Min(1.0, Math.Min((double)maxW / img.Width, (double)maxH / img.Height));
                    int w = Math.Max(1, (int)(img.Width * scale));
                    int h = Math.Max(1, (int)(img.Height * scale));
                    small = new Bitmap(w, h);
                    using (Graphics g = Graphics.FromImage(small))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.DrawImage(img, 0, 0, w, h);
                    }
                }
                string dest = ManagerStore.ThumbnailPath(scheme.Id);
                try
                {
                    if (File.Exists(dest)) File.Delete(dest);
                    small.Save(dest, System.Drawing.Imaging.ImageFormat.Png);
                }
                finally { small.Dispose(); }
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                AppPaths.Log("生成缩略图失败 " + scheme.Id + ": " + ex.Message);
                return false;
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }

        public static void SaveThumbnailFromImage(SchemeRecord scheme, Bitmap image)
        {
            if (scheme == null || image == null) return;
            try
            {
                Directory.CreateDirectory(ManagerStore.ThumbnailsDir);
                int maxW = 600, maxH = 300;
                double scale = Math.Min(1.0, Math.Min((double)maxW / image.Width, (double)maxH / image.Height));
                int w = Math.Max(1, (int)(image.Width * scale));
                int h = Math.Max(1, (int)(image.Height * scale));
                using (Bitmap small = new Bitmap(w, h))
                {
                    using (Graphics g = Graphics.FromImage(small))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.DrawImage(image, 0, 0, w, h);
                    }
                    string dest = ManagerStore.ThumbnailPath(scheme.Id);
                    if (File.Exists(dest)) File.Delete(dest);
                    small.Save(dest, System.Drawing.Imaging.ImageFormat.Png);
                }
            }
            catch (Exception ex) { AppPaths.Log("保存缩略图失败: " + ex.Message); }
        }
    }
}
