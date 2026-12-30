using System;
using System.IO;
using System.Reflection;

namespace LabelTool
{
    internal static class ResourceUtil
    {
        internal static Stream Open(string exactName, string suffix)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            Stream s = null;
            try { s = asm.GetManifestResourceStream(exactName); } catch { }
            if (s != null) return s;
            try
            {
                string[] names = asm.GetManifestResourceNames();
                for (int i = 0; i < names.Length; i++)
                {
                    if (names[i] != null && names[i].EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                    {
                        s = asm.GetManifestResourceStream(names[i]);
                        if (s != null) return s;
                    }
                }
            }
            catch { }
            return null;
        }
    }
}
