using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace LabelTool
{
    public static class AppIcon
    {
        private static Icon _icon;

        public static Icon Get()
        {
            if (_icon != null) return _icon;
            try
            {
                using (Stream s = ResourceUtil.Open("LabelTool.AppIcon.ico", ".AppIcon.ico"))
                {
                    if (s != null)
                    {
                        _icon = new Icon(s);
                        return _icon;
                    }
                }
            }
            catch { }
            try { _icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { }
            return _icon;
        }
    }
}
