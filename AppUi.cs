using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows.Forms;

namespace PPTAddinCommon
{
    /// <summary>
    /// VSTO 版与便携版共用的轻量 iOS 风格 UI 组件。
    /// 仅使用 net462 / WinForms 原生能力，避免额外依赖。
    /// </summary>
    internal static class AppIcon
    {
        private static Icon _cached;

        /// <summary>
        /// 统一使用项目 B1 图标（icon.ico）。优先读取程序集内嵌副本，
        /// 其次读取安装目录下的 ico.ico / icon.ico，最后回退系统图标。
        /// </summary>
        public static Icon Load()
        {
            if (_cached != null) return _cached;
            try
            {
                var asm = typeof(AppIcon).Assembly;
                var stream = asm.GetManifestResourceStream("PPTAddin.icon.ico");
                if (stream != null)
                {
                    _cached = new Icon(stream);
                    return _cached;
                }
            }
            catch { }

            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            foreach (string name in new[] { "ico.ico", "icon.ico" })
            {
                try
                {
                    string path = Path.Combine(baseDir, name);
                    if (File.Exists(path))
                    {
                        _cached = new Icon(path);
                        return _cached;
                    }
                }
                catch { }
            }
            _cached = SystemIcons.Application;
            return _cached;
        }

        public static void ApplyTo(Form form)
        {
            if (form == null || form.IsDisposed) return;
            try { form.Icon = Load(); form.ShowIcon = true; }
            catch { }
        }
    }

    internal static class IosTheme
    {
        public static readonly Color Background = Color.FromArgb(242, 242, 247);
        public static readonly Color Card = Color.White;
        public static readonly Color Accent = Color.FromArgb(0, 122, 255);
        public static readonly Color AccentPressed = Color.FromArgb(0, 96, 208);
        public static readonly Color Text = Color.FromArgb(28, 28, 30);
        public static readonly Color Secondary = Color.FromArgb(118, 118, 128);
        public static readonly Color Separator = Color.FromArgb(220, 220, 226);

        public static Font UiFont(float size = 9F, FontStyle style = FontStyle.Regular)
        {
            return new Font("微软雅黑", size, style, GraphicsUnit.Point, (byte)134);
        }

        public static void StyleForm(Form form)
        {
            if (form == null || form.IsDisposed) return;
            form.BackColor = Background;
            form.Font = UiFont();
            AppIcon.ApplyTo(form);
        }

        public static void StyleLabel(Label label, bool secondary = false)
        {
            if (label == null) return;
            label.ForeColor = secondary ? Secondary : Text;
            label.Font = UiFont(9F);
        }

        public static void StyleTextBox(TextBoxBase box)
        {
            if (box == null) return;
            box.BorderStyle = BorderStyle.FixedSingle;
            box.BackColor = Color.White;
            box.ForeColor = Text;
            box.Font = UiFont(10F);
        }

        /// <summary>给设计器生成的普通 Button 套用 iOS 外观（保持原字段类型不变）。</summary>
        public static void StyleButton(Button button, bool primary = false)
        {
            if (button == null) return;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 0;
            button.Cursor = Cursors.Hand;
            button.Font = UiFont(9F);
            button.Padding = new Padding(4, 2, 4, 2);
            button.BackColor = primary ? Accent : Color.White;
            button.ForeColor = primary ? Color.White : Accent;
            button.Tag = "ios-button:" + (primary ? "1" : "0");
            button.MouseEnter -= ButtonHoverIn;
            button.MouseLeave -= ButtonHoverOut;
            button.MouseEnter += ButtonHoverIn;
            button.MouseLeave += ButtonHoverOut;
            ApplyRound(button, 10);
            button.Resize -= ButtonResized;
            button.Resize += ButtonResized;
        }

        private static void ButtonHoverIn(object sender, EventArgs e)
        {
            var b = sender as Button;
            if (b == null) return;
            bool primary = string.Equals(b.Tag as string, "ios-button:1", StringComparison.Ordinal);
            b.BackColor = primary ? AccentPressed : Color.FromArgb(240, 245, 255);
        }

        private static void ButtonHoverOut(object sender, EventArgs e)
        {
            var b = sender as Button;
            if (b == null) return;
            bool primary = string.Equals(b.Tag as string, "ios-button:1", StringComparison.Ordinal);
            b.BackColor = primary ? Accent : Color.White;
        }

        private static void ButtonResized(object sender, EventArgs e)
        {
            ApplyRound(sender as Control, 10);
        }

        // 上次应用圆角时的控件尺寸；尺寸未变时跳过 Region 重建（拖动侧栏宽度时高频触发）。
        // ConditionalWeakTable 的 TValue 必须是引用类型，故用轻量包装类存 Size。
        private sealed class RoundSizeHolder { public Size Size; }
        private static readonly ConditionalWeakTable<Control, RoundSizeHolder> RoundSizes =
            new ConditionalWeakTable<Control, RoundSizeHolder>();

        public static void ApplyRound(Control control, int radius)
        {
            if (control == null) return;
            try
            {
                int w = Math.Max(1, control.Width), h = Math.Max(1, control.Height);
                var size = new Size(w, h);
                RoundSizeHolder last;
                if (RoundSizes.TryGetValue(control, out last) && last.Size == size) return;
                RoundSizes.Remove(control);
                RoundSizes.Add(control, new RoundSizeHolder { Size = size });

                int r = Math.Min(radius, Math.Min(w, h) / 2);
                using (var path = new System.Drawing.Drawing2D.GraphicsPath())
                {
                    path.AddArc(0, 0, r, r, 180, 90);
                    path.AddArc(w - r, 0, r, r, 270, 90);
                    path.AddArc(w - r, h - r, r, r, 0, 90);
                    path.AddArc(0, h - r, r, r, 90, 90);
                    path.CloseFigure();
                    var region = new Region(path);
                    if (control.Region != null && control.Region != region) control.Region.Dispose();
                    control.Region = region;
                }
            }
            catch { }
        }
    }

    /// <summary>iOS 风格圆角卡片容器。</summary>
    internal class IosCard : Panel
    {
        private int _radius = 12;
        private Size _lastRegionSize;

        public IosCard()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = IosTheme.Card;
            ForeColor = IosTheme.Text;
            Margin = Padding.Empty;
            Padding = new Padding(12, 10, 12, 12);
        }

        public int Radius
        {
            get { return _radius; }
            set { _radius = Math.Max(2, value); _lastRegionSize = Size.Empty; ApplyRegion(); }
        }

        protected override void OnResize(EventArgs eventargs)
        {
            base.OnResize(eventargs);
            ApplyRegion();
        }

        private void ApplyRegion()
        {
            try
            {
                int w = Math.Max(1, Width), h = Math.Max(1, Height);
                var size = new Size(w, h);
                if (_lastRegionSize == size) return;
                _lastRegionSize = size;
                int r = Math.Min(_radius, Math.Min(w, h) / 2);
                using (var path = new GraphicsPath())
                {
                    path.AddArc(0, 0, r, r, 180, 90);
                    path.AddArc(w - r, 0, r, r, 270, 90);
                    path.AddArc(w - r, h - r, r, r, 0, 90);
                    path.AddArc(0, h - r, r, r, 90, 90);
                    path.CloseFigure();
                    var region = new Region(path);
                    if (Region != null && Region != region) Region.Dispose();
                    Region = region;
                }
            }
            catch { }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var pen = new Pen(IosTheme.Separator))
                e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && Region != null) Region.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>iOS 风格圆角按钮；文字过长时由调用方按测量结果加高，按钮本身不裁剪文字。</summary>
    internal class IosButton : Button
    {
        private bool _primary;
        private Color _baseColor;
        private Size _lastRegionSize;

        public IosButton(bool primary = true)
        {
            _primary = primary;
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            BackColor = primary ? IosTheme.Accent : Color.White;
            ForeColor = primary ? Color.White : IosTheme.Accent;
            _baseColor = BackColor;
            Font = IosTheme.UiFont(9F);
            Padding = new Padding(4, 2, 4, 2);
            TextAlign = ContentAlignment.MiddleCenter;
        }

        public bool Primary
        {
            get { return _primary; }
            set
            {
                _primary = value;
                _baseColor = value ? IosTheme.Accent : Color.White;
                ForeColor = value ? Color.White : IosTheme.Accent;
                BackColor = _baseColor;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ApplyRegion();
        }

        private void ApplyRegion()
        {
            try
            {
                int w = Math.Max(1, Width), h = Math.Max(1, Height);
                var size = new Size(w, h);
                if (_lastRegionSize == size) return;
                _lastRegionSize = size;
                int r = Math.Min(10, Math.Min(w, h) / 2);
                using (var path = new GraphicsPath())
                {
                    path.AddArc(0, 0, r, r, 180, 90);
                    path.AddArc(w - r, 0, r, r, 270, 90);
                    path.AddArc(w - r, h - r, r, r, 0, 90);
                    path.AddArc(0, h - r, r, r, 90, 90);
                    path.CloseFigure();
                    var region = new Region(path);
                    if (Region != null && Region != region) Region.Dispose();
                    Region = region;
                }
            }
            catch { }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            BackColor = _primary ? IosTheme.AccentPressed : Color.FromArgb(240, 245, 255);
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            BackColor = _baseColor;
            base.OnMouseLeave(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && Region != null) Region.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>按可用宽度测量文本所需高度，窄侧栏双行/三行按钮不会被截断。</summary>
    internal static class IosLayout
    {
        // TextRenderer.MeasureText 是相对昂贵的操作。拖动侧栏宽度时文字与字体不变、
        // 可用宽度只在一小段范围内变化，按 (文字, 字体, 宽度) 缓存可避免重复测量。
        // 容量上限防止宽度连续变化导致缓存无限增长。
        private const int CacheLimit = 512;
        private static readonly Dictionary<string, int> HeightCache = new Dictionary<string, int>();

        private static int CachedHeight(string text, Font font, int width, int minHeight, bool button)
        {
            string key = (button ? "B|" : "L|") + (text ?? string.Empty) + "|" +
                         (font == null ? "?" : font.Name + font.Size.ToString("R") + (int)font.Style) + "|" +
                         width + "|" + minHeight;
            int value;
            if (HeightCache.TryGetValue(key, out value)) return value;

            Size measured;
            try
            {
                measured = TextRenderer.MeasureText(text ?? string.Empty, font, new Size(width, int.MaxValue),
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.TextBoxControl);
            }
            catch { measured = new Size(width, 18); }

            if (button)
            {
                int lineHeight = Math.Max(16, font.Height + 2);
                int lines = Math.Max(1, (measured.Height + lineHeight - 1) / lineHeight);
                value = Math.Max(minHeight, lines * lineHeight + 12);
            }
            else
            {
                value = Math.Max(minHeight, measured.Height + 4);
            }

            if (HeightCache.Count >= CacheLimit) HeightCache.Clear();
            HeightCache[key] = value;
            return value;
        }

        public static int MeasureButtonHeight(string text, Font font, int availableWidth, int minHeight)
        {
            return CachedHeight(text, font, Math.Max(40, availableWidth - 12), minHeight, true);
        }

        public static int MeasureLabelHeight(string text, Font font, int availableWidth, int minHeight)
        {
            return CachedHeight(text, font, Math.Max(40, availableWidth), minHeight, false);
        }
    }
}
