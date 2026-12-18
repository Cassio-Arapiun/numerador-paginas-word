using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace NumeradorWord
{
    public static class AppTheme
    {
        // Calm, minimalist palette
        public static readonly Color BgWindow = Color.FromArgb(247, 248, 250);
        public static readonly Color BgSurface = Color.White;
        public static readonly Color BgSubtle = Color.FromArgb(248, 250, 252);
        public static readonly Color Border = Color.FromArgb(229, 233, 240);
        public static readonly Color BorderStrong = Color.FromArgb(209, 217, 228);

        public static readonly Color Primary = Color.FromArgb(37, 99, 235);
        public static readonly Color PrimaryHover = Color.FromArgb(29, 78, 216);
        public static readonly Color PrimaryPressed = Color.FromArgb(30, 64, 175);
        public static readonly Color PrimarySoftBg = Color.FromArgb(239, 246, 255);
        public static readonly Color PrimarySoftBorder = Color.FromArgb(191, 219, 254);

        public static readonly Color SuccessBg = Color.FromArgb(236, 253, 245);
        public static readonly Color SuccessFg = Color.FromArgb(5, 122, 85);

        public static readonly Color TextPrimary = Color.FromArgb(17, 24, 39);
        public static readonly Color TextSecondary = Color.FromArgb(100, 116, 139);
        public static readonly Color TextMuted = Color.FromArgb(148, 163, 184);

        public static readonly Color DisabledBg = Color.FromArgb(229, 233, 240);
        public static readonly Color DisabledFg = Color.FromArgb(148, 163, 184);

        public static float GetDpiScale(Control control)
        {
            try
            {
                using (Graphics g = control.CreateGraphics())
                {
                    if (g.DpiX > 0) return g.DpiX / 96f;
                }
            }
            catch { }
            return 1f;
        }

        public static int S(int px, float scale)
        {
            return (int)Math.Round(px * scale);
        }

        public static GraphicsPath CreateRoundedRect(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            int d = Math.Max(2, radius * 2);
            if (d > rect.Width) d = rect.Width;
            if (d > rect.Height) d = rect.Height;

            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool DestroyIcon(IntPtr handle);

        public static void PaintAppLogo(Graphics g, Rectangle rect)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;

            float s = Math.Min(rect.Width, rect.Height);
            float ox = rect.X + (rect.Width - s) / 2f;
            float oy = rect.Y + (rect.Height - s) / 2f;
            float pad = s * 0.04f;
            float bw = s - pad * 2f;
            RectangleF bgRect = new RectangleF(ox + pad, oy + pad, bw, bw);

            using (GraphicsPath bgPath = CreateRoundedRect(Rectangle.Round(bgRect), Math.Max(4, (int)(s * 0.22f))))
            using (LinearGradientBrush grad = new LinearGradientBrush(bgRect, Color.FromArgb(59, 130, 246), Color.FromArgb(29, 78, 216), 45f))
            {
                g.FillPath(grad, bgPath);
            }

            float dx = ox + s * 0.22f;
            float dy = oy + s * 0.17f;
            float dw = s * 0.48f;
            float dh = s * 0.62f;
            float fold = s * 0.13f;

            using (GraphicsPath docPath = new GraphicsPath())
            using (SolidBrush docBrush = new SolidBrush(Color.White))
            {
                docPath.AddPolygon(new[]
                {
                    new PointF(dx, dy),
                    new PointF(dx + dw - fold, dy),
                    new PointF(dx + dw, dy + fold),
                    new PointF(dx + dw, dy + dh),
                    new PointF(dx, dy + dh)
                });
                g.FillPath(docBrush, docPath);
            }

            using (GraphicsPath foldPath = new GraphicsPath())
            using (SolidBrush foldBrush = new SolidBrush(Color.FromArgb(191, 219, 254)))
            {
                foldPath.AddPolygon(new[]
                {
                    new PointF(dx + dw - fold, dy),
                    new PointF(dx + dw, dy + fold),
                    new PointF(dx + dw - fold, dy + fold)
                });
                g.FillPath(foldBrush, foldPath);
            }

            using (Pen linePen = new Pen(Color.FromArgb(148, 163, 184), Math.Max(1.2f, s * 0.032f)))
            {
                linePen.StartCap = LineCap.Round;
                linePen.EndCap = LineCap.Round;
                float lx1 = dx + dw * 0.16f;
                g.DrawLine(linePen, lx1, dy + dh * 0.34f, dx + dw * 0.66f, dy + dh * 0.34f);
                g.DrawLine(linePen, lx1, dy + dh * 0.50f, dx + dw * 0.78f, dy + dh * 0.50f);
                g.DrawLine(linePen, lx1, dy + dh * 0.66f, dx + dw * 0.55f, dy + dh * 0.66f);
            }

            float badgeSize = s * 0.36f;
            float bx = ox + s - pad - badgeSize - s * 0.03f;
            float by = oy + s - pad - badgeSize - s * 0.03f;
            RectangleF badgeRect = new RectangleF(bx, by, badgeSize, badgeSize);
            float haloPad = Math.Max(1.2f, s * 0.025f);

            using (SolidBrush halo = new SolidBrush(Color.FromArgb(29, 78, 216)))
            using (LinearGradientBrush badgeGrad = new LinearGradientBrush(badgeRect, Color.FromArgb(16, 185, 129), Color.FromArgb(5, 150, 105), 45f))
            {
                g.FillEllipse(halo, bx - haloPad, by - haloPad, badgeSize + haloPad * 2f, badgeSize + haloPad * 2f);
                g.FillEllipse(badgeGrad, badgeRect);
            }

            using (Font f = new Font("Segoe UI", Math.Max(6f, badgeSize * 0.56f), FontStyle.Bold, GraphicsUnit.Pixel))
            using (SolidBrush white = new SolidBrush(Color.White))
            using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                g.DrawString("#", f, white, badgeRect, sf);
            }
        }

        public static Icon CreateAppIcon()
        {
            try
            {
                string asmPath = System.Reflection.Assembly.GetExecutingAssembly().Location;
                if (!string.IsNullOrEmpty(asmPath) && System.IO.File.Exists(asmPath))
                {
                    Icon extracted = Icon.ExtractAssociatedIcon(asmPath);
                    if (extracted != null) return extracted;
                }
            }
            catch { }

            using (var bmp = new Bitmap(32, 32))
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                PaintAppLogo(g, new Rectangle(0, 0, 32, 32));
                IntPtr hIcon = bmp.GetHicon();
                try { return (Icon)Icon.FromHandle(hIcon).Clone(); }
                finally { DestroyIcon(hIcon); }
            }
        }
    }

    public enum ButtonVariant
    {
        Primary,
        Secondary,
        Ghost,
        DangerSubtle
    }

    public class ModernButton : Control
    {
        private bool _hovered;
        private bool _pressed;
        private ButtonVariant _variant = ButtonVariant.Secondary;
        private int _radius = 6;
        private bool _isToggleActive;
        private int _padX = 14;
        private int _padY = 7;

        public ButtonVariant Variant
        {
            get { return _variant; }
            set { _variant = value; Invalidate(); }
        }

        public int BorderRadius
        {
            get { return _radius; }
            set { _radius = value; Invalidate(); }
        }

        public bool IsToggleActive
        {
            get { return _isToggleActive; }
            set { _isToggleActive = value; Invalidate(); }
        }

        public int HorizontalPad
        {
            get { return _padX; }
            set { _padX = value; PerformLayout(); Invalidate(); }
        }

        public int VerticalPad
        {
            get { return _padY; }
            set { _padY = value; PerformLayout(); Invalidate(); }
        }

        public ModernButton()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.Selectable,
                true);
            Cursor = Cursors.Hand;
            Font = new Font("Segoe UI Semibold", 9.2f);
            Size = new Size(100, 34);
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size measured = TextRenderer.MeasureText(
                string.IsNullOrEmpty(Text) ? " " : Text,
                Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);

            float scale = AppTheme.GetDpiScale(this);
            int w = measured.Width + AppTheme.S(_padX * 2, scale);
            int h = Math.Max(measured.Height + AppTheme.S(_padY * 2, scale), MinimumSize.Height);
            return new Size(Math.Max(w, MinimumSize.Width), h);
        }

        public void FitToText(float scale, int minHeightPx = 32, int minWidthPx = 0)
        {
            Size measured = TextRenderer.MeasureText(
                string.IsNullOrEmpty(Text) ? " " : Text,
                Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);

            int w = Math.Max(measured.Width + AppTheme.S(_padX * 2, scale), AppTheme.S(minWidthPx, scale));
            int h = Math.Max(measured.Height + AppTheme.S(_padY * 2, scale), AppTheme.S(minHeightPx, scale));
            Size = new Size(w, h);
        }

        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            if (AutoSize) Size = GetPreferredSize(Size.Empty);
            Invalidate();
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            _hovered = true;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hovered = false;
            _pressed = false;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left && Enabled)
            {
                _pressed = true;
                Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _pressed = false;
            Invalidate();
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            Cursor = Enabled ? Cursors.Hand : Cursors.Default;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);

            Color fill;
            Color fg;
            Color border = Color.Transparent;

            if (!Enabled)
            {
                fill = _variant == ButtonVariant.Ghost ? Color.Transparent : AppTheme.DisabledBg;
                fg = AppTheme.DisabledFg;
                border = _variant == ButtonVariant.Secondary ? AppTheme.Border : Color.Transparent;
            }
            else if (_isToggleActive)
            {
                fill = _hovered ? Color.FromArgb(219, 234, 254) : AppTheme.PrimarySoftBg;
                fg = AppTheme.PrimaryHover;
                border = AppTheme.Primary;
            }
            else
            {
                switch (_variant)
                {
                    case ButtonVariant.Primary:
                        fill = _pressed ? AppTheme.PrimaryPressed : (_hovered ? AppTheme.PrimaryHover : AppTheme.Primary);
                        fg = Color.White;
                        break;

                    case ButtonVariant.Ghost:
                        fill = _pressed ? Color.FromArgb(226, 232, 240) : (_hovered ? AppTheme.PrimarySoftBg : Color.Transparent);
                        fg = _hovered ? AppTheme.PrimaryHover : AppTheme.TextSecondary;
                        break;

                    case ButtonVariant.DangerSubtle:
                        fill = _pressed ? Color.FromArgb(254, 226, 226) : (_hovered ? Color.FromArgb(254, 242, 242) : Color.White);
                        fg = Color.FromArgb(185, 28, 28);
                        border = _hovered ? Color.FromArgb(252, 165, 165) : AppTheme.BorderStrong;
                        break;

                    default:
                        fill = _pressed ? Color.FromArgb(226, 232, 240) : (_hovered ? Color.FromArgb(241, 245, 249) : Color.White);
                        fg = AppTheme.TextPrimary;
                        border = _hovered ? Color.FromArgb(148, 163, 184) : AppTheme.BorderStrong;
                        break;
                }
            }

            using (GraphicsPath path = AppTheme.CreateRoundedRect(rect, _radius))
            {
                if (fill != Color.Transparent)
                {
                    using (SolidBrush br = new SolidBrush(fill)) g.FillPath(br, path);
                }
                if (border != Color.Transparent)
                {
                    using (Pen pen = new Pen(border, 1f)) g.DrawPath(pen, path);
                }
            }

            TextRenderer.DrawText(
                g,
                Text,
                Font,
                ClientRectangle,
                fg,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }

    public class SegmentedControl : Control
    {
        private string[] _items = new string[0];
        private int _selectedIndex;
        private int _hoverIndex = -1;

        public event EventHandler SelectedIndexChanged;

        public string[] Items
        {
            get { return _items; }
            set
            {
                _items = value ?? new string[0];
                if (_selectedIndex >= _items.Length) _selectedIndex = 0;
                Invalidate();
            }
        }

        public int SelectedIndex
        {
            get { return _selectedIndex; }
            set
            {
                if (_items.Length == 0) return;
                int clamped = Math.Max(0, Math.Min(_items.Length - 1, value));
                if (clamped != _selectedIndex)
                {
                    _selectedIndex = clamped;
                    Invalidate();
                    if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty);
                }
            }
        }

        public SegmentedControl()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            Cursor = Cursors.Hand;
            Font = new Font("Segoe UI", 8.8f);
            Height = 34;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int idx = HitTest(e.X);
            if (idx != _hoverIndex)
            {
                _hoverIndex = idx;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverIndex = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left && Enabled)
            {
                int idx = HitTest(e.X);
                if (idx >= 0) SelectedIndex = idx;
            }
        }

        private int HitTest(int x)
        {
            if (_items.Length == 0 || Width <= 0) return -1;
            float segW = Width / (float)_items.Length;
            int idx = (int)(x / segW);
            return Math.Max(0, Math.Min(_items.Length - 1, idx));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            Rectangle outer = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath bgPath = AppTheme.CreateRoundedRect(outer, 7))
            using (SolidBrush bgBrush = new SolidBrush(Color.FromArgb(241, 245, 249)))
            using (Pen borderPen = new Pen(AppTheme.Border, 1f))
            {
                g.FillPath(bgBrush, bgPath);
                g.DrawPath(borderPen, bgPath);
            }

            if (_items.Length == 0) return;

            int pad = 3;
            float segW = (Width - pad * 2) / (float)_items.Length;

            for (int i = 0; i < _items.Length; i++)
            {
                Rectangle segRect = new Rectangle(
                    pad + (int)Math.Round(i * segW),
                    pad,
                    Math.Max(10, (int)Math.Round(segW)),
                    Height - pad * 2 - 1);

                bool isSelected = (i == _selectedIndex);
                if (isSelected)
                {
                    using (GraphicsPath selPath = AppTheme.CreateRoundedRect(segRect, 5))
                    using (SolidBrush selBrush = new SolidBrush(Color.White))
                    using (Pen selBorder = new Pen(Color.FromArgb(209, 217, 228), 1f))
                    {
                        g.FillPath(selBrush, selPath);
                        g.DrawPath(selBorder, selPath);
                    }
                }
                else if (i == _hoverIndex && Enabled)
                {
                    using (GraphicsPath hovPath = AppTheme.CreateRoundedRect(segRect, 5))
                    using (SolidBrush hovBrush = new SolidBrush(Color.FromArgb(229, 234, 242)))
                    {
                        g.FillPath(hovBrush, hovPath);
                    }
                }

                Color fg = isSelected ? AppTheme.PrimaryHover : AppTheme.TextSecondary;
                using (Font f = new Font(Font.FontFamily, Font.Size, isSelected ? FontStyle.Bold : FontStyle.Regular))
                {
                    TextRenderer.DrawText(
                        g,
                        _items[i],
                        f,
                        segRect,
                        fg,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                }
            }
        }
    }

    public class EmptyDropZoneControl : Panel
    {
        public event EventHandler OpenClicked;

        private readonly ModernButton _btnSelect;
        private readonly float _scale;

        public EmptyDropZoneControl(float dpiScale)
        {
            _scale = dpiScale;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            BackColor = Color.White;

            _btnSelect = new ModernButton
            {
                Text = "Abrir documento Word",
                Variant = ButtonVariant.Primary,
                BorderRadius = AppTheme.S(8, _scale),
                HorizontalPad = 20,
                VerticalPad = 9,
                Font = new Font("Segoe UI Semibold", 9.6f)
            };
            _btnSelect.FitToText(_scale, 40, 200);
            _btnSelect.Click += (s, e) =>
            {
                if (OpenClicked != null) OpenClicked(this, EventArgs.Empty);
            };
            Controls.Add(_btnSelect);
            LayoutButton();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutButton();
            Invalidate();
        }

        private void LayoutButton()
        {
            if (_btnSelect == null) return;
            int cy = Height / 2;
            _btnSelect.Location = new Point(
                Math.Max(10, (Width - _btnSelect.Width) / 2),
                Math.Max(10, cy + AppTheme.S(44, _scale)));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            int margin = AppTheme.S(24, _scale);
            Rectangle box = new Rectangle(
                margin,
                margin,
                Math.Max(80, Width - margin * 2),
                Math.Max(120, Height - margin * 2));

            using (GraphicsPath path = AppTheme.CreateRoundedRect(box, AppTheme.S(12, _scale)))
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(250, 251, 253)))
            using (Pen dash = new Pen(Color.FromArgb(203, 213, 225), 1.5f))
            {
                dash.DashStyle = DashStyle.Dash;
                g.FillPath(bg, path);
                g.DrawPath(dash, path);
            }

            int cx = Width / 2;
            int cy = Height / 2;

            int circleSize = AppTheme.S(58, _scale);
            Rectangle iconCircle = new Rectangle(cx - circleSize / 2, cy - AppTheme.S(98, _scale), circleSize, circleSize);
            using (SolidBrush cBrush = new SolidBrush(AppTheme.PrimarySoftBg))
            {
                g.FillEllipse(cBrush, iconCircle);
            }

            int dw = AppTheme.S(24, _scale);
            int dh = AppTheme.S(30, _scale);
            int dx = cx - dw / 2;
            int dy = iconCircle.Y + (circleSize - dh) / 2;
            Rectangle docRect = new Rectangle(dx, dy, dw, dh);
            using (GraphicsPath docPath = AppTheme.CreateRoundedRect(docRect, 3))
            using (SolidBrush docFill = new SolidBrush(Color.White))
            using (Pen docPen = new Pen(AppTheme.Primary, 1.8f))
            {
                g.FillPath(docFill, docPath);
                g.DrawPath(docPen, docPath);
                int lx1 = dx + AppTheme.S(5, _scale);
                int lx2 = dx + dw - AppTheme.S(5, _scale);
                g.DrawLine(docPen, lx1, dy + AppTheme.S(9, _scale), lx2, dy + AppTheme.S(9, _scale));
                g.DrawLine(docPen, lx1, dy + AppTheme.S(15, _scale), lx2 - AppTheme.S(2, _scale), dy + AppTheme.S(15, _scale));
                g.DrawLine(docPen, lx1, dy + AppTheme.S(21, _scale), lx2 - AppTheme.S(5, _scale), dy + AppTheme.S(21, _scale));
            }

            int textW = Math.Max(60, Width - margin * 2 - AppTheme.S(24, _scale));
            int textX = (Width - textW) / 2;

            Rectangle titleRect = new Rectangle(textX, cy - AppTheme.S(28, _scale), textW, AppTheme.S(32, _scale));
            using (Font fTitle = new Font("Segoe UI Semibold", 12.5f))
            {
                TextRenderer.DrawText(
                    g,
                    "Arraste seu documento Word aqui",
                    fTitle,
                    titleRect,
                    AppTheme.TextPrimary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
            }

            Rectangle subRect = new Rectangle(textX, cy + AppTheme.S(6, _scale), textW, AppTheme.S(28, _scale));
            using (Font fSub = new Font("Segoe UI", 9.2f))
            {
                TextRenderer.DrawText(
                    g,
                    "Suporta .docx, .doc e .rtf",
                    fSub,
                    subRect,
                    AppTheme.TextSecondary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
            }
        }
    }

    public class PillLabel : Control
    {
        private Color _pillBg = AppTheme.PrimarySoftBg;
        private Color _pillFg = AppTheme.PrimaryHover;
        private readonly float _scale;

        public Color PillBackColor
        {
            get { return _pillBg; }
            set { _pillBg = value; Invalidate(); }
        }

        public Color PillForeColor
        {
            get { return _pillFg; }
            set { _pillFg = value; Invalidate(); }
        }

        public PillLabel(float dpiScale = 1f)
        {
            _scale = dpiScale;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            Font = new Font("Segoe UI Semibold", 8.8f);
            Height = AppTheme.S(28, _scale);
        }

        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            ResizeToText();
            Invalidate();
        }

        public void ResizeToText()
        {
            Size measured = TextRenderer.MeasureText(
                string.IsNullOrEmpty(Text) ? " " : Text,
                Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
            Width = measured.Width + AppTheme.S(22, _scale);
            Height = Math.Max(measured.Height + AppTheme.S(10, _scale), AppTheme.S(26, _scale));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = AppTheme.CreateRoundedRect(rect, Height / 2))
            using (SolidBrush br = new SolidBrush(_pillBg))
            {
                g.FillPath(br, path);
            }

            TextRenderer.DrawText(
                g,
                Text,
                Font,
                ClientRectangle,
                _pillFg,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }

    public class FlatMenuRenderer : ToolStripProfessionalRenderer
    {
        public FlatMenuRenderer() : base(new FlatMenuColorTable())
        {
            RoundedEdges = false;
        }
    }

    internal class FlatMenuColorTable : ProfessionalColorTable
    {
        public override Color MenuItemSelected { get { return AppTheme.PrimarySoftBg; } }
        public override Color MenuItemBorder { get { return AppTheme.PrimarySoftBorder; } }
        public override Color MenuItemSelectedGradientBegin { get { return AppTheme.PrimarySoftBg; } }
        public override Color MenuItemSelectedGradientEnd { get { return AppTheme.PrimarySoftBg; } }
        public override Color ToolStripDropDownBackground { get { return Color.White; } }
        public override Color ImageMarginGradientBegin { get { return Color.FromArgb(248, 250, 252); } }
        public override Color ImageMarginGradientMiddle { get { return Color.FromArgb(248, 250, 252); } }
        public override Color ImageMarginGradientEnd { get { return Color.FromArgb(248, 250, 252); } }
        public override Color MenuBorder { get { return AppTheme.BorderStrong; } }
        public override Color SeparatorDark { get { return AppTheme.Border; } }
    }

    public class ModernSuccessDialog : Form
    {
        private readonly float _dpi;
        private readonly string _filePath;
        private Point _dragStart;
        private bool _dragging;

        public ModernSuccessDialog(string title, string subtitle, string filePath, float dpiScale)
        {
            _dpi = dpiScale > 0 ? dpiScale : 1f;
            _filePath = filePath ?? string.Empty;

            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.2f);
            KeyPreview = true;

            int w = S(440);
            int h = S(286);
            ClientSize = new Size(w, h);

            // Allow gentle dragging on empty surface
            MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) { _dragging = true; _dragStart = e.Location; } };
            MouseMove += (s, e) => { if (_dragging) Location = new Point(Left + e.X - _dragStart.X, Top + e.Y - _dragStart.Y); };
            MouseUp += (s, e) => { _dragging = false; };

            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape || e.KeyCode == Keys.Enter)
                {
                    DialogResult = DialogResult.OK;
                    Close();
                }
            };

            // Checkmark badge drawn at top center
            var iconPanel = new Panel
            {
                Size = new Size(S(56), S(56)),
                Location = new Point((w - S(56)) / 2, S(24)),
                BackColor = Color.White
            };
            iconPanel.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle circle = new Rectangle(1, 1, iconPanel.Width - 3, iconPanel.Height - 3);
                using (SolidBrush bg = new SolidBrush(AppTheme.SuccessBg))
                using (Pen ring = new Pen(Color.FromArgb(167, 243, 208), 1.4f))
                {
                    g.FillEllipse(bg, circle);
                    g.DrawEllipse(ring, circle);
                }
                using (Pen chk = new Pen(AppTheme.SuccessFg, S(2) + 0.6f))
                {
                    chk.StartCap = LineCap.Round;
                    chk.EndCap = LineCap.Round;
                    chk.LineJoin = LineJoin.Round;
                    int cw = iconPanel.Width;
                    int ch = iconPanel.Height;
                    g.DrawLines(chk, new[]
                    {
                        new PointF(cw * 0.30f, ch * 0.52f),
                        new PointF(cw * 0.44f, ch * 0.66f),
                        new PointF(cw * 0.71f, ch * 0.36f)
                    });
                }
            };

            var lblTitle = new Label
            {
                Text = title,
                Font = new Font("Segoe UI Semibold", 12f),
                ForeColor = AppTheme.TextPrimary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(24), S(90), w - S(48), S(28)),
                AutoEllipsis = true
            };

            var lblSub = new Label
            {
                Text = subtitle,
                Font = new Font("Segoe UI", 9.2f),
                ForeColor = AppTheme.TextSecondary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(24), S(120), w - S(48), S(24)),
                AutoEllipsis = true
            };

            // Soft file path card
            var fileCard = new Panel
            {
                Bounds = new Rectangle(S(24), S(154), w - S(48), S(56)),
                BackColor = AppTheme.BgSubtle,
                Padding = new Padding(S(12), S(8), S(12), S(8))
            };
            fileCard.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (GraphicsPath path = AppTheme.CreateRoundedRect(new Rectangle(0, 0, fileCard.Width - 1, fileCard.Height - 1), S(8)))
                using (Pen p = new Pen(AppTheme.Border))
                {
                    e.Graphics.DrawPath(p, path);
                }
            };

            string fileName = string.IsNullOrEmpty(_filePath) ? "" : System.IO.Path.GetFileName(_filePath);
            string dirPath = string.IsNullOrEmpty(_filePath) ? "" : (System.IO.Path.GetDirectoryName(_filePath) ?? "");

            var lblFile = new Label
            {
                Text = fileName,
                Font = new Font("Segoe UI Semibold", 9.0f),
                ForeColor = AppTheme.TextPrimary,
                Dock = DockStyle.Top,
                Height = S(20),
                AutoEllipsis = true
            };
            var lblDir = new Label
            {
                Text = dirPath,
                Font = new Font("Segoe UI", 8.1f),
                ForeColor = AppTheme.TextMuted,
                Dock = DockStyle.Fill,
                AutoEllipsis = true
            };
            fileCard.Controls.Add(lblDir);
            fileCard.Controls.Add(lblFile);

            // Bottom action buttons
            int btnY = S(228);
            int rightEdge = w - S(24);

            var btnDone = new ModernButton
            {
                Text = "Concluir",
                Variant = ButtonVariant.Primary,
                BorderRadius = S(7),
                HorizontalPad = 18,
                VerticalPad = 6
            };
            btnDone.FitToText(_dpi, 36, 94);
            btnDone.Location = new Point(rightEdge - btnDone.Width, btnY);
            btnDone.Click += (s, e) => { DialogResult = DialogResult.OK; Close(); };

            var btnOpenFile = new ModernButton
            {
                Text = "Abrir arquivo",
                Variant = ButtonVariant.Secondary,
                BorderRadius = S(7),
                HorizontalPad = 14,
                VerticalPad = 6,
                Visible = !string.IsNullOrEmpty(_filePath) && System.IO.File.Exists(_filePath)
            };
            btnOpenFile.FitToText(_dpi, 36, 104);
            btnOpenFile.Location = new Point(btnDone.Left - S(8) - btnOpenFile.Width, btnY);
            btnOpenFile.Click += (s, e) =>
            {
                try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(_filePath) { UseShellExecute = true }); } catch { }
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnOpenFolder = new ModernButton
            {
                Text = "Abrir pasta",
                Variant = ButtonVariant.Ghost,
                BorderRadius = S(7),
                HorizontalPad = 12,
                VerticalPad = 6,
                Visible = !string.IsNullOrEmpty(_filePath) && System.IO.File.Exists(_filePath)
            };
            btnOpenFolder.FitToText(_dpi, 36, 86);
            btnOpenFolder.Location = new Point(S(24), btnY);
            btnOpenFolder.Click += (s, e) =>
            {
                try { System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + _filePath + "\""); } catch { }
            };

            Controls.AddRange(new Control[] { iconPanel, lblTitle, lblSub, fileCard, btnOpenFolder, btnOpenFile, btnDone });
        }

        private int S(int px)
        {
            return AppTheme.S(px, _dpi);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen border = new Pen(AppTheme.BorderStrong, 1f))
            {
                e.Graphics.DrawRectangle(border, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
            }
        }
    }

    public class ModernAboutDialog : Form
    {
        private readonly float _dpi;
        private Point _dragStart;
        private bool _dragging;

        public ModernAboutDialog(float dpiScale)
        {
            _dpi = dpiScale > 0 ? dpiScale : 1f;

            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.2f);
            KeyPreview = true;

            int w = S(420);
            int h = S(340);
            ClientSize = new Size(w, h);

            MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) { _dragging = true; _dragStart = e.Location; } };
            MouseMove += (s, e) => { if (_dragging) Location = new Point(Left + e.X - _dragStart.X, Top + e.Y - _dragStart.Y); };
            MouseUp += (s, e) => { _dragging = false; };

            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape || e.KeyCode == Keys.Enter)
                {
                    DialogResult = DialogResult.OK;
                    Close();
                }
            };

            // App icon badge at top center
            var iconPanel = new Panel
            {
                Size = new Size(S(64), S(64)),
                Location = new Point((w - S(64)) / 2, S(20)),
                BackColor = Color.White
            };
            iconPanel.Paint += (s, e) =>
            {
                AppTheme.PaintAppLogo(e.Graphics, new Rectangle(0, 0, iconPanel.Width, iconPanel.Height));
            };

            var lblName = new Label
            {
                Text = "Numerador de Páginas Word",
                Font = new Font("Segoe UI Semibold", 12.2f),
                ForeColor = AppTheme.TextPrimary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(24), S(90), w - S(48), S(28))
            };

            var lblDesc = new Label
            {
                Text = "Leitura de páginas, contagem de palavras e caracteres, numeração seletiva e exportação para PDF.",
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = AppTheme.TextSecondary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(28), S(120), w - S(56), S(38))
            };

            // Credits card with clickable GitHub profile link
            var creditCard = new Panel
            {
                Bounds = new Rectangle(S(28), S(166), w - S(56), S(96)),
                BackColor = AppTheme.BgSubtle,
                Padding = new Padding(S(14), S(10), S(14), S(10))
            };
            creditCard.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (GraphicsPath path = AppTheme.CreateRoundedRect(new Rectangle(0, 0, creditCard.Width - 1, creditCard.Height - 1), S(8)))
                using (Pen p = new Pen(AppTheme.Border))
                {
                    e.Graphics.DrawPath(p, path);
                }
            };

            var lblCreditLabel = new Label
            {
                Text = "CRÉDITOS  •  LICENÇA MIT",
                Font = new Font("Segoe UI Semibold", 7.8f),
                ForeColor = AppTheme.TextMuted,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock = DockStyle.Top,
                Height = S(18)
            };
            var lblAuthor = new Label
            {
                Text = "Cássio Arapiun",
                Font = new Font("Segoe UI Semibold", 11.4f),
                ForeColor = AppTheme.TextPrimary,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock = DockStyle.Top,
                Height = S(28)
            };
            var lnkGithub = new LinkLabel
            {
                Text = "https://github.com/Cassio-Arapiun",
                Font = new Font("Segoe UI", 8.8f),
                LinkColor = AppTheme.Primary,
                ActiveLinkColor = AppTheme.PrimaryPressed,
                VisitedLinkColor = AppTheme.PrimaryHover,
                LinkBehavior = LinkBehavior.HoverUnderline,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock = DockStyle.Fill,
                Cursor = Cursors.Hand
            };
            lnkGithub.LinkClicked += (s, e) =>
            {
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("https://github.com/Cassio-Arapiun") { UseShellExecute = true });
                }
                catch { }
            };

            creditCard.Controls.Add(lnkGithub);
            creditCard.Controls.Add(lblAuthor);
            creditCard.Controls.Add(lblCreditLabel);

            var btnClose = new ModernButton
            {
                Text = "Fechar",
                Variant = ButtonVariant.Primary,
                BorderRadius = S(7),
                HorizontalPad = 24,
                VerticalPad = 6
            };
            btnClose.FitToText(_dpi, 36, 110);
            btnClose.Location = new Point((w - btnClose.Width) / 2, S(282));
            btnClose.Click += (s, e) => { DialogResult = DialogResult.OK; Close(); };

            Controls.AddRange(new Control[] { iconPanel, lblName, lblDesc, creditCard, btnClose });
        }

        private int S(int px)
        {
            return AppTheme.S(px, _dpi);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen border = new Pen(AppTheme.BorderStrong, 1f))
            {
                e.Graphics.DrawRectangle(border, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
            }
        }
    }

    public class SplashForm : Form
    {
        private readonly float _dpi;
        private readonly System.Windows.Forms.Timer _animTimer;
        private float _progress;
        private string _statusText = "Inicializando...";
        private readonly Panel _barPanel;
        private readonly Label _lblStatus;

        public SplashForm()
        {
            AutoScaleMode = AutoScaleMode.None;
            _dpi = AppTheme.GetDpiScale(this);

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.White;
            DoubleBuffered = true;
            Font = new Font("Segoe UI", 9.2f);

            int w = S(380);
            int h = S(254);
            ClientSize = new Size(w, h);

            var logo = new Panel
            {
                Size = new Size(S(68), S(68)),
                Location = new Point((w - S(68)) / 2, S(28)),
                BackColor = Color.White
            };
            logo.Paint += (s, e) => AppTheme.PaintAppLogo(e.Graphics, new Rectangle(0, 0, logo.Width, logo.Height));

            var lblTitle = new Label
            {
                Text = "Numerador de Páginas Word",
                Font = new Font("Segoe UI Semibold", 12.2f),
                ForeColor = AppTheme.TextPrimary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(20), S(106), w - S(40), S(28))
            };

            var lblAuthor = new Label
            {
                Text = "por Cássio Arapiun",
                Font = new Font("Segoe UI", 8.6f),
                ForeColor = AppTheme.TextMuted,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(20), S(134), w - S(40), S(20))
            };

            _barPanel = new Panel
            {
                Bounds = new Rectangle(S(46), S(178), w - S(92), S(6)),
                BackColor = Color.White
            };
            _barPanel.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle track = new Rectangle(0, 0, _barPanel.Width - 1, _barPanel.Height - 1);
                using (GraphicsPath tp = AppTheme.CreateRoundedRect(track, _barPanel.Height / 2))
                using (SolidBrush tb = new SolidBrush(Color.FromArgb(226, 232, 240)))
                {
                    e.Graphics.FillPath(tb, tp);
                }

                int fillW = Math.Max(_barPanel.Height, (int)(_barPanel.Width * Math.Min(1f, Math.Max(0.08f, _progress))));
                Rectangle fillRect = new Rectangle(0, 0, Math.Min(fillW, _barPanel.Width - 1), _barPanel.Height - 1);
                using (GraphicsPath fp = AppTheme.CreateRoundedRect(fillRect, _barPanel.Height / 2))
                using (SolidBrush fb = new SolidBrush(AppTheme.Primary))
                {
                    e.Graphics.FillPath(fb, fp);
                }
            };

            _lblStatus = new Label
            {
                Text = _statusText,
                Font = new Font("Segoe UI", 8.4f),
                ForeColor = AppTheme.TextSecondary,
                TextAlign = ContentAlignment.MiddleCenter,
                Bounds = new Rectangle(S(24), S(196), w - S(48), S(22))
            };

            Controls.AddRange(new Control[] { logo, lblTitle, lblAuthor, _barPanel, _lblStatus });

            _animTimer = new System.Windows.Forms.Timer { Interval = 25 };
            _animTimer.Tick += (s, e) =>
            {
                if (_progress < 0.92f)
                {
                    _progress += 0.045f;
                    _barPanel.Invalidate();
                }
            };
            _animTimer.Start();
        }

        public void SetProgress(float value, string message)
        {
            _progress = Math.Max(0f, Math.Min(1f, value));
            _statusText = message ?? string.Empty;
            if (!IsDisposed)
            {
                _lblStatus.Text = _statusText;
                _barPanel.Invalidate();
            }
        }

        private int S(int px)
        {
            return AppTheme.S(px, _dpi);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen border = new Pen(AppTheme.BorderStrong, 1f))
            {
                e.Graphics.DrawRectangle(border, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _animTimer != null)
            {
                _animTimer.Stop();
                _animTimer.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    public class LoadingOverlayControl : Control
    {
        private readonly float _dpi;
        private readonly System.Windows.Forms.Timer _timer;
        private float _angle;
        private int _percent;
        private string _message = "Processando...";

        public LoadingOverlayControl(float dpiScale)
        {
            _dpi = dpiScale > 0 ? dpiScale : 1f;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            BackColor = AppTheme.BgWindow;
            Visible = false;

            _timer = new System.Windows.Forms.Timer { Interval = 28 };
            _timer.Tick += (s, e) =>
            {
                _angle = (_angle + 12f) % 360f;
                Invalidate();
            };
        }

        public void StartLoading(string message)
        {
            _message = string.IsNullOrWhiteSpace(message) ? "Processando..." : message;
            _percent = 0;
            Visible = true;
            BringToFront();
            _timer.Start();
            Invalidate();
        }

        public void UpdateLoading(int percent, string message)
        {
            _percent = Math.Max(0, Math.Min(100, percent));
            if (!string.IsNullOrWhiteSpace(message)) _message = message;
            Invalidate();
        }

        public void StopLoading()
        {
            _timer.Stop();
            Visible = false;
        }

        private int S(int px)
        {
            return AppTheme.S(px, _dpi);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            // Calm neutral backdrop
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(245, 247, 250)))
            {
                g.FillRectangle(bg, ClientRectangle);
            }

            int cardW = Math.Min(S(360), Math.Max(S(240), Width - S(40)));
            int cardH = S(178);
            int cx = (Width - cardW) / 2;
            int cy = (Height - cardH) / 2;
            Rectangle cardRect = new Rectangle(cx, cy, cardW, cardH);

            using (GraphicsPath shPath = AppTheme.CreateRoundedRect(new Rectangle(cx + 2, cy + 4, cardW, cardH), S(12)))
            using (SolidBrush sh = new SolidBrush(Color.FromArgb(18, 15, 23, 42)))
            {
                g.FillPath(sh, shPath);
            }

            using (GraphicsPath cardPath = AppTheme.CreateRoundedRect(cardRect, S(12)))
            using (SolidBrush cardBg = new SolidBrush(Color.White))
            using (Pen cardPen = new Pen(AppTheme.Border, 1f))
            {
                g.FillPath(cardBg, cardPath);
                g.DrawPath(cardPen, cardPath);
            }

            // Smooth animated spinner ring
            int spinSize = S(38);
            Rectangle spinRect = new Rectangle(cx + (cardW - spinSize) / 2, cy + S(24), spinSize, spinSize);
            using (Pen trackPen = new Pen(Color.FromArgb(226, 232, 240), S(3)))
            using (Pen arcPen = new Pen(AppTheme.Primary, S(3)))
            {
                arcPen.StartCap = LineCap.Round;
                arcPen.EndCap = LineCap.Round;
                g.DrawEllipse(trackPen, spinRect);
                g.DrawArc(arcPen, spinRect, _angle, 100f);
            }

            // Status message
            Rectangle msgRect = new Rectangle(cx + S(20), cy + S(76), cardW - S(40), S(38));
            using (Font fMsg = new Font("Segoe UI Semibold", 9.6f))
            {
                TextRenderer.DrawText(
                    g,
                    _message,
                    fMsg,
                    msgRect,
                    AppTheme.TextPrimary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
            }

            // Smooth progress bar
            int barW = cardW - S(64);
            int barH = S(6);
            int bx = cx + S(32);
            int by = cy + S(126);
            Rectangle trackRect = new Rectangle(bx, by, barW, barH);
            using (GraphicsPath tp = AppTheme.CreateRoundedRect(trackRect, barH / 2))
            using (SolidBrush tb = new SolidBrush(Color.FromArgb(226, 232, 240)))
            {
                g.FillPath(tb, tp);
            }

            if (_percent > 0)
            {
                int fw = Math.Max(barH, (int)(barW * (_percent / 100f)));
                Rectangle fillRect = new Rectangle(bx, by, Math.Min(fw, barW), barH);
                using (GraphicsPath fp = AppTheme.CreateRoundedRect(fillRect, barH / 2))
                using (SolidBrush fb = new SolidBrush(AppTheme.Primary))
                {
                    g.FillPath(fb, fp);
                }
            }

            string pctText = _percent > 0 ? (_percent + "%") : "Aguarde...";
            Rectangle pctRect = new Rectangle(cx + S(20), cy + S(140), cardW - S(40), S(20));
            using (Font fPct = new Font("Segoe UI", 8.2f))
            {
                TextRenderer.DrawText(
                    g,
                    pctText,
                    fPct,
                    pctRect,
                    AppTheme.TextMuted,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _timer != null)
            {
                _timer.Stop();
                _timer.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
