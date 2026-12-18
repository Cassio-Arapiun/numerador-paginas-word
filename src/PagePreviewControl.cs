using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NumeradorWord
{
    public class PagePreviewControl : Control
    {
        private WordPageInfo _page;
        private PageNumberAssignment _assignment;
        private NumberingOptions _options;

        public PagePreviewControl()
        {
            SetStyle(
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.UserPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw,
                true);
            BackColor = AppTheme.BgSubtle;
            MinimumSize = new Size(100, 130);
        }

        public void SetPreview(WordPageInfo page, PageNumberAssignment assignment, NumberingOptions options)
        {
            _page = page;
            _assignment = assignment;
            _options = options;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            // Background rounded card
            Rectangle outer = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath bgPath = AppTheme.CreateRoundedRect(outer, 8))
            using (SolidBrush bgBrush = new SolidBrush(Color.FromArgb(241, 245, 249)))
            using (Pen bgPen = new Pen(AppTheme.Border, 1f))
            {
                g.FillPath(bgBrush, bgPath);
                g.DrawPath(bgPen, bgPath);
            }

            // Compute A4 aspect ratio (1 : 1.414) fitted inside control with padding
            int pad = 10;
            int availW = Math.Max(40, Width - pad * 2);
            int availH = Math.Max(40, Height - pad * 2);

            float aspect = 1f / 1.414f;
            int sheetH = availH;
            int sheetW = (int)(sheetH * aspect);
            if (sheetW > availW)
            {
                sheetW = availW;
                sheetH = (int)(sheetW / aspect);
            }

            int x = (Width - sheetW) / 2;
            int y = (Height - sheetH) / 2;
            Rectangle sheetRect = new Rectangle(x, y, sheetW, sheetH);

            // Soft elevation shadow
            using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(22, 15, 23, 42)))
            {
                g.FillRectangle(shadowBrush, x + 2, y + 3, sheetW, sheetH);
            }

            // Crisp white A4 sheet
            using (SolidBrush paperBrush = new SolidBrush(Color.White))
            using (Pen borderPen = new Pen(Color.FromArgb(203, 213, 225), 1f))
            {
                g.FillRectangle(paperBrush, sheetRect);
                g.DrawRectangle(borderPen, sheetRect);
            }

            if (_page == null || _options == null)
            {
                // Clean wireframe skeleton lines for empty preview
                using (SolidBrush skel = new SolidBrush(Color.FromArgb(226, 232, 240)))
                {
                    int mx = x + 12;
                    int mw = Math.Max(10, sheetW - 24);
                    g.FillRectangle(skel, mx, y + 26, (int)(mw * 0.65), 4);
                    g.FillRectangle(skel, mx, y + 36, mw, 3);
                    g.FillRectangle(skel, mx, y + 43, (int)(mw * 0.85), 3);
                    g.FillRectangle(skel, mx, y + 50, (int)(mw * 0.9), 3);
                    g.FillRectangle(skel, mx, y + 62, (int)(mw * 0.55), 3);
                    g.FillRectangle(skel, mx, y + 69, mw, 3);
                    g.FillRectangle(skel, mx, y + 76, (int)(mw * 0.75), 3);
                }
                return;
            }

            int marginX = Math.Max(8, sheetW / 10);
            int bandH = Math.Max(18, sheetH / 8);

            Rectangle headerRect = new Rectangle(x + marginX, y + 5, sheetW - marginX * 2, bandH);
            Rectangle footerRect = new Rectangle(x + marginX, y + sheetH - bandH - 5, sheetW - marginX * 2, bandH);
            Rectangle bodyRect = new Rectangle(
                x + marginX,
                headerRect.Bottom + 5,
                sheetW - marginX * 2,
                Math.Max(16, footerRect.Top - headerRect.Bottom - 10));

            // Subtle header/footer separator guides
            using (Pen guidePen = new Pen(Color.FromArgb(226, 232, 240), 1f))
            {
                guidePen.DashStyle = DashStyle.Dot;
                g.DrawLine(guidePen, x + 5, headerRect.Bottom + 1, x + sheetW - 5, headerRect.Bottom + 1);
                g.DrawLine(guidePen, x + 5, footerRect.Top - 1, x + sheetW - 5, footerRect.Top - 1);
            }

            // Body preview text scaled proportionally to sheet size
            string bodyText = !string.IsNullOrWhiteSpace(_page.TextPreview)
                ? _page.TextPreview
                : "(Sem texto)";

            float bodyFontPt = Math.Max(5.8f, Math.Min(7.6f, sheetH / 32f));
            using (Font bodyFont = new Font("Segoe UI", bodyFontPt, FontStyle.Regular))
            using (SolidBrush bodyBrush = new SolidBrush(Color.FromArgb(100, 116, 139)))
            {
                StringFormat bodySf = new StringFormat { Trimming = StringTrimming.EllipsisWord };
                g.DrawString(bodyText, bodyFont, bodyBrush, bodyRect, bodySf);
            }

            // Highlight target band (header or footer)
            Rectangle targetBand = (_options.Position == NumberPosition.Header) ? headerRect : footerRect;
            bool isNumbered = _assignment != null && _assignment.IsNumbered && !string.IsNullOrEmpty(_assignment.DisplayText);

            if (isNumbered)
            {
                using (SolidBrush hiBrush = new SolidBrush(AppTheme.PrimarySoftBg))
                using (Pen hiPen = new Pen(Color.FromArgb(147, 197, 253), 1f))
                {
                    g.FillRectangle(hiBrush, targetBand);
                    g.DrawRectangle(hiPen, targetBand);
                }

                FontStyle style = FontStyle.Regular;
                if (_options.Bold) style |= FontStyle.Bold;
                if (_options.Italic) style |= FontStyle.Italic;

                float scaledSize = Math.Max(7.2f, Math.Min(10.5f, _options.FontSize * 0.85f));
                string fontFamily = string.IsNullOrWhiteSpace(_options.FontName) ? "Arial" : _options.FontName;

                Font numFont;
                try { numFont = new Font(fontFamily, scaledSize, style); }
                catch { numFont = new Font("Arial", scaledSize, style); }

                using (numFont)
                using (SolidBrush numBrush = new SolidBrush(AppTheme.PrimaryHover))
                {
                    StringFormat sf = new StringFormat
                    {
                        LineAlignment = StringAlignment.Center,
                        Trimming = StringTrimming.EllipsisCharacter,
                        FormatFlags = StringFormatFlags.NoWrap
                    };
                    if (_options.Alignment == HorizontalAlign.Left) sf.Alignment = StringAlignment.Near;
                    else if (_options.Alignment == HorizontalAlign.Center) sf.Alignment = StringAlignment.Center;
                    else sf.Alignment = StringAlignment.Far;

                    Rectangle textRect = new Rectangle(targetBand.X + 3, targetBand.Y, Math.Max(8, targetBand.Width - 6), targetBand.Height);
                    g.DrawString(_assignment.DisplayText, numFont, numBrush, textRect, sf);
                }
            }
            else
            {
                using (SolidBrush mutedBg = new SolidBrush(Color.FromArgb(248, 250, 252)))
                using (Pen mutedPen = new Pen(Color.FromArgb(226, 232, 240), 1f))
                using (Font mutedFont = new Font("Segoe UI", 6.2f, FontStyle.Italic))
                using (SolidBrush mutedText = new SolidBrush(AppTheme.TextMuted))
                {
                    g.FillRectangle(mutedBg, targetBand);
                    g.DrawRectangle(mutedPen, targetBand);
                    StringFormat sf = new StringFormat
                    {
                        Alignment = StringAlignment.Center,
                        LineAlignment = StringAlignment.Center
                    };
                    g.DrawString("Sem nº", mutedFont, mutedText, targetBand, sf);
                }
            }
        }
    }
}
