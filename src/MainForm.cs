using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace NumeradorWord
{
    public class MainForm : Form
    {
        // State
        private WordDocumentInfo _docInfo;
        private List<PageNumberAssignment> _assignments = new List<PageNumberAssignment>();
        private bool _isBusy;
        private bool _suppressEvents;
        private readonly string _initialFilePath;
        private float _dpi = 1f;
        private bool _isStackedMode;
        private ToolTip _toolTip;
        private Font _fontDisplayBold;
        private Font _fontDisplayMuted;
        private Icon _appIcon;
        private LoadingOverlayControl _loadingOverlay;
        private const string EmptySummaryText = "Abra um documento .docx, .doc ou .rtf para começar";
        private ToolStripMenuItem _mnuRemember;
        private readonly List<ToolStripItem> _documentMenuItems = new List<ToolStripItem>();
        private bool _highlightRealNumbers;

        // Top Bar
        private Panel _topBar;
        private ModernButton _btnOpen;
        private Label _lblFileName;
        private Label _lblFileSummary;
        private ModernButton _btnTools;
        private ModernButton _btnAbout;
        private ContextMenuStrip _toolsMenu;

        // Responsive Workspace Container
        private Panel _workspaceHost;
        private Panel _leftCard;
        private Panel _rightCard;

        // Left Workspace Controls
        private Panel _quickBarHost;
        private FlowLayoutPanel _quickFlow;
        private ModernButton _btnSelAll;
        private ModernButton _btnSelNone;
        private ModernButton _btnSelInvert;
        private NumericUpDown _numFromPage;
        private ComboBox _cmbParity;
        private SegmentedControl _segView;
        private ToolStripItem _mnuReviewTitles;
        private ModernButton _btnApplyFrom;
        private TextBox _txtRange;
        private ModernButton _btnApplyRange;
        private DataGridView _gridPages;
        private EmptyDropZoneControl _dropZone;

        // Right Settings Controls
        private Panel _settingsScroll;
        private TableLayoutPanel _settingsTable;
        private SegmentedControl _segMode;
        private NumericUpDown _numStart;
        private SegmentedControl _segPosition;
        private SegmentedControl _segAlign;
        private ComboBox _cmbFormat;
        private Panel _pnlCustomFormat;
        private TextBox _txtPrefix;
        private TextBox _txtSuffix;
        private ComboBox _cmbFont;
        private NumericUpDown _numFontSize;
        private ModernButton _btnBold;
        private ModernButton _btnItalic;

        // Compact Live Preview
        private PagePreviewControl _pagePreview;
        private Label _lblPreviewTitle;
        private PillLabel _pillPreviewValue;
        private Label _lblPreviewExcerpt;

        // Pinned Action Footer
        private Panel _actionFooter;
        private CheckBox _chkOpenAfterSave;
        private ModernButton _btnApplySave;
        private ModernButton _btnExportPdf;
        private ProgressBar _progressBar;
        private Label _lblStatus;

        public MainForm(string initialFilePath = null)
        {
            _initialFilePath = initialFilePath;
            AutoScaleMode = AutoScaleMode.None;
            _dpi = AppTheme.GetDpiScale(this);

            InitializeUi();
            AppSettings settings = AppSettings.Load(AppSettings.DefaultPath);
            _mnuRemember.Checked = settings.Remember;
            ApplySettingsToUi(settings);
            UpdateUiState();
            UpdatePreviewAndSummary();
            LayoutResponsiveWorkspace();
        }

        private int S(int px)
        {
            return AppTheme.S(px, _dpi);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            LayoutResponsiveWorkspace();
            if (!string.IsNullOrWhiteSpace(_initialFilePath) && File.Exists(_initialFilePath))
            {
                LoadDocumentAsync(_initialFilePath);
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_workspaceHost != null)
            {
                LayoutResponsiveWorkspace();
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e);
            if (!e.Cancel) SaveSettings();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.O)) { PromptOpenDocument(); return true; }
            if (keyData == (Keys.Control | Keys.S)) { ApplyAndSave(); return true; }
            if (keyData == (Keys.Control | Keys.Shift | Keys.S)) { ApplyAndSave(); return true; }
            if (keyData == Keys.F5) { ReloadDocument(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_toolTip != null) { _toolTip.Dispose(); _toolTip = null; }
                if (_fontDisplayBold != null) { _fontDisplayBold.Dispose(); _fontDisplayBold = null; }
                if (_fontDisplayMuted != null) { _fontDisplayMuted.Dispose(); _fontDisplayMuted = null; }
                if (_appIcon != null) { _appIcon.Dispose(); _appIcon = null; }
            }
            base.Dispose(disposing);
        }

        private void InitializeUi()
        {
            Text = "Numerador de Páginas Word";
            StartPosition = FormStartPosition.CenterScreen;

            // Fit comfortably within current working screen area
            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            int targetW = Math.Min(S(1240), Math.Max(S(860), wa.Width - S(48)));
            int targetH = Math.Min(S(760), Math.Max(S(600), wa.Height - S(64)));
            Size = new Size(targetW, targetH);
            MinimumSize = new Size(Math.Min(S(640), wa.Width - 40), Math.Min(S(540), wa.Height - 40));

            BackColor = AppTheme.BgWindow;
            Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            AllowDrop = true;

            _toolTip = new ToolTip();
            _fontDisplayBold = new Font("Segoe UI Semibold", 9.2f);
            _fontDisplayMuted = new Font("Segoe UI", 9f);

            try
            {
                _appIcon = AppTheme.CreateAppIcon();
                Icon = _appIcon;
            }
            catch { }

            DragEnter += OnFormDragEnter;
            DragDrop += OnFormDragDrop;

            BuildToolsMenu();
            _topBar = BuildTopBar();
            _workspaceHost = BuildWorkspaceHost();
            _loadingOverlay = new LoadingOverlayControl(_dpi) { Dock = DockStyle.Fill };
            _workspaceHost.Controls.Add(_loadingOverlay);

            Controls.Add(_workspaceHost);
            Controls.Add(_topBar);
        }

        // ==================== Single Clean Top Bar ====================

        private void BuildToolsMenu()
        {
            _toolsMenu = new ContextMenuStrip
            {
                Renderer = new FlatMenuRenderer(),
                Font = new Font("Segoe UI", 9.2f)
            };

            _toolsMenu.Items.Add("Preset TCC/ABNT...", null, (s, e) => PromptAcademicPreset());
            _toolsMenu.Items.Add("Estilo ABNT (cabeçalho à direita, Arial 10)", null, (s, e) => ApplyAbntStylePreset());
            _toolsMenu.Items.Add(new ToolStripSeparator());
            _toolsMenu.Items.Add("Marcar apenas páginas ímpares", null, (s, e) => SelectParity(PageParity.Odd));
            _toolsMenu.Items.Add("Marcar apenas páginas pares", null, (s, e) => SelectParity(PageParity.Even));
            _toolsMenu.Items.Add(new ToolStripSeparator());
            _documentMenuItems.Add(_toolsMenu.Items.Add("Recarregar documento (F5)", null, (s, e) => ReloadDocument()));
            _documentMenuItems.Add(_toolsMenu.Items.Add("Salvar Word... (Ctrl+S)", null, (s, e) => ApplyAndSave()));
            _documentMenuItems.Add(_toolsMenu.Items.Add("Exportar PDF...", null, (s, e) => ExportDocumentToPdf()));
            _documentMenuItems.Add(_toolsMenu.Items.Add("Remover numeração do documento", null, (s, e) => PromptRemoveNumbering()));
            _toolsMenu.Items.Add(new ToolStripSeparator());
            _mnuRemember = new ToolStripMenuItem("Lembrar configurações") { CheckOnClick = true, Checked = true };
            _toolsMenu.Items.Add(_mnuRemember);
            _toolsMenu.Items.Add("Restaurar configurações padrão", null, (s, e) => ResetSettings());
            _toolsMenu.Items.Add("Sobre...", null, (s, e) => ShowAboutDialog());
        }

        private Panel BuildTopBar()
        {
            var bar = new Panel
            {
                Dock = DockStyle.Top,
                Height = S(62),
                BackColor = AppTheme.BgSurface,
                Padding = new Padding(S(16), S(10), S(16), S(10))
            };
            bar.Paint += (s, e) =>
            {
                using (Pen p = new Pen(AppTheme.Border))
                {
                    e.Graphics.DrawLine(p, 0, bar.Height - 1, bar.Width, bar.Height - 1);
                }
            };

            var tbl = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 1,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tbl.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            _btnOpen = new ModernButton
            {
                Text = "Abrir documento",
                Variant = ButtonVariant.Primary,
                BorderRadius = S(7),
                HorizontalPad = 16,
                VerticalPad = 6,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, S(14), 0)
            };
            _btnOpen.FitToText(_dpi, 36);
            _btnOpen.Click += (s, e) => PromptOpenDocument();
            _toolTip.SetToolTip(_btnOpen, "Abrir um documento .docx, .doc ou .rtf (Ctrl+O)");

            var titleStack = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 0, S(12), 0)
            };

            _lblFileName = new Label
            {
                Text = "Numerador de Páginas Word",
                Font = new Font("Segoe UI Semibold", 10.2f),
                ForeColor = AppTheme.TextPrimary,
                Dock = DockStyle.Top,
                Height = S(22),
                TextAlign = ContentAlignment.BottomLeft,
                AutoEllipsis = true
            };
            _lblFileSummary = new Label
            {
                Text = EmptySummaryText,
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = AppTheme.TextSecondary,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.TopLeft,
                AutoEllipsis = true
            };
            titleStack.Controls.Add(_lblFileSummary);
            titleStack.Controls.Add(_lblFileName);

            _btnTools = new ModernButton
            {
                Text = "Menu  ▾",
                Variant = ButtonVariant.Secondary,
                BorderRadius = S(7),
                HorizontalPad = 14,
                VerticalPad = 7,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0, 0, S(8), 0)
            };
            _btnTools.FitToText(_dpi, 36);
            _btnTools.Click += (s, e) =>
            {
                _toolsMenu.Show(_btnTools, new Point(_btnTools.Width - _toolsMenu.PreferredSize.Width, _btnTools.Height + S(4)));
            };

            _btnAbout = new ModernButton
            {
                Text = "Sobre",
                Variant = ButtonVariant.Ghost,
                BorderRadius = S(7),
                HorizontalPad = 12,
                VerticalPad = 7,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };
            _btnAbout.FitToText(_dpi, 36);
            _btnAbout.Click += (s, e) => ShowAboutDialog();

            tbl.Controls.Add(_btnOpen, 0, 0);
            tbl.Controls.Add(titleStack, 1, 0);
            tbl.Controls.Add(_btnTools, 2, 0);
            tbl.Controls.Add(_btnAbout, 3, 0);
            bar.Controls.Add(tbl);
            return bar;
        }

        // ==================== Responsive Workspace ====================

        private Panel BuildWorkspaceHost()
        {
            var host = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = AppTheme.BgWindow,
                AutoScroll = false
            };

            _leftCard = BuildLeftPagesCard();
            _rightCard = BuildRightSettingsCard();

            host.Controls.Add(_leftCard);
            host.Controls.Add(_rightCard);
            return host;
        }

        private void LayoutResponsiveWorkspace()
        {
            if (_workspaceHost == null || _leftCard == null || _rightCard == null) return;

            int pad = S(14);
            int gap = S(12);
            int availW = _workspaceHost.ClientSize.Width;
            int availH = _workspaceHost.ClientSize.Height;
            if (availW < 100 || availH < 100) return;

            bool shouldStack = availW < S(820);

            if (!shouldStack)
            {
                if (_isStackedMode)
                {
                    _isStackedMode = false;
                    _workspaceHost.AutoScroll = false;
                }

                // Fluid right panel (~33% of width) so the left table has generous space for all columns
                int rightW = Math.Max(S(350), Math.Min(S(400), (int)(availW * 0.33f)));
                int leftW = Math.Max(S(420), availW - pad * 2 - gap - rightW);
                int cardH = Math.Max(S(260), availH - pad * 2);

                _leftCard.SetBounds(pad, pad, leftW, cardH);
                _rightCard.SetBounds(pad + leftW + gap, pad, rightW, cardH);
            }
            else
            {
                if (!_isStackedMode)
                {
                    _isStackedMode = true;
                    _workspaceHost.AutoScroll = true;
                }

                int scrollW = SystemInformation.VerticalScrollBarWidth;
                int fullW = Math.Max(S(320), availW - pad * 2 - scrollW);
                int topH = Math.Max(S(300), (int)(availH * 0.52f));
                int bottomH = Math.Max(S(520), availH - pad);

                _leftCard.SetBounds(pad, pad, fullW, topH);
                _rightCard.SetBounds(pad, pad + topH + gap, fullW, bottomH);
            }

            UpdateSettingsInnerWidth();
            AdjustQuickBarHeight();
        }

        private void UpdateSettingsInnerWidth()
        {
            if (_settingsScroll == null || _settingsTable == null) return;
            int scrollBarW = _settingsScroll.VerticalScroll.Visible ? SystemInformation.VerticalScrollBarWidth : 0;
            int innerW = _settingsScroll.ClientSize.Width - _settingsScroll.Padding.Horizontal - scrollBarW;
            if (innerW > 120)
            {
                _settingsTable.MaximumSize = new Size(innerW, 0);
                _settingsTable.MinimumSize = new Size(innerW, 0);
                _settingsTable.Width = innerW;
            }
        }

        private void AdjustQuickBarHeight()
        {
            if (_quickBarHost == null || _quickFlow == null || !_quickBarHost.Visible) return;
            int prefH = _quickFlow.GetPreferredSize(new Size(Math.Max(100, _quickBarHost.Width - _quickBarHost.Padding.Horizontal), 0)).Height;
            _quickBarHost.Height = prefH + _quickBarHost.Padding.Vertical + 1;
        }

        // ==================== Left Pages Card ====================

        private Panel BuildLeftPagesCard()
        {
            var card = new Panel
            {
                BackColor = AppTheme.BgSurface,
                Padding = new Padding(1)
            };
            card.Paint += DrawCardOutline;

            // Responsive wrapping quick selection toolbar
            _quickBarHost = new Panel
            {
                Dock = DockStyle.Top,
                BackColor = AppTheme.BgSubtle,
                Padding = new Padding(S(12), S(8), S(12), S(8)),
                Visible = false
            };
            _quickBarHost.Paint += (s, e) =>
            {
                using (Pen p = new Pen(AppTheme.Border))
                {
                    e.Graphics.DrawLine(p, 0, _quickBarHost.Height - 1, _quickBarHost.Width, _quickBarHost.Height - 1);
                }
            };

            _quickFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                AutoSize = true,
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            _btnSelAll = CreateQuickBtn("Todas");
            _btnSelAll.Click += (s, e) => SetAllSelection(true);

            _btnSelNone = CreateQuickBtn("Nenhuma");
            _btnSelNone.Click += (s, e) => SetAllSelection(false);

            _btnSelInvert = CreateQuickBtn("Inverter");
            _btnSelInvert.Click += (s, e) => InvertSelection();

            // Group: "A partir de: [1] [OK]" kept together on wrap
            var grpFrom = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(S(6), 0, S(6), S(4)),
                BackColor = Color.Transparent
            };
            var lblFrom = new Label
            {
                Text = "A partir de:",
                AutoSize = true,
                ForeColor = AppTheme.TextSecondary,
                Font = new Font("Segoe UI", 8.8f),
                Margin = new Padding(0, S(6), S(5), 0)
            };
            _numFromPage = new NumericUpDown
            {
                Minimum = 1,
                Maximum = 9999,
                Value = 1,
                Width = S(56),
                Font = new Font("Segoe UI", 9f),
                Margin = new Padding(0, S(3), S(4), 0)
            };
            _cmbParity = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = S(82),
                Font = new Font("Segoe UI", 9f),
                Margin = new Padding(0, S(3), S(4), 0)
            };
            _cmbParity.Items.AddRange(new object[] { "Todas", "Pares", "Ímpares" }); // ordem de PageParity
            _cmbParity.SelectedIndex = 0;
            _btnApplyFrom = CreateQuickBtn("OK");
            _btnApplyFrom.Margin = new Padding(0, S(1), 0, 0);
            _btnApplyFrom.Click += (s, e) => SelectFromPage((int)_numFromPage.Value);
            grpFrom.Controls.AddRange(new Control[] { lblFrom, _numFromPage, _cmbParity, _btnApplyFrom });
            const string fromTip = "Marca da página informada até o fim (todas, pares ou ímpares) e desmarca as anteriores.";
            _toolTip.SetToolTip(lblFrom, fromTip);
            _toolTip.SetToolTip(_numFromPage, fromTip);
            _toolTip.SetToolTip(_cmbParity, fromTip);
            _toolTip.SetToolTip(_btnApplyFrom, fromTip);

            // Group: "Intervalo: [3-8, 10] [OK]" kept together on wrap
            var grpRange = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(S(4), 0, 0, S(4)),
                BackColor = Color.Transparent
            };
            var lblRange = new Label
            {
                Text = "Intervalo:",
                AutoSize = true,
                ForeColor = AppTheme.TextSecondary,
                Font = new Font("Segoe UI", 8.8f),
                Margin = new Padding(0, S(6), S(5), 0)
            };
            _txtRange = new TextBox
            {
                Width = S(96),
                Font = new Font("Segoe UI", 9f),
                Margin = new Padding(0, S(3), S(4), 0)
            };
            const string rangeTip = "Páginas a numerar, por exemplo: 3-8, 10, 12-15. As demais serão desmarcadas.";
            _toolTip.SetToolTip(lblRange, rangeTip);
            _toolTip.SetToolTip(_txtRange, rangeTip + " Pressione Enter para aplicar.");
            _txtRange.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    ApplyRangeText(_txtRange.Text);
                }
            };
            _btnApplyRange = CreateQuickBtn("Marcar");
            _btnApplyRange.Margin = new Padding(0, S(1), 0, 0);
            _btnApplyRange.Click += (s, e) => ApplyRangeText(_txtRange.Text);
            grpRange.Controls.AddRange(new Control[] { lblRange, _txtRange, _btnApplyRange });
            _toolTip.SetToolTip(_btnApplyRange, "Marca somente as páginas do intervalo digitado.");

            _quickFlow.Controls.AddRange(new Control[] { _btnSelAll, _btnSelNone, _btnSelInvert, grpFrom, grpRange, BuildViewToggle() });
            _quickBarHost.Controls.Add(_quickFlow);
            _quickBarHost.Resize += (s, e) => AdjustQuickBarHeight();

            // Clean borderless DataGridView
            _gridPages = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = Color.FromArgb(241, 245, 249),
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AutoGenerateColumns = false,
                EnableHeadersVisualStyles = false,
                Visible = false
            };

            _gridPages.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.White,
                ForeColor = AppTheme.TextSecondary,
                Font = new Font("Segoe UI Semibold", 8.8f),
                Padding = new Padding(S(8), S(6), S(8), S(6)),
                SelectionBackColor = Color.White,
                SelectionForeColor = AppTheme.TextSecondary,
                WrapMode = DataGridViewTriState.True
            };
            _gridPages.ColumnHeadersHeight = S(50);
            _gridPages.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            _gridPages.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _gridPages.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCells;
            _gridPages.RowTemplate.Height = S(40);
            _gridPages.RowTemplate.MinimumHeight = S(38);
            _gridPages.DefaultCellStyle = new DataGridViewCellStyle
            {
                Font = new Font("Segoe UI", 9.1f),
                ForeColor = AppTheme.TextPrimary,
                SelectionBackColor = AppTheme.PrimarySoftBg,
                SelectionForeColor = AppTheme.TextPrimary,
                Padding = new Padding(S(6), S(6), S(6), S(6)),
                WrapMode = DataGridViewTriState.False
            };

            var colCheck = new DataGridViewCheckBoxColumn
            {
                Name = "ColCheck",
                HeaderText = "✓",
                Width = S(42),
                MinimumWidth = S(38),
                Resizable = DataGridViewTriState.False,
                DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter }
            };
            colCheck.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;

            var colPage = new DataGridViewTextBoxColumn
            {
                Name = "ColPage",
                HeaderText = "Página",
                Width = S(74),
                MinimumWidth = S(68),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle { Font = new Font("Segoe UI Semibold", 9.1f) }
            };

            var colContent = new DataGridViewTextBoxColumn
            {
                Name = "ColContent",
                HeaderText = "Conteúdo",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                MinimumWidth = S(180),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    WrapMode = DataGridViewTriState.True,
                    Padding = new Padding(S(6), S(6), S(8), S(6))
                }
            };

            var colWords = new DataGridViewTextBoxColumn
            {
                Name = "ColWords",
                HeaderText = "Palavras",
                Width = S(80),
                MinimumWidth = S(72),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    Alignment = DataGridViewContentAlignment.MiddleRight,
                    ForeColor = AppTheme.TextSecondary,
                    SelectionForeColor = AppTheme.TextSecondary
                }
            };
            colWords.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;

            var colCharsWith = new DataGridViewTextBoxColumn
            {
                Name = "ColCharsWith",
                HeaderText = "Caracteres\ncom espaço",
                Width = S(104),
                MinimumWidth = S(94),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    Alignment = DataGridViewContentAlignment.MiddleRight,
                    ForeColor = AppTheme.TextSecondary,
                    SelectionForeColor = AppTheme.TextSecondary
                }
            };
            colCharsWith.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;

            var colCharsNo = new DataGridViewTextBoxColumn
            {
                Name = "ColCharsNo",
                HeaderText = "Caracteres\nsem espaço",
                Width = S(104),
                MinimumWidth = S(94),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    Alignment = DataGridViewContentAlignment.MiddleRight,
                    ForeColor = AppTheme.TextSecondary,
                    SelectionForeColor = AppTheme.TextSecondary
                }
            };
            colCharsNo.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;

            var colDisplay = new DataGridViewTextBoxColumn
            {
                Name = "ColDisplay",
                HeaderText = "Exibirá",
                Width = S(86),
                MinimumWidth = S(76),
                ReadOnly = true,
                DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleRight }
            };
            colDisplay.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;

            _gridPages.Columns.AddRange(new DataGridViewColumn[]
            {
                colCheck, colPage, colContent, colWords, colCharsWith, colCharsNo, colDisplay
            });

            var rowMenu = new ContextMenuStrip { Renderer = new FlatMenuRenderer() };
            rowMenu.Items.Add("Marcar / Desmarcar página", null, (s, e) => ToggleSelectedRowCheck());
            rowMenu.Items.Add("Numerar a partir desta página", null, (s, e) => SelectFromSelectedRow());
            rowMenu.Items.Add(new ToolStripSeparator());
            rowMenu.Items.Add("Personalizar texto desta página...", null, (s, e) => PromptCustomTextForSelectedRow());
            rowMenu.Items.Add("Limpar texto personalizado", null, (s, e) => ClearCustomTextForSelectedRow());
            _mnuReviewTitles = rowMenu.Items.Add("Revisar títulos desta página...", null, (s, e) => ReviewTitlesForSelectedRow());
            rowMenu.Opening += (s, e) => _mnuReviewTitles.Enabled = HasTitles();
            _gridPages.ContextMenuStrip = rowMenu;

            _gridPages.CellMouseDown += (s, e) =>
            {
                if (e.RowIndex >= 0 && e.Button == MouseButtons.Right)
                {
                    _gridPages.ClearSelection();
                    _gridPages.Rows[e.RowIndex].Selected = true;
                }
            };
            _gridPages.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex < 0 || e.ColumnIndex <= 0) return;
                if (_gridPages.Columns[e.ColumnIndex].Name == "ColContent" && _segView.SelectedIndex == 1) ReviewTitlesForSelectedRow();
                else PromptCustomTextForSelectedRow();
            };
            _gridPages.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (_gridPages.IsCurrentCellDirty && _gridPages.CurrentCell is DataGridViewCheckBoxCell)
                {
                    _gridPages.CommitEdit(DataGridViewDataErrorContexts.Commit);
                }
            };
            _gridPages.CellValueChanged += OnGridCellValueChanged;
            _gridPages.SelectionChanged += (s, e) => UpdateSelectedPageVisualPreview();
            _gridPages.CellFormatting += OnGridCellFormatting;

            _dropZone = new EmptyDropZoneControl(_dpi)
            {
                Dock = DockStyle.Fill,
                Visible = true
            };
            _dropZone.OpenClicked += (s, e) => PromptOpenDocument();

            card.Controls.Add(_dropZone);
            card.Controls.Add(_gridPages);
            card.Controls.Add(_quickBarHost);
            return card;
        }

        // ==================== Right Minimalist Settings Card ====================

        private Panel BuildRightSettingsCard()
        {
            var card = new Panel
            {
                BackColor = AppTheme.BgSurface,
                Padding = new Padding(1)
            };
            card.Paint += DrawCardOutline;

            // 1. Pinned Auto-Sized Action Footer (NEVER clips at any DPI)
            _actionFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = AppTheme.BgSubtle,
                Padding = new Padding(S(16), S(12), S(16), S(12))
            };
            _actionFooter.Paint += (s, e) =>
            {
                using (Pen p = new Pen(AppTheme.Border))
                {
                    e.Graphics.DrawLine(p, 0, 0, _actionFooter.Width, 0);
                }
            };

            var footerStack = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = Color.Transparent
            };
            footerStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _chkOpenAfterSave = new CheckBox
            {
                Text = "Abrir arquivo após salvar",
                Checked = false,
                AutoSize = true,
                Font = new Font("Segoe UI", 8.9f),
                ForeColor = AppTheme.TextPrimary,
                Margin = new Padding(0, 0, 0, S(10))
            };

            var btnRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = S(42),
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 0, 0, S(6))
            };
            btnRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 64));
            btnRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 36));
            btnRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            _btnApplySave = new ModernButton
            {
                Text = "Salvar Word...",
                Variant = ButtonVariant.Primary,
                Dock = DockStyle.Fill,
                BorderRadius = S(8),
                Font = new Font("Segoe UI Semibold", 9.6f),
                Margin = new Padding(0, 0, S(6), 0)
            };
            _btnApplySave.Click += (s, e) => ApplyAndSave();
            _toolTip.SetToolTip(_btnApplySave, "Salvar o documento numerado (Ctrl+S)");

            _btnExportPdf = new ModernButton
            {
                Text = "Exportar PDF",
                Variant = ButtonVariant.Secondary,
                Dock = DockStyle.Fill,
                BorderRadius = S(8),
                Font = new Font("Segoe UI Semibold", 9.2f),
                Margin = new Padding(0)
            };
            _btnExportPdf.Click += (s, e) => ExportDocumentToPdf();

            btnRow.Controls.Add(_btnApplySave, 0, 0);
            btnRow.Controls.Add(_btnExportPdf, 1, 0);

            _progressBar = new ProgressBar
            {
                Dock = DockStyle.Top,
                Height = S(6),
                Minimum = 0,
                Maximum = 100,
                Visible = false,
                Margin = new Padding(0, 0, 0, S(4))
            };

            _lblStatus = new Label
            {
                Text = WordComService.IsWordInstalled() ? "Pronto  •  Microsoft Word conectado" : "Pronto  •  Modo OpenXML",
                Font = new Font("Segoe UI", 8.2f),
                ForeColor = AppTheme.TextMuted,
                Dock = DockStyle.Top,
                AutoSize = true,
                MaximumSize = new Size(S(380), 0),
                Margin = new Padding(0)
            };

            footerStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footerStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footerStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footerStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            footerStack.Controls.Add(_chkOpenAfterSave, 0, 0);
            footerStack.Controls.Add(btnRow, 0, 1);
            footerStack.Controls.Add(_progressBar, 0, 2);
            footerStack.Controls.Add(_lblStatus, 0, 3);
            _actionFooter.Controls.Add(footerStack);

            // 2. Clean Scrollable Settings Body
            _settingsScroll = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = AppTheme.BgSurface,
                Padding = new Padding(S(16), S(10), S(16), S(8))
            };
            _settingsScroll.Resize += (s, e) => UpdateSettingsInnerWidth();

            _settingsTable = new TableLayoutPanel
            {
                Location = new Point(S(16), S(10)),
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = AppTheme.BgSurface
            };
            _settingsTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            int r = 0;

            // --- 1. Contagem + Início ---
            AddFieldRow(_settingsTable, ref r, "Contagem", BuildModeAndStartControl());

            // --- 2. Posição ---
            _segPosition = new SegmentedControl
            {
                Items = new[] { "Cabeçalho", "Rodapé" },
                SelectedIndex = 1,
                Dock = DockStyle.Top,
                Height = S(30)
            };
            _segPosition.SelectedIndexChanged += OnOptionChanged;
            AddFieldRow(_settingsTable, ref r, "Posição", _segPosition);

            // --- 3. Alinhamento (full words, zero abbreviations!) ---
            _segAlign = new SegmentedControl
            {
                Items = new[] { "Esquerda", "Centro", "Direita" },
                SelectedIndex = 2,
                Dock = DockStyle.Top,
                Height = S(30)
            };
            _segAlign.SelectedIndexChanged += OnOptionChanged;
            AddFieldRow(_settingsTable, ref r, "Alinhamento", _segAlign);

            // --- 4. Formato ---
            _cmbFormat = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Top,
                Font = new Font("Segoe UI", 9.2f)
            };
            _cmbFormat.Items.AddRange(new object[]
            {
                "1, 2, 3...",
                "Página 1",
                "1 / Total",
                "Página 1 de Total",
                "Página 1 de Marcadas",
                "I, II, III (Romano)",
                "i, ii, iii (romano)",
                "Personalizado"
            });
            _cmbFormat.SelectedIndex = 0;
            _cmbFormat.SelectedIndexChanged += OnOptionChanged;
            AddFieldRow(_settingsTable, ref r, "Formato", _cmbFormat);

            // Custom Prefix / Suffix (hidden unless Personalizado is selected)
            _pnlCustomFormat = BuildCustomFormatRow();
            _settingsTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _settingsTable.Controls.Add(_pnlCustomFormat, 0, r++);

            // --- 5. Fonte + Tamanho + Negrito/Itálico ---
            AddFieldRow(_settingsTable, ref r, "Fonte", BuildFontControlRow());

            // --- Divider ---
            var div = new Panel
            {
                Dock = DockStyle.Top,
                Height = 1,
                BackColor = AppTheme.Border,
                Margin = new Padding(0, S(6), 0, S(8))
            };
            _settingsTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _settingsTable.Controls.Add(div, 0, r++);

            // --- 6. Compact Visual Preview ---
            var previewCard = BuildCompactPreviewRow();
            _settingsTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _settingsTable.Controls.Add(previewCard, 0, r++);

            _settingsScroll.Controls.Add(_settingsTable);
            card.Controls.Add(_settingsScroll);
            card.Controls.Add(_actionFooter);
            return card;
        }

        private Control BuildModeAndStartControl()
        {
            var row = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Margin = new Padding(0)
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(78)));

            _segMode = new SegmentedControl
            {
                Items = new[] { "Nº Real", "Sequencial" },
                SelectedIndex = 0,
                Dock = DockStyle.Fill,
                Height = S(30),
                Margin = new Padding(0, 0, S(8), 0)
            };
            _segMode.SelectedIndexChanged += OnOptionChanged;
            _toolTip.SetToolTip(_segMode,
                "Nº Real: cada página marcada mostra sua posição no documento (a página 4 exibe 4).\n" +
                "Sequencial: numera só as páginas marcadas, em ordem (1, 2, 3...).");

            _numStart = new NumericUpDown
            {
                Minimum = 1,
                Maximum = 9999,
                Value = 1,
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.2f),
                Margin = new Padding(0, S(2), 0, 0)
            };
            _toolTip.SetToolTip(_numStart, "Número inicial. Em Nº Real, desloca a numeração (com 5, a página 1 exibe 5).");
            _numStart.ValueChanged += OnOptionChanged;

            row.Controls.Add(_segMode, 0, 0);
            row.Controls.Add(_numStart, 1, 0);
            return row;
        }

        private Panel BuildCustomFormatRow()
        {
            var pnl = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                Visible = false,
                Margin = new Padding(0, 0, 0, S(10))
            };

            var tbl = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2
            };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            _txtPrefix = new TextBox { Text = "Pág. ", Dock = DockStyle.Top, Font = new Font("Segoe UI", 9.2f), Margin = new Padding(0, 0, S(6), 0) };
            _txtPrefix.TextChanged += OnOptionChanged;
            _txtSuffix = new TextBox { Text = "", Dock = DockStyle.Top, Font = new Font("Segoe UI", 9.2f), Margin = new Padding(S(6), 0, 0, 0) };
            _txtSuffix.TextChanged += OnOptionChanged;

            var lblP = new Label { Text = "Prefixo", AutoSize = true, ForeColor = AppTheme.TextSecondary, Font = new Font("Segoe UI", 8.2f) };
            var lblS = new Label { Text = "Sufixo", AutoSize = true, ForeColor = AppTheme.TextSecondary, Font = new Font("Segoe UI", 8.2f), Margin = new Padding(S(6), 0, 0, 0) };

            tbl.Controls.Add(lblP, 0, 0);
            tbl.Controls.Add(lblS, 1, 0);
            tbl.Controls.Add(_txtPrefix, 0, 1);
            tbl.Controls.Add(_txtSuffix, 1, 1);

            pnl.Controls.Add(tbl);
            return pnl;
        }

        private Control BuildFontControlRow()
        {
            var row = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 4,
                Margin = new Padding(0)
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(66)));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(36)));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(34)));

            _cmbFont = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.2f),
                Margin = new Padding(0, S(2), S(6), 0)
            };
            _cmbFont.Items.AddRange(new object[] { "Arial", "Times New Roman", "Calibri", "Segoe UI", "Georgia", "Verdana", "Cambria" });
            _cmbFont.SelectedIndex = 0;
            _cmbFont.SelectedIndexChanged += OnOptionChanged;

            _numFontSize = new NumericUpDown
            {
                Minimum = 7,
                Maximum = 28,
                Value = 10,
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.2f),
                Margin = new Padding(0, S(2), S(6), 0)
            };
            _numFontSize.ValueChanged += OnOptionChanged;

            _btnBold = new ModernButton
            {
                Text = "N",
                Font = new Font("Segoe UI", 9.2f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                Height = S(28),
                BorderRadius = S(5),
                HorizontalPad = 4,
                VerticalPad = 2,
                Margin = new Padding(0, S(1), S(4), 0)
            };
            _btnBold.Click += (s, e) =>
            {
                _btnBold.IsToggleActive = !_btnBold.IsToggleActive;
                OnOptionChanged(s, e);
            };

            _btnItalic = new ModernButton
            {
                Text = "I",
                Font = new Font("Segoe UI", 9.2f, FontStyle.Italic),
                Dock = DockStyle.Fill,
                Height = S(28),
                BorderRadius = S(5),
                HorizontalPad = 4,
                VerticalPad = 2,
                Margin = new Padding(0, S(1), 0, 0)
            };
            _btnItalic.Click += (s, e) =>
            {
                _btnItalic.IsToggleActive = !_btnItalic.IsToggleActive;
                OnOptionChanged(s, e);
            };

            row.Controls.Add(_cmbFont, 0, 0);
            row.Controls.Add(_numFontSize, 1, 0);
            row.Controls.Add(_btnBold, 2, 0);
            row.Controls.Add(_btnItalic, 3, 0);
            return row;
        }

        private Control BuildCompactPreviewRow()
        {
            var row = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = S(182),
                ColumnCount = 2,
                Margin = new Padding(0)
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(138)));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _pagePreview = new PagePreviewControl
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0)
            };

            var info = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(S(12), S(2), 0, 0)
            };

            _lblPreviewTitle = new Label
            {
                Text = "Prévia da página",
                Font = new Font("Segoe UI Semibold", 9.4f),
                ForeColor = AppTheme.TextPrimary,
                Dock = DockStyle.Top,
                Height = S(22),
                AutoEllipsis = true
            };

            var pillWrap = new Panel
            {
                Dock = DockStyle.Top,
                Height = S(34),
                Padding = new Padding(0, S(3), 0, S(3))
            };
            _pillPreviewValue = new PillLabel(_dpi)
            {
                Text = "Sem documento",
                PillBackColor = Color.FromArgb(241, 245, 249),
                PillForeColor = AppTheme.TextMuted,
                Location = new Point(0, S(2))
            };
            pillWrap.Controls.Add(_pillPreviewValue);

            _lblPreviewExcerpt = new Label
            {
                Text = "Selecione uma página à esquerda para ver onde o número aparecerá.",
                Font = new Font("Segoe UI", 8.4f),
                ForeColor = AppTheme.TextSecondary,
                Dock = DockStyle.Fill,
                AutoEllipsis = true
            };

            info.Controls.Add(_lblPreviewExcerpt);
            info.Controls.Add(pillWrap);
            info.Controls.Add(_lblPreviewTitle);

            row.Controls.Add(_pagePreview, 0, 0);
            row.Controls.Add(info, 1, 0);
            return row;
        }

        private void AddFieldRow(TableLayoutPanel tbl, ref int rowIndex, string labelText, Control fieldControl)
        {
            var lbl = new Label
            {
                Text = labelText,
                Font = new Font("Segoe UI Semibold", 8.3f),
                ForeColor = AppTheme.TextSecondary,
                AutoSize = true,
                Margin = new Padding(0, rowIndex == 0 ? 0 : S(3), 0, S(2))
            };
            tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tbl.Controls.Add(lbl, 0, rowIndex++);

            fieldControl.Margin = new Padding(0);
            tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tbl.Controls.Add(fieldControl, 0, rowIndex++);
        }

        // ==================== Document Loading ====================

        private void PromptOpenDocument()
        {
            if (_isBusy) return;
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "Abrir documento";
                ofd.Filter = "Documentos (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf|Todos os arquivos (*.*)|*.*";
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    LoadDocumentAsync(ofd.FileName);
                }
            }
        }

        private void ReloadDocument()
        {
            if (_isBusy || _docInfo == null) return;
            LoadDocumentAsync(_docInfo.FilePath);
        }

        private void LoadDocumentAsync(string filePath)
        {
            if (_isBusy) return;
            if (!File.Exists(filePath))
            {
                MessageBox.Show(this, "Arquivo não encontrado:\n" + filePath, "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            SetBusy(true, "Lendo páginas do documento...");

            RunOnStaThread(() =>
            {
                try
                {
                    WordDocumentInfo info = WordComService.IsWordInstalled()
                        ? WordComService.InspectDocument(filePath, (cur, max, msg) => ReportProgress(cur, msg))
                        : OpenXmlFallbackService.InspectDocx(filePath);

                    SafeInvoke(() =>
                    {
                        _docInfo = info;
                        PopulateGridFromDocument();
                        SetBusy(false, "Documento lido: " + info.TotalPages + " página(s).");
                    });
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        SetBusy(false, "Falha ao abrir documento.", true);
                        MessageBox.Show(
                            this,
                            "Não foi possível abrir o documento.\n\nDetalhes: " + ex.Message,
                            "Erro ao Abrir",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);
                    });
                }
            });
        }

        private void PopulateGridFromDocument()
        {
            _suppressEvents = true;
            try
            {
                _gridPages.Rows.Clear();
                _segView.SelectedIndex = 0;
                _gridPages.Columns["ColContent"].HeaderText = "Conteúdo";

                bool hasDoc = _docInfo != null;
                _dropZone.Visible = !hasDoc;
                _quickBarHost.Visible = hasDoc;
                _gridPages.Visible = hasDoc;

                if (!hasDoc)
                {
                    _lblFileName.Text = "Numerador de Páginas Word";
                    _lblFileSummary.Text = EmptySummaryText;
                    return;
                }

                _lblFileName.Text = _docInfo.FileName;
                _numFromPage.Maximum = Math.Max(1, _docInfo.TotalPages);
                if (_numFromPage.Value > _docInfo.TotalPages) _numFromPage.Value = 1;

                var ptBr = new System.Globalization.CultureInfo("pt-BR");
                foreach (WordPageInfo page in _docInfo.Pages)
                {
                    string wordsLabel = page.WordCount.ToString("N0", ptBr);
                    string charsWithLabel = page.CharCount.ToString("N0", ptBr);
                    string charsNoLabel = page.CharCountNoSpaces.ToString("N0", ptBr);
                    int rowIdx = _gridPages.Rows.Add(
                        page.IsSelected,
                        "Pág. " + page.PageNumber,
                        page.HeadingPreview,
                        wordsLabel,
                        charsWithLabel,
                        charsNoLabel,
                        "");
                    _gridPages.Rows[rowIdx].Tag = page;
                }

                if (_gridPages.Rows.Count > 0)
                {
                    _gridPages.Rows[0].Selected = true;
                }
            }
            finally
            {
                _suppressEvents = false;
            }

            AdjustQuickBarHeight();
            UpdatePreviewAndSummary();
            UpdateUiState();
        }

        // ==================== Titles / Chapters ====================

        private Control BuildViewToggle()
        {
            _segView = new SegmentedControl
            {
                Items = new[] { "Conteúdo", "Títulos/Capítulos" },
                Width = S(250),
                Height = S(28),
                Margin = new Padding(S(6), S(1), 0, S(4))
            };
            _toolTip.SetToolTip(_segView,
                "Títulos/Capítulos: procura títulos em cada página.\n" +
                "Clique duas vezes em um título para revisar, corrigir ou desmarcar.");
            _segView.SelectedIndexChanged += (s, e) => OnViewChanged();
            return _segView;
        }

        private bool HasTitles()
        {
            return _docInfo != null && _docInfo.Pages.Count > 0 && _docInfo.Pages[0].Titles != null;
        }

        private void OnViewChanged()
        {
            if (_suppressEvents || _docInfo == null || _isBusy) return;
            if (_segView.SelectedIndex == 1 && !HasTitles()) DetectTitlesAsync();
            else RefreshContentColumn();
        }

        private void DetectTitlesAsync()
        {
            if (!WordComService.IsWordInstalled())
            {
                _segView.SelectedIndex = 0;
                MessageBox.Show(this, "Microsoft Word é necessário para detectar títulos.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            WordDocumentInfo doc = _docInfo;
            SetBusy(true, "Procurando títulos...");
            RunOnStaThread(() =>
            {
                try
                {
                    List<ParagraphInfo> paragraphs = WordComService.ReadParagraphs(
                        doc.FilePath, doc.TotalPages, (cur, max, msg) => ReportProgress(cur, msg));
                    List<List<TitleCandidate>> titles = TitleDetector.Detect(paragraphs, doc.Pages.Count);

                    SafeInvoke(() =>
                    {
                        for (int i = 0; i < doc.Pages.Count; i++) doc.Pages[i].Titles = titles[i];
                        int found = 0;
                        foreach (List<TitleCandidate> page in titles) found += page.Count;
                        SetBusy(false, found > 0 ? found + " título(s) encontrado(s)." : "Nenhum título encontrado.");
                        RefreshContentColumn();
                    });
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        SetBusy(false, "Falha ao procurar títulos.", true);
                        _segView.SelectedIndex = 0;
                        MessageBox.Show(this, "Não foi possível procurar títulos.\n\nDetalhes: " + ex.Message, "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    });
                }
            });
        }

        private void RefreshContentColumn()
        {
            if (_docInfo == null) return;
            bool titles = _segView.SelectedIndex == 1 && HasTitles();
            _gridPages.Columns["ColContent"].HeaderText = titles ? "Títulos/Capítulos" : "Conteúdo";
            _suppressEvents = true;
            try
            {
                for (int i = 0; i < _gridPages.Rows.Count && i < _docInfo.Pages.Count; i++)
                {
                    _gridPages.Rows[i].Cells["ColContent"].Value = titles
                        ? TitleDetector.Describe(_docInfo.Pages, i)
                        : _docInfo.Pages[i].HeadingPreview;
                }
            }
            finally
            {
                _suppressEvents = false;
            }
        }

        private void ReviewTitlesForSelectedRow()
        {
            int idx = GetSelectedRowIndex();
            if (_isBusy || !HasTitles() || idx < 0 || idx >= _docInfo.Pages.Count) return;
            WordPageInfo page = _docInfo.Pages[idx];

            using (var dlg = new Form())
            {
                dlg.Text = "Títulos da página " + page.PageNumber;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.ShowInTaskbar = false;
                dlg.BackColor = Color.White;
                dlg.ClientSize = new Size(S(620), S(280));
                dlg.Font = new Font("Segoe UI", 9.2f);

                var grid = new DataGridView
                {
                    Dock = DockStyle.Fill,
                    BackgroundColor = Color.White,
                    BorderStyle = BorderStyle.None,
                    RowHeadersVisible = false,
                    AllowUserToResizeRows = false,
                    AllowUserToDeleteRows = false
                };
                grid.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Usar", Width = S(50) });
                grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Título (editável)", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
                grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Origem", Width = S(150), ReadOnly = true });
                foreach (TitleCandidate c in page.Titles)
                {
                    int row = grid.Rows.Add(c.Enabled, c.Text, c.SourceLabel);
                    grid.Rows[row].Tag = c;
                }
                grid.DefaultValuesNeeded += (s, e) =>
                {
                    e.Row.Cells[0].Value = true;
                    e.Row.Cells[2].Value = "manual";
                };

                var bar = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    Height = S(50),
                    FlowDirection = FlowDirection.RightToLeft,
                    Padding = new Padding(S(8))
                };
                var btnCancel = new ModernButton { Text = "Cancelar", Variant = ButtonVariant.Secondary };
                btnCancel.FitToText(_dpi, 32, 86);
                btnCancel.Click += (s, e) => { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };
                var btnOk = new ModernButton { Text = "OK", Variant = ButtonVariant.Primary };
                btnOk.FitToText(_dpi, 32, 86);
                btnOk.Click += (s, e) => { grid.EndEdit(); dlg.DialogResult = DialogResult.OK; dlg.Close(); };
                bar.Controls.Add(btnCancel);
                bar.Controls.Add(btnOk);

                dlg.Controls.Add(grid);
                dlg.Controls.Add(bar);
                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                var updated = new List<TitleCandidate>();
                foreach (DataGridViewRow row in grid.Rows)
                {
                    if (row.IsNewRow) continue;
                    string text = (Convert.ToString(row.Cells[1].Value) ?? string.Empty).Trim();
                    if (text.Length == 0) continue;
                    var original = row.Tag as TitleCandidate;
                    updated.Add(new TitleCandidate
                    {
                        Text = text,
                        Enabled = Convert.ToBoolean(row.Cells[0].Value),
                        Source = original != null && original.Text == text ? original.Source : TitleSource.Manual
                    });
                }
                page.Titles = updated;
            }
            RefreshContentColumn();
        }

        // ==================== Selection & Presets ====================

        private void SetAllSelection(bool selected)
        {
            if (_docInfo == null || _isBusy) return;
            foreach (WordPageInfo page in _docInfo.Pages) page.IsSelected = selected;
            SyncGridCheckboxesFromModel();
            UpdatePreviewAndSummary();
        }

        private void InvertSelection()
        {
            if (_docInfo == null || _isBusy) return;
            foreach (WordPageInfo page in _docInfo.Pages) page.IsSelected = !page.IsSelected;
            SyncGridCheckboxesFromModel();
            UpdatePreviewAndSummary();
        }

        private void SelectParity(PageParity parity)
        {
            _cmbParity.SelectedIndex = (int)parity;
            SelectFromPage((int)_numFromPage.Value);
        }

        private void SelectFromPage(int startPage)
        {
            if (_docInfo == null || _isBusy) return;
            int clamped = Math.Max(1, Math.Min(_docInfo.TotalPages, startPage));
            PageParity parity = (PageParity)_cmbParity.SelectedIndex;
            int count = NumberingCalculator.SelectFrom(_docInfo.Pages, clamped, parity);
            SyncGridCheckboxesFromModel();
            UpdatePreviewAndSummary();
            string which = parity == PageParity.Even ? "páginas pares" : (parity == PageParity.Odd ? "páginas ímpares" : "todas as páginas");
            SetStatus("Marcadas " + which + " a partir da " + clamped + " (" + count + ").");
        }

        private void ApplyRangeText(string expression)
        {
            if (_docInfo == null || _isBusy) return;
            string error;
            HashSet<int> selectedSet = NumberingCalculator.ParsePageRange(expression, _docInfo.TotalPages, out error);
            if (error != null)
            {
                MessageBox.Show(this, error, "Intervalo Inválido", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            foreach (WordPageInfo page in _docInfo.Pages) page.IsSelected = selectedSet.Contains(page.PageNumber);
            SyncGridCheckboxesFromModel();
            UpdatePreviewAndSummary();
            SetStatus("Intervalo aplicado: " + selectedSet.Count + " página(s).");
        }

        private void PromptAcademicPreset()
        {
            if (_isBusy) return;

            bool hasDoc = _docInfo != null;
            int skipCount;
            using (var dlg = new Form())
            {
                dlg.Text = "Preset TCC/ABNT";
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.ShowInTaskbar = false;
                dlg.BackColor = Color.White;
                dlg.ClientSize = new Size(S(440), S(232));
                dlg.Font = new Font("Segoe UI", 9.2f);

                var lblInfo = new Label
                {
                    Text = "Ao aplicar, a numeração passa a ser:\nNº Real, começando em 1, no rodapé, alinhada à direita.\n" +
                           "Formato e fonte não mudam.",
                    Left = S(18), Top = S(14), Width = S(404), Height = S(64), ForeColor = AppTheme.TextPrimary
                };
                var chkSkip = new CheckBox
                {
                    Text = "Desmarcar as primeiras páginas (capa e pré-textuais):",
                    Left = S(18), Top = S(86), Width = S(340), Height = S(26),
                    Checked = hasDoc && _docInfo.TotalPages > 1,
                    Enabled = hasDoc && _docInfo.TotalPages > 1
                };
                var numSkip = new NumericUpDown
                {
                    Minimum = 1,
                    Maximum = hasDoc ? Math.Max(1, _docInfo.TotalPages - 1) : 1,
                    Value = 1,
                    Left = S(362), Top = S(88), Width = S(60),
                    Enabled = chkSkip.Checked
                };
                chkSkip.CheckedChanged += (s, e) => numSkip.Enabled = chkSkip.Checked;

                var lblNote = new Label
                {
                    Text = hasDoc
                        ? "1 = só a capa. As marcações das demais páginas são mantidas."
                        : "Abra um documento para escolher as páginas sem número.",
                    Left = S(18), Top = S(120), Width = S(404), Height = S(40), ForeColor = AppTheme.TextSecondary
                };

                var btnCancel = new ModernButton { Text = "Cancelar", Variant = ButtonVariant.Secondary };
                btnCancel.FitToText(_dpi, 32, 86);
                btnCancel.Location = new Point(S(422) - btnCancel.Width, S(180));
                btnCancel.Click += (s, e) => { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                var btnOk = new ModernButton { Text = "Aplicar", Variant = ButtonVariant.Primary };
                btnOk.FitToText(_dpi, 32, 86);
                btnOk.Location = new Point(btnCancel.Left - S(8) - btnOk.Width, S(180));
                btnOk.Click += (s, e) => { dlg.DialogResult = DialogResult.OK; dlg.Close(); };

                dlg.Controls.AddRange(new Control[] { lblInfo, chkSkip, numSkip, lblNote, btnOk, btnCancel });
                dlg.KeyPreview = true;
                dlg.KeyDown += (s, e) =>
                {
                    if (e.KeyCode == Keys.Enter) { dlg.DialogResult = DialogResult.OK; dlg.Close(); }
                    else if (e.KeyCode == Keys.Escape) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); }
                };

                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                skipCount = chkSkip.Checked ? (int)numSkip.Value : 0;
            }

            ApplyAcademicPreset(skipCount);
        }

        private void ApplyAcademicPreset(int skipCount)
        {
            _suppressEvents = true;
            try
            {
                _segMode.SelectedIndex = (int)NumberingMode.RealPageNumber;
                _numStart.Value = 1;
                _segPosition.SelectedIndex = (int)NumberPosition.Footer;
                _segAlign.SelectedIndex = (int)HorizontalAlign.Right;
            }
            finally
            {
                _suppressEvents = false;
            }

            if (_docInfo != null && skipCount > 0)
            {
                NumberingCalculator.UnselectLeadingPages(_docInfo.Pages, skipCount);
                SyncGridCheckboxesFromModel();
            }
            UpdatePreviewAndSummary();
            SetStatus("Preset TCC/ABNT aplicado" +
                (skipCount > 0 ? " (" + skipCount + " página(s) inicial(is) sem número)." : "."));
        }

        private void ApplyAbntStylePreset()
        {
            _suppressEvents = true;
            try
            {
                _segMode.SelectedIndex = 0;
                _numStart.Value = 1;
                _cmbFormat.SelectedIndex = 0;
                _pnlCustomFormat.Visible = false;
                _segPosition.SelectedIndex = 0; // Cabeçalho
                _segAlign.SelectedIndex = 2; // Direita
                _cmbFont.SelectedItem = "Arial";
                _numFontSize.Value = 10;
                _btnBold.IsToggleActive = false;
                _btnItalic.IsToggleActive = false;
            }
            finally
            {
                _suppressEvents = false;
            }
            UpdatePreviewAndSummary();
            SetStatus("Padrão ABNT aplicado (Cabeçalho à direita, Arial 10).");
        }

        private void ResetSettings()
        {
            ApplySettingsToUi(new AppSettings());
            _suppressEvents = true;
            try
            {
                _numStart.Value = 1;
                _cmbParity.SelectedIndex = 0;
                _chkOpenAfterSave.Checked = false;
            }
            finally
            {
                _suppressEvents = false;
            }
            UpdatePreviewAndSummary();
            SetStatus("Configurações padrão restauradas.");
        }

        private void ApplySettingsToUi(AppSettings settings)
        {
            _suppressEvents = true;
            try
            {
                _segMode.SelectedIndex = (int)settings.Mode;
                _segPosition.SelectedIndex = (int)settings.Position;
                _segAlign.SelectedIndex = (int)settings.Alignment;
                _cmbFormat.SelectedIndex = (int)settings.FormatStyle;
                _pnlCustomFormat.Visible = settings.FormatStyle == NumberFormatStyle.Custom;
                _txtPrefix.Text = settings.CustomPrefix;
                _txtSuffix.Text = settings.CustomSuffix;
                _cmbFont.SelectedIndex = Math.Max(0, _cmbFont.Items.IndexOf(settings.FontName));
                _numFontSize.Value = Math.Max(_numFontSize.Minimum, Math.Min(_numFontSize.Maximum, settings.FontSize));
                _btnBold.IsToggleActive = settings.Bold;
                _btnItalic.IsToggleActive = settings.Italic;
            }
            finally
            {
                _suppressEvents = false;
            }
        }

        private void SaveSettings()
        {
            NumberingOptions opts = ReadOptionsFromUi();
            new AppSettings
            {
                Remember = _mnuRemember.Checked,
                Mode = opts.Mode,
                Position = opts.Position,
                Alignment = opts.Alignment,
                FormatStyle = opts.FormatStyle,
                CustomPrefix = opts.CustomPrefix,
                CustomSuffix = opts.CustomSuffix,
                FontName = opts.FontName,
                FontSize = (int)opts.FontSize,
                Bold = opts.Bold,
                Italic = opts.Italic
            }.Save(AppSettings.DefaultPath);
        }

        private int GetSelectedRowIndex()
        {
            if (_gridPages.SelectedRows.Count > 0) return _gridPages.SelectedRows[0].Index;
            if (_gridPages.CurrentCell != null) return _gridPages.CurrentCell.RowIndex;
            return -1;
        }

        private void ToggleSelectedRowCheck()
        {
            int idx = GetSelectedRowIndex();
            if (_docInfo == null || idx < 0 || idx >= _docInfo.Pages.Count) return;
            _docInfo.Pages[idx].IsSelected = !_docInfo.Pages[idx].IsSelected;
            SyncGridCheckboxesFromModel();
            UpdatePreviewAndSummary();
        }

        private void SelectFromSelectedRow()
        {
            int idx = GetSelectedRowIndex();
            if (_docInfo == null || idx < 0 || idx >= _docInfo.Pages.Count) return;
            int p = _docInfo.Pages[idx].PageNumber;
            _numFromPage.Value = p;
            SelectFromPage(p);
        }

        private void PromptCustomTextForSelectedRow()
        {
            int idx = GetSelectedRowIndex();
            if (_docInfo == null || idx < 0 || idx >= _docInfo.Pages.Count) return;
            WordPageInfo page = _docInfo.Pages[idx];
            string input = ShowInputDialog(
                "Texto da Página " + page.PageNumber,
                "Texto personalizado para esta página (deixe vazio para automático):",
                page.CustomOverride);
            if (input == null) return;

            page.CustomOverride = input.Trim();
            if (!string.IsNullOrEmpty(page.CustomOverride))
            {
                page.IsSelected = true;
                SyncGridCheckboxesFromModel();
            }
            UpdatePreviewAndSummary();
        }

        private void ClearCustomTextForSelectedRow()
        {
            int idx = GetSelectedRowIndex();
            if (_docInfo == null || idx < 0 || idx >= _docInfo.Pages.Count) return;
            _docInfo.Pages[idx].CustomOverride = string.Empty;
            UpdatePreviewAndSummary();
        }

        private void SyncGridCheckboxesFromModel()
        {
            _suppressEvents = true;
            try
            {
                for (int i = 0; i < _gridPages.Rows.Count && _docInfo != null && i < _docInfo.Pages.Count; i++)
                {
                    _gridPages.Rows[i].Cells["ColCheck"].Value = _docInfo.Pages[i].IsSelected;
                }
                // A caixa em foco fica em modo de edição e não redesenha sozinha.
                if (_gridPages.CurrentCell is DataGridViewCheckBoxCell) _gridPages.RefreshEdit();
            }
            finally
            {
                _suppressEvents = false;
            }
        }

        // ==================== Options & Live Preview ====================

        private NumberingOptions ReadOptionsFromUi()
        {
            return new NumberingOptions
            {
                Mode = (NumberingMode)_segMode.SelectedIndex,
                StartNumber = (int)_numStart.Value,
                FormatStyle = (NumberFormatStyle)Math.Max(0, _cmbFormat.SelectedIndex),
                CustomPrefix = _txtPrefix.Text,
                CustomSuffix = _txtSuffix.Text,
                Position = (NumberPosition)_segPosition.SelectedIndex,
                Alignment = (HorizontalAlign)_segAlign.SelectedIndex,
                FontName = _cmbFont.SelectedItem != null ? _cmbFont.SelectedItem.ToString() : "Arial",
                FontSize = (float)_numFontSize.Value,
                Bold = _btnBold.IsToggleActive,
                Italic = _btnItalic.IsToggleActive,
                ReplaceExistingInTarget = true,
                SaveAsNewFile = true,
                OpenAfterSave = _chkOpenAfterSave.Checked
            };
        }

        private void OnOptionChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            _pnlCustomFormat.Visible = (_cmbFormat.SelectedIndex == (int)NumberFormatStyle.Custom);
            UpdatePreviewAndSummary();
        }

        private void OnGridCellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_suppressEvents || _docInfo == null || e.RowIndex < 0 || e.RowIndex >= _docInfo.Pages.Count) return;
            if (e.ColumnIndex == 0)
            {
                object val = _gridPages.Rows[e.RowIndex].Cells[0].Value;
                _docInfo.Pages[e.RowIndex].IsSelected = val != null && Convert.ToBoolean(val);
                UpdatePreviewAndSummary();
            }
        }

        private void OnGridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_docInfo == null || e.RowIndex < 0 || e.RowIndex >= _docInfo.Pages.Count) return;
            if (e.ColumnIndex == 6)
            {
                bool numbered = e.RowIndex < _assignments.Count && _assignments[e.RowIndex].IsNumbered;
                if (numbered && _highlightRealNumbers)
                {
                    e.CellStyle.BackColor = AppTheme.PrimarySoftBg;
                }
                if (numbered)
                {
                    e.CellStyle.ForeColor = AppTheme.PrimaryHover;
                    e.CellStyle.SelectionForeColor = AppTheme.PrimaryHover;
                    e.CellStyle.Font = _fontDisplayBold;
                }
                else
                {
                    e.CellStyle.ForeColor = AppTheme.TextMuted;
                    e.CellStyle.SelectionForeColor = AppTheme.TextMuted;
                    e.CellStyle.Font = _fontDisplayMuted;
                }
            }
        }

        private void UpdatePreviewAndSummary()
        {
            if (_docInfo == null)
            {
                _assignments = new List<PageNumberAssignment>();
                _lblFileName.Text = "Numerador de Páginas Word";
                _lblFileSummary.Text = EmptySummaryText;
                _lblPreviewTitle.Text = "Prévia da página";
                _pillPreviewValue.Text = "Sem documento";
                _pillPreviewValue.PillBackColor = Color.FromArgb(241, 245, 249);
                _pillPreviewValue.PillForeColor = AppTheme.TextMuted;
                _lblPreviewExcerpt.Text = "Selecione uma página à esquerda para visualizar a numeração.";
                _pagePreview.SetPreview(null, null, null);
                return;
            }

            NumberingOptions opts = ReadOptionsFromUi();
            _assignments = NumberingCalculator.ComputeAssignments(_docInfo.Pages, opts);

            int selectedCount = 0;
            _highlightRealNumbers = opts.Mode == NumberingMode.RealPageNumber &&
                                    _docInfo.Pages.Exists(p => !p.IsSelected);
            string realTip = !_highlightRealNumbers ? string.Empty
                : "Nº Real: a página mantém o número da sua posição no documento" +
                  (opts.StartNumber > 1 ? " (somado ao início " + opts.StartNumber + ")" : "") +
                  ", mesmo com páginas desmarcadas.";
            DataGridViewColumn colDisplay = _gridPages.Columns["ColDisplay"];
            colDisplay.HeaderText = _highlightRealNumbers ? "Exibirá ⓘ" : "Exibirá";
            colDisplay.HeaderCell.ToolTipText = realTip;
            colDisplay.HeaderCell.Style.ForeColor = _highlightRealNumbers ? AppTheme.PrimaryHover : AppTheme.TextSecondary;
            _suppressEvents = true;
            try
            {
                for (int i = 0; i < _assignments.Count && i < _gridPages.Rows.Count; i++)
                {
                    PageNumberAssignment a = _assignments[i];
                    bool isCustom = !string.IsNullOrWhiteSpace(_docInfo.Pages[i].CustomOverride);
                    _gridPages.Rows[i].Cells["ColDisplay"].ToolTipText = a.IsNumbered && !isCustom ? realTip : string.Empty;
                    if (a.IsNumbered)
                    {
                        selectedCount++;
                        _gridPages.Rows[i].Cells["ColDisplay"].Value = a.DisplayText;
                    }
                    else
                    {
                        _gridPages.Rows[i].Cells["ColDisplay"].Value = "—";
                    }
                }
            }
            finally
            {
                _suppressEvents = false;
            }

            int total = _docInfo.TotalPages;
            int unselected = Math.Max(0, total - selectedCount);
            _lblFileSummary.Text =
                total + (total == 1 ? " página" : " páginas") +
                "  •  " + selectedCount + " numerada(s)" +
                "  •  " + unselected + " sem número";

            _gridPages.InvalidateColumn(6);
            UpdateSelectedPageVisualPreview();
        }

        private void UpdateSelectedPageVisualPreview()
        {
            if (_docInfo == null || _docInfo.Pages.Count == 0)
            {
                _pagePreview.SetPreview(null, null, null);
                return;
            }

            int idx = GetSelectedRowIndex();
            if (idx < 0 || idx >= _docInfo.Pages.Count) idx = 0;

            WordPageInfo page = _docInfo.Pages[idx];
            PageNumberAssignment assignment = idx < _assignments.Count ? _assignments[idx] : null;
            NumberingOptions opts = ReadOptionsFromUi();

            var ptBr = new System.Globalization.CultureInfo("pt-BR");
            _lblPreviewTitle.Text = "Página " + page.PageNumber + " de " + _docInfo.TotalPages;
            if (assignment != null && assignment.IsNumbered)
            {
                _pillPreviewValue.Text = "Exibirá: " + assignment.DisplayText;
                _pillPreviewValue.PillBackColor = AppTheme.PrimarySoftBg;
                _pillPreviewValue.PillForeColor = AppTheme.PrimaryHover;
            }
            else
            {
                _pillPreviewValue.Text = "Sem número";
                _pillPreviewValue.PillBackColor = Color.FromArgb(241, 245, 249);
                _pillPreviewValue.PillForeColor = AppTheme.TextMuted;
            }

            string statsLine = page.WordCount.ToString("N0", ptBr) + " palavras" + Environment.NewLine +
                               page.CharCount.ToString("N0", ptBr) + " caracteres com espaço" + Environment.NewLine +
                               page.CharCountNoSpaces.ToString("N0", ptBr) + " caracteres sem espaço";
            string excerptBody = !string.IsNullOrWhiteSpace(page.TextPreview)
                ? page.TextPreview
                : "(Página em branco ou somente imagens)";
            _lblPreviewExcerpt.Text = statsLine + Environment.NewLine + Environment.NewLine + excerptBody;
            _pagePreview.SetPreview(page, assignment, opts);
        }

        // ==================== Apply / Remove / Export ====================

        private List<WordPageInfo> ClonePagesSnapshot()
        {
            var pagesSnapshot = new List<WordPageInfo>(_docInfo.Pages.Count);
            foreach (var p in _docInfo.Pages)
            {
                pagesSnapshot.Add(new WordPageInfo
                {
                    PageNumber = p.PageNumber,
                    HeadingPreview = p.HeadingPreview,
                    TextPreview = p.TextPreview,
                    WordCount = p.WordCount,
                    CharCount = p.CharCount,
                    CharCountNoSpaces = p.CharCountNoSpaces,
                    SectionIndex = p.SectionIndex,
                    IsSelected = p.IsSelected,
                    CustomOverride = p.CustomOverride
                });
            }
            return pagesSnapshot;
        }

        private void ApplyAndSave()
        {
            if (_isBusy || _docInfo == null) return;

            if (!WordComService.IsWordInstalled())
            {
                MessageBox.Show(
                    this,
                    "Microsoft Word não foi detectado neste computador.\nPara gravar a numeração no documento, o Microsoft Word precisa estar instalado.",
                    "Microsoft Word Necessário",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            NumberingOptions opts = ReadOptionsFromUi();
            string outputPath;

            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "Escolher onde salvar o documento numerado";
                sfd.Filter = SaveFilter;
                sfd.FilterIndex = SaveFilterIndex(_docInfo.FilePath);
                sfd.InitialDirectory = Path.GetDirectoryName(_docInfo.FilePath);
                sfd.FileName = Path.GetFileName(NumberingCalculator.BuildDefaultOutputPath(_docInfo.FilePath));
                sfd.OverwritePrompt = true;
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                outputPath = sfd.FileName;
            }

            List<WordPageInfo> pagesSnapshot = ClonePagesSnapshot();
            string sourcePath = _docInfo.FilePath;
            SetBusy(true, "Aplicando numeração no Word...");

            RunOnStaThread(() =>
            {
                try
                {
                    ApplyResult result = WordComService.ApplyNumbering(
                        sourcePath, outputPath, pagesSnapshot, opts, false,
                        (cur, max, msg) => ReportProgress(cur, msg));

                    SafeInvoke(() =>
                    {
                        SetBusy(false, result.Message);
                        if (opts.OpenAfterSave && File.Exists(result.OutputPath))
                        {
                            try { Process.Start(new ProcessStartInfo(result.OutputPath) { UseShellExecute = true }); } catch { }
                        }
                        ShowSuccessDialog("Documento salvo com sucesso", result.Message, result.OutputPath);
                    });
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        SetBusy(false, "Erro ao aplicar numeração.", true);
                        MessageBox.Show(
                            this,
                            "Não foi possível salvar o documento.\nVerifique se o arquivo de destino não está aberto no Word.\n\nDetalhes: " + ex.Message,
                            "Erro ao Salvar",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);
                    });
                }
            });
        }

        private const string SaveFilter =
            "Documento Word (*.docx)|*.docx|Documento Word 97-2003 (*.doc)|*.doc|Formato Rich Text (*.rtf)|*.rtf";

        private static int SaveFilterIndex(string sourcePath)
        {
            string ext = Path.GetExtension(sourcePath).ToLowerInvariant();
            return ext == ".doc" ? 2 : (ext == ".rtf" ? 3 : 1);
        }

        private void PromptRemoveNumbering()
        {
            if (_isBusy || _docInfo == null) return;
            if (!WordComService.IsWordInstalled())
            {
                MessageBox.Show(this, "Microsoft Word é necessário para remover a numeração.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var dr = MessageBox.Show(
                this,
                "Limpar a numeração de Cabeçalho e Rodapé do documento?",
                "Remover Numeração",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (dr != DialogResult.Yes) return;

            string outputPath;
            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "Escolher onde salvar o documento sem numeração";
                sfd.Filter = SaveFilter;
                sfd.FilterIndex = SaveFilterIndex(_docInfo.FilePath);
                sfd.InitialDirectory = Path.GetDirectoryName(_docInfo.FilePath);
                sfd.FileName = Path.GetFileNameWithoutExtension(_docInfo.FilePath) + "_sem_numeracao" + Path.GetExtension(_docInfo.FilePath);
                sfd.OverwritePrompt = true;
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                outputPath = sfd.FileName;
            }
            string sourcePath = _docInfo.FilePath;

            SetBusy(true, "Removendo numeração...");
            RunOnStaThread(() =>
            {
                try
                {
                    ApplyResult result = WordComService.RemoveAllNumbering(
                        sourcePath, outputPath, true, true,
                        (cur, max, msg) => ReportProgress(cur, msg));

                    SafeInvoke(() =>
                    {
                        SetBusy(false, result.Message);
                        SetAllSelection(false); // só depois de liberar: é ignorado durante a operação
                        ShowSuccessDialog("Numeração removida", result.Message, result.OutputPath);
                    });
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        SetBusy(false, "Erro ao remover numeração.", true);
                        MessageBox.Show(this, "Erro ao remover numeração:\n" + ex.Message, "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    });
                }
            });
        }

        private void ExportDocumentToPdf()
        {
            if (_isBusy || _docInfo == null) return;
            if (!WordComService.IsWordInstalled())
            {
                MessageBox.Show(this, "Microsoft Word é necessário para exportar PDF.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "Exportar Documento Numerado para PDF";
                sfd.Filter = "Arquivo PDF (*.pdf)|*.pdf";
                sfd.InitialDirectory = Path.GetDirectoryName(_docInfo.FilePath);
                sfd.FileName = Path.GetFileNameWithoutExtension(_docInfo.FilePath) + "_numerado.pdf";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                string pdfTarget = sfd.FileName;
                string tempDocx = Path.Combine(Path.GetTempPath(), "numword_" + Guid.NewGuid().ToString("N") + Path.GetExtension(_docInfo.FilePath));
                NumberingOptions opts = ReadOptionsFromUi();
                string sourcePath = _docInfo.FilePath;
                List<WordPageInfo> pagesSnapshot = ClonePagesSnapshot();

                SetBusy(true, "Gerando PDF...");
                RunOnStaThread(() =>
                {
                    try
                    {
                        ApplyResult res = WordComService.ApplyNumbering(
                            sourcePath, tempDocx, pagesSnapshot, opts, true,
                            (cur, max, msg) => ReportProgress(cur, msg));

                        if (string.IsNullOrEmpty(res.PdfPath) || !File.Exists(res.PdfPath))
                        {
                            throw new IOException("O Microsoft Word não gerou o arquivo PDF.");
                        }
                        File.Copy(res.PdfPath, pdfTarget, true);
                        try { File.Delete(res.PdfPath); } catch { }
                        try { File.Delete(tempDocx); } catch { }

                        SafeInvoke(() =>
                        {
                            SetBusy(false, "PDF exportado com sucesso.");
                            if (opts.OpenAfterSave && File.Exists(pdfTarget))
                            {
                                try { Process.Start(new ProcessStartInfo(pdfTarget) { UseShellExecute = true }); } catch { }
                            }
                            ShowSuccessDialog("PDF exportado com sucesso", "Arquivo PDF gerado com a numeração aplicada.", pdfTarget);
                        });
                    }
                    catch (Exception ex)
                    {
                        try { File.Delete(tempDocx); } catch { }
                        SafeInvoke(() =>
                        {
                            SetBusy(false, "Erro ao exportar PDF.", true);
                            MessageBox.Show(this, "Erro ao exportar PDF:\n" + ex.Message, "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        });
                    }
                });
            }
        }

        // ==================== Drag & Drop ====================

        private void OnFormDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0 && IsSupportedWordFile(files[0]))
                {
                    e.Effect = DragDropEffects.Copy;
                    return;
                }
            }
            e.Effect = DragDropEffects.None;
        }

        private void OnFormDragDrop(object sender, DragEventArgs e)
        {
            if (_isBusy) return;
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0 && IsSupportedWordFile(files[0]))
                {
                    LoadDocumentAsync(files[0]);
                }
            }
        }

        private static bool IsSupportedWordFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".docx" || ext == ".doc" || ext == ".rtf";
        }

        // ==================== UI Helpers ====================

        private void SetStatus(string message, bool isError = false)
        {
            _lblStatus.ForeColor = isError ? Color.FromArgb(185, 28, 28) : AppTheme.TextMuted;
            _lblStatus.Text = message;
        }

        private void SetBusy(bool busy, string message, bool isError = false)
        {
            _isBusy = busy;
            SetStatus(message, isError);
            _progressBar.Visible = busy;
            if (!busy) _progressBar.Value = 0;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
            if (_loadingOverlay != null)
            {
                if (_leftCard != null) _leftCard.Visible = !busy;
                if (_rightCard != null) _rightCard.Visible = !busy;
                if (busy) _loadingOverlay.StartLoading(message);
                else _loadingOverlay.StopLoading();
            }
            UpdateUiState();
        }

        private void SafeInvoke(Action action)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke(action); } catch { }
        }

        private void ReportProgress(int percent, string message)
        {
            SafeInvoke(() =>
            {
                int clamped = Math.Max(0, Math.Min(100, percent));
                _progressBar.Value = clamped;
                SetStatus(message);
                if (_loadingOverlay != null && _loadingOverlay.Visible)
                {
                    _loadingOverlay.UpdateLoading(clamped, message);
                }
            });
        }

        private void UpdateUiState()
        {
            bool hasDoc = _docInfo != null;
            _btnOpen.Enabled = !_isBusy;
            _btnTools.Enabled = !_isBusy;
            _btnSelAll.Enabled = !_isBusy && hasDoc;
            _btnSelNone.Enabled = !_isBusy && hasDoc;
            _btnSelInvert.Enabled = !_isBusy && hasDoc;
            _numFromPage.Enabled = !_isBusy && hasDoc;
            _cmbParity.Enabled = !_isBusy && hasDoc;
            _segView.Enabled = !_isBusy && hasDoc;
            _btnApplyFrom.Enabled = !_isBusy && hasDoc;
            _txtRange.Enabled = !_isBusy && hasDoc;
            _btnApplyRange.Enabled = !_isBusy && hasDoc;
            _gridPages.Enabled = !_isBusy && hasDoc;
            _btnApplySave.Enabled = !_isBusy && hasDoc;
            _btnExportPdf.Enabled = !_isBusy && hasDoc;
            foreach (ToolStripItem item in _documentMenuItems) item.Enabled = !_isBusy && hasDoc;
        }

        private ModernButton CreateQuickBtn(string text)
        {
            var btn = new ModernButton
            {
                Text = text,
                Variant = ButtonVariant.Secondary,
                BorderRadius = S(6),
                HorizontalPad = 10,
                VerticalPad = 4,
                Font = new Font("Segoe UI Semibold", 8.6f),
                Margin = new Padding(0, S(1), S(6), S(4))
            };
            btn.FitToText(_dpi, 28);
            return btn;
        }

        private static void RunOnStaThread(Action action)
        {
            var thread = new Thread(() => action()) { IsBackground = true };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        private static void DrawCardOutline(object sender, PaintEventArgs e)
        {
            Control c = (Control)sender;
            using (Pen p = new Pen(AppTheme.Border))
            {
                e.Graphics.DrawRectangle(p, 0, 0, c.Width - 1, c.Height - 1);
            }
        }

        private void ShowAboutDialog()
        {
            using (var dlg = new ModernAboutDialog(_dpi))
            {
                dlg.ShowDialog(this);
            }
        }

        private void ShowSuccessDialog(string title, string subtitle, string filePath)
        {
            using (var dlg = new ModernSuccessDialog(title, subtitle, filePath, _dpi))
            {
                dlg.ShowDialog(this);
            }
        }

        private string ShowInputDialog(string title, string prompt, string defaultValue)
        {
            using (var dlg = new Form())
            {
                dlg.Text = title;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.BackColor = Color.White;
                dlg.ClientSize = new Size(S(400), S(144));
                dlg.Font = new Font("Segoe UI", 9.2f);

                var lbl = new Label { Text = prompt, Left = S(18), Top = S(14), Width = S(364), Height = S(36), ForeColor = AppTheme.TextPrimary };
                var txt = new TextBox { Text = defaultValue ?? "", Left = S(18), Top = S(54), Width = S(364) };

                var btnCancel = new ModernButton { Text = "Cancelar", Variant = ButtonVariant.Secondary };
                btnCancel.FitToText(_dpi, 32, 86);
                btnCancel.Location = new Point(S(382) - btnCancel.Width, S(96));
                btnCancel.Click += (s, e) => { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); };

                var btnOk = new ModernButton { Text = "OK", Variant = ButtonVariant.Primary };
                btnOk.FitToText(_dpi, 32, 86);
                btnOk.Location = new Point(btnCancel.Left - S(8) - btnOk.Width, S(96));
                btnOk.Click += (s, e) => { dlg.DialogResult = DialogResult.OK; dlg.Close(); };

                dlg.Controls.AddRange(new Control[] { lbl, txt, btnOk, btnCancel });
                dlg.KeyPreview = true;
                dlg.KeyDown += (s, e) =>
                {
                    if (e.KeyCode == Keys.Enter) { dlg.DialogResult = DialogResult.OK; dlg.Close(); }
                    else if (e.KeyCode == Keys.Escape) { dlg.DialogResult = DialogResult.Cancel; dlg.Close(); }
                };

                return dlg.ShowDialog(this) == DialogResult.OK ? txt.Text : null;
            }
        }
    }
}
