using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using RevisionChangeFinder.Application;
using RevisionChangeFinder.Domain;
using RevisionChangeFinder.Infrastructure;

namespace RevisionChangeFinder.Presentation
{
    public partial class MainForm : Form
    {
        private const string AllColumnsOption = "Column: All Columns";

        private static readonly Color CanvasColor = Color.FromArgb(244, 246, 249);
        private static readonly Color CardBorderColor = Color.FromArgb(226, 232, 240);
        private static readonly Color InputBorderColor = Color.FromArgb(203, 213, 225);
        private static readonly Color TextDark = Color.FromArgb(15, 23, 42);
        private static readonly Color TextMuted = Color.FromArgb(100, 116, 139);

        private static readonly Color ModifiedBackColor = Color.FromArgb(254, 243, 199);
        private static readonly Color ModifiedForeColor = Color.FromArgb(180, 83, 9);
        private static readonly Color AddedBackColor = Color.FromArgb(220, 252, 231);
        private static readonly Color AddedForeColor = Color.FromArgb(5, 150, 105);
        private static readonly Color RemovedBackColor = Color.FromArgb(254, 226, 226);
        private static readonly Color RemovedForeColor = Color.FromArgb(220, 38, 38);
        private static readonly Color UnchangedForeColor = Color.FromArgb(51, 65, 85);

        private readonly CompareService _service;
        private readonly ExcelExporter _exporter = new ExcelExporter();
        private CompareResult _result;
        private string _oldFilePath = string.Empty;
        private string _newFilePath = string.Empty;
        private string _lastBrowseFolder;
        private ChangeType? _statusFilter = null;

        // Dashboard layout controls
        private Panel _pnlHeader;
        private Button _btnCompare;
        private Button _btnExport;

        private Panel _pnlBody;
        private Panel _pnlOldCard;
        private Panel _pnlNewCard;
        private Panel _pnlSwapIcon;
        private Button _btnBrowseOld;
        private Button _btnBrowseNew;
        private Label _lblOldFileName;
        private Label _lblOldMeta;
        private Label _lblNewFileName;
        private Label _lblNewMeta;
        private bool _oldDragHover;
        private bool _newDragHover;

        private Panel _pnlStatModified;
        private Panel _pnlStatAdded;
        private Panel _pnlStatRemoved;
        private Panel _pnlStatUnchanged;

        private Panel _pnlGridCard;
        private Panel _pnlToolbar;
        private Panel _pnlSearchBox;
        private TextBox _txtSearch;
        private Panel _pnlColBox;
        private ComboBox _cmbShowCol;
        private CheckBox _chkChanges;
        private Button _btnTabAll;
        private Button _btnTabModified;
        private Button _btnTabAdded;
        private Button _btnTabRemoved;
        private Panel _pnlEmptyState;

        private Panel _pnlBottom;
        private Label _lblStatusInfo;
        private Label _lblRowCountInfo;

        // Required by the Windows Forms designer.
        public MainForm()
        {
            InitializeComponent();
            ApplyApplicationIcon();
            BuildDashboardUI();
            EnableGridDoubleBuffering();
            Resize += (s, e) => LayoutDashboard();
            LayoutDashboard();
        }

        public MainForm(CompareService service) : this()
        {
            _service = service;
            ResetShowColumns();
            UpdateExportButtonState();
        }

        private void ApplyApplicationIcon()
        {
            try
            {
                Icon exeIcon = Icon.ExtractAssociatedIcon(System.Windows.Forms.Application.ExecutablePath);
                if (exeIcon != null) Icon = exeIcon;
            }
            catch
            {
                // Ignore in designer or restricted environments.
            }
        }

        private void EnableGridDoubleBuffering()
        {
            PropertyInfo prop = typeof(DataGridView).GetProperty(
                "DoubleBuffered",
                BindingFlags.Instance | BindingFlags.NonPublic);
            if (prop != null) prop.SetValue(_grid, true, null);
        }

        private static void EnableDoubleBuffered(Control c)
        {
            PropertyInfo prop = typeof(Control).GetProperty(
                "DoubleBuffered",
                BindingFlags.Instance | BindingFlags.NonPublic);
            if (prop != null) prop.SetValue(c, true, null);
        }

        private void BuildDashboardUI()
        {
            BackColor = CanvasColor;
            Controls.Remove(_grid);

            // 1. Top Header Bar (White, crisp bottom border)
            _pnlHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 64,
                BackColor = Color.White
            };
            EnableDoubleBuffered(_pnlHeader);
            _pnlHeader.Paint += PnlHeader_Paint;

            _btnCompare = new Button
            {
                Text = "Compare Files  ⇄",
                Size = new Size(146, 36),
                Font = new Font("Segoe UI", 9.25F, FontStyle.Bold),
                ForeColor = Color.White,
                Cursor = Cursors.Hand
            };
            ConfigureRoundedButton(_btnCompare, 7, null, Color.FromArgb(37, 99, 235), Color.FromArgb(29, 78, 216));
            _btnCompare.Click += btnCompare_Click;

            _btnExport = new Button
            {
                Text = "Export to Excel",
                Size = new Size(138, 36),
                Font = new Font("Segoe UI", 9.25F, FontStyle.Bold),
                ForeColor = Color.FromArgb(5, 150, 105),
                Cursor = Cursors.Hand,
                Enabled = false
            };
            ConfigureRoundedButton(_btnExport, 7, InputBorderColor, Color.White, Color.FromArgb(240, 253, 244));
            _btnExport.Click += btnExport_Click;

            _pnlHeader.Controls.Add(_btnCompare);
            _pnlHeader.Controls.Add(_btnExport);

            // 2. Bottom Footer Bar
            _pnlBottom = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 36,
                BackColor = Color.White
            };
            EnableDoubleBuffered(_pnlBottom);
            _pnlBottom.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorderColor, 1))
                    e.Graphics.DrawLine(pen, 0, 0, _pnlBottom.Width, 0);

                Color dotColor = _result != null ? Color.FromArgb(16, 185, 129) : Color.FromArgb(148, 163, 184);
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var b = new SolidBrush(dotColor))
                    e.Graphics.FillEllipse(b, 18, 12, 11, 11);
            };

            _lblStatusInfo = new Label
            {
                Location = new Point(36, 9),
                Size = new Size(650, 18),
                Font = new Font("Segoe UI", 8.75F),
                ForeColor = TextMuted,
                Text = "Ready — select or drop Old and New (.xlsx / .csv) files"
            };
            _lblRowCountInfo = new Label
            {
                Size = new Size(320, 18),
                Font = new Font("Segoe UI", 8.75F),
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.MiddleRight,
                Text = "Export ready"
            };
            _pnlBottom.Controls.Add(_lblStatusInfo);
            _pnlBottom.Controls.Add(_lblRowCountInfo);

            // 3. Main Body Container
            _pnlBody = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = CanvasColor
            };

            // File Cards (Old & New)
            _pnlOldCard = CreateFileCard(true, out _lblOldFileName, out _lblOldMeta, out _btnBrowseOld);
            _pnlNewCard = CreateFileCard(false, out _lblNewFileName, out _lblNewMeta, out _btnBrowseNew);
            _btnBrowseOld.Click += btnBrowseOld_Click;
            _btnBrowseNew.Click += btnBrowseNew_Click;

            _pnlSwapIcon = new Panel { Size = new Size(34, 34), BackColor = CanvasColor };
            EnableDoubleBuffered(_pnlSwapIcon);
            _pnlSwapIcon.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var fill = new SolidBrush(Color.White))
                using (var pen = new Pen(CardBorderColor, 1f))
                {
                    e.Graphics.FillEllipse(fill, 1, 1, 31, 31);
                    e.Graphics.DrawEllipse(pen, 1, 1, 31, 31);
                }
                using (var f = new Font("Segoe UI", 11F, FontStyle.Bold))
                {
                    TextRenderer.DrawText(e.Graphics, "⇄", f, new Rectangle(0, 0, 34, 34), TextMuted,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                }
            };

            // 4 KPI Cards
            _pnlStatModified = CreateStatCard("Modified", "rows changed", Color.FromArgb(217, 119, 6), 0);
            _pnlStatAdded = CreateStatCard("Added", "rows inserted", Color.FromArgb(5, 150, 105), 1);
            _pnlStatRemoved = CreateStatCard("Removed", "rows deleted", Color.FromArgb(220, 38, 38), 2);
            _pnlStatUnchanged = CreateStatCard("Unchanged", "matching rows", Color.FromArgb(71, 85, 105), 3);

            // Results Card + Toolbar
            _pnlGridCard = new Panel { BackColor = Color.White };
            EnableDoubleBuffered(_pnlGridCard);
            _pnlGridCard.Paint += (s, e) => DrawRoundedCard(_pnlGridCard, e.Graphics, 8f, CardBorderColor, false);

            _pnlToolbar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 52,
                BackColor = Color.White
            };
            _pnlToolbar.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorderColor, 1))
                    e.Graphics.DrawLine(pen, 0, _pnlToolbar.Height - 1, _pnlToolbar.Width, _pnlToolbar.Height - 1);
            };

            _pnlSearchBox = new Panel
            {
                Location = new Point(14, 10),
                Size = new Size(250, 32),
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(10, 6, 10, 5)
            };
            EnableDoubleBuffered(_pnlSearchBox);
            _pnlSearchBox.Paint += (s, e) => DrawRoundedCard(_pnlSearchBox, e.Graphics, 6f, InputBorderColor, false);
            _txtSearch = new TextBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = TextDark,
                Font = new Font("Segoe UI", 9.25F)
            };
            _txtSearch.TextChanged += (s, e) => BindGrid();
            _pnlSearchBox.Controls.Add(_txtSearch);

            _pnlColBox = new Panel
            {
                Location = new Point(276, 10),
                Size = new Size(195, 32),
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(6, 4, 6, 4)
            };
            EnableDoubleBuffered(_pnlColBox);
            _pnlColBox.Paint += (s, e) => DrawRoundedCard(_pnlColBox, e.Graphics, 6f, InputBorderColor, false);
            _cmbShowCol = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = TextDark,
                Font = new Font("Segoe UI", 9F)
            };
            _cmbShowCol.SelectedIndexChanged += (s, e) => BindGrid();
            _pnlColBox.Controls.Add(_cmbShowCol);

            _chkChanges = new CheckBox
            {
                AutoSize = true,
                Location = new Point(486, 16),
                Text = "Show only changes",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(51, 65, 85),
                Cursor = Cursors.Hand
            };
            _chkChanges.CheckedChanged += (s, e) => BindGrid();

            _btnTabAll = CreateFilterTab("All (0)", null);
            _btnTabModified = CreateFilterTab("Modified (0)", ChangeType.Modified);
            _btnTabAdded = CreateFilterTab("Added (0)", ChangeType.Added);
            _btnTabRemoved = CreateFilterTab("Removed (0)", ChangeType.Removed);

            _pnlToolbar.Controls.Add(_pnlSearchBox);
            _pnlToolbar.Controls.Add(_pnlColBox);
            _pnlToolbar.Controls.Add(_chkChanges);
            _pnlToolbar.Controls.Add(_btnTabAll);
            _pnlToolbar.Controls.Add(_btnTabModified);
            _pnlToolbar.Controls.Add(_btnTabAdded);
            _pnlToolbar.Controls.Add(_btnTabRemoved);

            // Style Grid like light spreadsheet table
            _grid.Dock = DockStyle.Fill;
            _grid.CellBorderStyle = DataGridViewCellBorderStyle.Single;
            _grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _grid.ColumnHeadersHeight = 36;
            _grid.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Padding = new Padding(8, 0, 8, 0),
                SelectionBackColor = Color.FromArgb(248, 250, 252),
                SelectionForeColor = Color.FromArgb(51, 65, 85)
            };
            _grid.DefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.White,
                ForeColor = TextDark,
                Font = new Font("Segoe UI", 9F),
                Padding = new Padding(8, 3, 8, 3),
                SelectionBackColor = Color.FromArgb(239, 246, 255),
                SelectionForeColor = Color.FromArgb(30, 58, 138)
            };

            var gridInner = new Panel { Dock = DockStyle.Fill, Padding = new Padding(1) };
            gridInner.Controls.Add(_grid);
            _pnlGridCard.Controls.Add(gridInner);
            _pnlGridCard.Controls.Add(_pnlToolbar);

            SetupEmptyState(gridInner);
            UpdateFilterTabStyles();

            _pnlBody.Controls.Add(_pnlOldCard);
            _pnlBody.Controls.Add(_pnlSwapIcon);
            _pnlBody.Controls.Add(_pnlNewCard);
            _pnlBody.Controls.Add(_pnlStatModified);
            _pnlBody.Controls.Add(_pnlStatAdded);
            _pnlBody.Controls.Add(_pnlStatRemoved);
            _pnlBody.Controls.Add(_pnlStatUnchanged);
            _pnlBody.Controls.Add(_pnlGridCard);

            Controls.Add(_pnlBody);
            Controls.Add(_pnlHeader);
            Controls.Add(_pnlBottom);
        }

        private Panel CreateFileCard(bool isOld, out Label lblName, out Label lblMeta, out Button btnChange)
        {
            var card = new Panel { BackColor = Color.White, AllowDrop = true };
            EnableDoubleBuffered(card);

            var lblCaption = new Label
            {
                Location = new Point(62, 13),
                Size = new Size(260, 16),
                Font = new Font("Segoe UI", 8.5F),
                ForeColor = TextMuted,
                Text = isOld ? "Old Revision (Base)" : "New Revision (Revised)"
            };
            lblName = new Label
            {
                Location = new Point(62, 30),
                Size = new Size(280, 21),
                Font = new Font("Segoe UI", 10.25F, FontStyle.Bold),
                ForeColor = TextDark,
                AutoEllipsis = true,
                Text = isOld ? "Select or drop Old file..." : "Select or drop New file..."
            };
            lblMeta = new Label
            {
                Location = new Point(62, 52),
                Size = new Size(260, 16),
                Font = new Font("Segoe UI", 8.25F),
                ForeColor = TextMuted,
                Text = "Supports .xlsx and .csv"
            };
            btnChange = new Button
            {
                Text = "Change File",
                Size = new Size(106, 30),
                Font = new Font("Segoe UI", 8.75F, FontStyle.Bold),
                ForeColor = TextDark,
                Cursor = Cursors.Hand
            };
            ConfigureRoundedButton(btnChange, 6, InputBorderColor, Color.White, Color.FromArgb(241, 245, 249));

            card.Controls.Add(lblCaption);
            card.Controls.Add(lblName);
            card.Controls.Add(lblMeta);
            card.Controls.Add(btnChange);

            card.Paint += (s, e) =>
            {
                bool hovered = isOld ? _oldDragHover : _newDragHover;
                DrawRoundedCard(card, e.Graphics, 8f, hovered ? Color.FromArgb(37, 99, 235) : CardBorderColor, hovered);

                // Draw green Excel-style file icon on left
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                var iconRect = new RectangleF(16f, 20f, 36f, 40f);
                using (GraphicsPath p = CreateRoundedRectF(iconRect, 6f))
                using (var b = new SolidBrush(Color.FromArgb(220, 252, 231)))
                using (var pen = new Pen(Color.FromArgb(16, 185, 129), 1.2f))
                {
                    e.Graphics.FillPath(b, p);
                    e.Graphics.DrawPath(pen, p);
                }
                using (var f = new Font("Segoe UI", 11F, FontStyle.Bold))
                {
                    TextRenderer.DrawText(e.Graphics, "X", f, new Rectangle(16, 20, 36, 40),
                        Color.FromArgb(5, 150, 105), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                }
            };

            WireCardDragDrop(card, isOld);
            return card;
        }

        private Panel CreateStatCard(string title, string subtitle, Color accent, int barIndex)
        {
            var card = new Panel { BackColor = Color.White, Tag = 0 };
            EnableDoubleBuffered(card);
            card.Paint += (s, e) =>
            {
                DrawRoundedCard(card, e.Graphics, 8f, CardBorderColor, false);
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                int count = (card.Tag is int) ? (int)card.Tag : 0;
                using (var titleFont = new Font("Segoe UI", 11.5F, FontStyle.Bold))
                using (var subFont = new Font("Segoe UI", 8.5F))
                {
                    string head = title + ": ";
                    Size headSz = TextRenderer.MeasureText(head, titleFont);
                    TextRenderer.DrawText(g, head, titleFont, new Point(16, 14), accent);
                    TextRenderer.DrawText(g, count.ToString(), titleFont, new Point(12 + headSz.Width, 14), TextDark);
                    TextRenderer.DrawText(g, subtitle, subFont, new Point(16, 39), TextMuted);
                }

                // Mini vertical bars on the right
                int rx = card.Width - 28;
                using (var light = new SolidBrush(Color.FromArgb(55, accent)))
                using (var solid = new SolidBrush(accent))
                {
                    g.FillRectangle(light, rx, 26, 5, 24);
                    g.FillRectangle(solid, rx + 8, 16 + (barIndex % 2) * 4, 5, 34 - (barIndex % 2) * 4);
                }
            };
            return card;
        }

        private Button CreateFilterTab(string text, ChangeType? filterValue)
        {
            var btn = new Button
            {
                Text = text,
                Height = 28,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.5F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Tag = filterValue
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.Click += (s, e) =>
            {
                _statusFilter = filterValue;
                UpdateFilterTabStyles();
                BindGrid();
            };
            return btn;
        }

        private void UpdateFilterTabStyles()
        {
            Button[] tabs = { _btnTabAll, _btnTabModified, _btnTabAdded, _btnTabRemoved };
            foreach (Button tab in tabs)
            {
                if (tab == null) continue;
                var val = (ChangeType?)tab.Tag;
                bool active = val == _statusFilter;
                tab.BackColor = active ? Color.FromArgb(241, 245, 249) : Color.White;
                tab.ForeColor = active ? TextDark : TextMuted;
                tab.FlatAppearance.BorderSize = active ? 1 : 0;
                tab.FlatAppearance.BorderColor = CardBorderColor;
            }
        }

        private void LayoutDashboard()
        {
            if (_pnlBody == null) return;

            // Header buttons
            if (_btnExport != null && _btnCompare != null)
            {
                _btnExport.Location = new Point(_pnlHeader.Width - 158, 14);
                _btnCompare.Location = new Point(_btnExport.Left - 156, 14);
                _pnlHeader.Invalidate();
            }

            if (_lblRowCountInfo != null)
            {
                _lblRowCountInfo.Location = new Point(_pnlBottom.Width - 340, 9);
                _pnlBottom.Invalidate();
            }

            int pad = 18;
            int bodyW = _pnlBody.Width;
            int bodyH = _pnlBody.Height;
            int usableW = Math.Max(400, bodyW - pad * 2);

            // Row 1: File Cards (y = 14, h = 80)
            int swapW = 34;
            int gap = 10;
            int fileCardW = (usableW - swapW - gap * 2) / 2;
            _pnlOldCard.SetBounds(pad, 14, fileCardW, 80);
            _pnlSwapIcon.SetBounds(pad + fileCardW + gap, 37, swapW, swapW);
            _pnlNewCard.SetBounds(pad + fileCardW + gap * 2 + swapW, 14, usableW - fileCardW - gap * 2 - swapW, 80);

            _btnBrowseOld.Location = new Point(_pnlOldCard.Width - 120, 25);
            _btnBrowseNew.Location = new Point(_pnlNewCard.Width - 120, 25);
            _lblOldFileName.Width = Math.Max(100, _pnlOldCard.Width - 190);
            _lblNewFileName.Width = Math.Max(100, _pnlNewCard.Width - 190);

            // Row 2: 4 KPI Cards (y = 106, h = 68)
            int statGap = 12;
            int statW = (usableW - statGap * 3) / 4;
            _pnlStatModified.SetBounds(pad, 106, statW, 68);
            _pnlStatAdded.SetBounds(pad + (statW + statGap), 106, statW, 68);
            _pnlStatRemoved.SetBounds(pad + (statW + statGap) * 2, 106, statW, 68);
            _pnlStatUnchanged.SetBounds(pad + (statW + statGap) * 3, 106, usableW - (statW + statGap) * 3, 68);

            // Row 3: Grid Card (y = 186, fills remaining)
            int gridH = Math.Max(180, bodyH - 186 - 12);
            _pnlGridCard.SetBounds(pad, 186, usableW, gridH);

            // Toolbar right-side tabs
            int rx = _pnlToolbar.Width - 14;
            Button[] rTabs = { _btnTabRemoved, _btnTabAdded, _btnTabModified, _btnTabAll };
            foreach (Button t in rTabs)
            {
                int tw = TextRenderer.MeasureText(t.Text, t.Font).Width + 18;
                rx -= tw;
                t.SetBounds(rx, 12, tw, 28);
                rx -= 4;
            }

            _pnlOldCard.Invalidate();
            _pnlNewCard.Invalidate();
            _pnlStatModified.Invalidate();
            _pnlStatAdded.Invalidate();
            _pnlStatRemoved.Invalidate();
            _pnlStatUnchanged.Invalidate();
            _pnlGridCard.Invalidate();
        }

        private void PnlHeader_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            using (var pen = new Pen(CardBorderColor, 1))
                g.DrawLine(pen, 0, _pnlHeader.Height - 1, _pnlHeader.Width, _pnlHeader.Height - 1);

            // App Icon tile on left
            var tileRect = new RectangleF(18f, 14f, 36f, 36f);
            using (GraphicsPath p = CreateRoundedRectF(tileRect, 8f))
            using (var b = new SolidBrush(Color.FromArgb(15, 23, 42)))
                g.FillPath(b, p);
            using (GraphicsPath p1 = CreateRoundedRectF(new RectangleF(24f, 20f, 13f, 17f), 2f))
            using (var b1 = new SolidBrush(Color.FromArgb(245, 158, 11)))
                g.FillPath(b1, p1);
            using (GraphicsPath p2 = CreateRoundedRectF(new RectangleF(32f, 24f, 14f, 18f), 2f))
            using (var b2 = new SolidBrush(Color.FromArgb(16, 185, 129)))
                g.FillPath(b2, p2);

            using (var titleFont = new Font("Segoe UI", 13.5F, FontStyle.Bold))
            using (var subFont = new Font("Segoe UI", 8.5F))
            using (var pillFont = new Font("Segoe UI", 7.75F, FontStyle.Bold))
            {
                string title = "Revision Change Finder";
                Size tSz = TextRenderer.MeasureText(title, titleFont);
                TextRenderer.DrawText(g, title, titleFont, new Point(64, 12), TextDark);
                TextRenderer.DrawText(g, "Compare Excel revisions side-by-side and export highlighted changes", subFont, new Point(65, 36), TextMuted);

                var pillRect = new RectangleF(68 + tSz.Width, 15f, 80f, 20f);
                using (GraphicsPath pillPath = CreateRoundedRectF(pillRect, 10f))
                using (var pillBrush = new SolidBrush(Color.FromArgb(241, 245, 249)))
                using (var pillPen = new Pen(CardBorderColor, 1f))
                {
                    g.FillPath(pillBrush, pillPath);
                    g.DrawPath(pillPen, pillPath);
                }
                TextRenderer.DrawText(g, ".XLSX • .CSV", pillFont, Rectangle.Round(pillRect), TextMuted,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }

        private static void DrawRoundedCard(Panel panel, Graphics g, float radius, Color borderColor, bool dashed)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            Color parentBg = panel.Parent != null ? panel.Parent.BackColor : CanvasColor;
            g.Clear(parentBg);

            RectangleF rect = new RectangleF(0.5f, 0.5f, panel.Width - 1.5f, panel.Height - 1.5f);
            using (GraphicsPath path = CreateRoundedRectF(rect, radius))
            using (var fill = new SolidBrush(panel.BackColor))
            using (var pen = new Pen(borderColor, dashed ? 1.8f : 1f))
            {
                if (dashed) pen.DashStyle = DashStyle.Dash;
                g.FillPath(fill, path);
                g.DrawPath(pen, path);
            }
        }

        private static void ConfigureRoundedButton(Button btn, int radius, Color? borderColor, Color normalBack, Color hoverBack)
        {
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderSize = 0;
            bool isHovered = false;
            bool isPressed = false;

            btn.MouseEnter += (s, e) => { isHovered = true; btn.Invalidate(); };
            btn.MouseLeave += (s, e) => { isHovered = false; isPressed = false; btn.Invalidate(); };
            btn.MouseDown += (s, e) => { if (e.Button == MouseButtons.Left) { isPressed = true; btn.Invalidate(); } };
            btn.MouseUp += (s, e) => { isPressed = false; btn.Invalidate(); };

            btn.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                Color parentBg = btn.Parent != null ? btn.Parent.BackColor : Color.White;
                g.Clear(parentBg);

                Color fill = !btn.Enabled
                    ? Color.FromArgb(241, 245, 249)
                    : isPressed
                        ? ControlPaint.Dark(hoverBack, 0.04f)
                        : isHovered
                            ? hoverBack
                            : normalBack;

                RectangleF rect = new RectangleF(0.5f, 0.5f, btn.Width - 1.5f, btn.Height - 1.5f);
                using (GraphicsPath path = CreateRoundedRectF(rect, radius))
                using (var brush = new SolidBrush(fill))
                {
                    g.FillPath(brush, path);
                    if (borderColor.HasValue)
                    {
                        using (var pen = new Pen(borderColor.Value, 1f))
                            g.DrawPath(pen, path);
                    }
                }

                Color textColor = btn.Enabled ? btn.ForeColor : Color.FromArgb(148, 163, 184);
                TextRenderer.DrawText(g, btn.Text, btn.Font, btn.ClientRectangle, textColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            };
        }

        private static GraphicsPath CreateRoundedRectF(RectangleF bounds, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(bounds.X, bounds.Y, d, d, 180f, 90f);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270f, 90f);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0f, 90f);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        private void SetupEmptyState(Panel parent)
        {
            _pnlEmptyState = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Visible = true };
            EnableDoubleBuffered(_pnlEmptyState);
            _pnlEmptyState.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                int cx = _pnlEmptyState.Width / 2;
                int cy = (_pnlEmptyState.Height / 2) - 16;

                using (var circleBrush = new SolidBrush(Color.FromArgb(239, 246, 255)))
                using (var circlePen = new Pen(Color.FromArgb(191, 219, 254), 1.5f))
                {
                    g.FillEllipse(circleBrush, cx - 30f, cy - 60f, 60f, 60f);
                    g.DrawEllipse(circlePen, cx - 30f, cy - 60f, 60f, 60f);
                }
                using (GraphicsPath p1 = CreateRoundedRectF(new RectangleF(cx - 14f, cy - 42f, 18f, 22f), 3f))
                using (var b1 = new SolidBrush(Color.FromArgb(245, 158, 11)))
                    g.FillPath(b1, p1);
                using (GraphicsPath p2 = CreateRoundedRectF(new RectangleF(cx - 3f, cy - 36f, 18f, 22f), 3f))
                using (var b2 = new SolidBrush(Color.FromArgb(16, 185, 129)))
                using (var wPen = new Pen(Color.White, 1.5f))
                {
                    g.FillPath(b2, p2);
                    g.DrawPath(wPen, p2);
                }

                using (var titleFont = new Font("Segoe UI", 12F, FontStyle.Bold))
                using (var subFont = new Font("Segoe UI", 9.25F))
                {
                    TextRenderer.DrawText(g, "No Comparison Loaded Yet", titleFont,
                        new Rectangle(20, cy + 10, _pnlEmptyState.Width - 40, 26), TextDark,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                    TextRenderer.DrawText(g, "Select or drop Old and New (.xlsx / .csv) files above, then click Compare Files.", subFont,
                        new Rectangle(20, cy + 36, _pnlEmptyState.Width - 40, 22), TextMuted,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                }
            };
            _pnlEmptyState.Resize += (s, e) => _pnlEmptyState.Invalidate();
            parent.Controls.Add(_pnlEmptyState);
            _pnlEmptyState.BringToFront();
        }

        private void WireCardDragDrop(Panel card, bool isOld)
        {
            DragEventHandler onEnter = (s, e) =>
            {
                string[] valid = GetValidDroppedFiles(e.Data);
                if (valid.Length == 0) { e.Effect = DragDropEffects.None; return; }
                e.Effect = DragDropEffects.Copy;
                if (isOld) _oldDragHover = true; else _newDragHover = true;
                card.Invalidate();
            };
            DragEventHandler onLeave = (s, e) => { };
            EventHandler onDragLeave = (s, e) =>
            {
                Point p = card.PointToClient(Cursor.Position);
                if (!card.ClientRectangle.Contains(p))
                {
                    if (isOld) _oldDragHover = false; else _newDragHover = false;
                    card.Invalidate();
                }
            };
            DragEventHandler onDrop = (s, e) =>
            {
                _oldDragHover = false;
                _newDragHover = false;
                card.Invalidate();

                string[] valid = GetValidDroppedFiles(e.Data);
                if (valid.Length == 0) { ShowError("Please drop only .xlsx or .csv files."); return; }

                try
                {
                    if (valid.Length >= 2)
                    {
                        LoadOldRevision(valid[0]);
                        LoadNewRevision(valid[1]);
                    }
                    else if (isOld)
                    {
                        LoadOldRevision(valid[0]);
                    }
                    else
                    {
                        LoadNewRevision(valid[0]);
                    }
                }
                catch (Exception ex) { ShowError(ex.Message); }
            };

            card.DragEnter += onEnter;
            card.DragOver += onEnter;
            card.DragLeave += onDragLeave;
            card.DragDrop += onDrop;
        }

        private static string[] GetValidDroppedFiles(IDataObject data)
        {
            if (data == null || !data.GetDataPresent(DataFormats.FileDrop)) return new string[0];
            var files = data.GetData(DataFormats.FileDrop) as string[];
            if (files == null) return new string[0];
            return files.Where(f => File.Exists(f) &&
                (string.Equals(Path.GetExtension(f), ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                 string.Equals(Path.GetExtension(f), ".csv", StringComparison.OrdinalIgnoreCase))).ToArray();
        }

        private void btnBrowseOld_Click(object sender, EventArgs e)
        {
            string picked = PickFile(_oldFilePath);
            if (picked == null) return;
            try { LoadOldRevision(picked); }
            catch (Exception ex) { ShowError(ex.Message); }
        }

        private void btnBrowseNew_Click(object sender, EventArgs e)
        {
            string picked = PickFile(_newFilePath);
            if (picked == null) return;
            LoadNewRevision(picked);
        }

        private string PickFile(string currentPath)
        {
            string initialFolder = !string.IsNullOrEmpty(currentPath) && File.Exists(currentPath)
                ? Path.GetDirectoryName(currentPath)
                : _lastBrowseFolder;

            using (var dialog = new ExcelFilePickerDialog("Select Excel or CSV File", initialFolder))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return null;
                _lastBrowseFolder = dialog.CurrentFolder;
                return dialog.SelectedFilePath;
            }
        }

        private void LoadOldRevision(string path)
        {
            _oldFilePath = path;
            _result = null;
            UpdateFileCardLabels(path, _lblOldFileName, _lblOldMeta);
            ResetShowColumns();
            object[] headers = _service.GetHeaders(path).Cast<object>().ToArray();
            _cmbShowCol.Items.AddRange(headers);
            BindGrid();
            _lblStatusInfo.Text = "Loaded Old Revision: " + Path.GetFileName(path);
        }

        private void LoadNewRevision(string path)
        {
            _newFilePath = path;
            _result = null;
            UpdateFileCardLabels(path, _lblNewFileName, _lblNewMeta);
            BindGrid();
            _lblStatusInfo.Text = "Loaded New Revision: " + Path.GetFileName(path);
        }

        private static void UpdateFileCardLabels(string path, Label lblName, Label lblMeta)
        {
            var info = new FileInfo(path);
            lblName.Text = info.Name;
            string sizeText = info.Length < 1024 ? info.Length + " B"
                : info.Length < 1024 * 1024 ? (info.Length / 1024.0).ToString("0.0") + " KB"
                : (info.Length / (1024.0 * 1024.0)).ToString("0.0") + " MB";
            lblMeta.Text = sizeText + " • " + info.Extension.TrimStart('.').ToUpperInvariant();
        }

        private async void btnCompare_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_oldFilePath) || string.IsNullOrEmpty(_newFilePath))
            {
                ShowError("Please select both Old and New files.");
                return;
            }

            try
            {
                UseWaitCursor = true;
                _btnCompare.Enabled = false;
                _btnExport.Enabled = false;
                _lblStatusInfo.Text = "Comparing revisions...";

                _result = await Task.Run(() => _service.Compare(_oldFilePath, _newFilePath, null));
                BindGrid();
            }
            catch (Exception ex)
            {
                ShowError(ex.Message);
                _lblStatusInfo.Text = "Comparison failed.";
            }
            finally
            {
                UseWaitCursor = false;
                _btnCompare.Enabled = true;
                UpdateExportButtonState();
            }
        }

        private async void btnExport_Click(object sender, EventArgs e)
        {
            if (_result == null) return;

            using (var dialog = new SaveFileDialog
            {
                Title = "Export Comparison to Excel",
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = string.Format("RevisionComparison_{0:yyyyMMdd_HHmmss}.xlsx", DateTime.Now)
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                string outputPath = dialog.FileName;
                bool onlyChanges = _chkChanges.Checked;
                int? focusColIndex = GetSelectedShowColumnIndex();

                try
                {
                    UseWaitCursor = true;
                    _btnExport.Enabled = false;
                    _btnCompare.Enabled = false;
                    _lblStatusInfo.Text = "Exporting to Excel...";

                    int exportedRows = await Task.Run(() => _exporter.Export(outputPath, _result, onlyChanges, focusColIndex));
                    _lblStatusInfo.Text = string.Format("Exported {0} row(s) to {1}", exportedRows, Path.GetFileName(outputPath));
                    MessageBox.Show(this, string.Format("Successfully exported {0} row(s) to:\n{1}", exportedRows, outputPath),
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    ShowError("Export failed: " + ex.Message);
                    _lblStatusInfo.Text = "Export failed.";
                }
                finally
                {
                    UseWaitCursor = false;
                    _btnCompare.Enabled = true;
                    UpdateExportButtonState();
                }
            }
        }

        private void ResetShowColumns()
        {
            _cmbShowCol.Items.Clear();
            _cmbShowCol.Items.Add(AllColumnsOption);
            _cmbShowCol.SelectedIndex = 0;
        }

        private int? GetSelectedShowColumnIndex()
        {
            if (_result == null || _cmbShowCol.SelectedIndex <= 0) return null;
            string colName = _cmbShowCol.Text;
            for (int i = 0; i < _result.Columns.Count; i++)
            {
                if (string.Equals(_result.Columns[i].Name, colName, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return null;
        }

        private void UpdateExportButtonState()
        {
            _btnExport.Enabled = _result != null;
            _btnExport.Invalidate();
        }

        private void BindGrid()
        {
            _grid.Columns.Clear();
            UpdateSummaryCardsAndTabs();
            UpdateExportButtonState();
            _pnlBottom.Invalidate();

            if (_pnlEmptyState != null)
            {
                _pnlEmptyState.Visible = _result == null;
                if (_pnlEmptyState.Visible) _pnlEmptyState.BringToFront();
            }

            if (_result == null) return;

            int? focusColIndex = GetSelectedShowColumnIndex();
            var visibleColIndices = new List<int>();
            if (focusColIndex.HasValue) visibleColIndices.Add(focusColIndex.Value);
            else for (int i = 0; i < _result.Columns.Count; i++) visibleColIndices.Add(i);

            _grid.Columns.Add("_row", "Row");
            _grid.Columns[0].FillWeight = 45;
            _grid.Columns.Add("_status", "Status");
            _grid.Columns[1].FillWeight = 85;

            for (int i = 0; i < visibleColIndices.Count; i++)
            {
                ColumnResult column = _result.Columns[visibleColIndices[i]];
                string suffix = column.Change == ChangeType.Unchanged ? string.Empty : " [" + column.Change + "]";
                _grid.Columns.Add("c" + i, column.Name + suffix);
            }

            string search = (_txtSearch.Text ?? string.Empty).Trim();

            for (int r = 0; r < _result.Rows.Count; r++)
            {
                RowResult row = _result.Rows[r];
                if (_chkChanges.Checked && row.Change == ChangeType.Unchanged) continue;
                if (_statusFilter.HasValue && row.Change != _statusFilter.Value) continue;
                if (_chkChanges.Checked && focusColIndex.HasValue && row.Change == ChangeType.Modified && focusColIndex.Value < row.Cells.Count)
                {
                    if (row.Cells[focusColIndex.Value].Change == ChangeType.Unchanged) continue;
                }

                if (search.Length > 0 && !RowMatchesSearch(row, visibleColIndices, search)) continue;

                DataGridViewRow gridRow = _grid.Rows[_grid.Rows.Add()];
                gridRow.Cells[0].Value = (r + 1).ToString();
                gridRow.Cells[0].Style.ForeColor = TextMuted;

                DataGridViewCell statusCell = gridRow.Cells[1];
                statusCell.Value = FormatStatusText(row.Change);
                statusCell.Style.BackColor = GetBackColor(row.Change);
                statusCell.Style.ForeColor = GetForeColor(row.Change);
                statusCell.Style.Font = new Font(_grid.Font, FontStyle.Bold);

                for (int i = 0; i < visibleColIndices.Count; i++)
                {
                    int colIdx = visibleColIndices[i];
                    if (colIdx >= row.Cells.Count) continue;
                    CellResult cell = row.Cells[colIdx];
                    DataGridViewCell gridCell = gridRow.Cells[i + 2];

                    gridCell.Value = cell.Change == ChangeType.Modified ? cell.OldValue + " → " + cell.NewValue
                        : cell.Change == ChangeType.Removed ? cell.OldValue
                        : cell.NewValue;
                    gridCell.Style.BackColor = GetBackColor(cell.Change);
                    gridCell.Style.ForeColor = GetForeColor(cell.Change);
                }
            }

            int changes = Count(ChangeType.Modified) + Count(ChangeType.Added) + Count(ChangeType.Removed);
            _lblStatusInfo.Text = string.Format("Comparison complete • {0} change(s) detected", changes);
            _lblRowCountInfo.Text = string.Format("Showing {0} of {1} row(s) • Export ready", _grid.Rows.Count, _result.Rows.Count);
        }

        private static bool RowMatchesSearch(RowResult row, List<int> visibleColIndices, string query)
        {
            for (int i = 0; i < visibleColIndices.Count; i++)
            {
                int idx = visibleColIndices[i];
                if (idx >= row.Cells.Count) continue;
                CellResult c = row.Cells[idx];
                if ((!string.IsNullOrEmpty(c.OldValue) && c.OldValue.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (!string.IsNullOrEmpty(c.NewValue) && c.NewValue.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return true;
                }
            }
            return false;
        }

        private void UpdateSummaryCardsAndTabs()
        {
            int mod = _result == null ? 0 : Count(ChangeType.Modified);
            int add = _result == null ? 0 : Count(ChangeType.Added);
            int rem = _result == null ? 0 : Count(ChangeType.Removed);
            int unc = _result == null ? 0 : Count(ChangeType.Unchanged);

            _pnlStatModified.Tag = mod; _pnlStatModified.Invalidate();
            _pnlStatAdded.Tag = add; _pnlStatAdded.Invalidate();
            _pnlStatRemoved.Tag = rem; _pnlStatRemoved.Invalidate();
            _pnlStatUnchanged.Tag = unc; _pnlStatUnchanged.Invalidate();

            _btnTabAll.Text = string.Format("All ({0})", mod + add + rem + unc);
            _btnTabModified.Text = string.Format("Modified ({0})", mod);
            _btnTabAdded.Text = string.Format("Added ({0})", add);
            _btnTabRemoved.Text = string.Format("Removed ({0})", rem);
            LayoutDashboard();
        }

        private int Count(ChangeType change)
        {
            return _result.Rows.Count(r => r.Change == change);
        }

        private static string FormatStatusText(ChangeType change)
        {
            switch (change)
            {
                case ChangeType.Modified: return "~ Modified";
                case ChangeType.Added: return "+ Added";
                case ChangeType.Removed: return "- Removed";
                default: return "Unchanged";
            }
        }

        private static Color GetBackColor(ChangeType change)
        {
            switch (change)
            {
                case ChangeType.Modified: return ModifiedBackColor;
                case ChangeType.Added: return AddedBackColor;
                case ChangeType.Removed: return RemovedBackColor;
                default: return Color.White;
            }
        }

        private static Color GetForeColor(ChangeType change)
        {
            switch (change)
            {
                case ChangeType.Modified: return ModifiedForeColor;
                case ChangeType.Added: return AddedForeColor;
                case ChangeType.Removed: return RemovedForeColor;
                default: return UnchangedForeColor;
            }
        }

        private void ShowError(string message)
        {
            MessageBox.Show(this, message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
