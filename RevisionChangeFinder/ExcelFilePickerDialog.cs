using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace RevisionChangeFinder.Presentation
{
    public class ExcelFilePickerDialog : Form
    {
        private readonly ComboBox _cmbFolder;
        private readonly Button _btnBrowseFolder;
        private readonly TextBox _txtSearch;
        private readonly DataGridView _fileGrid;
        private readonly Label _lblCount;
        private readonly Button _btnSelect;
        private readonly Button _btnCancel;

        private readonly List<FileInfo> _allFiles = new List<FileInfo>();

        public string SelectedFilePath { get; private set; }
        public string CurrentFolder { get; private set; }

        public ExcelFilePickerDialog(string title, string initialFolder)
        {
            Text = title;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(720, 480);
            BackColor = Color.FromArgb(241, 245, 249);
            Font = new Font("Segoe UI", 9.5F);

            var pnlTop = new Panel
            {
                Dock = DockStyle.Top,
                Height = 88,
                BackColor = Color.White,
                Padding = new Padding(14, 12, 14, 10)
            };

            var lblFolder = new Label
            {
                Text = "Folder",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                Location = new Point(14, 16),
                AutoSize = true
            };

            _cmbFolder = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(80, 12),
                Size = new Size(496, 25),
                BackColor = Color.FromArgb(248, 250, 252)
            };

            _btnBrowseFolder = new Button
            {
                Text = "Other Folder...",
                Location = new Point(586, 11),
                Size = new Size(120, 27),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(226, 232, 240),
                ForeColor = Color.FromArgb(30, 41, 59),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnBrowseFolder.FlatAppearance.BorderSize = 0;

            var lblSearch = new Label
            {
                Text = "Search",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                Location = new Point(14, 52),
                AutoSize = true
            };

            _txtSearch = new TextBox
            {
                Location = new Point(80, 49),
                Size = new Size(626, 24),
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            pnlTop.Controls.Add(lblFolder);
            pnlTop.Controls.Add(_cmbFolder);
            pnlTop.Controls.Add(_btnBrowseFolder);
            pnlTop.Controls.Add(lblSearch);
            pnlTop.Controls.Add(_txtSearch);

            var pnlGridHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(14, 10, 14, 10),
                BackColor = Color.FromArgb(241, 245, 249)
            };

            _fileGrid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                EnableHeadersVisualStyles = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                GridColor = Color.FromArgb(226, 232, 240)
            };
            _fileGrid.ColumnHeadersHeight = 34;
            _fileGrid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            _fileGrid.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.FromArgb(30, 41, 59),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Padding = new Padding(8, 0, 8, 0),
                SelectionBackColor = Color.FromArgb(30, 41, 59),
                SelectionForeColor = Color.White
            };
            _fileGrid.DefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.White,
                ForeColor = Color.FromArgb(30, 41, 59),
                Font = new Font("Segoe UI", 9F),
                Padding = new Padding(8, 3, 8, 3),
                SelectionBackColor = Color.FromArgb(219, 234, 254),
                SelectionForeColor = Color.FromArgb(30, 58, 138)
            };
            _fileGrid.RowTemplate.Height = 30;
            _fileGrid.Columns.Add("colName", "File Name");
            _fileGrid.Columns.Add("colType", "Type");
            _fileGrid.Columns.Add("colSize", "Size");
            _fileGrid.Columns.Add("colDate", "Modified");
            _fileGrid.Columns[0].FillWeight = 48;
            _fileGrid.Columns[1].FillWeight = 14;
            _fileGrid.Columns[2].FillWeight = 14;
            _fileGrid.Columns[3].FillWeight = 24;

            pnlGridHost.Controls.Add(_fileGrid);

            var pnlBottom = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 52,
                BackColor = Color.White
            };

            _lblCount = new Label
            {
                Location = new Point(14, 16),
                Size = new Size(420, 20),
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Segoe UI", 9F)
            };

            _btnSelect = new Button
            {
                Text = "Open",
                Location = new Point(510, 10),
                Size = new Size(94, 32),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Enabled = false
            };
            _btnSelect.FlatAppearance.BorderSize = 0;

            _btnCancel = new Button
            {
                Text = "Cancel",
                Location = new Point(612, 10),
                Size = new Size(94, 32),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(226, 232, 240),
                ForeColor = Color.FromArgb(30, 41, 59),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                DialogResult = DialogResult.Cancel
            };
            _btnCancel.FlatAppearance.BorderSize = 0;

            pnlBottom.Controls.Add(_lblCount);
            pnlBottom.Controls.Add(_btnSelect);
            pnlBottom.Controls.Add(_btnCancel);

            Controls.Add(pnlGridHost);
            Controls.Add(pnlTop);
            Controls.Add(pnlBottom);

            AcceptButton = _btnSelect;
            CancelButton = _btnCancel;

            _cmbFolder.SelectedIndexChanged += (s, e) =>
            {
                if (_cmbFolder.SelectedItem != null)
                {
                    LoadFolder(_cmbFolder.SelectedItem.ToString());
                }
            };
            _btnBrowseFolder.Click += BtnBrowseFolder_Click;
            _txtSearch.TextChanged += (s, e) => BindFiles();
            _fileGrid.SelectionChanged += (s, e) => UpdateSelectState();
            _fileGrid.CellDoubleClick += (s, e) => { if (e.RowIndex >= 0) ConfirmSelection(); };
            _btnSelect.Click += (s, e) => ConfirmSelection();

            PopulateFolderPresets(initialFolder);
        }

        private void PopulateFolderPresets(string initialFolder)
        {
            var candidates = new List<string>();
            if (!string.IsNullOrEmpty(initialFolder) && Directory.Exists(initialFolder))
            {
                candidates.Add(initialFolder);
            }

            AddIfExists(candidates, Environment.GetFolderPath(Environment.SpecialFolder.Desktop));
            AddIfExists(candidates, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"));
            AddIfExists(candidates, Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));

            foreach (string path in candidates)
            {
                _cmbFolder.Items.Add(path);
            }

            if (_cmbFolder.Items.Count > 0)
            {
                _cmbFolder.SelectedIndex = 0;
            }
        }

        private static void AddIfExists(List<string> list, string path)
        {
            if (string.IsNullOrEmpty(path) || !Directory.Exists(path)) return;
            if (!list.Any(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase)))
            {
                list.Add(path);
            }
        }

        private void BtnBrowseFolder_Click(object sender, EventArgs e)
        {
            using (var dialog = new FolderBrowserDialog
            {
                Description = "Select folder containing Excel (.xlsx) or CSV (.csv) files",
                SelectedPath = CurrentFolder ?? Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                string chosen = dialog.SelectedPath;
                int existingIndex = -1;
                for (int i = 0; i < _cmbFolder.Items.Count; i++)
                {
                    if (string.Equals(_cmbFolder.Items[i].ToString(), chosen, StringComparison.OrdinalIgnoreCase))
                    {
                        existingIndex = i;
                        break;
                    }
                }

                if (existingIndex >= 0)
                {
                    _cmbFolder.SelectedIndex = existingIndex;
                }
                else
                {
                    _cmbFolder.Items.Insert(0, chosen);
                    _cmbFolder.SelectedIndex = 0;
                }
            }
        }

        private void LoadFolder(string folder)
        {
            CurrentFolder = folder;
            _allFiles.Clear();

            try
            {
                var dir = new DirectoryInfo(folder);
                FileInfo[] files = dir.GetFiles()
                    .Where(f => (f.Attributes & FileAttributes.Hidden) == 0 &&
                                (string.Equals(f.Extension, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(f.Extension, ".csv", StringComparison.OrdinalIgnoreCase)))
                    .OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase)
                    .ToArray();

                _allFiles.AddRange(files);
            }
            catch
            {
                // Ignore inaccessible folder errors and show empty list.
            }

            BindFiles();
        }

        private void BindFiles()
        {
            _fileGrid.Rows.Clear();
            string query = (_txtSearch.Text ?? string.Empty).Trim();

            foreach (FileInfo file in _allFiles)
            {
                if (query.Length > 0 && file.Name.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }

                int rowIdx = _fileGrid.Rows.Add(
                    file.Name,
                    file.Extension.ToUpperInvariant().TrimStart('.'),
                    FormatSize(file.Length),
                    file.LastWriteTime.ToString("dd-MMM-yyyy HH:mm"));
                _fileGrid.Rows[rowIdx].Tag = file.FullName;
            }

            _lblCount.Text = string.Format("{0} Excel / CSV file(s) found", _fileGrid.Rows.Count);
            UpdateSelectState();
        }

        private void UpdateSelectState()
        {
            _btnSelect.Enabled = _fileGrid.SelectedRows.Count > 0;
            _btnSelect.BackColor = _btnSelect.Enabled
                ? Color.FromArgb(37, 99, 235)
                : Color.FromArgb(148, 163, 184);
        }

        private void ConfirmSelection()
        {
            if (_fileGrid.SelectedRows.Count == 0) return;
            SelectedFilePath = _fileGrid.SelectedRows[0].Tag as string;
            if (!string.IsNullOrEmpty(SelectedFilePath))
            {
                DialogResult = DialogResult.OK;
                Close();
            }
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("0.0") + " MB";
        }
    }
}
