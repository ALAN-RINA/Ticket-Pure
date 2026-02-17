using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using System.Drawing;
using System.IO;
using System.Reflection;

namespace Ticket_Pure
{
    public class MainForm : Form
    {
        // ======= UI =======
        private readonly MenuStrip menu = new MenuStrip();
        private readonly ToolStripMenuItem fileMenu = new ToolStripMenuItem("파일(&F)");
        private readonly ToolStripMenuItem editMenu = new ToolStripMenuItem("편집(&E)");

        private readonly ToolStripMenuItem miNew = new ToolStripMenuItem("새로 만들기");
        private readonly ToolStripMenuItem miOpen = new ToolStripMenuItem("불러오기");
        private readonly ToolStripMenuItem miSave = new ToolStripMenuItem("저장");
        private readonly ToolStripMenuItem miSaveAs = new ToolStripMenuItem("다른 이름으로 저장");

        private readonly ToolStripMenuItem miUndo = new ToolStripMenuItem("되돌리기");
        private readonly ToolStripMenuItem miCut = new ToolStripMenuItem("오리기");
        private readonly ToolStripMenuItem miCopy = new ToolStripMenuItem("복사");
        private readonly ToolStripMenuItem miPaste = new ToolStripMenuItem("붙여넣기");
        private readonly ToolStripMenuItem miRerun = new ToolStripMenuItem("다시 실행");
        private readonly ToolStripMenuItem miFind = new ToolStripMenuItem("찾기");

        private readonly TableLayoutPanel root = new TableLayoutPanel();
        private readonly FlowLayoutPanel filterPanel = new FlowLayoutPanel();
        private readonly DataGridView grid = new DataGridView();

        private readonly StatusStrip status = new StatusStrip();
        private readonly ToolStripStatusLabel statusLabel = new ToolStripStatusLabel();

        // 바코드 스캐너 입력용 (키보드처럼 Enter까지 들어오는 경우가 대부분)
        private readonly TextBox txtScan = new TextBox();

        // 필터 TextBox들 (colKey -> textbox)
        private readonly Dictionary<string, TextBox> filters = new Dictionary<string, TextBox>();

        // ======= DATA =======
        private DataTable table = new DataTable();
        private BindingSource bs = new BindingSource();

        // Barcode -> DataRow (빠른 검색)
        private readonly Dictionary<string, DataRow> byBarcode = new Dictionary<string, DataRow>(StringComparer.OrdinalIgnoreCase);

        // 파일 상태
        private string currentPath = null;
        private bool isDirty = false;
        private bool suppressDirty = false;

        // 마지막 1회 Undo(셀 편집)
        private Tuple<int, int, object, object> lastEdit = null;

        // ===== Columns =====
        private const string COL_CONFIRM = "ConfirmState";   // int: 0/1/2
        private const string COL_TIME = "ConfirmAt";         // string: yyyy-MM-dd HH:mm:ss
        private const string COL_BARCODE = "Barcode";
        private const string COL_NAME = "Name";
        private const string COL_PHONE = "Phone";
        private const string COL_PARTY = "PartySize";        // int?
        private const string COL_AMOUNT = "Amount";          // decimal?

        // Undo capture
        private object beginEditOldValue = null;
        private int beginEditRow = -1;
        private int beginEditCol = -1;

        public MainForm()
        {
            Text = "Ticket Pure Beta";
            this.ShowIcon = true;
            this.ShowInTaskbar = true;
            ApplyEmbeddedIcon();
            Width = 1200;
            Height = 720;
            KeyPreview = true;

            BuildMenu();
            BuildLayout();
            BuildGridColumns();
            BuildDataTable();
            BindData();
            WireEvents();

            NewDocument();
            FocusScan();
        }

        // =========================
        // UI BUILD
        // =========================
        private void BuildMenu()
        {
            fileMenu.DropDownItems.AddRange(new ToolStripItem[] { miNew, miOpen, miSave, miSaveAs });
            editMenu.DropDownItems.AddRange(new ToolStripItem[]
            {
                miUndo, new ToolStripSeparator(),
                miCut, miCopy, miPaste, new ToolStripSeparator(),
                miRerun, miFind
            });

            menu.Items.Add(fileMenu);
            menu.Items.Add(editMenu);
            menu.Dock = DockStyle.Top;

            // Shortcuts
            miNew.ShortcutKeys = Keys.Control | Keys.N;
            miOpen.ShortcutKeys = Keys.Control | Keys.O;
            miSave.ShortcutKeys = Keys.Control | Keys.S;
            miSaveAs.ShortcutKeys = Keys.Control | Keys.Shift | Keys.S;

            miUndo.ShortcutKeys = Keys.Control | Keys.Z;
            miCut.ShortcutKeys = Keys.Control | Keys.X;
            miCopy.ShortcutKeys = Keys.Control | Keys.C;
            miPaste.ShortcutKeys = Keys.Control | Keys.V;

            miFind.ShortcutKeys = Keys.Control | Keys.F;
            miRerun.ShortcutKeys = Keys.F5;
        }

        private void BuildLayout()
        {
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 2;
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));   // filter
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));   // grid

            filterPanel.Dock = DockStyle.Fill;
            filterPanel.AutoScroll = true;
            filterPanel.WrapContents = false;
            filterPanel.FlowDirection = FlowDirection.LeftToRight;
            filterPanel.Padding = new Padding(8);

            grid.Dock = DockStyle.Fill;
            grid.AllowUserToAddRows = true;
            grid.AllowUserToDeleteRows = true;
            grid.AutoGenerateColumns = false;
            grid.MultiSelect = true;
            grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
            grid.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            grid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;

            status.Dock = DockStyle.Bottom;
            statusLabel.Spring = true;
            statusLabel.Text = "Ready";
            status.Items.Add(statusLabel);

            // 스캔 박스(숨김)
            txtScan.Visible = false;
            Controls.Add(txtScan);

            root.Controls.Add(filterPanel, 0, 0);
            root.Controls.Add(grid, 0, 1);

            Controls.Add(root);
            Controls.Add(menu);
            Controls.Add(status);

            MainMenuStrip = menu;
        }

        private void BuildGridColumns()
        {
            var colConfirm = new DataGridViewCheckBoxColumn
            {
                Name = "확인 여부",
                DataPropertyName = COL_CONFIRM, // int -> CheckState 변환은 이벤트에서
                ThreeState = true,
                Width = 80,
                SortMode = DataGridViewColumnSortMode.Automatic
            };

            var colTime = new DataGridViewTextBoxColumn
            {
                Name = "확인 시간",
                DataPropertyName = COL_TIME,
                Width = 160
            };

            var colBarcode = new DataGridViewTextBoxColumn { Name = "바코드", DataPropertyName = COL_BARCODE, Width = 180 };
            var colName = new DataGridViewTextBoxColumn { Name = "이름", DataPropertyName = COL_NAME, Width = 140 };
            var colPhone = new DataGridViewTextBoxColumn { Name = "전화번호", DataPropertyName = COL_PHONE, Width = 150 };
            var colParty = new DataGridViewTextBoxColumn { Name = "동반 인원", DataPropertyName = COL_PARTY, Width = 90 };
            var colAmount = new DataGridViewTextBoxColumn { Name = "금액", DataPropertyName = COL_AMOUNT, Width = 110 };

            grid.Columns.AddRange(new DataGridViewColumn[] { colConfirm, colTime, colBarcode, colName, colPhone, colParty, colAmount });
        }

        private void BuildFilterRow()
        {
            filterPanel.Controls.Clear();
            filters.Clear();

            AddFilterBox("확인 여부(0/1/2)", COL_CONFIRM, 140);
            AddFilterBox("확인 시간", COL_TIME, 140);
            AddFilterBox("바코드", COL_BARCODE, 160);
            AddFilterBox("이름", COL_NAME, 120);
            AddFilterBox("전화번호", COL_PHONE, 140);
            AddFilterBox("동반 인원", COL_PARTY, 110);
            AddFilterBox("금액", COL_AMOUNT, 110);
        }

        private void AddFilterBox(string caption, string colKey, int width)
        {
            var panel = new Panel { Width = width, Height = 28 };
            var tb = new TextBox { Width = width - 6, Left = 3, Top = 3 };

            // .NET 6 WinForms: PlaceholderText 지원
            tb.PlaceholderText = caption;

            tb.Tag = colKey;
            tb.TextChanged += (s, e) => ApplyFilter();

            panel.Controls.Add(tb);
            filterPanel.Controls.Add(panel);
            filters[colKey] = tb;
        }

        // =========================
        // DATA BUILD / BIND
        // =========================
        private void BuildDataTable()
        {
            table = new DataTable("Roster");

            table.Columns.Add(COL_CONFIRM, typeof(int));
            table.Columns.Add(COL_TIME, typeof(string));
            table.Columns.Add(COL_BARCODE, typeof(string));
            table.Columns.Add(COL_NAME, typeof(string));
            table.Columns.Add(COL_PHONE, typeof(string));
            table.Columns.Add(COL_PARTY, typeof(int));
            table.Columns.Add(COL_AMOUNT, typeof(decimal));

            table.Columns[COL_CONFIRM].DefaultValue = 0;
            table.Columns[COL_TIME].DefaultValue = "";
        }

        private void BindData()
        {
            bs = new BindingSource();
            bs.DataSource = table;

            grid.DataSource = bs;

            BuildFilterRow();
            RebuildBarcodeIndex();
        }

        // =========================
        // EVENTS
        // =========================
        private void WireEvents()
        {
            // Menu
            miNew.Click += (s, e) => NewDocumentWithPrompt();
            miOpen.Click += (s, e) => OpenWithPrompt();
            miSave.Click += (s, e) => Save();
            miSaveAs.Click += (s, e) => SaveAs();

            miUndo.Click += (s, e) => UndoLastEdit();
            miCut.Click += (s, e) => CutSelection();
            miCopy.Click += (s, e) => CopySelection();
            miPaste.Click += (s, e) => PasteClipboard();

            miFind.Click += (s, e) => ShowFindDialog();
            miRerun.Click += (s, e) => Rerun();

            // Grid changes -> dirty
            grid.CellValueChanged += (s, e) => MarkDirty();
            grid.RowsAdded += (s, e) => MarkDirty();
            grid.RowsRemoved += (s, e) => MarkDirty();
            grid.UserDeletingRow += (s, e) => MarkDirty();

            grid.DataError += (s, e) =>
            {
                ShowError("입력 형식 오류가 있습니다.");
                e.ThrowException = false;
            };

            // Confirm state 3-state mapping
            grid.CellFormatting += Grid_CellFormatting_Confirm;
            grid.CellParsing += Grid_CellParsing_Confirm;

            // Confirm time click -> now
            grid.CellClick += Grid_CellClick_TimeStamp;

            // Delete clears selected cells
            grid.KeyDown += Grid_KeyDown_DeleteClear;

            // Undo capture
            grid.CellBeginEdit += Grid_CellBeginEdit_CaptureOld;
            grid.CellEndEdit += Grid_CellEndEdit_CaptureNew;

            // Scan input
            txtScan.KeyDown += TxtScan_KeyDown;

            // ESC to refocus scan
            this.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                {
                    FocusScan();
                    e.Handled = true;
                }
            };

            // Closing prompt
            this.FormClosing += MainForm_FormClosing;
        }

        // =========================
        // 3-state checkbox mapping
        // =========================
        private void Grid_CellFormatting_Confirm(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (grid.Columns[e.ColumnIndex].DataPropertyName != COL_CONFIRM) return;

            if (e.Value == null || e.Value == DBNull.Value)
            {
                e.Value = CheckState.Unchecked;
                e.FormattingApplied = true;
                return;
            }

            int v = Convert.ToInt32(e.Value, CultureInfo.InvariantCulture);
            if (v == 1) e.Value = CheckState.Checked;
            else if (v == 2) e.Value = CheckState.Indeterminate;
            else e.Value = CheckState.Unchecked;

            e.FormattingApplied = true;
        }

        private void Grid_CellParsing_Confirm(object sender, DataGridViewCellParsingEventArgs e)
        {
            if (grid.Columns[e.ColumnIndex].DataPropertyName != COL_CONFIRM) return;

            if (e.Value is CheckState)
            {
                var cs = (CheckState)e.Value;
                if (cs == CheckState.Checked) e.Value = 1;
                else if (cs == CheckState.Indeterminate) e.Value = 2;
                else e.Value = 0;

                e.ParsingApplied = true;
            }
            else if (e.Value is bool)
            {
                e.Value = ((bool)e.Value) ? 1 : 0;
                e.ParsingApplied = true;
            }
        }

        // =========================
        // Confirm time cell click -> Now
        // =========================
        private void Grid_CellClick_TimeStamp(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;

            var col = grid.Columns[e.ColumnIndex];
            if (col.DataPropertyName != COL_TIME) return;

            var now = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            suppressDirty = true;
            grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = now;
            suppressDirty = false;
            MarkDirty();
        }

        // =========================
        // Delete clears selected cells
        // =========================
        private void Grid_KeyDown_DeleteClear(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Delete) return;
            if (grid.SelectedCells.Count == 0) return;

            suppressDirty = true;
            foreach (DataGridViewCell cell in grid.SelectedCells)
            {
                if (cell.RowIndex < 0 || cell.ColumnIndex < 0) continue;
                if (grid.Rows[cell.RowIndex].IsNewRow) continue;

                string prop = grid.Columns[cell.ColumnIndex].DataPropertyName;
                if (prop == COL_CONFIRM) cell.Value = 0;
                else cell.Value = DBNull.Value;
            }
            suppressDirty = false;
            MarkDirty();

            e.Handled = true;
        }

        // =========================
        // Undo (last 1)
        // =========================
        private void Grid_CellBeginEdit_CaptureOld(object sender, DataGridViewCellCancelEventArgs e)
        {
            beginEditRow = e.RowIndex;
            beginEditCol = e.ColumnIndex;
            beginEditOldValue = grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value;
        }

        private void Grid_CellEndEdit_CaptureNew(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != beginEditRow || e.ColumnIndex != beginEditCol) return;

            var newVal = grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value;
            lastEdit = Tuple.Create(e.RowIndex, e.ColumnIndex, beginEditOldValue, newVal);
        }

        private void UndoLastEdit()
        {
            if (lastEdit == null)
            {
                ShowInfo("되돌릴 내용이 없습니다.");
                return;
            }

            int r = lastEdit.Item1;
            int c = lastEdit.Item2;
            object oldV = lastEdit.Item3;

            if (r < 0 || c < 0 || r >= grid.Rows.Count) return;

            suppressDirty = true;
            grid.Rows[r].Cells[c].Value = oldV ?? DBNull.Value;
            suppressDirty = false;

            MarkDirty();
            ShowInfo("마지막 편집을 되돌렸습니다.");
        }

        // =========================
        // Clipboard copy/cut/paste
        // =========================
        private void CopySelection()
        {
            try
            {
                var data = grid.GetClipboardContent();
                if (data != null) Clipboard.SetDataObject(data);
                ShowInfo("복사 완료");
            }
            catch
            {
                ShowError("복사 실패");
            }
        }

        private void CutSelection()
        {
            CopySelection();
            Grid_KeyDown_DeleteClear(null, new KeyEventArgs(Keys.Delete));
            ShowInfo("오리기 완료");
        }

        private void PasteClipboard()
        {
            if (grid.CurrentCell == null) return;

            string text = Clipboard.GetText();
            if (string.IsNullOrWhiteSpace(text)) return;

            var lines = text.Replace("\r\n", "\n").Split('\n');
            int startRow = grid.CurrentCell.RowIndex;
            int startCol = grid.CurrentCell.ColumnIndex;

            suppressDirty = true;

            for (int i = 0; i < lines.Length; i++)
            {
                if (string.IsNullOrEmpty(lines[i])) continue;

                var cells = lines[i].Split('\t');
                int r = startRow + i;

                // 필요하면 행 추가
                if (r >= grid.Rows.Count - 1) // 마지막은 NewRow
                {
                    bs.AddNew();
                }

                if (r >= grid.Rows.Count) break;
                if (grid.Rows[r].IsNewRow) continue;

                for (int j = 0; j < cells.Length; j++)
                {
                    int c = startCol + j;
                    if (c >= grid.Columns.Count) break;

                    string prop = grid.Columns[c].DataPropertyName;
                    object value = ConvertStringToColumnType(prop, cells[j]);

                    grid.Rows[r].Cells[c].Value = value ?? DBNull.Value;
                }
            }

            suppressDirty = false;
            MarkDirty();
            ShowInfo("붙여넣기 완료");
        }

        private object ConvertStringToColumnType(string prop, string s)
        {
            s = (s ?? "").Trim();
            if (s.Length == 0) return null;

            if (prop == COL_CONFIRM)
            {
                int iv;
                if (int.TryParse(s, out iv) && iv >= 0 && iv <= 2) return iv;
                if (s.Contains("보류")) return 2;
                if (s.Contains("확인")) return 1;
                return 0;
            }

            if (prop == COL_PARTY)
            {
                int iv;
                if (int.TryParse(s, out iv)) return iv;
                return null;
            }

            if (prop == COL_AMOUNT)
            {
                decimal dv;
                if (decimal.TryParse(s, out dv)) return dv;
                return null;
            }

            return s;
        }

        // =========================
        // Scan input
        // =========================
        private void FocusScan()
        {
            txtScan.Text = "";
            txtScan.Focus();
        }

        private void TxtScan_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;

            var code = (txtScan.Text ?? "").Trim();
            txtScan.Clear();

            if (code.Length == 0)
            {
                FocusScan();
                return;
            }

            HandleScannedBarcode(code);
            FocusScan();
        }

        private void HandleScannedBarcode(string code)
        {
            if (!IsValidBarcodeFormat(code))
            {
                ShowError("유효하지 않은 바코드입니다");
                return;
            }

            DataRow row;
            if (!byBarcode.TryGetValue(code, out row))
            {
                ShowError("명단에 없는 바코드입니다");
                return;
            }

            suppressDirty = true;
            row[COL_CONFIRM] = 1;
            row[COL_TIME] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            suppressDirty = false;

            MarkDirty();

            // 선택/스크롤
            int idx = table.Rows.IndexOf(row);
            if (idx >= 0 && idx < grid.Rows.Count)
            {
                grid.ClearSelection();
                if (!grid.Rows[idx].IsNewRow)
                {
                    grid.Rows[idx].Selected = true;
                    if (idx >= 0) grid.FirstDisplayedScrollingRowIndex = Math.Max(0, idx - 3);
                }
            }

            ShowOk("확인 처리: " + code);
        }

        private bool IsValidBarcodeFormat(string code)
        {
            // 숫자만 + 길이(8/12/13/14)
            if (code == null) return false;
            code = code.Trim();

            int len = code.Length;
            if (!(len == 8 || len == 12 || len == 13 || len == 14)) return false;

            return code.All(char.IsDigit);
        }

        // =========================
        // Filter
        // =========================
        private void ApplyFilter()
        {
            var parts = new List<string>();

            foreach (var kv in filters)
            {
                string col = kv.Key;
                string text = (kv.Value.Text ?? "").Trim();
                if (text.Length == 0) continue;

                if (col == COL_CONFIRM)
                {
                    int iv;
                    if (int.TryParse(text, out iv) && iv >= 0 && iv <= 2)
                        parts.Add(COL_CONFIRM + " = " + iv.ToString(CultureInfo.InvariantCulture));
                    else
                        parts.Add(COL_CONFIRM + " = 1");
                }
                else if (col == COL_PARTY)
                {
                    int iv;
                    if (int.TryParse(text, out iv))
                        parts.Add(COL_PARTY + " = " + iv.ToString(CultureInfo.InvariantCulture));
                    else
                        parts.Add("Convert(" + COL_PARTY + ", 'System.String') LIKE '%" + EscapeLike(text) + "%'");
                }
                else if (col == COL_AMOUNT)
                {
                    decimal dv;
                    if (decimal.TryParse(text, out dv))
                        parts.Add(COL_AMOUNT + " = " + dv.ToString(CultureInfo.InvariantCulture));
                    else
                        parts.Add("Convert(" + COL_AMOUNT + ", 'System.String') LIKE '%" + EscapeLike(text) + "%'");
                }
                else
                {
                    parts.Add(col + " LIKE '%" + EscapeLike(text) + "%'");
                }
            }

            string filter = string.Join(" AND ", parts);
            table.DefaultView.RowFilter = filter;
            ShowInfo(filter.Length == 0 ? "필터 해제(전체 표시)" : "필터 적용");
        }

        private string EscapeLike(string s)
        {
            return (s ?? "")
                .Replace("[", "[[]")
                .Replace("%", "[%]")
                .Replace("*", "[*]")
                .Replace("'", "''");
        }

        // =========================
        // File ops
        // =========================
        private void NewDocumentWithPrompt()
        {
            if (!ConfirmLoseChangesIfDirty()) return;
            NewDocument();
        }

        private void OpenWithPrompt()
        {
            if (!ConfirmLoseChangesIfDirty()) return;

            using (var ofd = new OpenFileDialog())
            {
                ofd.Filter = "Excel Files (*.xlsx)|*.xlsx|All Files (*.*)|*.*";
                ofd.Title = "엑셀 파일 불러오기";

                if (ofd.ShowDialog(this) != DialogResult.OK) return;
                LoadFromExcel(ofd.FileName);
            }
        }

        private void NewDocument()
        {
            suppressDirty = true;

            table.Clear();
            currentPath = null;
            isDirty = false;
            UpdateTitle();

            suppressDirty = false;

            RebuildBarcodeIndex();
            ShowInfo("새 문서 생성");
        }

        private void LoadFromExcel(string path)
        {
            suppressDirty = true;

            var loaded = ReadExcelToDataTable(path);

            table = loaded;
            bs.DataSource = table;
            grid.DataSource = bs;

            BuildFilterRow();
            table.DefaultView.RowFilter = "";

            currentPath = path;
            isDirty = false;
            UpdateTitle();

            suppressDirty = false;

            RebuildBarcodeIndex();
            ShowOk("불러오기 완료");
        }

        private void Save()
        {
            if (currentPath == null)
            {
                SaveAs();
                return;
            }

            try
            {
                WriteDataTableToExcel(currentPath, table);
                isDirty = false;
                UpdateTitle();
                ShowOk("저장 완료");
            }
            catch (Exception ex)
            {
                ShowError("저장 실패: " + ex.Message);
            }
        }

        private void SaveAs()
        {
            using (var sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel Files (*.xlsx)|*.xlsx";
                sfd.Title = "다른 이름으로 저장";
                sfd.FileName = currentPath != null ? System.IO.Path.GetFileName(currentPath) : "Roster.xlsx";

                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    WriteDataTableToExcel(sfd.FileName, table);
                    currentPath = sfd.FileName;
                    isDirty = false;
                    UpdateTitle();
                    ShowOk("저장 완료");
                }
                catch (Exception ex)
                {
                    ShowError("저장 실패: " + ex.Message);
                }
            }
        }

        private void Rerun()
        {
            if (currentPath == null)
            {
                ShowInfo("다시 실행: 현재 불러온 파일이 없습니다.");
                return;
            }

            if (!ConfirmLoseChangesIfDirty()) return;
            LoadFromExcel(currentPath);
        }

        private bool ConfirmLoseChangesIfDirty()
        {
            if (!isDirty) return true;

            var res = MessageBox.Show(
                this,
                "저장하시겠습니까?",
                "확인",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question);

            if (res == DialogResult.Cancel) return false;

            if (res == DialogResult.Yes)
            {
                Save();
                return !isDirty;
            }

            return true; // No
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (!isDirty) return;

            var res = MessageBox.Show(
                this,
                "저장하시겠습니까?",
                "종료",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question);

            if (res == DialogResult.Cancel)
            {
                e.Cancel = true;
                return;
            }

            if (res == DialogResult.Yes)
            {
                Save();
                if (isDirty) e.Cancel = true; // 저장 실패/취소
            }
        }

        private void MarkDirty()
        {
            if (suppressDirty) return;
            isDirty = true;

            RebuildBarcodeIndex();
            UpdateTitle();
        }

        private void UpdateTitle()
        {
            string name = currentPath == null ? "새 문서" : System.IO.Path.GetFileName(currentPath);
            Text = "Ticket Pure Beta 1.0 - " + name + (isDirty ? " *" : "");
        }

        // =========================
        // Barcode index
        // =========================
        private void RebuildBarcodeIndex()
        {
            byBarcode.Clear();

            foreach (DataRow row in table.Rows)
            {
                var code = (row[COL_BARCODE] == DBNull.Value) ? "" : (row[COL_BARCODE] + "").Trim();
                if (string.IsNullOrWhiteSpace(code)) continue;
                byBarcode[code] = row;
            }
        }

        // =========================
        // Excel IO (ClosedXML)
        // =========================
        private DataTable ReadExcelToDataTable(string path)
        {
            var dt = new DataTable("Roster");

            dt.Columns.Add(COL_CONFIRM, typeof(int));
            dt.Columns.Add(COL_TIME, typeof(string));
            dt.Columns.Add(COL_BARCODE, typeof(string));
            dt.Columns.Add(COL_NAME, typeof(string));
            dt.Columns.Add(COL_PHONE, typeof(string));
            dt.Columns.Add(COL_PARTY, typeof(int));
            dt.Columns.Add(COL_AMOUNT, typeof(decimal));

            using (var wb = new XLWorkbook(path))
            {
                var ws = wb.Worksheets.First();

                // Header mapping (KOR/ENG)
                var headerRow = ws.Row(1);
                var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                int lastCol = ws.LastColumnUsed().ColumnNumber();
                for (int c = 1; c <= lastCol; c++)
                {
                    var h = headerRow.Cell(c).GetString().Trim();
                    if (!string.IsNullOrWhiteSpace(h)) map[h] = c;
                }

                int cConfirm = GetCol(map, "확인 여부", "ConfirmState");
                int cTime = GetCol(map, "확인 시간", "ConfirmAt");
                int cBarcode = GetCol(map, "바코드", "Barcode");
                int cName = GetCol(map, "이름", "Name");
                int cPhone = GetCol(map, "전화번호", "Phone");
                int cParty = GetCol(map, "동반 인원", "PartySize");
                int cAmount = GetCol(map, "금액", "Amount");

                int lastRow = ws.LastRowUsed().RowNumber();
                for (int r = 2; r <= lastRow; r++)
                {
                    var row = dt.NewRow();

                    row[COL_CONFIRM] = ReadInt(ws, r, cConfirm, 0);
                    row[COL_TIME] = ReadString(ws, r, cTime, "");
                    row[COL_BARCODE] = ReadString(ws, r, cBarcode, "");
                    row[COL_NAME] = ReadString(ws, r, cName, "");
                    row[COL_PHONE] = ReadString(ws, r, cPhone, "");

                    int? party = ReadNullableInt(ws, r, cParty);
                    if (party.HasValue) row[COL_PARTY] = party.Value; else row[COL_PARTY] = DBNull.Value;

                    decimal? amt = ReadNullableDecimal(ws, r, cAmount);
                    if (amt.HasValue) row[COL_AMOUNT] = amt.Value; else row[COL_AMOUNT] = DBNull.Value;

                    // 비어있는 줄 스킵
                    if (string.IsNullOrWhiteSpace(row[COL_BARCODE] + "") &&
                        string.IsNullOrWhiteSpace(row[COL_NAME] + "") &&
                        string.IsNullOrWhiteSpace(row[COL_PHONE] + ""))
                    {
                        continue;
                    }

                    dt.Rows.Add(row);
                }
            }

            return dt;
        }

        private int GetCol(Dictionary<string, int> map, params string[] names)
        {
            foreach (var n in names)
            {
                int idx;
                if (map.TryGetValue(n, out idx)) return idx;
            }
            return -1;
        }

        private string ReadString(IXLWorksheet ws, int r, int c, string def)
        {
            if (c < 0) return def;
            return ws.Cell(r, c).GetString().Trim();
        }

        private int ReadInt(IXLWorksheet ws, int r, int c, int def)
        {
            if (c < 0) return def;
            var s = ws.Cell(r, c).GetString().Trim();
            int v;
            if (int.TryParse(s, out v)) return v;
            int vi;
            if (ws.Cell(r, c).TryGetValue<int>(out vi)) return vi;
            return def;
        }

        private int? ReadNullableInt(IXLWorksheet ws, int r, int c)
        {
            if (c < 0) return null;
            var s = ws.Cell(r, c).GetString().Trim();
            int v;
            if (int.TryParse(s, out v)) return v;
            int vi;
            if (ws.Cell(r, c).TryGetValue<int>(out vi)) return vi;
            return null;
        }

        private decimal? ReadNullableDecimal(IXLWorksheet ws, int r, int c)
        {
            if (c < 0) return null;
            var s = ws.Cell(r, c).GetString().Trim();
            decimal v;
            if (decimal.TryParse(s, out v)) return v;
            decimal vd;
            if (ws.Cell(r, c).TryGetValue<decimal>(out vd)) return vd;
            return null;
        }

        private void WriteDataTableToExcel(string path, DataTable dt)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Roster");

                ws.Cell(1, 1).Value = "확인 여부";
                ws.Cell(1, 2).Value = "확인 시간";
                ws.Cell(1, 3).Value = "바코드";
                ws.Cell(1, 4).Value = "이름";
                ws.Cell(1, 5).Value = "전화번호";
                ws.Cell(1, 6).Value = "동반 인원";
                ws.Cell(1, 7).Value = "금액";

                int r = 2;
                foreach (DataRow row in dt.Rows)
                {
                    ws.Cell(r, 1).Value = row[COL_CONFIRM] == DBNull.Value ? 0 : Convert.ToInt32(row[COL_CONFIRM], CultureInfo.InvariantCulture);
                    ws.Cell(r, 2).Value = row[COL_TIME] == DBNull.Value ? "" : Convert.ToString(row[COL_TIME]);
                    ws.Cell(r, 3).Value = row[COL_BARCODE] == DBNull.Value ? "" : Convert.ToString(row[COL_BARCODE]);
                    ws.Cell(r, 4).Value = row[COL_NAME] == DBNull.Value ? "" : Convert.ToString(row[COL_NAME]);
                    ws.Cell(r, 5).Value = row[COL_PHONE] == DBNull.Value ? "" : Convert.ToString(row[COL_PHONE]);

                    // ✅ XLCellValue 오류 방지: object를 그대로 넣지 말고 명시 변환
                    ws.Cell(r, 6).Value = row[COL_PARTY] == DBNull.Value ? "" : Convert.ToInt32(row[COL_PARTY], CultureInfo.InvariantCulture);
                    ws.Cell(r, 7).Value = row[COL_AMOUNT] == DBNull.Value ? "" : Convert.ToDecimal(row[COL_AMOUNT], CultureInfo.InvariantCulture);

                    r++;
                }

                ws.Columns().AdjustToContents();
                wb.SaveAs(path);
            }
        }

        // =========================
        // Find dialog (no Microsoft.VisualBasic)
        // =========================
        private void ShowFindDialog()
        {
            using (var dlg = new FindForm())
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                var needle = (dlg.Keyword ?? "").Trim();
                if (needle.Length == 0) return;

                FindNext(needle);
            }
        }

        private void FindNext(string needle)
        {
            // 현재 선택 다음부터 검색
            int startRow = 0;
            if (grid.CurrentCell != null) startRow = grid.CurrentCell.RowIndex;

            for (int r = startRow; r < grid.Rows.Count; r++)
            {
                if (grid.Rows[r].IsNewRow) continue;

                foreach (DataGridViewCell cell in grid.Rows[r].Cells)
                {
                    var s = cell.Value == null ? "" : cell.Value.ToString();
                    if ((s ?? "").IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        grid.ClearSelection();
                        grid.CurrentCell = cell;
                        cell.Selected = true;
                        ShowOk("찾음: 행 " + (r + 1));
                        return;
                    }
                }
            }

            ShowInfo("찾지 못했습니다.");
        }

        // =========================
        // Status helpers
        // =========================
        private void ShowOk(string msg) { statusLabel.Text = msg; }
        private void ShowInfo(string msg) { statusLabel.Text = msg; }
        private void ShowError(string msg)
        {
            statusLabel.Text = msg;
            System.Media.SystemSounds.Beep.Play();
        }

        private void ApplyEmbeddedIcon()
        {
            try
            {
                var asm = Assembly.GetExecutingAssembly();
                string resourceName = "Ticket_Pure.RINA.ico";

                using (var s = asm.GetManifestResourceStream(resourceName))
                {
                    if (s == null) return; // 못 찾으면 그냥 아이콘 적용 안 함
                    using (var temp = new System.Drawing.Icon(s))
                    {
                        this.Icon = (System.Drawing.Icon)temp.Clone();
                    }
                }
            }
            catch
            {
                // 아이콘 때문에 앱이 죽으면 안 됨
            }
        }


    }

    // 간단 찾기 다이얼로그
    internal class FindForm : Form
    {
        private readonly TextBox tb = new TextBox();
        private readonly Button ok = new Button();
        private readonly Button cancel = new Button();

        public string Keyword { get; private set; }

        public FindForm()
        {
            Text = "찾기";
            Width = 360;
            Height = 130;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;

            tb.Left = 12;
            tb.Top = 12;
            tb.Width = 320;

            ok.Text = "확인";
            ok.Left = 176;
            ok.Top = 45;
            ok.Width = 75;
            ok.DialogResult = DialogResult.OK;

            cancel.Text = "취소";
            cancel.Left = 257;
            cancel.Top = 45;
            cancel.Width = 75;
            cancel.DialogResult = DialogResult.Cancel;

            AcceptButton = ok;
            CancelButton = cancel;

            Controls.Add(tb);
            Controls.Add(ok);
            Controls.Add(cancel);

            ok.Click += (s, e) => { Keyword = tb.Text; };
        }
    }
}
