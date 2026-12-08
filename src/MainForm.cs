// 하나은행 이체파일 생성기 화면
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace HanaTransfer
{
    sealed class MainForm : Form
    {
        const int CNo = 0, CBank = 1, CAcc = 2, CAmt = 3, CPlate = 4, COut = 5, CIn = 6, CState = 7;

        RichTextBox input;
        DataGridView grid;
        ToolStripStatusLabel summary;
        Button undoDelete;
        readonly SortedDictionary<int, DataGridViewRow> deletedRows = new SortedDictionary<int, DataGridViewRow>();
        bool busy, pending, dirty;
        int groupSeq, errorCount, reviewCount;
        readonly Dictionary<string, DateTime> history = Store.LoadHistory();

        public MainForm()
        {
            Text = "하나은행 이체파일 생성기";
            Font = new Font("맑은 고딕", 9.75f);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(1100, 700);
            MinimumSize = new Size(820, 520);
            StartPosition = FormStartPosition.CenterScreen;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch (Exception) { }
            BuildGrid();
            BuildLayout();
            UpdateSummary();
            Shown += (s, e) => OfferRestore();
            FormClosing += OnFormClosing;
        }

        // ───────────── 작업 보관·복원 ─────────────
        List<WorkRow> CurrentWork() => grid.Rows.Cast<DataGridViewRow>().Select(r => new WorkRow
        {
            Bank = Cell(r, CBank), Account = Cell(r, CAcc), Amount = Cell(r, CAmt), Plate = Cell(r, CPlate),
            OutMemo = Cell(r, COut), InMemo = Cell(r, CIn), Group = Group(r),
        }).ToList();

        void OfferRestore()
        {
            var rows = Store.LoadWork();
            if (rows.Count == 0) return;
            if (MessageBox.Show(this, $"저장하지 않고 닫은 작업({rows.Count}건)이 있어요. 이어서 할까요?\r\n\r\n[아니요]를 누르면 지워요.", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                Store.ClearWork();
                return;
            }
            busy = true;
            try
            {
                foreach (var w in rows.Take(Rules.MaxRows))
                {
                    int i = grid.Rows.Add("", Rules.IsBankName(w.Bank) ? w.Bank : null, w.Account, w.Amount, w.Plate, w.OutMemo, w.InMemo, "");
                    grid.Rows[i].Tag = w.Group;
                    if (w.Group != null && w.Group.StartsWith("g") && int.TryParse(w.Group.Substring(1), out int n)) groupSeq = Math.Max(groupSeq, n);
                }
            }
            finally { busy = false; }
            RefreshAll();
            summary.Text += "  ·  이전 작업을 불러왔어요.";
        }

        void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            grid.EndEdit();
            if (!dirty || grid.Rows.Count == 0) return;
            if (MessageBox.Show(this, $"엑셀로 저장하지 않은 이체 {grid.Rows.Count}건이 있어요. 닫을까요?\r\n\r\n다음에 열면 이어서 할 수 있어요.", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                e.Cancel = true;
            else
                Store.SaveWork(CurrentWork());
        }

        // ───────────── 화면 구성 ─────────────
        static Button MakeButton(string text, EventHandler onClick)
        {
            var b = new Button { Text = text, AutoSize = true, Padding = new Padding(6, 2, 6, 2), Margin = new Padding(0, 0, 6, 6) };
            b.Click += onClick;
            return b;
        }

        void BuildLayout()
        {
            // 1) 입력 칸
            var top = new Panel { Dock = DockStyle.Top, Height = 170, Padding = new Padding(10, 8, 10, 4) };
            input = new RichTextBox
            {
                ScrollBars = RichTextBoxScrollBars.Vertical, DetectUrls = false, MaxLength = 32767,
                AcceptsTab = true, Dock = DockStyle.Fill, Font = new Font("맑은 고딕", 9.75f),
            };
            var side = new FlowLayoutPanel { Dock = DockStyle.Right, FlowDirection = FlowDirection.TopDown, Width = 150, Padding = new Padding(8, 0, 0, 0) };
            var add = MakeButton("표에 추가  ↓", (s, e) => AddParsedInput(input.Text));
            add.Font = new Font(Font, FontStyle.Bold);
            side.Controls.Add(add);
            side.Controls.Add(MakeButton("입력 지우기", (s, e) => { input.Clear(); input.Focus(); }));
            var hint = new Label
            {
                Dock = DockStyle.Top, Height = 24,
                Text = "① Slack·메모 원문이나 엑셀에서 복사한 행(은행·계좌·금액·메모)을 붙여넣고 [표에 추가]를 눌러요.",
            };
            top.Controls.Add(input);
            top.Controls.Add(side);
            top.Controls.Add(hint);

            // 2) 표 도구
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(10, 6, 10, 0) };
            bar.Controls.Add(new Label { Text = "② 표에서 확인·수정", AutoSize = true, Margin = new Padding(0, 6, 12, 0) });
            bar.Controls.Add(MakeButton("+ 행 추가", OnAddRow));
            bar.Controls.Add(MakeButton("선택 삭제", OnDeleteRows));
            bar.Controls.Add(MakeButton("전체 지우기", OnClearAll));
            undoDelete = MakeButton("삭제 되돌리기", OnUndoDelete);
            undoDelete.Enabled = false;
            bar.Controls.Add(undoDelete);
            var save = MakeButton("③ 엑셀 저장 (.xlsx)", OnSave);
            save.Font = new Font(Font, FontStyle.Bold);
            save.Margin = new Padding(24, 0, 0, 6);
            bar.Controls.Add(save);

            // 3) 아래 요약
            var status = new StatusStrip();
            summary = new ToolStripStatusLabel { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
            status.Items.Add(summary);

            // Dock은 나중에 넣은 컨트롤부터 자리를 잡아요.
            Controls.Add(grid);
            Controls.Add(bar);
            Controls.Add(top);
            Controls.Add(status);
        }

        static DataGridViewTextBoxColumn TextCol(string header, int weight) =>
            new DataGridViewTextBoxColumn { HeaderText = header, FillWeight = weight, SortMode = DataGridViewColumnSortMode.NotSortable };

        void BuildGrid()
        {
            grid = new DataGridView
            {
                Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToResizeRows = false, RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, BackgroundColor = SystemColors.Window,
                EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            };
            var no = TextCol("No.", 5);
            no.ReadOnly = true;
            no.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            var bank = new DataGridViewComboBoxColumn
            {
                HeaderText = "입금은행", FillWeight = 12, FlatStyle = FlatStyle.Flat,
                DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton, MaxDropDownItems = 20,
            };
            bank.Items.AddRange(Rules.BankNames.Cast<object>().ToArray());
            var amt = TextCol("입금액(원)", 14);
            amt.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            var state = TextCol("상태", 26);
            state.ReadOnly = true;

            grid.Columns.AddRange(no, bank, TextCol("입금계좌번호", 18), amt, TextCol("차량번호", 11),
                TextCol("출금통장표시", 13), TextCol("입금통장표시", 13), state);

            grid.CellDoubleClick += OnCellDoubleClick;
            grid.CellValueChanged += (s, e) => { if (!busy && e.RowIndex >= 0) ScheduleRefresh(); };
            grid.CurrentCellDirtyStateChanged += (s, e) =>
            {
                // 은행 드롭다운은 고르자마자 반영해요.
                if (grid.IsCurrentCellDirty && grid.CurrentCell?.ColumnIndex == CBank)
                    grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.DataError += (s, e) => e.ThrowException = false;
            grid.KeyDown += OnGridKeyDown;
        }

        // ───────────── 셀 도우미 ─────────────
        static string Cell(DataGridViewRow r, int c) => r.Cells[c].Value?.ToString().Trim() ?? "";
        static void SetCell(DataGridViewRow r, int c, string v) { if (Cell(r, c) != v) r.Cells[c].Value = v; }
        static string Group(DataGridViewRow r) => r.Tag as string;

        void AddItem(Item it)
        {
            string outMemo = it.OutMemo ?? it.Plate, inMemo = it.InMemo ?? it.Plate;
            object bank = Rules.IsBankName(it.Bank) ? it.Bank : null;
            grid.Rows.Add("", bank, it.Account, it.Amount, it.Plate, outMemo, inMemo, "");
        }

        // ───────────── 정리 · 분할 · 검사 ─────────────
        void ScheduleRefresh()
        {
            if (busy || pending) return;
            pending = true;
            BeginInvoke(new MethodInvoker(RefreshAll));
        }

        void RefreshAll()
        {
            pending = false;
            if (busy || grid.IsCurrentCellInEditMode) return;   // 편집 중에는 끝난 뒤 다시 불려요
            busy = true;
            try { Normalize(); SplitLarge(); ValidateRows(); }
            finally { busy = false; }
            dirty = grid.Rows.Count > 0;
            Store.SaveWork(CurrentWork());
            UpdateSummary();
        }

        void Normalize()
        {
            foreach (DataGridViewRow r in grid.Rows)
            {
                string digits = Regex.Replace(Cell(r, CAcc), @"[\s-]", "");
                if (digits.Length > 0 && Regex.IsMatch(digits, @"^\d+$")) SetCell(r, CAcc, digits);

                long a = Rules.ParseAmount(Cell(r, CAmt));
                if (a > 0) SetCell(r, CAmt, a.ToString("N0"));

                string plate = Regex.Replace(Cell(r, CPlate), @"\s", "");
                SetCell(r, CPlate, plate);
                // 차량번호를 넣었는데 통장표시가 비어 있으면 차량번호로 채워요.
                if (plate.Length > 0)
                {
                    if (Cell(r, COut).Length == 0) SetCell(r, COut, plate);
                    if (Cell(r, CIn).Length == 0) SetCell(r, CIn, plate);
                }
                SetCell(r, COut, Rules.CleanMemo(Cell(r, COut)));
                SetCell(r, CIn, Rules.CleanMemo(Cell(r, CIn)));
            }
        }

        // 1억 초과 → 1억씩 + 나머지. 100건을 넘게 되면 나누지 않고 오류로 남겨요.
        void SplitLarge()
        {
            for (int i = 0; i < grid.Rows.Count; i++)
            {
                var r = grid.Rows[i];
                long a = Rules.ParseAmount(Cell(r, CAmt));
                if (a <= Rules.Limit) continue;
                long full = a / Rules.Limit, rest = a % Rules.Limit;
                int parts = (int)(full + (rest > 0 ? 1 : 0));
                if (grid.Rows.Count - 1 + parts > Rules.MaxRows) continue;

                string g = Group(r);
                if (g == null) { g = "g" + (++groupSeq); r.Tag = g; }
                SetCell(r, CAmt, Rules.Limit.ToString("N0"));
                for (int k = 1; k < parts; k++)
                {
                    long v = k < full ? Rules.Limit : rest;
                    grid.Rows.Insert(i + k, "", r.Cells[CBank].Value, Cell(r, CAcc), v.ToString("N0"),
                        Cell(r, CPlate), Cell(r, COut), Cell(r, CIn), "");
                    grid.Rows[i + k].Tag = g;
                }
                i += parts - 1;
            }
        }

        void ValidateRows()
        {
            errorCount = reviewCount = 0;
            int n = grid.Rows.Count;
            for (int i = 0; i < n; i++)
            {
                var r = grid.Rows[i];
                SetCell(r, CNo, (i + 1).ToString());
                var errors = new List<string>();
                var reviews = new List<string>();

                string bank = Cell(r, CBank), acc = Cell(r, CAcc), amtText = Cell(r, CAmt);
                long a = Rules.ParseAmount(amtText);

                if (!Rules.IsBankName(bank)) errors.Add("은행 선택");
                if (!Regex.IsMatch(acc, @"^\d{8,16}$")) errors.Add("계좌번호 확인(숫자 8~16자리)");
                if (amtText.Length == 0) errors.Add("금액 없음");
                else if (a <= 0) errors.Add("금액 형식");
                else if (a > Rules.Limit) errors.Add("1억 초과 · 나누면 100건 초과");

                string plate = Cell(r, CPlate);
                if (plate.Length == 0 && Cell(r, CIn).Length == 0) reviews.Add("차량번호·메모 없음");
                else if (plate.Length > 0 && !Rules.PlateFull.IsMatch(plate)) reviews.Add("차량번호 형식");
                if (Regex.IsMatch(acc, @"^01[016789]\d{7,8}$")) reviews.Add("휴대폰 번호 모양 계좌");

                string g = Group(r);
                bool sameAcc = false, sameAll = false;
                for (int j = 0; j < n && acc.Length > 0; j++)
                {
                    if (j == i) continue;
                    var o = grid.Rows[j];
                    if (g != null && g == Group(o)) continue;
                    if (Cell(o, CBank) == bank && Cell(o, CAcc) == acc)
                    {
                        sameAcc = true;
                        if (Rules.ParseAmount(Cell(o, CAmt)) == a) sameAll = true;
                    }
                }
                if (sameAll) reviews.Add("같은 계좌·같은 금액 중복 · 두 번 송금 주의");
                else if (sameAcc) reviews.Add("같은 계좌 중복");
                if (a > 0 && Rules.IsBankName(bank) && acc.Length > 0 && history.TryGetValue(Store.Fingerprint(bank, acc, a), out DateTime savedOn))
                    reviews.Add($"{savedOn:M/d}에 저장한 파일에 같은 이체 · 두 번 송금 주의");
                if (g != null) reviews.Add("1억 이상 · 분할 송금");
                else if (a == Rules.Limit) reviews.Add("1억 이상");

                Color back;
                string state;
                if (errors.Count > 0) { errorCount++; back = Color.FromArgb(255, 228, 228); state = "✕ " + string.Join(" · ", errors); }
                else if (reviews.Count > 0) { reviewCount++; back = Color.FromArgb(255, 246, 214); state = "⚠ " + string.Join(" · ", reviews); }
                else { back = SystemColors.Window; state = "✓ 정상"; }
                SetCell(r, CState, state);
                r.DefaultCellStyle.BackColor = back;
            }
        }

        long Total() => grid.Rows.Cast<DataGridViewRow>().Select(r => Rules.ParseAmount(Cell(r, CAmt))).Where(a => a > 0).Sum();

        void UpdateSummary()
        {
            int n = grid.Rows.Count;
            summary.Text = n == 0
                ? "붙여넣은 내역이 없어요."
                : $"총 {n}건 · 총 이체금액 {Total():N0}원 · 오류 {errorCount}건 · 검토 {reviewCount}건 · 정상 {n - errorCount - reviewCount}건   (최대 {Rules.MaxRows}건)";
        }

        // ───────────── 이벤트 ─────────────
        void AddParsedInput(string text)
        {
            var items = TextParser.Parse(text);
            if (items.Count == 0)
            {
                MessageBox.Show(this, "은행·계좌번호·금액을 찾지 못했어요.\r\n원문을 확인하거나 [+ 행 추가]로 직접 넣어 주세요.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int added = 0;
            busy = true;
            try
            {
                foreach (var it in items)
                {
                    if (grid.Rows.Count >= Rules.MaxRows) break;
                    AddItem(it); added++;
                }
            }
            finally { busy = false; }
            RefreshAll();
            if (added < items.Count)
                MessageBox.Show(this, $"한 파일에는 최대 {Rules.MaxRows}건까지 넣을 수 있어서 {added}건만 추가했어요.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else
                input.Clear();
        }

        void OnAddRow(object sender, EventArgs e)
        {
            if (grid.Rows.Count >= Rules.MaxRows) { MessageBox.Show(this, "최대 100건까지 넣을 수 있어요.", Text); return; }
            busy = true;
            try { AddItem(new Item()); } finally { busy = false; }
            RefreshAll();
            grid.CurrentCell = grid.Rows[grid.Rows.Count - 1].Cells[CBank];
            grid.Focus();
        }

        void OnDeleteRows(object sender, EventArgs e)
        {
            var idx = new SortedSet<int>();
            foreach (DataGridViewCell c in grid.SelectedCells) idx.Add(c.RowIndex);
            foreach (DataGridViewRow r in grid.SelectedRows) idx.Add(r.Index);
            if (idx.Count == 0) return;
            grid.EndEdit();
            busy = true;
            try
            {
                deletedRows.Clear();
                foreach (int index in idx) deletedRows.Add(index, grid.Rows[index]);
                undoDelete.Enabled = true;
                foreach (int index in idx.Reverse())
                    if (index >= 0 && index < grid.Rows.Count) grid.Rows.RemoveAt(index);
            }
            finally { busy = false; }
            RefreshAll();
        }

        void OnUndoDelete(object sender, EventArgs e)
        {
            grid.EndEdit();
            if (grid.Rows.Count + deletedRows.Count > Rules.MaxRows) { MessageBox.Show(this, "삭제한 행을 복원하면 100건을 초과해요.", Text); return; }
            busy = true;
            try
            {
                foreach (var entry in deletedRows)
                    grid.Rows.Insert(Math.Min(entry.Key, grid.Rows.Count), entry.Value);
                deletedRows.Clear();
                undoDelete.Enabled = false;
            }
            finally { busy = false; }
            RefreshAll();
        }

        void OnClearAll(object sender, EventArgs e)
        {
            if (grid.Rows.Count == 0) return;
            if (MessageBox.Show(this, "표의 모든 줄을 지울까요?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            grid.EndEdit();
            deletedRows.Clear();
            foreach (DataGridViewRow row in grid.Rows) deletedRows.Add(row.Index, row);
            undoDelete.Enabled = true;
            grid.Rows.Clear();
            RefreshAll();
        }

        void OnSave(object sender, EventArgs e)
        {
            grid.EndEdit();
            RefreshAll();
            if (grid.Rows.Count == 0) { MessageBox.Show(this, "저장할 내역이 없어요.", Text); return; }
            if (errorCount > 0)
            {
                MessageBox.Show(this, $"오류가 {errorCount}건 있어요. 빨간 줄을 고친 뒤 저장해 주세요.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string ask = $"총 {grid.Rows.Count}건 · {Total():N0}원을 저장할까요?";
            if (reviewCount > 0) ask = $"검토 필요 {reviewCount}건(노란 줄)을 원문과 대조해 확인했나요?\r\n\r\n" + ask;
            if (MessageBox.Show(this, ask, Text, MessageBoxButtons.YesNo, reviewCount > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            var rows = grid.Rows.Cast<DataGridViewRow>().ToList();
            using (var dlg = new SaveFileDialog
            {
                Filter = "Excel 통합 문서 (*.xlsx)|*.xlsx",
                FileName = Rules.FileName(rows.Select(r => (Cell(r, CPlate), Rules.ParseAmount(Cell(r, CAmt)))), DateTime.Now),
                OverwritePrompt = true,
            })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                var data = new List<string[]> { new[] { "입금은행", "입금계좌번호", "입금액(원)", "출금통장표시", "입금통장표시", "CMS코드" } };
                data.AddRange(rows.Select(r => new[] { Cell(r, CBank), Cell(r, CAcc), Rules.ParseAmount(Cell(r, CAmt)).ToString(), Cell(r, COut), Cell(r, CIn), "" }));
                try
                {
                    Xlsx.Write(dlg.FileName, data);
                    Store.AddHistory(history, rows.Select(r => Store.Fingerprint(Cell(r, CBank), Cell(r, CAcc), Rules.ParseAmount(Cell(r, CAmt)))));
                    dirty = false;
                    Store.ClearWork();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "저장하지 못했어요.\r\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                if (MessageBox.Show(this, "저장했어요.\r\n" + dlg.FileName + "\r\n\r\n파일이 있는 폴더를 열까요?", Text,
                        MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    Process.Start("explorer.exe", "/select,\"" + dlg.FileName + "\"");
            }
        }

        void OnCellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            string text = grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value?.ToString() ?? "";
            if (text.Length == 0) return;
            UpdateSummary();
            try
            {
                Clipboard.SetText(text);
                summary.Text += "  ·  셀 값을 복사했어요.";
            }
            catch (ExternalException) { summary.Text += "  ·  복사하지 못했어요. 다시 시도해 주세요."; }
        }

        void OnGridKeyDown(object sender, KeyEventArgs e)
        {
            if (grid.IsCurrentCellInEditMode) return;
            if (e.Control && e.KeyCode == Keys.V)              // 표에 바로 붙여넣기
            {
                e.SuppressKeyPress = true;
                var richText = DataFormats.GetFormat(DataFormats.Rtf);
                bool hasRichText = input.CanPaste(richText);
                bool hasPlainText = Clipboard.ContainsText();
                if (!hasRichText && !hasPlainText) return;

                // 엑셀 행은 클립보드의 탭 구분 글을 그대로 써요.
                string plainText = hasPlainText ? Clipboard.GetText() : null;
                if (hasRichText) { input.SelectAll(); input.Paste(richText); }
                else input.Text = plainText;
                AddParsedInput(string.IsNullOrEmpty(plainText) ? input.Text : plainText);
            }
            else if (e.KeyCode == Keys.Delete)
            {
                var c = grid.CurrentCell;
                if (c != null && !c.ReadOnly && c.ColumnIndex != CBank)
                {
                    foreach (DataGridViewCell s in grid.SelectedCells)
                        if (!s.ReadOnly && s.ColumnIndex != CBank) s.Value = "";
                    e.Handled = true;
                }
            }
        }
    }
}
