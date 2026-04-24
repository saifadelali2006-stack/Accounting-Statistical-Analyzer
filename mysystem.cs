using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;

namespace AccountingSystem
{
    public class Account
    {
        public string Code { get; set; }
        public string Name { get; set; }
        public string Type { get; set; }
        public override string ToString()
        {
            return string.Format("{0} - {1}", Code, Name);
        }
    }

    public class JournalEntry
    {
        public DateTime Date { get; set; }
        public string DebitAccountCode { get; set; }
        public string CreditAccountCode { get; set; }
        public decimal Amount { get; set; }
        public string Description { get; set; }
        public bool IsPosted { get; set; }
        public DateTime? PostedDate { get; set; }
    }

    public partial class Form1 : Form
    {
        private TabControl tabMain;
        private DataGridView dgvAccounts, dgvJournal, dgvDayBook, dgvLedger, dgvTrialBalance;
        private TextBox txtAccountCode, txtAccountName, txtDate, txtAmount, txtDescription;
        private ComboBox cmbAccountType, cmbDebitAccount, cmbCreditAccount, cmbLedgerAccount;
        private Label lblLedgerBalance;
        private Button btnPostToLedger;
        private TextBox txtIncomeStatement, txtBalanceSheet;
        private List<Account> accounts = new List<Account>();
        private List<JournalEntry> journalEntries = new List<JournalEntry>();
        private string dataFilePath;

        public Form1()
        {
            InitializeComponentCustom();
            string appFolder = Application.StartupPath;
            dataFilePath = Path.Combine(appFolder, "AccountingData.xml");
            LoadDataFromXml();
            InitializeDataIfEmpty();
            RefreshAccountGrid();
            LoadComboBoxes();
        }

        private void InitializeDataIfEmpty()
        {
            if (accounts.Count == 0)
            {
                accounts.AddRange(new[]
                {
                    new Account { Code = "101", Name = "الصندوق", Type = "أصل" },
                    new Account { Code = "102", Name = "البنك", Type = "أصل" },
                    new Account { Code = "201", Name = "الموردون", Type = "خصم" },
                    new Account { Code = "301", Name = "رأس المال", Type = "حقوق ملكية" },
                    new Account { Code = "401", Name = "إيرادات الخدمات", Type = "إيراد" },
                    new Account { Code = "501", Name = "مصاريف الإيجار", Type = "مصروف" },
                    new Account { Code = "502", Name = "مصاريف الرواتب", Type = "مصروف" }
                });
                SaveDataToXml();
            }
        }

        private void InitializeComponentCustom()
        {
            this.Text = "النظام المحاسبي التعليمي المتكامل للمهندس سيف عادل الفاتش";
            this.Size = new Size(1100, 750);
            this.StartPosition = FormStartPosition.CenterScreen;

            // TabControl يملأ النافذة مباشرة بدون أي عوائق
            tabMain = new TabControl { Dock = DockStyle.Fill };

            // ========== قائمة الحسابات ==========
            var tabAccounts = new TabPage("قائمة الحسابات");
            var pnlAccountTop = new Panel { Dock = DockStyle.Top, Height = 80 };
            txtAccountCode = new TextBox { Location = new Point(70, 6), Width = 70 };
            txtAccountName = new TextBox { Location = new Point(205, 6), Width = 150 };
            cmbAccountType = new ComboBox { Location = new Point(410, 6), Width = 120, DropDownStyle = ComboBoxStyle.DropDownList };
            cmbAccountType.Items.AddRange(new[] { "أصل", "خصم", "حقوق ملكية", "إيراد", "مصروف" });
            cmbAccountType.SelectedIndex = 0;
            var btnAddAccount = new Button { Text = "إضافة حساب", Location = new Point(550, 4), BackColor = Color.LightGreen };
            btnAddAccount.Click += (s, e) => AddAccount();
            pnlAccountTop.Controls.AddRange(new Control[] {
                new Label { Text = "الرمز:", Location = new Point(10, 10), AutoSize = true }, txtAccountCode,
                new Label { Text = "الاسم:", Location = new Point(160, 10), AutoSize = true }, txtAccountName,
                new Label { Text = "النوع:", Location = new Point(370, 10), AutoSize = true }, cmbAccountType,
                btnAddAccount
            });
            dgvAccounts = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true };
            dgvAccounts.Columns.Add("CodeCol", "الرمز");
            dgvAccounts.Columns.Add("NameCol", "الاسم");
            dgvAccounts.Columns.Add("TypeCol", "النوع");
            tabAccounts.Controls.Add(dgvAccounts);
            tabAccounts.Controls.Add(pnlAccountTop);

            // ========== إدخال القيود ==========
            var tabJournal = new TabPage("إدخال القيود");
            var pnlJournalTop = new Panel { Dock = DockStyle.Top, Height = 140, Padding = new Padding(10) };
            txtDate = new TextBox { Location = new Point(90, 15), Width = 120, Text = DateTime.Now.ToShortDateString(), Font = new Font("Tahoma", 11) };
            cmbDebitAccount = new ComboBox { Location = new Point(280, 15), Width = 200, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Tahoma", 11) };
            cmbCreditAccount = new ComboBox { Location = new Point(560, 15), Width = 200, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Tahoma", 11) };
            txtAmount = new TextBox { Location = new Point(90, 55), Width = 120, Font = new Font("Tahoma", 11) };
            txtDescription = new TextBox { Location = new Point(280, 55), Width = 480, Font = new Font("Tahoma", 11) };
            var btnAddEntry = new Button { Text = "إضافة القيد", Location = new Point(15, 95), BackColor = Color.LightSkyBlue, Size = new Size(120, 34), Font = new Font("Tahoma", 10, FontStyle.Bold) };
            btnAddEntry.Click += (s, e) => AddJournalEntry();
            pnlJournalTop.Controls.AddRange(new Control[] {
                new Label { Text = "التاريخ:", Location = new Point(15, 18), AutoSize = true, Font = new Font("Tahoma", 11) }, txtDate,
                new Label { Text = "الحساب المدين:", Location = new Point(195, 18), AutoSize = true, Font = new Font("Tahoma", 11) }, cmbDebitAccount,
                new Label { Text = "الحساب الدائن:", Location = new Point(485, 18), AutoSize = true, Font = new Font("Tahoma", 11) }, cmbCreditAccount,
                new Label { Text = "المبلغ:", Location = new Point(15, 58), AutoSize = true, Font = new Font("Tahoma", 11) }, txtAmount,
                new Label { Text = "البيان:", Location = new Point(195, 58), AutoSize = true, Font = new Font("Tahoma", 11) }, txtDescription,
                btnAddEntry
            });
            dgvJournal = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true };
            dgvJournal.Columns.Add("DateCol", "التاريخ");
            dgvJournal.Columns.Add("DebitCol", "مدين");
            dgvJournal.Columns.Add("CreditCol", "دائن");
            dgvJournal.Columns.Add("AmountCol", "المبلغ");
            dgvJournal.Columns.Add("DescCol", "البيان");
            tabJournal.Controls.Add(dgvJournal);
            tabJournal.Controls.Add(pnlJournalTop);

            // ========== دفتر اليومية ==========
            var tabDayBook = new TabPage("دفتر اليومية");
            var pnlDayBookTop = new Panel { Dock = DockStyle.Top, Height = 50 };
            btnPostToLedger = new Button { Text = "📗 ترحيل القيود غير المرحّلة إلى الأستاذ", Location = new Point(15, 10), Size = new Size(280, 30), BackColor = Color.LightGoldenrodYellow };
            btnPostToLedger.Click += (s, e) => PostToLedger();
            pnlDayBookTop.Controls.Add(btnPostToLedger);
            dgvDayBook = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true };
            dgvDayBook.Columns.Add("DayDate", "التاريخ");
            dgvDayBook.Columns.Add("DayDesc", "البيان");
            dgvDayBook.Columns.Add("DayDebit", "مدين");
            dgvDayBook.Columns.Add("DayCredit", "دائن");
            dgvDayBook.Columns.Add("DayAmount", "المبلغ");
            dgvDayBook.Columns.Add("DayStatus", "الحالة");
            tabDayBook.Controls.Add(dgvDayBook);
            tabDayBook.Controls.Add(pnlDayBookTop);

            // ========== الأستاذ العام ==========
            var tabLedger = new TabPage("الأستاذ العام");
            var pnlLedgerTop = new Panel { Dock = DockStyle.Top, Height = 60 };
            cmbLedgerAccount = new ComboBox { Location = new Point(90, 10), Width = 250, DropDownStyle = ComboBoxStyle.DropDownList };
            cmbLedgerAccount.SelectedIndexChanged += (s, e) => ShowLedger();
            lblLedgerBalance = new Label { Location = new Point(360, 15), Font = new Font("Tahoma", 10, FontStyle.Bold) };
            pnlLedgerTop.Controls.AddRange(new Control[] {
                new Label { Text = "اختر الحساب:", Location = new Point(10, 15) }, cmbLedgerAccount, lblLedgerBalance
            });
            dgvLedger = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true };
            dgvLedger.Columns.Add("LedDate", "التاريخ");
            dgvLedger.Columns.Add("LedDesc", "البيان");
            dgvLedger.Columns.Add("LedDebit", "مدين");
            dgvLedger.Columns.Add("LedCredit", "دائن");
            dgvLedger.Columns.Add("LedBalance", "الرصيد");
            tabLedger.Controls.Add(dgvLedger);
            tabLedger.Controls.Add(pnlLedgerTop);

            // ========== ميزان المراجعة ==========
            var tabTrial = new TabPage("ميزان المراجعة");
            dgvTrialBalance = new DataGridView { Dock = DockStyle.Fill, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true };
            dgvTrialBalance.Columns.Add("TBAccount", "الحساب");
            dgvTrialBalance.Columns.Add("TBDebit", "مدين");
            dgvTrialBalance.Columns.Add("TBCredit", "دائن");
            var btnRefreshTB = new Button { Text = "تحديث ميزان المراجعة", Dock = DockStyle.Bottom, BackColor = Color.LightGoldenrodYellow };
            btnRefreshTB.Click += (s, e) => RefreshTrialBalance();
            tabTrial.Controls.Add(dgvTrialBalance);
            tabTrial.Controls.Add(btnRefreshTB);

            // ========== القوائم المالية ==========
            var tabFinancial = new TabPage("القوائم المالية");
            var pnlFinancial = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10) };
            var splitFin = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Vertical, SplitterDistance = 500 };
            txtIncomeStatement = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, Font = new Font("Courier New", 11), ScrollBars = ScrollBars.Vertical };
            txtBalanceSheet = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, Font = new Font("Courier New", 11), ScrollBars = ScrollBars.Vertical };
            splitFin.Panel1.Controls.Add(txtIncomeStatement);
            splitFin.Panel2.Controls.Add(txtBalanceSheet);
            splitFin.Panel1.Controls.Add(new Label { Text = "قائمة الدخل", Dock = DockStyle.Top, Font = new Font("Tahoma", 12, FontStyle.Bold), ForeColor = Color.DarkBlue });
            splitFin.Panel2.Controls.Add(new Label { Text = "الميزانية العمومية", Dock = DockStyle.Top, Font = new Font("Tahoma", 12, FontStyle.Bold), ForeColor = Color.DarkBlue });
            var btnGenFin = new Button { Text = "توليد القوائم المالية", Dock = DockStyle.Bottom, BackColor = Color.LightSalmon };
            btnGenFin.Click += (s, e) => GenerateFinancialStatements();
            tabFinancial.Controls.Add(pnlFinancial);
            pnlFinancial.Controls.Add(splitFin);
            pnlFinancial.Controls.Add(btnGenFin);

            tabMain.TabPages.AddRange(new[] { tabAccounts, tabJournal, tabDayBook, tabLedger, tabTrial, tabFinancial });

            // إضافة TabControl مباشرة إلى النموذج
            this.Controls.Add(tabMain);
        }

        private Account GetAccountByCode(string code)
        {
            return accounts.FirstOrDefault(a => a.Code == code);
        }

        private void LoadComboBoxes()
        {
            cmbDebitAccount.DataSource = new List<Account>(accounts);
            cmbCreditAccount.DataSource = new List<Account>(accounts);
            cmbLedgerAccount.DataSource = new List<Account>(accounts);
        }

        private void RefreshAccountGrid()
        {
            dgvAccounts.Rows.Clear();
            foreach (var a in accounts) dgvAccounts.Rows.Add(a.Code, a.Name, a.Type);
            LoadComboBoxes();
        }

        private void AddAccount()
        {
            if (string.IsNullOrWhiteSpace(txtAccountCode.Text) || string.IsNullOrWhiteSpace(txtAccountName.Text))
            {
                MessageBox.Show("أدخل الرمز والاسم."); return;
            }
            accounts.Add(new Account { Code = txtAccountCode.Text.Trim(), Name = txtAccountName.Text.Trim(), Type = cmbAccountType.SelectedItem.ToString() });
            SaveDataToXml();
            RefreshAccountGrid();
            txtAccountCode.Clear(); txtAccountName.Clear();
        }

        private void AddJournalEntry()
        {
            decimal amount;
            if (cmbDebitAccount.SelectedItem == null || cmbCreditAccount.SelectedItem == null ||
                !decimal.TryParse(txtAmount.Text, out amount) || amount <= 0)
            {
                MessageBox.Show("أكمل الحقول بمبلغ صحيح."); return;
            }

            DateTime date = DateTime.Now;
            DateTime.TryParse(txtDate.Text, out date);

            var entry = new JournalEntry
            {
                Date = date,
                DebitAccountCode = ((Account)cmbDebitAccount.SelectedItem).Code,
                CreditAccountCode = ((Account)cmbCreditAccount.SelectedItem).Code,
                Amount = amount,
                Description = txtDescription.Text.Trim(),
                IsPosted = false,
                PostedDate = null
            };
            journalEntries.Add(entry);
            SaveDataToXml();

            dgvJournal.Rows.Add(entry.Date.ToShortDateString(), ((Account)cmbDebitAccount.SelectedItem).Name, ((Account)cmbCreditAccount.SelectedItem).Name, entry.Amount, entry.Description);
            txtAmount.Clear(); txtDescription.Clear();
            RefreshDayBook();
        }

        private void RefreshDayBook()
        {
            dgvDayBook.Rows.Clear();
            foreach (var e in journalEntries)
            {
                string status = e.IsPosted ? "✅ مرحّل" : "❌ غير مرحّل";
                Account debitAcc = GetAccountByCode(e.DebitAccountCode);
                Account creditAcc = GetAccountByCode(e.CreditAccountCode);
                int rowIdx = dgvDayBook.Rows.Add(e.Date.ToShortDateString(), e.Description, debitAcc != null ? debitAcc.Name : "", creditAcc != null ? creditAcc.Name : "", e.Amount, status);
                dgvDayBook.Rows[rowIdx].DefaultCellStyle.BackColor = e.IsPosted ? Color.LightGreen : Color.LightSalmon;
            }
        }

        private void PostToLedger()
        {
            var unposted = journalEntries.Where(e => !e.IsPosted).ToList();
            if (unposted.Count == 0)
            {
                MessageBox.Show("جميع القيود مرحلة مسبقاً.");
                return;
            }
            foreach (var entry in unposted)
            {
                entry.IsPosted = true;
                entry.PostedDate = DateTime.Now;
            }
            SaveDataToXml();
            RefreshDayBook();
            ShowLedger();
            RefreshTrialBalance();
            MessageBox.Show(string.Format("تم ترحيل {0} قيد بنجاح.", unposted.Count));
        }

        private void ShowLedger()
        {
            dgvLedger.Rows.Clear();
            lblLedgerBalance.Text = "";
            if (cmbLedgerAccount.SelectedItem == null) return;
            Account selected = (Account)cmbLedgerAccount.SelectedItem;
            decimal balance = 0;
            var postedEntries = journalEntries
                .Where(e => e.IsPosted)
                .Where(e => e.DebitAccountCode == selected.Code || e.CreditAccountCode == selected.Code)
                .OrderBy(e => e.Date);

            foreach (var entry in postedEntries)
            {
                decimal debit = 0, credit = 0;
                if (entry.DebitAccountCode == selected.Code) debit = entry.Amount;
                if (entry.CreditAccountCode == selected.Code) credit = entry.Amount;
                if (selected.Type == "أصل" || selected.Type == "مصروف")
                    balance += debit - credit;
                else
                    balance += credit - debit;
                dgvLedger.Rows.Add(entry.Date.ToShortDateString(), entry.Description, debit, credit, balance);
            }
            lblLedgerBalance.Text = string.Format("الرصيد النهائي: {0}", balance);
        }

        private void RefreshTrialBalance()
        {
            dgvTrialBalance.Rows.Clear();
            var summary = new Dictionary<string, decimal>();
            foreach (var a in accounts) summary[a.Code] = 0;
            foreach (var e in journalEntries.Where(e => e.IsPosted))
            {
                Account debitAcc = GetAccountByCode(e.DebitAccountCode);
                Account creditAcc = GetAccountByCode(e.CreditAccountCode);
                decimal netDebit = (debitAcc != null && (debitAcc.Type == "أصل" || debitAcc.Type == "مصروف")) ? e.Amount : -e.Amount;
                decimal netCredit = (creditAcc != null && (creditAcc.Type == "أصل" || creditAcc.Type == "مصروف")) ? -e.Amount : e.Amount;
                summary[e.DebitAccountCode] += netDebit;
                summary[e.CreditAccountCode] += netCredit;
            }
            foreach (var kvp in summary)
            {
                Account acc = GetAccountByCode(kvp.Key);
                decimal debit = kvp.Value > 0 ? kvp.Value : 0;
                decimal credit = kvp.Value < 0 ? -kvp.Value : 0;
                dgvTrialBalance.Rows.Add(acc != null ? acc.Name : "", debit, credit);
            }

            decimal totalDebit = 0, totalCredit = 0;
            foreach (DataGridViewRow row in dgvTrialBalance.Rows)
            {
                if (row.Cells["TBDebit"].Value != null) totalDebit += Convert.ToDecimal(row.Cells["TBDebit"].Value);
                if (row.Cells["TBCredit"].Value != null) totalCredit += Convert.ToDecimal(row.Cells["TBCredit"].Value);
            }
            dgvTrialBalance.Rows.Add("المجموع", totalDebit, totalCredit);
            if (totalDebit == totalCredit)
                MessageBox.Show("✅ ميزان المراجعة متوازن. المجموع = " + totalDebit.ToString());
            else
                MessageBox.Show("❌ الميزان غير متوازن. فرق = " + Math.Abs(totalDebit - totalCredit).ToString());
        }

        private void GenerateFinancialStatements()
        {
            RefreshTrialBalance();
            string incomeText = "قائمة الدخل\n" + new string('-', 50) + "\nالإيرادات:\n";
            decimal totalRevenues = 0;
            foreach (var acc in accounts.Where(a => a.Type == "إيراد"))
            {
                decimal bal = GetAccountBalance(acc);
                incomeText += string.Format("{0}: {1}\n", acc.Name, bal);
                totalRevenues += bal;
            }
            incomeText += "\nالمصروفات:\n";
            decimal totalExpenses = 0;
            foreach (var acc in accounts.Where(a => a.Type == "مصروف"))
            {
                decimal bal = GetAccountBalance(acc);
                incomeText += string.Format("{0}: ({1})\n", acc.Name, bal);
                totalExpenses += bal;
            }
            decimal netIncome = totalRevenues - totalExpenses;
            incomeText += string.Format("\nصافي الدخل: {0}", netIncome);

            string balanceText = "الميزانية العمومية\n" + new string('-', 50) + "\nالأصول:\n";
            decimal totalAssets = 0;
            foreach (var acc in accounts.Where(a => a.Type == "أصل"))
            {
                decimal bal = GetAccountBalance(acc);
                balanceText += string.Format("{0}: {1}\n", acc.Name, bal);
                totalAssets += bal;
            }
            balanceText += string.Format("\nإجمالي الأصول: {0}\n\nالخصوم:\n", totalAssets);
            decimal totalLiabilities = 0;
            foreach (var acc in accounts.Where(a => a.Type == "خصم"))
            {
                decimal bal = GetAccountBalance(acc);
                balanceText += string.Format("{0}: {1}\n", acc.Name, bal);
                totalLiabilities += bal;
            }
            balanceText += "\nحقوق الملكية:\n";
            decimal totalEquity = 0;
            foreach (var acc in accounts.Where(a => a.Type == "حقوق ملكية"))
            {
                decimal bal = GetAccountBalance(acc);
                balanceText += string.Format("{0}: {1}\n", acc.Name, bal);
                totalEquity += bal;
            }
            balanceText += string.Format("صافي الدخل: {0}\n", netIncome);
            totalEquity += netIncome;
            balanceText += string.Format("\nإجمالي الخصوم وحقوق الملكية: {0}", totalLiabilities + totalEquity);

            txtIncomeStatement.Text = incomeText;
            txtBalanceSheet.Text = balanceText;
        }

        private decimal GetAccountBalance(Account acc)
        {
            decimal balance = 0;
            foreach (var e in journalEntries.Where(e => e.IsPosted))
            {
                if (e.DebitAccountCode == acc.Code)
                    balance += (acc.Type == "أصل" || acc.Type == "مصروف") ? e.Amount : -e.Amount;
                if (e.CreditAccountCode == acc.Code)
                    balance += (acc.Type == "أصل" || acc.Type == "مصروف") ? -e.Amount : e.Amount;
            }
            return balance;
        }

        private void SaveDataToXml()
        {
            XElement root = new XElement("AccountingData");
            XElement accountsElem = new XElement("Accounts");
            foreach (var a in accounts)
                accountsElem.Add(new XElement("Account",
                    new XAttribute("Code", a.Code),
                    new XAttribute("Name", a.Name),
                    new XAttribute("Type", a.Type)));
            root.Add(accountsElem);

            XElement entriesElem = new XElement("JournalEntries");
            foreach (var e in journalEntries)
            {
                XElement entryElem = new XElement("Entry",
                    new XAttribute("Date", e.Date.ToString("yyyy-MM-dd")),
                    new XAttribute("DebitCode", e.DebitAccountCode),
                    new XAttribute("CreditCode", e.CreditAccountCode),
                    new XAttribute("Amount", e.Amount),
                    new XAttribute("Description", e.Description ?? ""),
                    new XAttribute("IsPosted", e.IsPosted),
                    new XAttribute("PostedDate", e.PostedDate.HasValue ? e.PostedDate.Value.ToString("yyyy-MM-dd") : ""));
                entriesElem.Add(entryElem);
            }
            root.Add(entriesElem);
            root.Save(dataFilePath);
        }

        private void LoadDataFromXml()
        {
            if (!File.Exists(dataFilePath)) return;
            try
            {
                XElement root = XElement.Load(dataFilePath);
                XElement accsElement = root.Element("Accounts");
                if (accsElement != null)
                {
                    accounts = accsElement.Elements("Account").Select(a => new Account
                    {
                        Code = (string)a.Attribute("Code"),
                        Name = (string)a.Attribute("Name"),
                        Type = (string)a.Attribute("Type")
                    }).ToList();
                }
                XElement entriesElement = root.Element("JournalEntries");
                if (entriesElement != null)
                {
                    journalEntries = entriesElement.Elements("Entry").Select(e => new JournalEntry
                    {
                        Date = DateTime.Parse((string)e.Attribute("Date")),
                        DebitAccountCode = (string)e.Attribute("DebitCode"),
                        CreditAccountCode = (string)e.Attribute("CreditCode"),
                        Amount = decimal.Parse((string)e.Attribute("Amount")),
                        Description = (string)e.Attribute("Description"),
                        IsPosted = bool.Parse((string)e.Attribute("IsPosted")),
                        PostedDate = string.IsNullOrEmpty((string)e.Attribute("PostedDate")) ? (DateTime?)null : DateTime.Parse((string)e.Attribute("PostedDate"))
                    }).ToList();
                }
            }
            catch { }
        }
    }
}