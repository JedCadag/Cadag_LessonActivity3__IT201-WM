using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Cadag_LessonActivity3_IT201_WM
{
    public partial class Form1 : Form
    {
        // suppress recursive TextChanged handling when sanitizing
        private bool _suppressTextChanged = false;
        private ErrorProvider errorProvider;
        private DataGridView dataGridView1;

        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            // populate combo boxes with reasonable defaults
            comboBox2.Items.AddRange(new object[] { "Select...", "BS Information Technology", "BS Computer Science", "BSIT - Networking" });
            comboBox3.Items.AddRange(new object[] { "Select...", "1st Year", "2nd Year", "3rd Year", "4th Year" });
            comboBox4.Items.AddRange(new object[] { "No", "Yes" }); // Scholar
            // Mode: Full payment or Installment
            comboBox5.Items.AddRange(new object[] { "Full", "Installment" });

            comboBox2.SelectedIndex = 0;
            comboBox3.SelectedIndex = 0;
            comboBox4.SelectedIndex = 0;
            comboBox5.SelectedIndex = 0;

            // installments selector (comboBox1 from designer) - hidden unless Installment selected
            comboBox1.Items.Clear();
            comboBox1.Items.AddRange(new object[] { "1", "2", "3" });
            comboBox1.SelectedIndex = 0;
            comboBox1.Visible = false;

            comboBox5.SelectedIndexChanged += (s, ev) =>
            {
                comboBox1.Visible = string.Equals(comboBox5.Text, "Installment", StringComparison.OrdinalIgnoreCase);
            };

            // set button texts and wire events
            button1.Text = "Compute Fees";
            button2.Text = "Clear Student Information";
            button3.Text = "Clear Schedule of Courses";
            button4.Text = "Exit";

            button1.Click += (s, ev) => ComputeFees();
            button2.Click += (s, ev) => ClearStudentInformation();
            button3.Click += (s, ev) => ClearScheduleOfCourses();
            button4.Click += (s, ev) => Application.Exit();

            // restrict fee-related textboxes to numeric input
            var numericTextBoxes = new[] { textBox3, textBox4, textBox5, textBox6, textBox7, textBox8,
                                           textBox9, textBox10, textBox13, textBox11, textBox16, textBox15,
                                           textBox12, textBox17, textBox18, textBox19, textBox20 };
            foreach (var tb in numericTextBoxes)
            {
                tb.KeyPress += NumericTextBox_KeyPress;
                tb.Leave += NumericTextBox_Leave;
                tb.TextChanged += NumericTextBox_TextChanged;
                // Disable paste via shortcuts and context menu
                tb.ShortcutsEnabled = false;
                tb.ContextMenu = new ContextMenu();
                tb.KeyDown += NumericTextBox_KeyDown;
            }

            // error provider for feedback
            errorProvider = new ErrorProvider();
            errorProvider.BlinkStyle = ErrorBlinkStyle.NeverBlink;
            errorProvider.ContainerControl = this;

            // Make computed fields read-only so users cannot edit results
            var computedTextBoxes = new[] { textBox9, textBox10, textBox11, textBox12, textBox13,
                                            textBox15, textBox16, textBox17, textBox18, textBox19 };
            foreach (var tb in computedTextBoxes)
            {
                tb.ReadOnly = true;
                tb.BackColor = SystemColors.ControlLight;
                // ensure paste/shortcuts also disabled for these
                tb.ShortcutsEnabled = false;
                tb.ContextMenu = new ContextMenu();
            }
        }

        private void tableLayoutPanel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void InitializeCourseGrid()
        {
            // hide the existing table layout if present
            try { tableLayoutPanel1.Visible = false; } catch { }

            dataGridView1 = new DataGridView();
            dataGridView1.Name = "dataGridView1";
            dataGridView1.Location = new Point(12, 107);
            dataGridView1.Size = new Size(711, 197);
            dataGridView1.AllowUserToAddRows = false;
            dataGridView1.RowHeadersVisible = false;
            dataGridView1.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;

            // columns: #, Course Code, Section, Description, Lec Units, Lab Units, Cred Units, Time, Day, Room
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColIndex", HeaderText = "#", ReadOnly = true, Width = 23 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColCourse", HeaderText = "Course Code", Width = 110 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColSection", HeaderText = "Section", Width = 65 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColDesc", HeaderText = "Description", Width = 200 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColLec", HeaderText = "Lec. Units", Width = 60 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColLab", HeaderText = "Lab Units", Width = 60 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColCred", HeaderText = "Cred. Units", ReadOnly = true, Width = 60 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColTime", HeaderText = "Time", Width = 80 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColDay", HeaderText = "Day", Width = 60 });
            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn() { Name = "ColRoom", HeaderText = "Room", Width = 80 });

            // add default empty rows (7 rows)
            for (int i = 0; i < 7; i++)
            {
                int idx = dataGridView1.Rows.Add();
                dataGridView1.Rows[idx].Cells[0].Value = (i + 1).ToString();
            }

            // events
            dataGridView1.CellEndEdit += DataGridView1_CellEndEdit;
            dataGridView1.EditingControlShowing += DataGridView1_EditingControlShowing;

            this.Controls.Add(dataGridView1);
        }

        private void DataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            // if lec or lab edited, update credit and totals
            if (e.RowIndex < 0) return;
            var colName = dataGridView1.Columns[e.ColumnIndex].Name;
            if (colName == "ColLec" || colName == "ColLab")
            {
                UpdateRowCredit(e.RowIndex);
                UpdateTotalCredits();
            }
        }

        private void DataGridView1_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            // restrict Lec and Lab columns to numeric input
            var col = dataGridView1.CurrentCell.OwningColumn.Name;
            if (col == "ColLec" || col == "ColLab")
            {
                var tb = e.Control as TextBox;
                if (tb == null) return;
                // remove existing handler to avoid duplication
                tb.KeyPress -= DgvNumeric_KeyPress;
                tb.KeyPress += DgvNumeric_KeyPress;
            }
        }

        private void DgvNumeric_KeyPress(object sender, KeyPressEventArgs e)
        {
            // allow digits, control, and one dot
            var tb = sender as TextBox;
            char ch = e.KeyChar;
            if (char.IsControl(ch)) return;
            if (char.IsDigit(ch)) return;
            if (ch == '.')
            {
                if (tb != null && !tb.Text.Contains('.')) return;
            }
            e.Handled = true;
        }

        private void UpdateRowCredit(int rowIndex)
        {
            var row = dataGridView1.Rows[rowIndex];
            decimal lec = 0m, lab = 0m;
            decimal.TryParse(Convert.ToString(row.Cells[4].Value), out lec);
            decimal.TryParse(Convert.ToString(row.Cells[5].Value), out lab);
            var cred = lec + lab;
            row.Cells[6].Value = cred > 0 ? cred.ToString("0.##") : string.Empty;
        }

        private void UpdateTotalCredits()
        {
            decimal total = 0m;
            foreach (DataGridViewRow r in dataGridView1.Rows)
            {
                if (r.IsNewRow) continue;
                decimal c;
                if (decimal.TryParse(Convert.ToString(r.Cells[6].Value), out c)) total += c;
            }
            textBox20.Text = ((int)total).ToString();
        }

        private void textBox17_TextChanged(object sender, EventArgs e)
        {

        }

        // Helper: parse decimal safely
        private decimal ParseDecimal(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return 0m;
            decimal v;
            return decimal.TryParse(s, out v) ? v : 0m;
        }

        private void ComputeFees()
        {
            try
            {
                // Tuition / fees
                var tuition = ParseDecimal(textBox3.Text);
                var misc = ParseDecimal(textBox4.Text);

                // Other school fees: com lab (textBox6), SAP (textBox5), CISCO (textBox8), Exam (textBox7)
                var comLab = ParseDecimal(textBox6.Text);
                var sap = ParseDecimal(textBox5.Text);
                var cisco = ParseDecimal(textBox8.Text);
                var exam = ParseDecimal(textBox7.Text);

                var totalOther = comLab + sap + cisco + exam;
                textBox9.Text = totalOther.ToString("0.##");

                var subtotal = tuition + misc + totalOther;
                textBox10.Text = subtotal.ToString("0.##"); // total tuition and fees

                // discount: simple scholar discount (10% of tuition) if scholar selected
                decimal discount = 0m;
                if (string.Equals(comboBox4.Text, "Yes", StringComparison.OrdinalIgnoreCase))
                {
                    discount = Math.Round(tuition * 0.10m, 2);
                }
                textBox19.Text = discount.ToString("0.##");

                var grandTotal = subtotal - discount;
                textBox18.Text = grandTotal.ToString("0.##");

                // Mode of payment (display handled by the Mode comboBox)
                // (textBox14 was removed from the designer) 

                if (string.Equals(comboBox5.Text, "Installment", StringComparison.OrdinalIgnoreCase))
                {
                    // determine number of installments (1..3) from comboBox1
                    int numInstallments = 3;
                    try
                    {
                        if (!string.IsNullOrWhiteSpace(comboBox1.Text)) numInstallments = Math.Max(1, Math.Min(3, int.Parse(comboBox1.Text)));
                    }
                    catch { numInstallments = 3; }

                    // interest rate mapping (adjustable): 1 -> 2%, 2 -> 3%, 3 -> 5%
                    decimal interestRate;
                    switch (numInstallments)
                    {
                        case 1: interestRate = 0.02m; break;
                        case 2: interestRate = 0.03m; break;
                        default: interestRate = 0.05m; break;
                    }

                    var installmentCharge = Math.Round(grandTotal * interestRate, 2);
                    textBox13.Text = installmentCharge.ToString("0.##");

                    var totalWithCharge = grandTotal + installmentCharge;
                    var downpayment = Math.Round(totalWithCharge * 0.30m, 2); // 30% down
                    textBox12.Text = downpayment.ToString("0.##");

                    var remaining = totalWithCharge - downpayment;
                    var perInstallment = Math.Round(remaining / numInstallments, 2);

                    // assign to installment fields depending on count
                    textBox11.Text = numInstallments >= 1 ? perInstallment.ToString("0.##") : "0";
                    textBox16.Text = numInstallments >= 2 ? perInstallment.ToString("0.##") : "0";
                    textBox15.Text = numInstallments >= 3 ? perInstallment.ToString("0.##") : "0";

                    textBox17.Text = downpayment.ToString("0.##"); // amount due initially
                }
                else
                {
                    // Full payment: no installment charge, downpayment, or installments
                    textBox13.Text = "0";
                    textBox12.Text = "0";
                    textBox11.Text = "0";
                    textBox16.Text = "0";
                    textBox15.Text = "0";
                    textBox17.Text = grandTotal.ToString("0.##");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error computing fees: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ClearStudentInformation()
        {
            textBox1.Text = string.Empty; // Student Name
            textBox2.Text = string.Empty; // Student No
            comboBox2.SelectedIndex = 0;
            comboBox3.SelectedIndex = 0;
            comboBox4.SelectedIndex = 0;
            comboBox5.SelectedIndex = 0;
            // keep date/comboBox1 as-is (designer used ComboBox for date)
        }

        private void ClearScheduleOfCourses()
        {
            // clear any TextBox inside the tableLayoutPanel
            foreach (Control c in tableLayoutPanel1.Controls)
            {
                if (c is TextBox tb) tb.Text = string.Empty;
            }
            textBox20.Text = string.Empty; // total credit units
        }

        // KeyPress handler to allow only digits, one decimal point, and control keys
        private void NumericTextBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            var tb = sender as TextBox;
            char ch = e.KeyChar;
            if (char.IsControl(ch))
            {
                // allow control keys (backspace, delete, etc.)
                return;
            }
            // allow digits
            if (char.IsDigit(ch))
            {
                return;
            }
            // allow one decimal point
            if (ch == '.')
            {
                // textBox20 is integer-only (credits)
                if (tb != null && tb != textBox20 && !tb.Text.Contains('.'))
                {
                    return;
                }
            }
            // otherwise reject
            e.Handled = true;
        }

        // On leave, normalize the numeric format or clear invalid input
        private void NumericTextBox_Leave(object sender, EventArgs e)
        {
            var tb = sender as TextBox;
            if (tb == null) return;
            if (string.IsNullOrWhiteSpace(tb.Text)) return;
            if (tb == textBox20)
            {
                // integer-only
                int iv;
                if (int.TryParse(tb.Text, out iv))
                {
                    tb.Text = iv.ToString();
                }
                else
                {
                    tb.Text = string.Empty;
                }
                return;
            }

            decimal v;
            if (decimal.TryParse(tb.Text, out v))
            {
                tb.Text = v.ToString("0.##");
            }
            else
            {
                // invalid number, clear it
                tb.Text = string.Empty;
            }
        }

        // TextChanged handler that sanitizes pasted or typed input immediately
        private void NumericTextBox_TextChanged(object sender, EventArgs e)
        {
            if (_suppressTextChanged) return;
            var tb = sender as TextBox;
            if (tb == null) return;

            var original = tb.Text;
            if (string.IsNullOrEmpty(original))
            {
                errorProvider.SetError(tb, string.Empty);
                return;
            }

            // build sanitized string: allow digits and one decimal point (except textBox20 allows only digits)
            var sb = new System.Text.StringBuilder();
            bool hasDot = false;
            foreach (char c in original)
            {
                if (char.IsDigit(c)) sb.Append(c);
                else if (tb != textBox20 && c == '.' && !hasDot)
                {
                    sb.Append(c);
                    hasDot = true;
                }
                // ignore other chars
            }

            var filtered = sb.ToString();
            if (filtered != original)
            {
                try
                {
                    _suppressTextChanged = true;
                    int sel = tb.SelectionStart;
                    tb.Text = filtered;
                    tb.SelectionStart = Math.Min(filtered.Length, sel > 0 ? sel - 1 : 0);
                    errorProvider.SetError(tb, "Only numeric input (digits and one decimal point) is allowed");
                }
                finally
                {
                    _suppressTextChanged = false;
                }
            }
            else
            {
                // valid so clear any previous error
                errorProvider.SetError(tb, string.Empty);
            }
        }

        // Block Ctrl+V paste via keyboard for numeric textboxes
        private void NumericTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.V)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void labelCol5_Click(object sender, EventArgs e)
        {

        }
    }
}
