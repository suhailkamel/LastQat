using  System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data;
using System.Data.SqlClient;
using System.Drawing.Printing;

namespace ACUONTING
{
    public partial class فاتورة_مردود_مشتريات : Form
    {
        private string manualText = "";

        private PrintDocument printDocument = new PrintDocument();
        private PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
        private DataTable itemsDataTable;
        public فاتورة_مردود_مشتريات()
        {
            InitializeComponent();
        }
        private void ShawNam()
        {
            AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();

                // التحقق من وجود الحساب في جدول العملاء
                string BoxSql = "SELECT AcName FROM ACCOUNT";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    accountsCollection.Add(BoxReader["AcName"].ToString());
                }
                BoxReader.Close(); // تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

            // إعداد TextBox لاستخدام AutoComplete
            comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
            comboBox2.AutoCompleteCustomSource = accountsCollection;
        }
        private void ShawNamBo()
        {
            AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();

                // التحقق من وجود الحساب في جدول العملاء
                string BoxSql = "SELECT AcName FROM ACCOUNT";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    accountsCollection.Add(BoxReader["AcName"].ToString());
                }
                BoxReader.Close(); // تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

            // إعداد TextBox لاستخدام AutoComplete
            comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox3.AutoCompleteSource = AutoCompleteSource.CustomSource;
            comboBox3.AutoCompleteCustomSource = accountsCollection;
        }
        private void SaveBillDetails()
        {

            string unit = comboBox1.Text;
            string unitt = comboBox2.Text;
            string unitg = comboBox3.Text;
            string unith = comboBox4.Text;
            string unitf = comboBox5.Text;
            bool isValid = true;

            if (string.IsNullOrWhiteSpace(unit))
            {
                comboBox1.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox1.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitt))
            {
                comboBox2.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox2.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitg))
            {
                comboBox3.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox3.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unith))
            {
                comboBox4.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox4.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitf))
            {
                comboBox5.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox5.BackColor = Color.White;
            }

            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }


            string biType = "فاتورة مردود مشتريات"; // Assuming BiType is nvarchar(50)
            string amount = textBox1.Text; // Assuming Amount is decimal(18, 2)
            string payType = comboBox1.Text; // Assuming PayType is nvarchar(50)
            string biStatut = null; // Assuming BiStatut is tinyint
            string note = textBox2.Text; // Assuming Note is nvarchar(100)
            DateTime datebi = DateTime.Now; // Assuming Datebi is date
            DateTime dateAdd = DateTime.Now; // Assuming DateAdd is date
            DateTime? dateModify = null; // Assuming DateModify is date
            string idUserAdd = "1"; // Assuming IDUserAdd is int
            string idUserModify = "1"; // Assuming IDUserModify is int
            string yerDate = "1"; // Assuming YerDate is bigint
            string amId = comboBox4.SelectedValue?.ToString(); // Assuming AmID is bigint

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "INSERT INTO BILL (BiType, Amount, PayType, BiStatut, note, Datebi, DateAdd, DateModify, IDuserAdd, IDuserModify, YerDate, AmID) OUTPUT INSERTED.BID VALUES (@BiType, @Amount, @PayType, @BiStatut, @note, @Datebi, @DateAdd, @DateModify, @IDuserAdd, @IDuserModify, @YerDate, @AmID)";

            SqlCommand command = new SqlCommand(query, connection);

            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@BiType", biType);
            command.Parameters.AddWithValue("@Amount", !string.IsNullOrWhiteSpace(amount) ? (object)decimal.Parse(amount) : DBNull.Value);
            command.Parameters.AddWithValue("@PayType", payType);
            command.Parameters.AddWithValue("@BiStatut", !string.IsNullOrWhiteSpace(biStatut) ? (object)byte.Parse(biStatut) : DBNull.Value);
            command.Parameters.AddWithValue("@note", note);
            command.Parameters.AddWithValue("@Datebi", datebi);
            command.Parameters.AddWithValue("@DateAdd", dateAdd);
            command.Parameters.AddWithValue("@DateModify", dateModify.HasValue ? (object)dateModify.Value : DBNull.Value);
            command.Parameters.AddWithValue("@IDuserAdd", int.Parse(idUserAdd));
            command.Parameters.AddWithValue("@IDuserModify", int.Parse(idUserModify));
            command.Parameters.AddWithValue("@YerDate", long.Parse(yerDate));
            command.Parameters.AddWithValue("@AmID", !string.IsNullOrWhiteSpace(amId) ? (object)long.Parse(amId) : DBNull.Value);

            try
            {
                // تنفيذ الاستعلام واستعادة رقم الفاتورة المدخل
                object result = command.ExecuteScalar();
                if (result != null)
                {
                    string bid = result.ToString();
                    textBox10.Text = bid; // عرض رقم الفاتورة في textBox10
                }
                MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private void فاتورة_مردود_مشتريات_Load(object sender, EventArgs e)
        {
            ShawNam();
            ShawNamBo();
            // TODO: This line of code loads data into the 'acountSyDataSet.AMLA' table. You can move, or remove it, as needed.
            //this.aMLATableAdapter.Fill(this.acountSyDataSet.AMLA);
            // TODO: This line of code loads data into the 'acountSyDataSet.ACCOUNT' table. You can move, or remove it, as needed.
            //this.aCCOUNTTableAdapter.Fill(this.acountSyDataSet.ACCOUNT);
            itemsDataTable = LoadItemsData();
            InitializeDataGridView();
            AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();

                // التحقق من وجود الحساب في جدول العملاء
                string BoxSql = "SELECT ClassName FROM CATOGRAY";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    accountsCollection.Add(BoxReader["ClassName"].ToString());
                }
                BoxReader.Close(); // تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

            // إعداد TextBox لاستخدام AutoComplete
            comboBox5.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox5.AutoCompleteSource = AutoCompleteSource.CustomSource;
            comboBox5.AutoCompleteCustomSource = accountsCollection;
        }
        private DataTable LoadItemsData()
        {
            DataTable dataTable = new DataTable();
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "SELECT * FROM CATOGRAY"; // تأكد من تعديل اسم الجدول وعموده حسب قاعدة البيانات
            SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
            adapter.Fill(dataTable);
            dbConnection.disconnect();
            return dataTable;
        }
        private void InitializeDataGridView()
        {
            dataGridView1.Columns.Clear();

            // عمود رقم الصنف (الكود)
            var barcodeColumn = dataGridView1.Columns.Add("Barcode", "Barcode");
            dataGridView1.Columns[barcodeColumn].ReadOnly = false; // السماح بالتعديل

            // عمود اسم الصنف
            var itemNameColumn = dataGridView1.Columns.Add("اسم الصنف", "اسم الصنف");
            dataGridView1.Columns[itemNameColumn].ReadOnly = true; // منع التعديل

            // عمود الوحدة
            var unitColumn = dataGridView1.Columns.Add("الوحدة", "الوحدة");
            dataGridView1.Columns[unitColumn].ReadOnly = true; // منع التعديل

            // عمود سعر الوحدة
            var unitPriceColumn = dataGridView1.Columns.Add("سعر الوحدة", "سعر الوحدة");
            dataGridView1.Columns[unitPriceColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود الكمية
            var quantityColumn = dataGridView1.Columns.Add("الكمية", "الكمية");
            dataGridView1.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
            dataGridView1.Columns[quantityColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود إجمالي السعر بدون خصم
            var totalWithoutDiscountColumn = dataGridView1.Columns.Add("إجمالي السعر بدون خصم", "إجمالي السعر بدون خصم");
            dataGridView1.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود نسبة الخصم
            var discountRatioColumn = dataGridView1.Columns.Add("نسبة الخصم", "نسبة الخصم");
            dataGridView1.Columns[discountRatioColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود مبلغ الخصم
            var discountAmountColumn = dataGridView1.Columns.Add("مبلغ الخصم", "مبلغ الخصم");
            dataGridView1.Columns[discountAmountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[discountAmountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود إجمالي السعر بالخصم
            var totalWithDiscountColumn = dataGridView1.Columns.Add("إجمالي السعر بالخصم", "إجمالي السعر بالخصم");
            dataGridView1.Columns[totalWithDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalWithDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود الإجمالي النهائي
            var finalTotalColumn = dataGridView1.Columns.Add("الإجمالي النهائي", "الإجمالي النهائي");
            dataGridView1.Columns[finalTotalColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[finalTotalColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
        }



        private void CalculateTotals(int rowIndex)
        {
            decimal quantity = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["الكمية"].Value);
            decimal unitPrice = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["سعر الوحدة"].Value);

            decimal totalWithoutDiscount = unitPrice * quantity;

            dataGridView1.Rows[rowIndex].Cells["إجمالي السعر بدون خصم"].Value = totalWithoutDiscount;
            dataGridView1.Rows[rowIndex].Cells["مبلغ الخصم"].Value = 0;
            dataGridView1.Rows[rowIndex].Cells["إجمالي السعر بالخصم"].Value = totalWithoutDiscount;
            dataGridView1.Rows[rowIndex].Cells["الإجمالي النهائي"].Value = totalWithoutDiscount;
            UpdateTotalSum();
        }
        private void SaveInvoiceDetails()
        {
            string unit = comboBox1.Text;
            string unitt = comboBox2.Text;
            string unitg = comboBox3.Text;
            string unith = comboBox4.Text;
            string unitf = comboBox5.Text;
            bool isValid = true;

            if (string.IsNullOrWhiteSpace(unit))
            {
                comboBox1.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox1.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitt))
            {
                comboBox2.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox2.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitg))
            {
                comboBox3.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox3.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unith))
            {
                comboBox4.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox4.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitf))
            {
                comboBox5.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox5.BackColor = Color.White;
            }

            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["Barcode"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal totalWithoutDiscount = Convert.ToDecimal(row.Cells["إجمالي السعر بدون خصم"].Value);
                decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;
                decimal discountAmount = Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);
                decimal totalWithDiscount = Convert.ToDecimal(row.Cells["إجمالي السعر بالخصم"].Value);
                decimal finalTotal = Convert.ToDecimal(row.Cells["الإجمالي النهائي"].Value);

                if (string.IsNullOrWhiteSpace(idClass))
                {

                    return;
                }

                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "INSERT INTO BILLDETAL1 (BID, IDClass, Quantity, UnitPrice, TotalAmou, FreeQuantity, DiscountRatio, DiscountAmount) VALUES (@BID, @IDClass, @Quantity, @UnitPrice, @TotalAmou, @FreeQuantity, @DiscountRatio, @DiscountAmount)";

                SqlCommand command = new SqlCommand(query, connection);

                command.Parameters.AddWithValue("@BID", !string.IsNullOrWhiteSpace(textBox10.Text) ? (object)long.Parse(textBox10.Text) : DBNull.Value);
                command.Parameters.AddWithValue("@IDClass", long.Parse(idClass));
                command.Parameters.AddWithValue("@Quantity", quantity);
                command.Parameters.AddWithValue("@UnitPrice", unitPrice);
                command.Parameters.AddWithValue("@TotalAmou", totalWithoutDiscount);
                command.Parameters.AddWithValue("@FreeQuantity", totalWithDiscount); // Assuming FreeQuantity is always NULL
                command.Parameters.AddWithValue("@DiscountRatio", discountRatio);
                command.Parameters.AddWithValue("@DiscountAmount", finalTotal);
                MessageBox.Show("تم حفظ تفاصيل الفاتورة بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                try
                {
                    command.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }


        }
        private void comboBox2_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (checkBox1.Checked)
            {
                e.Handled = true; // منع الكتابة
            }
        }

        private void checkBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            comboBox2.Enabled = !checkBox1.Checked;
            comboBox2.BackColor = checkBox1.Checked ? Color.LightGray : Color.White;
        }

        private void comboBox5_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.Enter)
            {
                AddItemToDataGridView();
                e.Handled = true; // لمنع الصفارة عند الضغط على "Enter"
            }
        }

        private void comboBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (checkBox2.Checked)
            {
                e.Handled = true; // منع الكتابة
            }
        }

        private void checkBox2_KeyDown(object sender, KeyEventArgs e)
        {

            if (checkBox2.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            comboBox3.Enabled = !checkBox2.Checked;
            comboBox3.BackColor = checkBox2.Checked ? Color.LightGray : Color.White;
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {

            SaveBillDetails();
            SaveInvoiceDetails();
        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            printPreviewDialog.Document = printDocument1;
            printPreviewDialog.ShowDialog();
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            decimal totalDiscountAmount = 0; // متغير لتجميع ناتج الخصم لكل الصفوف

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow) continue;

                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;

                decimal totalWithoutDiscount = unitPrice * quantity;
                decimal discountAmount = totalWithoutDiscount * (discountRatio / 100);

                decimal totalWithDiscount = totalWithoutDiscount - discountAmount;
                decimal finalTotal = totalWithDiscount;

                row.Cells["مبلغ الخصم"].Value = discountAmount;
                row.Cells["إجمالي السعر بالخصم"].Value = totalWithDiscount;
                row.Cells["الإجمالي النهائي"].Value = finalTotal;

                totalDiscountAmount += discountAmount; // تجميع مبلغ الخصم

            }

            textBox3.Text = totalDiscountAmount.ToString();
            UpdateTotalSum();
        }

        private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dataGridView1.Columns["Barcode"].Index)
            {
                string barcode = dataGridView1.Rows[e.RowIndex].Cells["Barcode"].Value.ToString();
                DataRow[] rows = itemsDataTable.Select($"IDClass = '{barcode}'"); // تأكد من تعديل عمود الباركود هنا
                if (rows.Length > 0)
                {
                    DataRow row = rows[0];
                    dataGridView1.Rows[e.RowIndex].Cells["اسم الصنف"].Value = row["ClassName"];
                    dataGridView1.Rows[e.RowIndex].Cells["الوحدة"].Value = row["Unit"];
                    dataGridView1.Rows[e.RowIndex].Cells["سعر الوحدة"].Value = row["SelPrice"];
                    dataGridView1.Rows[e.RowIndex].Cells["نسبة الخصم"].Value = row["DiscountRatio"];
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الصنف.");
                }
            }
            else if (e.ColumnIndex == dataGridView1.Columns["الكمية"].Index)
            {
                CalculateTotals(e.RowIndex);
            }
        }


        private void UpdateTotalSum()
        {
            decimal totalSum = 0;
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                totalSum += Convert.ToDecimal(row.Cells["الإجمالي النهائي"].Value);
                textBox1.Text = totalSum.ToString();
            }

            // إزالة الصف الإجمالي القديم إن وجد
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.Tag != null && row.Tag.ToString() == "TotalRow")
                {
                    dataGridView1.Rows.Remove(row);
                    break;
                }
            }

            // إضافة الصف الإجمالي الجديد
            int rowIndex = dataGridView1.Rows.Add();
            DataGridViewRow totalRow = dataGridView1.Rows[rowIndex];
            totalRow.Cells["Barcode"].Value = "الإجمالي النهائي";
            totalRow.Cells["الإجمالي النهائي"].Value = totalSum.ToString("0.##");
            totalRow.DefaultCellStyle.BackColor = Color.LightGray;
            totalRow.ReadOnly = true;
            totalRow.Tag = "TotalRow";
        }
        private void AddItemToDataGridView()
        {
            string itemName = comboBox5.Text;
            MessageBox.Show($"محاولة إضافة الصنف: {itemName}");

            DataRow[] rows = itemsDataTable.Select($"ClassName = '{itemName}'");

            if (rows.Length > 0)
            {
                DataRow row = rows[0];
                MessageBox.Show($"تم العثور على الصنف: {row["ClassName"]}");

                int rowIndex = dataGridView1.Rows.Add();
                DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];
                dataGridViewRow.Cells["Barcode"].Value = row["IDClass"]; // Assuming IDClass is the barcode or identifier
                dataGridViewRow.Cells["اسم الصنف"].Value = row["ClassName"];
                dataGridViewRow.Cells["الوحدة"].Value = row["Unit"];
                dataGridViewRow.Cells["سعر الوحدة"].Value = Convert.ToDecimal(row["SelPrice"]).ToString("0.##");
                dataGridViewRow.Cells["نسبة الخصم"].Value = Convert.ToDecimal(row["DiscountRatio"]).ToString("0.##");

                // حساب الإجمالي بعد إضافة الصف
                UpdateTotalSum();

                MessageBox.Show("تمت إضافة الصنف بنجاح إلى DataGridView.");
            }
            else
            {
                MessageBox.Show("لم يتم العثور على الصنف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }


        private void printDocument1_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
            // إعداد الفونت وتنسيق الطباعة
            Font headerFont = new Font("Arial", 18, FontStyle.Bold);
            Font subHeaderFont = new Font("Arial", 12, FontStyle.Bold);
            Font font = new Font("Arial", 12);
            float fontHeight = font.GetHeight();
            int startX = 10;
            int startY = 10;
            int offset = 40;

            // عنوان الفاتورة
            e.Graphics.DrawString("فاتورة المبيعات", headerFont, Brushes.Black, startX, startY);
            offset += (int)fontHeight + 20;

            // رسم خط أفقي
            e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
            offset += 10;

            // طباعة رأس الجدول
            string header = "اسم الصنف\t\tالكمية\t\tسعر الوحدة\t\tالإجمالي";
            e.Graphics.DrawString(header, subHeaderFont, Brushes.Black, startX, startY + offset);
            offset += (int)fontHeight + 15;

            // رسم خط أفقي
            e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
            offset += 10;

            // طباعة تفاصيل الفاتورة
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string itemName = row.Cells["اسم الصنف"].Value?.ToString() ?? "";
                string quantity = row.Cells["الكمية"].Value?.ToString() ?? "";
                string unitPrice = row.Cells["سعر الوحدة"].Value?.ToString() ?? "";
                string finalTotal = row.Cells["الإجمالي النهائي"].Value?.ToString() ?? "";

                string rowDetails = $"{itemName}\t\t{quantity}\t\t{unitPrice}\t\t{finalTotal}";
                e.Graphics.DrawString(rowDetails, font, Brushes.Black, startX, startY + offset);
                offset += (int)fontHeight + 10;
            }

            // المسافات للفاصل
            offset += (int)fontHeight + 20;

            // رسم خط أفقي
            e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
            offset += 10;

            // إجمالي المبالغ
            decimal totalAmount = 0;
            decimal totalDiscount = 0;

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                totalAmount += Convert.ToDecimal(row.Cells["الإجمالي النهائي"].Value ?? 0);
                totalDiscount += Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value ?? 0);
            }

            // طباعة إجمالي الفاتورة بعد الخصم وإجمالي الخصم
            e.Graphics.DrawString($"إجمالي مبلغ الفاتورة بعد الخصم: {totalAmount:C}", subHeaderFont, Brushes.Black, startX, startY + offset);
            offset += (int)fontHeight + 10;
            e.Graphics.DrawString($"إجمالي المبلغ المخصوم: {totalDiscount:C}", subHeaderFont, Brushes.Black, startX, startY + offset);
        }

    }
}
