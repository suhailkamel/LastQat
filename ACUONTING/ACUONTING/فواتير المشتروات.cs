using System;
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
using System.IO;

namespace ACUONTING
{
    public partial class فواتير_المشتروات : Form
    {
        private string amount;
        private string userID;
        private string username;
        private int yearNumber;
        private string manualText = "";

        private PrintDocument printDocument = new PrintDocument();
        private PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
        private DataTable itemsDataTable;
        private object totalAmount;
        private object totalDiscountAmount;

        public فواتير_المشتروات(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة فواتير المشتريات - مستخدم النظام   " + username;
        }

        private void فواتير_المشتروات_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            guna2RadioButton1.Checked = true;
            ShawNam();
            ShawNamBo();
            // TODO: This line of code loads data into the 'acountSyDataSet.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.acountSyDataSet.AMLA);
            // TODO: This line of code loads data into the 'acountSyDataSet.ACCOUNT' table. You can move, or remove it, as needed.
            // this.aCCOUNTTableAdapter.Fill(this.acountSyDataSet.ACCOUNT);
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
       
            private void selectamount()
            {
                // تحويل النص إلى قيمة عددية للمقارنة
                if (Convert.ToDecimal(guna2TextBox3.Text) == 0)
                {
                    amount = guna2TextBox2.Text;
                }
                else
                {
                    amount = guna2TextBox1.Text;
                    AmountRat();
                }
            }

            private void ShawNam()
            {
                AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
                CON_1 db = new CON_1();
                try
                {
                    db.conn.Open();

                    // التحقق من وجود الحساب في جدول العملاء
                    string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank = 4 OR AcRank = 5";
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
                    string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank = 4 OR AcRank = 5";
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



                // Assuming BiType is nvarchar(50)
                string mount = guna2TextBox2.Text; // Assuming Amount is decimal(18, 2)
                string payType;
                if (guna2RadioButton1.Checked)
                {
                    payType = "نقد";
                }
                else
                {
                    payType = "آجل";
                }
                string biType = $"فاتورة شراء  {payType}";
                string biStatut = null; // Assuming BiStatut is tinyint
                string note = $"فاتوره شراء {payType}. من  {comboBox2.Text} . ,,{textBox2.Text}"; // Assuming Note is nvarchar(100)
                DateTime datebi = DateTime.Now; // Assuming Datebi is date
                DateTime dateAdd = DateTime.Now; // Assuming DateAdd is date
                DateTime? dateModify = null; // Assuming DateModify is date
                string idUserAdd = userID; // Assuming IDUserAdd is int
                                           // Assuming IDUserModify is int
                                           // Assuming YerDate is bigint
                string amId = guna2ComboBox1.SelectedValue?.ToString(); // Assuming AmID is bigint

                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "INSERT INTO BILL (BiType, Amount, PayType, BiStatut, note, Datebi, DateAdd, DateModify, IDuserAdd, IDuserModify, YerDate, AmID) OUTPUT INSERTED.BID VALUES (@BiType, @Amount, @PayType, @BiStatut, @note, @Datebi, @DateAdd, NULL, @IDuserAdd,NULL, @YerDate, @AmID)";

                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                command.Parameters.AddWithValue("@BiType", biType);
                command.Parameters.AddWithValue("@Amount", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
                command.Parameters.AddWithValue("@PayType", payType);
                command.Parameters.AddWithValue("@BiStatut", !string.IsNullOrWhiteSpace(biStatut) ? (object)byte.Parse(biStatut) : DBNull.Value);
                command.Parameters.AddWithValue("@note", note);
                command.Parameters.AddWithValue("@Datebi", datebi);
                command.Parameters.AddWithValue("@DateAdd", dateAdd);
                command.Parameters.AddWithValue("@DateModify", dateModify.HasValue ? (object)dateModify.Value : DBNull.Value);
                command.Parameters.AddWithValue("@IDuserAdd", int.Parse(idUserAdd));

                command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value);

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
            private void SillAc()
            {


                string biType = "فاتورة شراء "; // افترض أن BType هو nvarchar(50)
                string amount = guna2TextBox2.Text; // افترض أن Amount هو decimal(18, 2)
                string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
                string ACNU = "114"; // افترض أن رقم الحساب هو nvarchar(50)

                CON_1 dbConnection = new CON_1();

                try
                {
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        if (connection.State == ConnectionState.Closed)
                        {
                            connection.Open();
                        }

                        // إدخال البيانات في جدول BILLDETAILS
                        string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amuont,TRTYPE) VALUES (@BID, @AcNu, @BType, @Amuont,1)";
                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                            command.Parameters.AddWithValue("@BID", bid);
                            command.Parameters.AddWithValue("@AcNU", ACNU);
                            command.Parameters.AddWithValue("@BType", biType);
                            command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(amount) ? (object)decimal.Parse(amount) : DBNull.Value);

                            int rowsAffected = command.ExecuteNonQuery();

                            if (rowsAffected > 0)
                            {
                                //  MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }

                        if (connection.State == ConnectionState.Open)
                        {
                            connection.Close();
                        }
                    }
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
            private void AmountRat()
            {


                string biType = "فاتورة شراء "; // افترض أن BType هو nvarchar(50)
                string mount = guna2TextBox3.Text; // افترض أن Amount هو decimal(18, 2)
                string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
                string ACNU = "41101002"; // افترض أن رقم الحساب هو nvarchar(50)

                CON_1 dbConnection = new CON_1();

                try
                {
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        if (connection.State == ConnectionState.Closed)
                        {
                            connection.Open();
                        }

                        // إدخال البيانات في جدول BILLDETAILS
                        string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amuont,TRTYPE) VALUES (@BID, @AcNu, @BType, @Amuont,2)";
                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                            command.Parameters.AddWithValue("@BID", bid);
                            command.Parameters.AddWithValue("@AcNU", ACNU);
                            command.Parameters.AddWithValue("@BType", biType);
                            command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);

                            int rowsAffected = command.ExecuteNonQuery();

                            if (rowsAffected > 0)
                            {
                                //  MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }

                        if (connection.State == ConnectionState.Open)
                        {
                            connection.Close();
                        }
                    }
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

            private void AcAc()
            {



                string biType = "فاتورة شراء "; // افترض أن BType هو nvarchar(50)
                string mount = amount; // افترض أن Amount هو decimal(18, 2)
                string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
                string accountNumber = null; // سيتم جلب رقم الحساب بناءً على اسم الحساب

                CON_1 dbConnection = new CON_1();

                try
                {
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        if (connection.State == ConnectionState.Closed)
                        {
                            connection.Open();
                        }

                        // جلب رقم الحساب بناءً على اسم الحساب
                        string accountQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AccountName";
                        using (SqlCommand accountCommand = new SqlCommand(accountQuery, connection))
                        {
                            accountCommand.Parameters.AddWithValue("@AccountName", comboBox3.Text);
                            SqlDataReader reader = accountCommand.ExecuteReader();
                            if (reader.Read())
                            {
                                accountNumber = reader["AcNu"].ToString();
                            }
                            reader.Close();
                        }

                        if (accountNumber == null)
                        {
                            MessageBox.Show("لم يتم العثور على رقم الحساب المحدد.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        // إدخال البيانات في جدول BILLDETAILS
                        string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amuont,TRTYPE) VALUES (@BID, @AcNu, @BType, @Amuont,2)";
                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                            command.Parameters.AddWithValue("@BID", bid);
                            command.Parameters.AddWithValue("@AcNU", accountNumber);
                            command.Parameters.AddWithValue("@BType", biType);
                            command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);

                            int rowsAffected = command.ExecuteNonQuery();

                            if (rowsAffected > 0)
                            {
                                // MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }

                        if (connection.State == ConnectionState.Open)
                        {
                            connection.Close();
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }


            private void AcAcAmil()
            {
                bool isValid = true;
                string accountName = comboBox2.Text; // افترض أن هذا هو اسم الحساب المختار من comboBox2
                if (string.IsNullOrWhiteSpace(accountName))
                {
                    comboBox2.BackColor = Color.Blue;
                    isValid = false;
                }
                else
                {
                    comboBox2.BackColor = Color.White;
                }

                if (!isValid)
                {
                    MessageBox.Show("يرجى تعبئة جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string biType = "فاتورة شراء "; // افترض أن BType هو nvarchar(50)
                                               // افترض أن Amount هو decimal(18, 2)
                string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
                string accountNumber = null; // سيتم جلب رقم الحساب بناءً على اسم الحساب

                CON_1 dbConnection = new CON_1();

                try
                {
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        if (connection.State == ConnectionState.Closed)
                        {
                            connection.Open();
                        }

                        // جلب رقم الحساب بناءً على اسم الحساب
                        string accountQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AccountName";
                        using (SqlCommand accountCommand = new SqlCommand(accountQuery, connection))
                        {
                            accountCommand.Parameters.AddWithValue("@AccountName", accountName);
                            SqlDataReader reader = accountCommand.ExecuteReader();
                            if (reader.Read())
                            {
                                accountNumber = reader["AcNu"].ToString();
                            }
                            reader.Close();
                        }

                        if (accountNumber == null)
                        {
                            MessageBox.Show("لم يتم العثور على رقم الحساب المحدد.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        // إدخال البيانات في جدول BILLDETAILS
                        string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amuont,TRTYPE) VALUES (@BID, @AcNu, @BType, @Amuont,2)";
                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                            command.Parameters.AddWithValue("@BID", bid);
                            command.Parameters.AddWithValue("@AcNu", accountNumber);
                            command.Parameters.AddWithValue("@BType", biType);
                            command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(amount) ? (object)decimal.Parse(amount) : DBNull.Value);

                            int rowsAffected = command.ExecuteNonQuery();

                            if (rowsAffected > 0)
                            {
                                //  MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }

                        if (connection.State == ConnectionState.Open)
                        {
                            connection.Close();
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            private void guna2Button3_Click(object sender, EventArgs e)
            {

            }

            private void guna2RadioButton2_CheckedChanged(object sender, EventArgs e)
            {

            }

            private void guna2Button4_Click(object sender, EventArgs e)
            {

            }

            private void printDocument1_PrintPage(object sender, PrintPageEventArgs e)
            {

            }

            private void guna2RadioButton1_CheckedChanged(object sender, EventArgs e)
            {

            }

            private void checkBox1_CheckedChanged(object sender, EventArgs e)
            {

            }

            private void checkBox1_KeyDown(object sender, KeyEventArgs e)
            {

            }

            private void comboBox5_KeyDown(object sender, KeyEventArgs e)
            {

            }

            private void guna2Button2_Click(object sender, EventArgs e)
            {

            }

            private void comboBox3_KeyPress(object sender, KeyPressEventArgs e)
            {

            }

            private void comboBox2_KeyPress(object sender, KeyPressEventArgs e)
            {

            }

            private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
            {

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
                var barcodeColumn = dataGridView1.Columns.Add("ParcNum", "ParcNum");
                dataGridView1.Columns[barcodeColumn].ReadOnly = false; // السماح بالتعديل

                // عمود رقم الصنف (IDClass) - يتم إضافته بعد العمود الأول
                var idClassColumn = dataGridView1.Columns.Add("IDClass", "IDClass");
                dataGridView1.Columns[idClassColumn].ReadOnly = false; // السماح بالتعديل
                dataGridView1.Columns[idClassColumn].DisplayIndex = 1; // تأكيد العرض بعد العمود الأول

                // عمود اسم الصنف
                var itemNameColumn = dataGridView1.Columns.Add("اسم الصنف", "اسم الصنف");
                dataGridView1.Columns[itemNameColumn].ReadOnly = true; // منع التعديل

            var dateentha = dataGridView1.Columns.Add("تاريخ الانتهاء", "تاريخ الانتهاء");
            dataGridView1.Columns[itemNameColumn].ReadOnly = false;
            // عمود الوحدة
            var unitColumn = dataGridView1.Columns.Add("الوحدة", "الوحدة");
                dataGridView1.Columns[unitColumn].ReadOnly = true; // منع التعديل

                // عمود سعر الوحدة
                var unitPriceColumn = dataGridView1.Columns.Add("سعر الوحدة", "سعر الوحدة");
                dataGridView1.Columns[unitPriceColumn].ReadOnly = false; // منع التعديل
                dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
           
            var tacpr = dataGridView1.Columns.Add("سعر التكلفه", "سعر التكلفه");
            dataGridView1.Columns[unitPriceColumn].ReadOnly = false; // منع التعديل
            dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2";

            var saralb = dataGridView1.Columns.Add("سعر البيع", "سعر البيع");
            dataGridView1.Columns[unitPriceColumn].ReadOnly = false; // منع التعديل
            dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2";

            // عمود الكمية
            var quantityColumn = dataGridView1.Columns.Add("الكمية", "الكمية");
                dataGridView1.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
                dataGridView1.Columns[quantityColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

                // عمود إجمالي السعر بدون خصم
                var totalWithoutDiscountColumn = dataGridView1.Columns.Add("إجمالي السعر", "إجمالي السعر");
                dataGridView1.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
                dataGridView1.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

                // عمود نسبة الخصم
                var discountRatioColumn = dataGridView1.Columns.Add("نسبة الخصم", "نسبة الخصم");
                dataGridView1.Columns[discountRatioColumn].ReadOnly = false; // منع التعديل
                dataGridView1.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

                // عمود مبلغ الخصم
                var discountAmountColumn = dataGridView1.Columns.Add("مبلغ الخصم", "مبلغ الخصم");
                dataGridView1.Columns[discountAmountColumn].ReadOnly = true; // منع التعديل
                dataGridView1.Columns[discountAmountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة



                // عمود الإجمالي النهائي
                var finalTotalColumn = dataGridView1.Columns.Add("اجمالي المبلغ", "اجمالي المبلغ");
                dataGridView1.Columns[finalTotalColumn].ReadOnly = true; // منع التعديل
                dataGridView1.Columns[finalTotalColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            }



            private void CalculateTotals(int rowIndex)
            {
                decimal quantity = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["الكمية"].Value);
                decimal unitPrice = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["سعر الوحدة"].Value);

                decimal totalWithoutDiscount = unitPrice * quantity;

                dataGridView1.Rows[rowIndex].Cells["إجمالي السعر"].Value = totalWithoutDiscount;
                dataGridView1.Rows[rowIndex].Cells["مبلغ الخصم"].Value = 0;

                dataGridView1.Rows[rowIndex].Cells["اجمالي المبلغ"].Value = totalWithoutDiscount;

                UpdateTotalSum();
            }

            private void buttonCalculateDiscount_Click(object sender, EventArgs e)
            {

            }


            private void SaveInvoiceDetails()
            {

               
                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                    string idClass = row.Cells["IDClass"].Value?.ToString();
                    decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                    decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                    decimal totalWithoutDiscount = Convert.ToDecimal(row.Cells["إجمالي السعر"].Value);
                    decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;
                    decimal discountAmount = Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);

                    decimal finalTotal = Convert.ToDecimal(row.Cells["سعر التكلفه"].Value);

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
                    command.Parameters.AddWithValue("@FreeQuantity", discountAmount); // Assuming FreeQuantity is always NULL
                    command.Parameters.AddWithValue("@DiscountRatio", discountRatio);
                    command.Parameters.AddWithValue("@DiscountAmount", finalTotal);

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

            private void dataGridView1_CellEndEdit_1(object sender, DataGridViewCellEventArgs e)
            {
                
                
            }
            private void UpdateTotalSum()
            {
                decimal totalSum = 0;
                decimal totalSumoutr = 0;
                decimal totalSumwith = 0;
                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                    totalSum += Convert.ToDecimal(row.Cells["اجمالي المبلغ"].Value);
                    totalSumoutr += Convert.ToDecimal(row.Cells["إجمالي السعر"].Value);
                    totalSumwith += Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);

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
                totalRow.Cells["ParcNum"].Value = "اجمالي المبلغ النهائي";
                totalRow.Cells["اجمالي المبلغ"].Value = totalSum.ToString("0.##");
                totalRow.Cells["إجمالي السعر"].Value = totalSumoutr.ToString("0.##");
                totalRow.Cells["مبلغ الخصم"].Value = totalSumwith.ToString("0.##");
                totalRow.DefaultCellStyle.BackColor = Color.LightGray;
                totalRow.ReadOnly = true;
                totalRow.Tag = "TotalRow";
                guna2TextBox2.Text = totalSumoutr.ToString();
                guna2TextBox3.Text = totalSumwith.ToString();
                guna2TextBox1.Text = totalSum.ToString();
            }


        private void button1_Click(object sender, EventArgs e)
            {

            }

            private void button2_Click(object sender, EventArgs e)
            {

            }
            private void AddItemToDataGridView()
            {
                string itemName = comboBox5.Text;


                DataRow[] rows = itemsDataTable.Select($"ClassName = '{itemName}'");

                if (rows.Length > 0)
                {
                    DataRow row = rows[0];


                    int rowIndex = dataGridView1.Rows.Add();
                    DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];

                    dataGridViewRow.Cells["ParcNum"].Value = row["ParcNum"]; // Assuming ParcNum is the barcode or identifier
                    dataGridViewRow.Cells["IDClass"].Value = row["IDClass"]; // Adding the new column IDClass
                    dataGridViewRow.Cells["اسم الصنف"].Value = row["ClassName"];
                    dataGridViewRow.Cells["الوحدة"].Value = row["Unit"];
                    dataGridViewRow.Cells["سعر الوحدة"].Value = Convert.ToDecimal(row["purPrice"]).ToString("0.##");
                dataGridViewRow.Cells["سعر البيع"].Value = Convert.ToDecimal(row["SelPrice"]).ToString("0.##");
                dataGridViewRow.Cells["نسبة الخصم"].Value = Convert.ToDecimal(row["DiscountRatio"]).ToString("0.##");
                // استرجاع قيمة التاريخ
                if (DateTime.TryParse(row["ExpirationDate"].ToString(), out DateTime expirationDate))
                {
                    dataGridViewRow.Cells["تاريخ الانتهاء"].Value = expirationDate.ToString("dd/MM/yyyy"); // تنسيق التاريخ حسب الحاجة
                }
                else
                {
                    dataGridViewRow.Cells["تاريخ الانتهاء"].Value = DBNull.Value; // إذا لم يكن هناك قيمة تاريخية صالحة
                }

                // حساب الإجمالي بعد إضافة الصف
               


                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الصنف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }

           
            private void comboBox5_KeyDown_1(object sender, KeyEventArgs e)
            {
              
            }

            private void checkBox1_CheckedChanged_1(object sender, EventArgs e)
            {
               
            }

            private void checkBox1_KeyDown_1(object sender, KeyEventArgs e)
            {
              
            }

            private void comboBox2_KeyPress_1(object sender, KeyPressEventArgs e)
            {
               
            }

            private void comboBox3_KeyPress_1(object sender, KeyPressEventArgs e)
            {
               
            }

            private void checkBox2_KeyDown(object sender, KeyEventArgs e)
            {
               
            }

            private void guna2Button3_Click_1(object sender, EventArgs e)
            {
                
            }

            private void checkBox2_CheckedChanged(object sender, EventArgs e)
            {
                
            }

            private void guna2Button4_Click_1(object sender, EventArgs e)
            {
               
            }

            private void guna2Button1_Click(object sender, EventArgs e)
            {


              
            }
            private void UpdateComboBox3Stateee()
            {
                if (guna2RadioButton2.Checked)
                {
                    comboBox3.Enabled = false; // تعطيل الـ ComboBox3
                }
                else
                {
                    comboBox3.Enabled = true; // تمكين الـ ComboBox3
                }
            }
            private void guna2RadioButton2_CheckedChanged_1(object sender, EventArgs e)
            {
                UpdateComboBox3Stateee();
            }

            private void guna2Button5_Click(object sender, EventArgs e)
            {

                // تحقق مما إذا كان هناك صف محدد
                if (dataGridView1.SelectedRows.Count > 0)
                {
                    // الحصول على الصف المحدد
                    DataGridViewRow selectedRow = dataGridView1.SelectedRows[0];

                    // حذف الصف من الـ DataGridView
                    dataGridView1.Rows.Remove(selectedRow);
                    UpdateTotalSum();
                }
                else
                {
                    MessageBox.Show("يرجى تحديد البيانات اولا ليتم حذفها ");
                }


            }

        private void dataGridView1_CellEndEdit_2(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dataGridView1.Columns["ParcNum"].Index)
            {
                var cellValue = dataGridView1.Rows[e.RowIndex].Cells["ParcNum"].Value;

                // تحقق من أن حقل الباركود ليس فارغًا
                if (cellValue != null && !string.IsNullOrEmpty(cellValue.ToString()))
                {
                    string barcode = cellValue.ToString();
                    DataRow[] rows = itemsDataTable.Select($"ParcNum = '{barcode}'"); // تأكد من تعديل عمود الباركود هنا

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
            }
            else if (e.ColumnIndex == dataGridView1.Columns["الكمية"].Index)
            {
                CalculateTotals(e.RowIndex);
            }
        }

        private void comboBox5_Enter_1(object sender, EventArgs e)
        {
           
        }

        private void comboBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void comboBox5_KeyDown_2(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                AddItemToDataGridView();
                e.Handled = true; // لمنع الصفارة عند الضغط على "Enter"
            }
        }

        private void checkBox1_CheckedChanged_2(object sender, EventArgs e)
        {
            comboBox2.Enabled = !checkBox1.Checked;
            comboBox2.BackColor = checkBox1.Checked ? Color.LightGray : Color.White;
        }

        private void checkBox1_KeyDown_2(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void comboBox2_KeyPress_2(object sender, KeyPressEventArgs e)
        {
            if (checkBox1.Checked)
            {
                e.Handled = true; // منع الكتابة
            }
        }

        private void comboBox3_KeyPress_2(object sender, KeyPressEventArgs e)
        {
            if (checkBox2.Checked)
            {
                e.Handled = true; // منع الكتابة
            }
        }

        private void checkBox2_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (checkBox2.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void checkBox2_CheckedChanged_1(object sender, EventArgs e)
        {
            comboBox3.Enabled = !checkBox2.Checked;
            comboBox3.BackColor = checkBox2.Checked ? Color.LightGray : Color.White;
        }

        private void guna2Button4_Click_2(object sender, EventArgs e)
        {
            if (guna2RadioButton1.Checked)
            {


                string unitg = comboBox3.Text;


                bool isValid = true;




                if (string.IsNullOrWhiteSpace(unitg))
                {
                    comboBox3.BackColor = Color.Blue;
                    isValid = false;
                }
                else
                {
                    comboBox3.BackColor = Color.White;
                }


                if (!isValid)
                {
                    MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                SaveBillDetails();
                SaveInvoiceDetails();
                selectamount();
                SillAc();
                AcAc();
            
                MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);


            }
            else
            {
                string unitg = comboBox2.Text;
                bool isValid = true;
                if (string.IsNullOrWhiteSpace(unitg))
                {
                    comboBox2.BackColor = Color.Blue;
                    isValid = false;
                }
                else
                {
                    comboBox2.BackColor = Color.White;
                }
                if (!isValid)
                {
                    MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                SaveBillDetails();
                SaveInvoiceDetails();
                selectamount();
                SillAc();
                AcAcAmil();
               
                MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void guna2Button1_Click_1(object sender, EventArgs e)
        {
            guna2TextBox2.Clear();
            textBox2.Clear();
            guna2TextBox3.Clear();

            // تفريغ جميع ComboBox 


            comboBox2.SelectedIndex = -1;
            comboBox2.Text = string.Empty;


            comboBox5.SelectedIndex = -1;
            comboBox5.Text = string.Empty;

            // تفريغ DataGridView 

            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
        }

        private void guna2HtmlLabel11_Click(object sender, EventArgs e)
        {

        }

        private void guna2RadioButton1_CheckedChanged_1(object sender, EventArgs e)
        {

        }

        private void guna2RadioButton2_CheckedChanged_2(object sender, EventArgs e)
        {
            UpdateComboBox3Stateee();
        }

        private void guna2Button3_Click_2(object sender, EventArgs e)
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

                row.Cells["اجمالي المبلغ"].Value = finalTotal;

                totalDiscountAmount += discountAmount; // تجميع مبلغ الخصم
            }
            UpdateTotalSum();
        }

        private void guna2DateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
           
        }
        private void CalculateCostPrice()
        {
            // التأكد من أن DataGridView تحتوي على بيانات
            if (dataGridView1.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحساب سعر التكلفة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // التأكد من أن الأعمدة المطلوبة موجودة
            if (!dataGridView1.Columns.Contains("سعر الوحدة") || !dataGridView1.Columns.Contains("سعر التكلفه"))
            {
                MessageBox.Show("الأعمدة المطلوبة غير موجودة في DataGridView.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // الحصول على القيمة المدخلة
            if (!decimal.TryParse(guna2TextBox1.Text, out decimal totalCost))
            {
                MessageBox.Show("يرجى إدخال قيمة تكلفة صحيحة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // حساب المجموع الكلي لسعر الوحدات
            decimal totalUnitPrice = 0;
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (!row.IsNewRow && decimal.TryParse(row.Cells["سعر الوحدة"].Value?.ToString(), out decimal unitPrice))
                {
                    totalUnitPrice += unitPrice;
                }
            }

            if (totalUnitPrice == 0)
            {
                MessageBox.Show("لا يمكن حساب التكلفة، المجموع الكلي لسعر الوحدات هو 0.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // توزيع التكلفة على الأصناف بناءً على نسبة سعر الوحدة
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (!row.IsNewRow && decimal.TryParse(row.Cells["سعر الوحدة"].Value?.ToString(), out decimal unitPrice))
                {
                    decimal costPrice = (unitPrice / totalUnitPrice) * totalCost;
                    row.Cells["سعر التكلفه"].Value = costPrice.ToString("0.##");
                }
            }
        }
        private void SaveOrUpdateCostPrices()
        {
            // تأكد من وجود بيانات في DataGridView
            if (dataGridView1.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحفظها.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // الاتصال بقاعدة البيانات
            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                if (connection.State == ConnectionState.Closed)
                {
                    connection.Open();
                }

                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.IsNewRow) continue;

                    // الحصول على رقم الصنف وسعر التكلفة
                    string itemId = row.Cells["IDClass"].Value?.ToString();
                    string costPrice = row.Cells["سعر التكلفه"].Value?.ToString();

                    if (string.IsNullOrWhiteSpace(itemId) || string.IsNullOrWhiteSpace(costPrice)) continue;

                    // تحقق مما إذا كان الصنف موجودًا بالفعل في الجدول
                    string checkQuery = "SELECT COUNT(*) FROM Taklfa WHERE IDClass = @ItemId";
                    using (SqlCommand checkCommand = new SqlCommand(checkQuery, connection))
                    {
                        checkCommand.Parameters.AddWithValue("@ItemId", itemId);

                        int count = (int)checkCommand.ExecuteScalar();

                        if (count > 0)
                        {
                            // إذا كان الصنف موجودًا، نقوم بالتحديث
                            string updateQuery = "UPDATE Taklfa SET pricetaklfa = @CostPrice WHERE IDClass = @ItemId";
                            using (SqlCommand updateCommand = new SqlCommand(updateQuery, connection))
                            {
                                updateCommand.Parameters.AddWithValue("@ItemId", itemId);
                                updateCommand.Parameters.AddWithValue("@CostPrice", decimal.Parse(costPrice));

                                updateCommand.ExecuteNonQuery();
                            }
                        }
                        else
                        {
                            // إذا لم يكن الصنف موجودًا، نقوم بالإدخال
                            string insertQuery = "INSERT INTO Taklfa (IDClass, pricetaklfa) VALUES (@ItemId, @CostPrice)";
                            using (SqlCommand insertCommand = new SqlCommand(insertQuery, connection))
                            {
                                insertCommand.Parameters.AddWithValue("@ItemId", itemId);
                                insertCommand.Parameters.AddWithValue("@CostPrice", decimal.Parse(costPrice));

                                insertCommand.ExecuteNonQuery();
                            }
                        }
                    }
                }

                MessageBox.Show("تم حفظ البيانات بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        private DataTable GetInvoiceDetailsData(long itemId)
        {
            DataTable invoiceDetailsData = new DataTable();
            string query = @"
        SELECT 
            d.IDClass,
            d.Quantity,
            d.TotalAmou
        FROM 
            BILLDETAL1 d
        JOIN 
            BILL dd ON d.BID = dd.BID
        WHERE 
            dd.BiType = 'فاتورة شراء  نقد' AND d.IDClass = @ItemId"; // تأكد من استخدام أسماء الجداول والأعمدة الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@ItemId", itemId);

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                adapter.Fill(invoiceDetailsData);
            }

            return invoiceDetailsData;
        }

        private void CalculateAverageCost()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow) continue;

                long itemId = Convert.ToInt64(row.Cells["IDClass"].Value);
                DataTable invoiceDetailsData = GetInvoiceDetailsData(itemId);

                var itemDetails = invoiceDetailsData.AsEnumerable();

                if (itemDetails.Any())
                {
                    decimal totalCost = itemDetails.Sum(r => r.Field<decimal>("Quantity") * r.Field<decimal>("TotalAmou"));
                    decimal totalQuantity = itemDetails.Sum(r => r.Field<decimal>("Quantity"));

                    if (totalQuantity != 0)
                    {
                        decimal averageCost = totalCost / totalQuantity;
                        row.Cells["سعر التكلفه"].Value = averageCost.ToString("0.##");
                    }
                    else
                    {
                        row.Cells["سعر التكلفه"].Value = "0"; // أو أي قيمة تعبر عن عدم توفر بيانات
                    }
                }
                else
                {
                    row.Cells["سعر التكلفه"].Value = "0"; // أو أي قيمة تعبر عن عدم توفر بيانات
                }
            }
        }

        private void DisplayAverageCost()
        {
            if (!dataGridView1.Columns.Contains("سعر التكلفه"))
            {
                dataGridView1.Columns.Add("سعر التكلفة", "سعر التكلفة");
            }
            
        }

      
        private void guna2Button6_Click(object sender, EventArgs e)
        {
            CalculateAverageCost();
        }

        private void guna2Button5_Click_1(object sender, EventArgs e)
        {
           
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
    }
    }


