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
    public partial class مردود_المبيعات : Form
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

        public مردود_المبيعات(string userID, string username, int yearNumber)

        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة فواتير مردود المبيعات - مستخدم النظام   " + username;
        }

        private void مردود_المبيعات_Load(object sender, EventArgs e)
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
           
          

        }
        private void AddTotalRow(DataTable dataTable)
        {
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لإضافة صف الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // التأكد من عدم وجود صف إجماليات مكرر وحذفه إذا وجد
            DataRow existingTotalRow = dataTable.AsEnumerable().FirstOrDefault(row => row["اسم الصنف"] != null && row["اسم الصنف"].ToString() == "الإجمالي");
            if (existingTotalRow != null)
            {
                dataTable.Rows.Remove(existingTotalRow);
            }

            // حساب الإجماليات
            decimal totalUnitPrice = 0;
            decimal totalAmount = 0;
            decimal totalDiscount = 0;
            decimal totalAfterDiscount = 0;

            foreach (DataRow row in dataTable.Rows)
            {
                totalUnitPrice += row["سعر الوحدة"] != DBNull.Value ? row.Field<decimal?>("سعر الوحدة") ?? 0 : 0;
                totalAmount += row["اجمالي السعر"] != DBNull.Value ? row.Field<decimal?>("اجمالي السعر") ?? 0 : 0;
                totalDiscount += row["مبلغ الخصم"] != DBNull.Value ? row.Field<decimal?>("مبلغ الخصم") ?? 0 : 0;
                totalAfterDiscount += row["الاجمالي بعد الخصم"] != DBNull.Value ? row.Field<decimal?>("الاجمالي بعد الخصم") ?? 0 : 0;
            }

            // إنشاء صف الإجماليات
            DataRow totalRow = dataTable.NewRow();
            totalRow["اسم الصنف"] = "الإجمالي";
            totalRow["سعر الوحدة"] = totalUnitPrice;
            totalRow["اجمالي السعر"] = totalAmount;
            totalRow["مبلغ الخصم"] = totalDiscount;
            totalRow["الاجمالي بعد الخصم"] = totalAfterDiscount;
            guna2TextBox2.Text = totalAmount.ToString();
            guna2TextBox3.Text = totalDiscount.ToString();
            guna2TextBox1.Text = totalAfterDiscount.ToString();
            // إضافة صف الإجماليات إلى DataTable
            dataTable.Rows.Add(totalRow);

            // تخصيص الألوان لتمييز صف الإجماليات
            dataGridView1.DataSource = dataTable;
            foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
            {
                if (gridViewRow.Cells["اسم الصنف"].Value != null && gridViewRow.Cells["اسم الصنف"].Value.ToString() == "الإجمالي")
                {
                    gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                    gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                }
            }
        }



        private void FetchInvoiceDetails()
        {
            string invoiceNumber = textBox10.Text; // افترض أن اسم TextBox هو guna2TextBoxInvoiceNumber

            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                MessageBox.Show("الرجاء إدخال رقم الفاتورة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DataTable invoiceDetails = new DataTable();
            invoiceDetails.Columns.Add("رقم الصنف", typeof(long));
            invoiceDetails.Columns.Add("اسم الصنف", typeof(string));
            invoiceDetails.Columns.Add("الوحده", typeof(string));          
            invoiceDetails.Columns.Add("سعر الوحدة", typeof(decimal));
            invoiceDetails.Columns.Add("الكميه", typeof(decimal));
            invoiceDetails.Columns.Add("اجمالي السعر", typeof(decimal));
            invoiceDetails.Columns.Add("مبلغ الخصم", typeof(decimal));
            invoiceDetails.Columns.Add("الاجمالي بعد الخصم", typeof(decimal));
           

            try
            {
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    string query = @"
                SELECT 
                   
                    B.Amount AS [المبلغ], 
                    B.AmID AS [رقم العملة], 
                    K.ClassName AS [اسم الصنف],
                    K.Unit AS [الوحده],
                    BD1.IDClass AS [رقم الصنف],
                    BD1.Quantity AS [الكميه],
                    BD1.UnitPrice AS [سعر الوحدة],
                    BD1.TotalAmou AS [اجمالي السعر],
                    BD1.FreeQuantity AS [مبلغ الخصم],
                  
                    BD1.DiscountAmount AS [الاجمالي بعد الخصم]
                FROM 
                    BILL B
                    LEFT JOIN BILLDETAL1 BD1 ON B.BID = BD1.BID
                    LEFT JOIN CATOGRAY K ON BD1.IDClass = K.IDClass
                   
                WHERE 
                    B.BID = @BID";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@BID", invoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows)
                            {
                                while (reader.Read())
                                {
                                    invoiceDetails.Rows.Add(
                                        reader["رقم الصنف"],
                                        reader["اسم الصنف"],
                                        reader["الوحده"],
                                        reader["سعر الوحدة"],
                                        reader["الكميه"],
                                        reader["اجمالي السعر"],
                                        reader["مبلغ الخصم"],
                                        reader["الاجمالي بعد الخصم"]
                                     
                                    );
                                  
                                }
                            }
                            else
                            {
                                MessageBox.Show("لم يتم العثور على الفاتورة المطلوبة.", "معلومات", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                        }
                    }
                }

                // عرض البيانات في DataGridView أو أي عنصر واجهة مستخدم آخر
                dataGridView1.DataSource = invoiceDetails; // افترض أن لديك DataGridView لعرض البيانات
            
                // تحديث TextBoxes بناءً على القيم المسترجعة

            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء استرجاع بيانات الفاتورة: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            FetchInvoiceDetails();
           
                try
                {
                    // افترض أن لديك DataTable يحتوي على البيانات في DataGridView
                    DataTable invoiceDetails = dataGridView1.DataSource as DataTable;

                    if (invoiceDetails != null)
                    {
                        // إضافة صف الإجماليات
                        AddTotalRow(invoiceDetails);
                    }
                    else
                    {
                        MessageBox.Show("لا توجد بيانات لإضافة صف الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ أثناء حساب الإجماليات: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            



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
               
            }
            else
            {
                MessageBox.Show("يرجى تحديد البيانات اولا ليتم حذفها ");
            }
            try
            {
                // افترض أن لديك DataTable يحتوي على البيانات في DataGridView
                DataTable invoiceDetails = dataGridView1.DataSource as DataTable;

                if (invoiceDetails != null)
                {
                    // إضافة صف الإجماليات
                    AddTotalRow(invoiceDetails);
                }
                else
                {
                    MessageBox.Show("لا توجد بيانات لإضافة صف الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء حساب الإجماليات: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }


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
        private void SaveInvoiceDetails()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["رقم الصنف"].Value?.ToString();
                decimal quantity, unitPrice, totalWithoutDiscount, discountAmount, finalTotal;

                if (!decimal.TryParse(row.Cells["الكميه"].Value?.ToString(), out quantity)) quantity = 0;
                if (!decimal.TryParse(row.Cells["سعر الوحدة"].Value?.ToString(), out unitPrice)) unitPrice = 0;
                if (!decimal.TryParse(row.Cells["اجمالي السعر"].Value?.ToString(), out totalWithoutDiscount)) totalWithoutDiscount = 0;
                if (!decimal.TryParse(row.Cells["مبلغ الخصم"].Value?.ToString(), out discountAmount)) discountAmount = 0;
                if (!decimal.TryParse(row.Cells["الاجمالي بعد الخصم"].Value?.ToString(), out finalTotal)) finalTotal = 0;

                if (string.IsNullOrWhiteSpace(idClass))
                {
                    return;
                }

                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "INSERT INTO BILLDETAL1 (BID, IDClass, Quantity, UnitPrice, TotalAmou, FreeQuantity, DiscountRatio, DiscountAmount) VALUES (@BID, @IDClass, @Quantity, @UnitPrice, @TotalAmou, @FreeQuantity, NULL, @DiscountAmount)";

                SqlCommand command = new SqlCommand(query, connection);

                command.Parameters.AddWithValue("@BID", !string.IsNullOrWhiteSpace(guna2TextBox4.Text) ? (object)long.Parse(guna2TextBox4.Text) : DBNull.Value);
                command.Parameters.AddWithValue("@IDClass", long.Parse(idClass));
                command.Parameters.AddWithValue("@Quantity", quantity);
                command.Parameters.AddWithValue("@UnitPrice", unitPrice);
                command.Parameters.AddWithValue("@TotalAmou", totalWithoutDiscount);
                command.Parameters.AddWithValue("@FreeQuantity", discountAmount); // Assuming FreeQuantity is always NULL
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
            string biType = $"فاتورة مردود مبيعات  {payType}";
            string biStatut = null; // Assuming BiStatut is tinyint
            string note = $"فاتورة مردود مبيعات {payType} رقم {textBox10.Text} ل  {comboBox2.Text} ,, {textBox2.Text}"; // Assuming Note is nvarchar(100)
            DateTime datebi = guna2DateTimePicker1.Value; // Assuming Datebi is date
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
                    guna2TextBox4.Text = bid; // عرض رقم الفاتورة في textBox10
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


            string biType = "فاتورة مردود مبيعات "; // افترض أن BType هو nvarchar(50)
            string amount = guna2TextBox2.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = guna2TextBox4.Text; // افترض أن BID هو nvarchar(50)
            string ACNU = "32103002"; // افترض أن رقم الحساب هو nvarchar(50)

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


            string biType = "فاتورة مردود مبيعات "; // افترض أن BType هو nvarchar(50)
            string mount = guna2TextBox3.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = guna2TextBox4.Text; // افترض أن BID هو nvarchar(50)
            string ACNU = "32103004"; // افترض أن رقم الحساب هو nvarchar(50)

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



            string biType = "فاتورة مردود مبيعات "; // افترض أن BType هو nvarchar(50)
            string mount = amount; // افترض أن Amount هو decimal(18, 2)
            string bid = guna2TextBox4.Text; // افترض أن BID هو nvarchar(50)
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

            string biType = "فاتورة مردود مبيعات "; // افترض أن BType هو nvarchar(50)
                                           // افترض أن Amount هو decimal(18, 2)
            string bid = guna2TextBox4.Text; // افترض أن BID هو nvarchar(50)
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

        private void guna2Button4_Click(object sender, EventArgs e)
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

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            // تفريغ جميع TextBox 


            guna2TextBox2.Clear();
            textBox2.Clear();
            guna2TextBox3.Clear();

            // تفريغ جميع ComboBox 


            comboBox2.SelectedIndex = -1;
            comboBox2.Text = string.Empty;


          

            // تفريغ DataGridView 

            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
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
        private void guna2RadioButton2_CheckedChanged(object sender, EventArgs e)
        {
            UpdateComboBox3Stateee();
        }

        private void dataGridView1_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
           
                if (e.ColumnIndex == dataGridView1.Columns["الكميه"].Index ||
                    e.ColumnIndex == dataGridView1.Columns["سعر الوحدة"].Index ||
                    e.ColumnIndex == dataGridView1.Columns["مبلغ الخصم"].Index)
                {
                    // إعادة حساب الإجماليات عند تغيير القيم في الأعمدة المعنية
                    DataTable invoiceDetails = dataGridView1.DataSource as DataTable;
                    if (invoiceDetails != null)
                    {
                        // حساب الإجماليات
                        foreach (DataRow row in invoiceDetails.Rows)
                        {
                            decimal quantity = row.Field<decimal?>("الكميه") ?? 0;
                            decimal unitPrice = row.Field<decimal?>("سعر الوحدة") ?? 0;
                            decimal discount = row.Field<decimal?>("مبلغ الخصم") ?? 0;

                            row["اجمالي السعر"] = quantity * unitPrice;
                            row["الاجمالي بعد الخصم"] = (quantity * unitPrice) - discount;
                        }

                        // إضافة صف الإجماليات
                        AddTotalRow(invoiceDetails);
                    }
                }
            


        }

    }
}
