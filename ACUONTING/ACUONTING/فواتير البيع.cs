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
    public partial class فواتير_البيع : Form
    {
        private string amount;
        private decimal amounttt;
        private decimal amounttt1;
        private decimal cost = 0m;
        private decimal costtotalam = 0m;

        private decimal amo;
        private decimal amo1;
        private string resultt;
        private string userID;
        private string username;
        private string m;
        private int yearNumber;
        private string manualText = "";
        private string paytype;
        private PrintDocument printDocument = new PrintDocument();
        private PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
        private DataTable itemsDataTable;
        private object totalAmount;
        private object totalDiscountAmount;
        private int currentInvoiceIndex = -1;
        private List<(string InvoiceNumber, int BiStatut, string PyType ,string amid)> invoiceNumbers = new List<(string, int, string,string)>();
        private List<(string InvoiceNumber, int BiStatut, string PyType, string amid)> invoiceNumbers1 = new List<(string, int, string, string)>();
        private string Amid;
        private string connectionString;

        public فواتير_البيع(string userID, string username, int yearNumber, string m)
        {
           
            InitializeComponent();
            //this.amount = amount;
            this.userID = userID;
            this.username = username;
            this.m = m;
            this.yearNumber = yearNumber;
            if (m == "فاتوره بيع")
            {
                this.Text = "قائمة فواتير البيع - مستخدم النظام   " + username;
            }
            else
            {
                this.Text = "قائمة فواتير الشراء - مستخدم النظام   " + username;
            }
        }
        private void selectamount()
        {
            // تحويل النص إلى قيمة عددية للمقارنة
            if (Convert.ToDecimal(guna2TextBox3.Text) == 0)
            {
                amount = guna2TextBox11.Text;
            }
            else
            {
                amount = guna2TextBox1.Text;
                AmountRat();
                SomeMethoddescou();
            }
        }
        private void upselectamount()
        {
            // تحويل النص إلى قيمة عددية للمقارنة
            if (Convert.ToDecimal(guna2TextBox3.Text) == 0)
            {
                amount = guna2TextBox11.Text;
            }
            else
            {
                amount = guna2TextBox1.Text;
                upAmountRat();
            }
        }
        private void ShawNam()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();
            if (m == "فاتوره بيع")
            {
               
                try
                {
                    db.conn.Open();
                    string BoxSql = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='عميل'";
                    using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                    {

                        using (SqlDataReader BoxReader1 = command.ExecuteReader())
                        {
                            acc.Load(BoxReader1);
                        }
                    }
                    comboBox2.DataSource = acc;
                    comboBox2.DisplayMember = "AcName";
                    comboBox2.ValueMember = "AcNu";
                    AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                    foreach (DataRow row in acc.Rows)
                    {
                        catCollection.Add(row["AcName"].ToString());
                    }

                    comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    comboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                    comboBox2.AutoCompleteCustomSource = catCollection;
                    comboBox2.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
                finally
                {
                    db.conn.Close();
                }
               
            }
            else
            {
                try
                {
                    db.conn.Open();
                    string BoxSql = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='مورد'";
                    using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                    {

                        using (SqlDataReader BoxReader1 = command.ExecuteReader())
                        {
                            acc.Load(BoxReader1);
                        }
                    }
                    comboBox2.DataSource = acc;
                    comboBox2.DisplayMember = "AcName";
                    comboBox2.ValueMember = "AcNu";
                    AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                    foreach (DataRow row in acc.Rows)
                    {
                        catCollection.Add(row["AcName"].ToString());
                    }

                    comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    comboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                    comboBox2.AutoCompleteCustomSource = catCollection;
                    comboBox2.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
                finally
                {
                    db.conn.Close();
                }
            }
        }
        private void ShawNamBo()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='صندوق'";
                using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                {

                    using (SqlDataReader BoxReader1 = command.ExecuteReader())
                    {
                        acc.Load(BoxReader1);
                    }
                }
                comboBox3.DataSource = acc;
                comboBox3.DisplayMember = "AcName";
                comboBox3.ValueMember = "AcNu";
                AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in acc.Rows)
                {
                    catCollection.Add(row["AcName"].ToString());
                }

                comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox3.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox3.AutoCompleteCustomSource = catCollection;
                comboBox3.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }
        }
        private void ShawAmal()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT AmID, Name FROM AMLA";
                using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                {

                    using (SqlDataReader BoxReader1 = command.ExecuteReader())
                    {
                        acc.Load(BoxReader1);
                    }
                }
              
                guna2ComboBox2.DataSource = acc;
                guna2ComboBox2.DisplayMember = "Name";
                guna2ComboBox2.ValueMember = "AmID";
                AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in acc.Rows)
                {
                    catCollection.Add(row["Name"].ToString());
                }

                guna2ComboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                guna2ComboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                guna2ComboBox2.AutoCompleteCustomSource = catCollection;
                guna2ComboBox2.SelectedIndex = 0;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }
        }

        private void SaveBillDetails()
        {

           

            // Assuming BiType is nvarchar(50)
            string mount = guna2TextBox11.Text; // Assuming Amount is decimal(18, 2)
            string payType ; 
            if(guna2RadioButton1.Checked)
            {
                payType = "نقد";
            }
            else
            {
                payType = "آجل";
            }
            string biType = $"{m} {payType}";
           
          
            string note = $"{m} {payType} ل {comboBox2.Text} // {textBox2.Text} ";// Assuming Note is nvarchar(100)
            DateTime datebi = DateTime.Now; // Assuming Datebi is date
            DateTime dateAdd = DateTime.Now; // Assuming DateAdd is date
            DateTime? dateModify = null; // Assuming DateModify is date
            string idUserAdd = userID; // Assuming IDUserAdd is int
            // Assuming IDUserModify is int
           // Assuming YerDate is bigint
            string amId = guna2ComboBox2.SelectedValue?.ToString(); // Assuming AmID is bigint

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "INSERT INTO BILL (BiType, Amount, PayType, BiStatut, note, Datebi, DateAdd, DateModify, IDuserAdd, IDuserModify, YerDate, AmID) OUTPUT INSERTED.BID VALUES (@BiType, @Amount, @PayType, 1, @note, @Datebi, @DateAdd, NULL, @IDuserAdd,NULL, @YerDate, @AmID)";

            SqlCommand command = new SqlCommand(query, connection);

            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@BiType", biType);
            command.Parameters.AddWithValue("@Amount", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
            command.Parameters.AddWithValue("@PayType", payType);          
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
            string ACNU  ;
            string S;
            if (m == "فاتوره بيع")
            {
                string A = "41101001";
                ACNU = A;
                string s2 = "2";
                S = s2;
            }
            else
            {
                string A = "1105";
                ACNU = A;
                string s2 = "1";
                S = s2;
            }      
            string biType = $"{m}"; // افترض أن BType هو nvarchar(50)
            string amount = guna2TextBox11.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
            // افترض أن رقم الحساب هو nvarchar(50)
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
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNU", ACNU);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(amount) ? (object)decimal.Parse(amount) : DBNull.Value);
                        command.Parameters.AddWithValue("@TRTYPE",S);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox2.Text) ? (object)decimal.Parse(guna2TextBox2.Text) : DBNull.Value);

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

            string a = guna2TextBox3.Text;
            string b = guna2TextBox5.Text;
            
            if (decimal.TryParse(a, out decimal valueA) && decimal.TryParse(b, out decimal valueB))
            {
                decimal result = valueA * valueB;
                resultt = result.ToString(); // عرض النتيجة بدون أرقام بعد الفاصلة العشرية
            }

            string ACNU;
            string S;
            if (m == "فاتوره بيع")
            {
                string A = "32103004";
                ACNU = A;
                string s2 = "1";
                S = s2;
            }
            else
            {
                string A = "41101002";
                ACNU = A;
                string s2 = "2";
                S = s2;
            }
            string biType = $"{m}"; // افترض أن BType هو nvarchar(50)
            string mount = guna2TextBox3.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
           // افترض أن رقم الحساب هو nvarchar(50)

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
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNU", ACNU);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
                        command.Parameters.AddWithValue("@TRTYPE", S);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(resultt) ? (object)decimal.Parse(resultt) : DBNull.Value);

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


           
            string S;
            if (m == "فاتوره بيع")
            {
               
                string s2 = "1";
                S = s2;
            }
            else
            {
                
                string s2 = "2";
                S = s2;
            }
            string biType = $"{m}"; // افترض أن BType هو nvarchar(50)
            string mount =amount; // افترض أن Amount هو decimal(18, 2)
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
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNU", accountNumber);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(guna2TextBox1.Text) ? (object)decimal.Parse(guna2TextBox1.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@TRTYPE", S);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox6.Text) ? (object)decimal.Parse(guna2TextBox6.Text) : DBNull.Value);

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
            string S;
            if (m == "فاتوره بيع")
            {

                string s2 = "1";
                S = s2;
            }
            else
            {

                string s2 = "2";
                S = s2;
            }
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

            string biType = $"{m}";// افترض أن BType هو nvarchar(50)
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
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNU", accountNumber);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(guna2TextBox1.Text) ? (object)decimal.Parse(guna2TextBox1.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@TRTYPE", S);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox6.Text) ? (object)decimal.Parse(guna2TextBox6.Text) : DBNull.Value);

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

        private void costofsill()
        {
            

            try
            {
                if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
                {
                    if (!decimal.TryParse(guna2TextBox9.Text, out cost))
                    {
                        MessageBox.Show("الرجاء إدخال قيمة صحيحة في مربع النص.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    costtotalam = 0m;
                }
                else
                {
                    if (!decimal.TryParse(guna2TextBox5.Text, out decimal costsarf) || !decimal.TryParse(guna2TextBox9.Text, out decimal costtota))
                    {
                        MessageBox.Show("الرجاء إدخال قيم صحيحة في مربعات النص.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    cost = costtota / costsarf;
                    costtotalam = costtota;
                }

                // افترض أن هذا هو اسم الحساب المختار من comboBox2
                string biType = $"{m}"; // افترض أن BType هو nvarchar(50)
                string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
                string accountNumber = "32103001"; // سيتم جلب رقم الحساب بناءً على اسم الحساب

                CON_1 dbConnection = new CON_1();

                using (SqlConnection connection = dbConnection.connect())
                {
                    try
                    {
                        // إدخال البيانات في جدول BILLDETAILS
                        string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount, TRTYPE, SarfPrice, AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont, @TRTYPE, @SarfPrice, @AmoFor)";
                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            command.Parameters.AddWithValue("@BID", bid);
                            command.Parameters.AddWithValue("@AcNu", accountNumber ?? (object)DBNull.Value);
                            command.Parameters.AddWithValue("@BType", biType);
                            command.Parameters.AddWithValue("@Amuont", cost != 0m ? (object)cost : DBNull.Value);
                            command.Parameters.AddWithValue("@TRTYPE", 1);
                            command.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(guna2TextBox5.Text, out decimal sarfPrice) ? (object)sarfPrice : DBNull.Value);
                            command.Parameters.AddWithValue("@AmoFor", costtotalam != 0m ? (object)costtotalam : DBNull.Value);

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
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"حدث خطأ أثناء إدخال البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void costofsillMakh()
        {
            

            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                if (!decimal.TryParse(guna2TextBox9.Text, out cost))
                {
                    MessageBox.Show("الرجاء إدخال قيمة صحيحة في مربع النص.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                costtotalam = 0m;
            }
            else
            {
                if (!decimal.TryParse(guna2TextBox5.Text, out decimal costsarf) || !decimal.TryParse(guna2TextBox9.Text, out decimal costtota))
                {
                    MessageBox.Show("الرجاء إدخال قيم صحيحة في مربعات النص.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                cost = costtota / costsarf;
                costtotalam = costtota;
            }

          
           // افترض أن هذا هو اسم الحساب المختار من comboBox2
         
            string biType = $"{m}"; // افترض أن BType هو nvarchar(50)
            string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
            string accountNumber = "1105"; // سيتم جلب رقم الحساب بناءً على اسم الحساب

            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount, TRTYPE, SarfPrice, AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont, @TRTYPE, @SarfPrice, @AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNu", accountNumber ?? (object)DBNull.Value);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", cost != 0m ? (object)cost : DBNull.Value);
                        command.Parameters.AddWithValue("@TRTYPE", 2);
                        command.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(guna2TextBox5.Text, out decimal sarfPrice) ? (object)sarfPrice : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", costtotalam != 0m ? (object)costtotalam : DBNull.Value);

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
        private void UpdateTotalSum()
        {
            decimal totalSum = 0;
            decimal costtotal = 0;
            decimal totalSumoutr = 0;
            decimal totalSumwith = 0;
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                totalSum += Convert.ToDecimal(row.Cells["اجمالي المبلغ"].Value);
                totalSumoutr += Convert.ToDecimal(row.Cells["إجمالي السعر"].Value);
                totalSumwith += Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);
                costtotal += Convert.ToDecimal(row.Cells["اجمالي سعر التكلفه"].Value);

                amounttt = totalSumoutr;
                amounttt1 = totalSum;
                guna2TextBox3.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox11.Text = Math.Round(totalSumoutr, 2).ToString("N2");
                guna2TextBox7.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox1.Text = Math.Round(totalSum, 2).ToString("N2");
                guna2TextBox8.Text = Math.Round(totalSum, 2).ToString("N2");
                guna2TextBox9.Text = Math.Round(costtotal, 2).ToString("N2");
            }



        }
        private void UpdateTotalSum11()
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

                amounttt = totalSumoutr;
                amounttt1 = totalSum;
                guna2TextBox3.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox11.Text = Math.Round(totalSumoutr, 2).ToString("N2");
                guna2TextBox7.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox1.Text = Math.Round(totalSum, 2).ToString("N2");
                guna2TextBox8.Text = Math.Round(totalSum, 2).ToString("N2");
            }



        }

        private void فواتير_البيع_Load(object sender, EventArgs e)
        {
            guna2HtmlLabel16.Text = "فاتوره جديده";
            label1.Text = m;
            if (m == "فاتوره بيع")
            {
                guna2HtmlLabel10.Text = "العميل اسم";

                guna2TextBox11.Clear();
                textBox2.Clear();
                guna2TextBox3.Clear();
                textBox10.Clear();
                guna2TextBox1.Clear();
                // تفريغ جميع ComboBox 

                guna2Button8.Visible = true;
                comboBox2.SelectedIndex = -1;
                comboBox2.Text = string.Empty;


                comboBox5.SelectedIndex = -1;
                comboBox5.Text = string.Empty;

                // تفريغ DataGridView 

                dataGridView1.DataSource = null;
                dataGridView1.Rows.Clear();
                // TODO: This line of code loads data into the 'sAIDALIADataSet1.ACCOUNT' table. You can move, or remove it, as needed.
                // this.aCCOUNTTableAdapter.Fill(this.sAIDALIADataSet1.ACCOUNT);
                // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
                
                guna2RadioButton1.Checked = true;
                ShawAmal();
                ShawNam();
                ShawNamBo();
                // TODO: This line of code loads data into the 'acountSyDataSet.AMLA' table. You can move, or remove it, as needed.
                // this.aMLATableAdapter.Fill(this.acountSyDataSet.AMLA);
                // TODO: This line of code loads data into the 'acountSyDataSet.ACCOUNT' table. You can move, or remove it, as needed.
                // this.aCCOUNTTableAdapter.Fill(this.acountSyDataSet.ACCOUNT);
                itemsDataTable = LoadItemsData();
                InitializeDataGridView();
            }
            else
            {

                ShawAmal();
                guna2HtmlLabel10.Text = "المورد اسم";
                guna2RadioButton1.Checked = true;
                itemsDataTable = LoadItemsData();
                guna2TextBox11.Clear();
                textBox2.Clear();
                guna2TextBox3.Clear();
                textBox10.Clear();
                guna2TextBox1.Clear();
                // تفريغ جميع ComboBox 
                comboBox2.SelectedIndex = -1;
                comboBox2.Text = string.Empty;
                comboBox5.SelectedIndex = -1;
                comboBox5.Text = string.Empty;
                // تفريغ DataGridView 
                dataGridView1.DataSource = null;
                dataGridView1.Rows.Clear();
                ShawNam();
                ShawNamBo();
                DataGridViewInitializer initializer = new DataGridViewInitializer(dataGridView1);
                initializer.Initialize();
            }
            CON_1 db = new CON_1();
            DataTable cat = new DataTable();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT IDClass, ClassName FROM CATOGRAY";
                using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                {

                    using (SqlDataReader BoxReader1 = command.ExecuteReader())
                    {
                        cat.Load(BoxReader1);
                    }
                }
                comboBox5.DataSource = cat;
                comboBox5.DisplayMember = "ClassName";
                comboBox5.ValueMember = "IDClass";
                AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in cat.Rows)
                {
                    catCollection.Add(row["ClassName"].ToString());
                }

                comboBox5.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox5.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox5.AutoCompleteCustomSource = catCollection;
                comboBox5.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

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
        private BindingSource GetItems()
        {
            DataTable items = new DataTable();
            BindingSource bindingSource = new BindingSource();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT IDClass, ClassName FROM CATOGRAY";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataAdapter adapter = new SqlDataAdapter(BoxCmd);
                adapter.Fill(items);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

            bindingSource.DataSource = items;
            return bindingSource;
        }

        private void InitializeDataGridView()
        {
            // عمود رقم الصنف (الكود)
            var barcodeColumn = dataGridView1.Columns.Add("ParcNum", "ParcNum");
            dataGridView1.Columns[barcodeColumn].ReadOnly = true; // السماح بالتعديل

            // عمود رقم الصنف (IDClass) - يتم إضافته بعد العمود الأول
            var idClassColumn = dataGridView1.Columns.Add("رقم الصنف", "رقم الصنف");
            dataGridView1.Columns[idClassColumn].ReadOnly = true; // السماح بالتعديل
            dataGridView1.Columns[idClassColumn].DisplayIndex = 1; // تأكيد العرض بعد العمود الأول

            // عمود "اسم الصنف" من نوع ComboBox
            DataGridViewComboBoxColumn comboBoxColumn = new DataGridViewComboBoxColumn();
            comboBoxColumn.Name = "اسم الصنف";
            comboBoxColumn.HeaderText = "اسم الصنف";
            comboBoxColumn.DataSource = GetItems(); // طريقة لجلب البيانات التي ستظهر في الـ ComboBox
            comboBoxColumn.ValueMember = "ClassName"; // القيمة التي سيتم عرضها في الـ ComboBox
            comboBoxColumn.DisplayMember = "ClassName"; // القيمة التي سيتم عرضها
            comboBoxColumn.ReadOnly = true;
            comboBoxColumn.Width = 180;
            dataGridView1.Columns.Add(comboBoxColumn);

            // إضافة حدث EditingControlShowing لتفعيل AutoComplete
          
            // باقي الأعمدة
            // عمود الوحدة
            var unitColumn = dataGridView1.Columns.Add("الوحدة", "الوحدة");
            dataGridView1.Columns[unitColumn].ReadOnly = true; // منع التعديل

            // عمود الكمية
            var quantityColumn = dataGridView1.Columns.Add("الكمية", "الكمية");
            dataGridView1.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
            dataGridView1.Columns[quantityColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
         
            // عمود سعر الوحدة
            var unitPriceColumn = dataGridView1.Columns.Add("سعر الوحدة", "سعر الوحدة");
            dataGridView1.Columns[unitPriceColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            var selprice = dataGridView1.Columns.Add("سعر البيع", "سعر البيع");
            dataGridView1.Columns[selprice].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[selprice].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[selprice].Visible = false;

            var Taklufapr = dataGridView1.Columns.Add("سعر التكلفه", "سعر التكلفه");
            dataGridView1.Columns[Taklufapr].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[Taklufapr].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[Taklufapr].Visible = false;
          
            var totalpricetaklfa = dataGridView1.Columns.Add("اجمالي سعر التكلفه", "اجمالي سعر التكلفه");
            dataGridView1.Columns[totalpricetaklfa].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalpricetaklfa].DefaultCellStyle.Format = "N2";
            dataGridView1.Columns[totalpricetaklfa].Visible = false;
            // عمود إجمالي السعر بدون خصم
            var totalWithoutDiscountColumn = dataGridView1.Columns.Add("إجمالي السعر", "إجمالي السعر");
            dataGridView1.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود نسبة الخصم
            var discountRatioColumn = dataGridView1.Columns.Add("نسبة الخصم", "نسبة الخصم");
            dataGridView1.Columns[discountRatioColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[discountRatioColumn].Visible = false; // جعل العمود مخفيًا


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

        private void SaveInvoiceDetails1()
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
        private void SaveInvoiceDetails()
        {   
            string unitt = comboBox2.Text;
            string unitg = comboBox3.Text;
            string unith = guna2ComboBox2.Text;
            string unitf = comboBox5.Text;
            bool isValid = true;
            if (string.IsNullOrWhiteSpace(unith))
            {
                guna2ComboBox2.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                guna2ComboBox2.BackColor = Color.White;
            }


            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["رقم الصنف"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal totalWithoutDiscount = Convert.ToDecimal(row.Cells["إجمالي السعر"].Value);
                decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;
                decimal discountAmount = Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);
              
                decimal finalTotal = Convert.ToDecimal(row.Cells["اجمالي المبلغ"].Value);
               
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



        private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (m == "فاتوره بيع")
            {


                if (dataGridView1.Columns[e.ColumnIndex].Name == "الكمية")
                {
                    // Get the values from the edited row
                    DataGridViewRow row = dataGridView1.Rows[e.RowIndex];
                    if (row.Cells["الكمية"].Value != null && row.Cells["رقم الصنف"].Value != null)
                    {
                        // Parse the values
                        if (int.TryParse(row.Cells["الكمية"].Value.ToString(), out int quantitySold) &&
                            int.TryParse(row.Cells["رقم الصنف"].Value.ToString(), out int itemid))
                        {

                            decimal quantityininv = GetCurrentStock(Convert.ToInt64(itemid));
                            if (quantitySold > quantityininv)
                            {
                                MessageBox.Show("لا يوجد كمية كافية لديك فقط " + quantityininv);
                                row.Cells["الكمية"].Value = 1;

                            }

                        }
                    }
                    int rowIndex = dataGridView1.CurrentRow.Index;
                    CalculateRowTotal(rowIndex);
                    CalculateTotals1(rowIndex);
                }
                
            }
            else
            {

                DataGridViewRow row = dataGridView1.Rows[e.RowIndex];
                if (dataGridView1.Columns[e.ColumnIndex].Name == "الكمية" || dataGridView1.Columns[e.ColumnIndex].Name == "سعر الوحدة")
                {
                    // Get the values from the edited row
                    if (row.Cells["الكمية"].Value != null && row.Cells["رقم الصنف"].Value != null)
                    {
                        if (int.TryParse(row.Cells["الكمية"].Value.ToString(), out int quantitySold))
                        {

                           
                            if (quantitySold ==0)
                            {
                                MessageBox.Show("يجب ان تكون الكمية اكثر من الصفر " );
                                row.Cells["الكمية"].Value = 1;

                            }

                        }
                    }
                    int rowIndex = dataGridView1.CurrentRow.Index;
                    CalculateRowTotal1(rowIndex);
                    CalculateTotals1(rowIndex);
                }
                   
                    if (dataGridView1.Columns[e.ColumnIndex].Name == "سعر البيع" || dataGridView1.Columns[e.ColumnIndex].Name == "سعر الوحدة")
                    {
                        
                        if (row.Cells["سعر البيع"].Value != null && row.Cells["سعر الوحدة"].Value != null)
                        {
                        // Parse the values
                        if (decimal.TryParse(row.Cells["سعر البيع"].Value.ToString(), out decimal quantitySold) &&
                            decimal.TryParse(row.Cells["سعر الوحدة"].Value.ToString(), out decimal itemid))
                        {

                            if (quantitySold == 0)
                            {
                                MessageBox.Show("يجب ان تكون سعر البيع اكثر من الصفر ");
                                row.Cells["سعر البيع"].Value = 1;

                            }
                            if (itemid == 0)
                            {
                                MessageBox.Show("يجب ان تكون الكمية اكثر من الصفر ");
                                row.Cells["سعر الوحدة"].Value = 1;

                            }

                        }
                        int rowIndex = dataGridView1.CurrentRow.Index;
                            CalculateRowTotal1(rowIndex);
                            CalculateTotals1(rowIndex);
                        }
                        
                            // Parse the values
                           
                        

                    }
            }
        }
        private void CalculateTotals1(int rowIndex)
        {
            try
            {
                decimal quantity = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["الكمية"].Value);
                decimal unitPrice = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["سعر الوحدة"].Value);
                decimal totalWithoutDiscount = unitPrice * quantity;
                dataGridView1.Rows[rowIndex].Cells["إجمالي السعر"].Value = totalWithoutDiscount;
                dataGridView1.Rows[rowIndex].Cells["مبلغ الخصم"].Value = 0;

                dataGridView1.Rows[rowIndex].Cells["اجمالي المبلغ"].Value = totalWithoutDiscount;

                UpdateTotalSum1();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حساب الإجماليات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void CalculateRowTotal(int rowIndex)
        {
            try
            {
                var row = dataGridView1.Rows[rowIndex];
                if (decimal.TryParse(row.Cells["سعر الوحدة"].Value.ToString(), out decimal unitPrice) &&
                    decimal.TryParse(row.Cells["سعر التكلفه"].Value.ToString(), out decimal costPrice) &&
                    decimal.TryParse(row.Cells["الكمية"].Value.ToString(), out decimal quantity))
                {
                    decimal totalPrice = unitPrice * quantity;
                    decimal totalCostPrice = costPrice * quantity;

                    row.Cells["إجمالي السعر"].Value = totalPrice.ToString("0");
                    row.Cells["اجمالي سعر التكلفه"].Value = totalCostPrice.ToString("0");
                    row.Cells["اجمالي المبلغ"].Value = totalPrice.ToString("0");

                    UpdateTotalSum();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حساب إجمالي الصف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void CalculateRowTotal1(int rowIndex)
        {
            try
            {
                var row = dataGridView1.Rows[rowIndex];
                if (decimal.TryParse(row.Cells["سعر الوحدة"].Value.ToString(), out decimal unitPrice) &&
                    decimal.TryParse(row.Cells["الكمية"].Value.ToString(), out decimal quantity))
                {
                    decimal totalPrice = unitPrice * quantity;

                    row.Cells["إجمالي السعر"].Value = totalPrice.ToString("0");
                    row.Cells["اجمالي المبلغ"].Value = totalPrice.ToString("0");

                    UpdateTotalSum11();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حساب إجمالي الصف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {

        }
        private void UpdateTotalSum1()
        {
            try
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
                amounttt = totalSumoutr;
                amounttt1 = totalSum;

                guna2TextBox3.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox7.Text = Math.Round(totalSumwith, 2).ToString("N2");
                guna2TextBox1.Text = Math.Round(totalSum, 2).ToString("N2");
                guna2TextBox11.Text = Math.Round(totalSum, 2).ToString("N2");
                guna2TextBox8.Text = Math.Round(totalSum, 2).ToString("N2");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء تحديث الإجمالي: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void AddItemToDataGridView2()
        {
            try
            {
                // 1. Get the ID of the item trying to be added
                long itemName = Convert.ToInt64(comboBox5.SelectedValue);
                decimal currentStock = GetCurrentStock(itemName);
                

                // Logic: If stock is 0 or less, stop and show message
                if (currentStock <= 0)
                {
                    MessageBox.Show("الكمية غير متوفرة في الرصيد",
                                    "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return; // STOP HERE
                }
                // ============================================================
                // START: CHECK IF EXISTS
                // ============================================================
                foreach (DataGridViewRow dgvRow in dataGridView1.Rows)
                {
                    // Skip the empty placeholder row if one exists
                    if (dgvRow.IsNewRow) continue;

                    // Check if the cell has a value to avoid errors
                    if (dgvRow.Cells["رقم الصنف"].Value != null)
                    {
                        long existingID = Convert.ToInt64(dgvRow.Cells["رقم الصنف"].Value);

                        if (existingID == itemName)
                        {
                            // OPTION A: Show warning and stop
                            MessageBox.Show("هذا الصنف مضاف مسبقاً في القائمة!", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return; // Exit the function immediately (do not add row)

                            // OPTION B (Alternative): Increase Quantity instead of stopping
                            // dgvRow.Cells["الكمية"].Value = Convert.ToDecimal(dgvRow.Cells["الكمية"].Value) + 1;
                            // CalculateTotals1(dgvRow.Index);
                            // UpdateTotalSum1();
                            // return; 
                        }
                    }
                }


                DataRow[] rows = itemsDataTable.Select($"IDClass = {itemName}");

                if (rows.Length > 0)
                {
                    DataRow row = rows[0];

                    int rowIndex = dataGridView1.Rows.Add();
                    DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];

                    dataGridViewRow.Cells["ParcNum"].Value = row["ParcNum"];
                    dataGridViewRow.Cells["رقم الصنف"].Value = row["IDClass"];
                    dataGridViewRow.Cells["اسم الصنف"].Value = row["ClassName"];
                    dataGridViewRow.Cells["الوحدة"].Value = row["Unit"];
                    // Note: Using ToString() here turns numbers into text. 
                    // Ideally, remove .ToString("0.##") if you want to calculate math later on these cells.
                    dataGridViewRow.Cells["سعر الوحدة"].Value = row["SelPrice"];
                    dataGridViewRow.Cells["سعر التكلفه"].Value = row["purPrice"];
                    dataGridViewRow.Cells["سعر البيع"].Value = row["SelPrice"];
                    dataGridViewRow.Cells["نسبة الخصم"].Value = row["DiscountRatio"];
                    dataGridViewRow.Cells["الكمية"].Value = 1;

              
                CalculateRowTotal(rowIndex);
                CalculateTotals1(rowIndex);
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الصنف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء إضافة الصنف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void AddItemToDataGridView()
        {
            try
            {
                // 1. Get the ID of the item trying to be added
                long itemName = Convert.ToInt64(comboBox5.SelectedValue);
                bool a = true;
                a = CheckIfIdExists(itemName);
                if (!a)
                {
                    addtobalance(itemName);
                }
                foreach (DataGridViewRow dgvRow in dataGridView1.Rows)
                {
                    // Skip the empty placeholder row if one exists
                    if (dgvRow.IsNewRow) continue;

                    // Check if the cell has a value to avoid errors
                    if (dgvRow.Cells["رقم الصنف"].Value != null)
                    {
                        long existingID = Convert.ToInt64(dgvRow.Cells["رقم الصنف"].Value);

                        if (existingID == itemName)
                        {
                            // OPTION A: Show warning and stop
                            MessageBox.Show("هذا الصنف مضاف مسبقاً في القائمة!", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return; // Exit the function immediately (do not add row)

                            // OPTION B (Alternative): Increase Quantity instead of stopping
                            // dgvRow.Cells["الكمية"].Value = Convert.ToDecimal(dgvRow.Cells["الكمية"].Value) + 1;
                            // CalculateTotals1(dgvRow.Index);
                            // UpdateTotalSum1();
                            // return; 
                            
                        }
                    }
                }


                DataRow[] rows = itemsDataTable.Select($"IDClass = {itemName}");

                if (rows.Length > 0)
                {
                    DataRow row = rows[0];

                    int rowIndex = dataGridView1.Rows.Add();
                    DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];

                    dataGridViewRow.Cells["ParcNum"].Value = row["ParcNum"];
                    dataGridViewRow.Cells["رقم الصنف"].Value = row["IDClass"];
                    dataGridViewRow.Cells["اسم الصنف"].Value = row["ClassName"];
                    dataGridViewRow.Cells["الوحدة"].Value = row["Unit"];
                    // Note: Using ToString() here turns numbers into text. 
                    // Ideally, remove .ToString("0.##") if you want to calculate math later on these cells.
                    dataGridViewRow.Cells["سعر الوحدة"].Value = row["purPrice"];
                    dataGridViewRow.Cells["سعر البيع"].Value = row["SelPrice"];
                    dataGridViewRow.Cells["نسبة الخصم"].Value = row["DiscountRatio"];
                    dataGridViewRow.Cells["تاريخ الانتهاء"].Value = row["ExpirationDate"];
                    dataGridViewRow.Cells["الكمية"].Value = 1;

                    CalculateRowTotal1(rowIndex);
                    CalculateTotals1(rowIndex);

                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الصنف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء إضافة الصنف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Method to check quantity in database
        private decimal GetCurrentStock(long itemId)
        {
            decimal stock = 0;
            CON_1 dbConnection = new CON_1();

            // TODO: Update "YourConnectionString" to your actual connection variable
            using (SqlConnection connection = dbConnection.connect())
            {
                try
                {
                    //connection.Open();
                    // Optional: If you have multiple stores, add "AND StoreID = ..."
                    string query = "SELECT Quantity FROM balanceM WHERE IDClass = @id";

                    using (SqlCommand cmd = new SqlCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@id", itemId);

                        object result = cmd.ExecuteScalar();

                        if (result != null && result != DBNull.Value)
                        {
                            stock = Convert.ToDecimal(result);
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Log error or show message if database fails
                    MessageBox.Show("خطأ في الاتصال بقاعدة البيانات: " + ex.Message);
                    return 0; // Return 0 on error so item isn't added
                }
            }

            return stock;
        }
      



        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
          
        }

        private void comboBox5_Enter(object sender, EventArgs e)
        {
            
        }

        private void comboBox5_KeyDown(object sender, KeyEventArgs e)
        {
            
            if (e.KeyCode == Keys.Enter)
            {
                if (m == "فاتوره بيع")
                {
                    AddItemToDataGridView2();

                }
                else
                {
                    AddItemToDataGridView();
                }
                e.Handled = true; // لمنع الصفارة عند الضغط على "Enter"
            }
        }


        private void button3_Click(object sender, EventArgs e)
        {

        }

        private void printDocument1_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
           
            }

            private void printDocument1_EndPrint(object sender, PrintEventArgs e)
        {

        }

        private void printDocument1_BeginPrint(object sender, PrintEventArgs e)
        {

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            comboBox2.Enabled = !checkBox1.Checked;
            comboBox2.BackColor = checkBox1.Checked ? Color.LightGray : Color.White;


        }

        private void checkBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void comboBox2_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (checkBox1.Checked)
            {
                e.Handled = true; // منع الكتابة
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

        private void guna2Button1_Click(object sender, EventArgs e)
        {
         

        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            if(guna2RadioButton1.Checked)
            { paytype = "نقد";
            }
            else
            {
                paytype = "آجل";
            }
            string companyName = string.Empty;
            byte[] photoBytes = null;
            string arabicDesc = string.Empty;
            string englishDesc = string.Empty;
            string phone = string.Empty;
            string fax = string.Empty;

            // استخدام كلاس CON_1 لاتصال قاعدة البيانات
            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                if (connection.State == ConnectionState.Closed)
                {
                    connection.Open();
                }

                string query = "SELECT Name, photo, Disc, Englidhdisc, phone, fax FROM CompanyInform";
                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    SqlDataReader reader = command.ExecuteReader();
                    if (reader.Read())
                    {
                        companyName = reader["Name"].ToString();
                        photoBytes = reader["photo"] as byte[];
                        arabicDesc = reader["Disc"].ToString();
                        englishDesc = reader["Englidhdisc"].ToString();
                        phone = reader["phone"].ToString();
                        fax = reader["fax"].ToString();
                    }
                    reader.Close();
                }
            }

            DataSet ds = new DataSet();
            DataTable dataTable = new DataTable();
            dataTable.Columns.Add("اسم الصنف", typeof(string));
            dataTable.Columns.Add("الوحده", typeof(string));
            dataTable.Columns.Add("الكميه", typeof(decimal));
            dataTable.Columns.Add("سعر الوحده", typeof(decimal));
            dataTable.Columns.Add("الاجمالي", typeof(decimal));
            dataTable.Columns.Add("رقم الفاتوره", typeof(string));
            dataTable.Columns.Add("اسم العميل", typeof(string));
            dataTable.Columns.Add("العمله", typeof(string));
            dataTable.Columns.Add("نوع الفاتوره", typeof(string));
            dataTable.Columns.Add("نوع الدفع", typeof(string));
            dataTable.Columns.Add("اجمالي المبلغ", typeof(decimal));
            dataTable.Columns.Add("مبلغ الخصم", typeof(decimal));
            dataTable.Columns.Add("المبلغ المطلوب", typeof(decimal));
            dataTable.Columns.Add("مستخدم النظام", typeof(string));

            if (m == "فاتوره بيع")
            {
                foreach (DataGridViewRow dgv in dataGridView1.Rows)
                {
                    if (dgv.IsNewRow) continue;
                    dataTable.Rows.Add(
                        dgv.Cells[2].Value ?? DBNull.Value,
                        dgv.Cells[3].Value ?? DBNull.Value,
                        dgv.Cells[4].Value ?? DBNull.Value,
                        dgv.Cells[5].Value ?? DBNull.Value,
                        dgv.Cells[9].Value ?? DBNull.Value,
                       textBox10.Text,
                       comboBox2.Text,
                       guna2ComboBox2.Text,
                       m,
                        paytype,
                        guna2TextBox11.Text,
                        guna2TextBox3.Text,
                         guna2TextBox1.Text,
                          username


                    );
                }
            }
            else
            {
                foreach (DataGridViewRow dgv in dataGridView1.Rows)
                {
                    if (dgv.IsNewRow) continue;
                    dataTable.Rows.Add(
                        dgv.Cells[2].Value ?? DBNull.Value,
                        dgv.Cells[4].Value ?? DBNull.Value,
                        dgv.Cells[7].Value ?? DBNull.Value,
                        dgv.Cells[5].Value ?? DBNull.Value,
                        dgv.Cells[11].Value ?? DBNull.Value,
                       textBox10.Text,
                       comboBox2.Text,
                       guna2ComboBox2.Text,
                       m,
                        paytype,
                        guna2TextBox11.Text,
                        guna2TextBox3.Text,
                         guna2TextBox1.Text,
                          username


                    );
                }
            }


            // تعبئة DataTable بالبيانات من DataGridView
           

            ds.Tables.Add(dataTable);

            // إضافة بيانات الشركة بشكل منفصل في التقرير
            DataTable companyTable = new DataTable();
            companyTable.Columns.Add("اسم الشركة", typeof(string));
            companyTable.Columns.Add("الوصف العربي", typeof(string));
            companyTable.Columns.Add("الوصف الإنجليزي", typeof(string));
            companyTable.Columns.Add("الهاتف", typeof(string));
            companyTable.Columns.Add("الفاكس", typeof(string));
            companyTable.Columns.Add("الصورة", typeof(byte[]));
            companyTable.Rows.Add(companyName, arabicDesc, englishDesc, phone, fax, photoBytes);
            ds.Tables.Add(companyTable);

            ds.WriteXmlSchema("silevoice.xml");
            طباعه_الحركه_اليوميه xm = new طباعه_الحركه_اليوميه();
            CrystalReport5 crm = new CrystalReport5();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();

        }
        private void CalculateDiscountsAndUpdateTotal()
        {
            try
            {
                decimal totalDiscountAmount = 0; // متغير لتجميع ناتج الخصم لكل الصفوف

                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.IsNewRow || row.Cells["سعر الوحدة"].Value == null || row.Cells["الكمية"].Value == null) continue;

                    // استخدام TryParse لفحص القيم والتحويل إلى decimal
                    if (decimal.TryParse(row.Cells["سعر الوحدة"].Value.ToString(), out decimal unitPrice) &&
                        decimal.TryParse(row.Cells["الكمية"].Value.ToString(), out decimal quantity))
                    {
                        decimal discountRatio = 0;
                        if (row.Cells["نسبة الخصم"].Value != null)
                        {
                            decimal.TryParse(row.Cells["نسبة الخصم"].Value.ToString(), out discountRatio);
                        }

                        decimal totalWithoutDiscount = unitPrice * quantity;
                        decimal discountAmount = totalWithoutDiscount * (discountRatio / 100);
                        decimal totalWithDiscount = totalWithoutDiscount - discountAmount;
                        decimal finalTotal = totalWithDiscount;

                        row.Cells["مبلغ الخصم"].Value = discountAmount;
                        row.Cells["اجمالي المبلغ"].Value = finalTotal;

                        totalDiscountAmount += discountAmount; // تجميع مبلغ الخصم
                    }
                }

                UpdateTotalSum();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حساب الخصومات وتحديث الإجمالي: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            CalculateDiscountsAndUpdateTotal();
        }


        private void printPreviewDialog1_Load(object sender, EventArgs e)
        {

        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            comboBox3.Enabled = !checkBox2.Checked;
            comboBox3.BackColor = checkBox2.Checked ? Color.LightGray : Color.White;
        }

        private void checkBox2_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (checkBox2.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            
        }

        private void checkBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void comboBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }
        private void UpdateInvoiceDetails2()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["IDClass"].Value?.ToString();             
                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal takprice = Convert.ToDecimal(row.Cells["سعر التكلفه"].Value);
                DateTime expirationDate;
                if (DateTime.TryParse(row.Cells["تاريخ الانتهاء"].Value?.ToString(), out expirationDate))
                {
                    // تمت عملية التحويل بنجاح، يمكنك الآن استخدام قيمة التاريخ
                }
                else
                {
                    // لم تتم عملية التحويل بنجاح
                    MessageBox.Show("قيمة تاريخ الانتهاء غير صالحة.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                if (string.IsNullOrWhiteSpace(idClass))
                {
                    return;
                }
                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "UPDATE CATOGRAY SET PurPrice = @PurPrice,ExpirationDate = @ExpirationDate,TakPrice = @TakPrice WHERE  IDClass = @IDClass";
                SqlCommand command = new SqlCommand(query, connection);            
                command.Parameters.AddWithValue("@IDClass", long.Parse(idClass));              
                command.Parameters.AddWithValue("@PurPrice", unitPrice);
                command.Parameters.AddWithValue("@TakPrice", takprice);
                command.Parameters.AddWithValue("@ExpirationDate", expirationDate);
                try
                {
                    command.ExecuteNonQuery();
                   
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {
            if(guna2RadioButton1.Checked)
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
                if (m == "فاتوره بيع")
                {
                    SaveInvoiceDetails();
                    SomeMethodToM();
                    SomeMethodToAddAmount();
                    SomeMethodToAddAmount1();
                    costofsillMakh();
                    costofsill();
                    SomeMethodToAcostofsill();
                    SomeMethodMinsMakhzoun();
                }
                else
                {
                    SaveInvoiceDetails1();
                    UpdateInvoiceDetails2();
                    SomeMethodToADDM();
                    SomeMethodToAddAmount1p();
                    SomeMethodToDeductAmount1box();
                }
              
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
                if (m == "فاتوره بيع")
                {
                    SaveInvoiceDetails();
                    SomeMethodToM();
                    SomeMethodToAddAmount1();
                    SomeMethodToDeductAmount();
                    SomeMethodToAcostofsill();
                    SomeMethodMinsMakhzoun();

                }
                else
                {
                    SaveInvoiceDetails1();
                    UpdateInvoiceDetails2();
                    SomeMethodToADDM();
                    SomeMethodToAddAmount1p();
                    SomeMethodToDeductAmount();
                }

                selectamount();
                SillAc();
                AcAcAmil();
                MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
          
        }
        private void amou()
        {
            decimal R;
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
             amo = Convert.ToDecimal(guna2TextBox1.Text);
                amo1 = Convert.ToDecimal(guna2TextBox11.Text);
            }
            else
            {
                amo = Convert.ToDecimal(guna2TextBox6.Text);
                amo1 = Convert.ToDecimal(guna2TextBox8.Text);
            }
        }
        public void SomeMethodToAddAmount()
        {
            amou();


                CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(amo);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodToAddAmount1()
        {
            amou();
            SomeMethodMinsMakhzoun();
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = "ايرادات  المبيعات";
            decimal amount = Convert.ToDecimal(amo1);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethoddescou()
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                CON_1 dbConnection = new CON_1();
                AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

                string accountName = "الخصم المسموح بة";
                decimal amount = Convert.ToDecimal(guna2TextBox3.Text);

                addAmountManager.AddAmount(accountName, amount);
            }
            else
            {
                CON_1 dbConnection = new CON_1();
                AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

                string accountName = "الخصم المسموح بة";
                decimal amount = Convert.ToDecimal(resultt);

                addAmountManager.AddAmount(accountName, amount);
            }

        }
        public void SomeMethodToAddAmount1p()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = "المخزون الرئيسي";
            decimal amount = Convert.ToDecimal(amo1);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodToAcostofsill()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = "تكلفة المبيعات";
            decimal amount = Convert.ToDecimal(guna2TextBox9.Text);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodMinsMakhzoun()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = "المخزون الرئيسي";
            decimal amount = Convert.ToDecimal(guna2TextBox9.Text);

            deductAmountManager.DeductAmount(accountName, amount);


        }
        public void SomeMethodToAddAmount2p()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = comboBox2.Text;
            decimal amount = Convert.ToDecimal(amo);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodToDeductAmount()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox2.Text;
            decimal amount = Convert.ToDecimal(amo);

            deductAmountManager.DeductAmount(accountName, amount);


        }
        public void SomeMethodToDeductAmount1box()
        {
            amou();
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(amo);

            deductAmountManager.DeductAmount(accountName, amount);


        }
      

        private void guna2Button1_Click_1(object sender, EventArgs e)
        {
                }

        private void guna2RadioButton1_CheckedChanged(object sender, EventArgs e)
        {
            if (guna2RadioButton1.Checked)
            {
                comboBox2.Enabled = false; // تعطيل الـ ComboBox3
            }
            else
            {
                comboBox2.Enabled = true; // تمكين الـ ComboBox3
            }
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

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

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
                // Check if there is exactly 1 column
                // count real rows only (ignoring the blank bottom row)
                int realRowCount = 0;
                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (!row.IsNewRow) realRowCount++;
                }

                // If there is exactly 1 real item
                if (realRowCount == 1)
                {
                    // Clear all rows
                    dataGridView1.Rows.Clear();
                }
                else
                {
                    UpdateTotalSum();
                    UpdateTotalSum1();
                }
            }
                else
                {
                    MessageBox.Show("يرجى تحديد البيانات اولا ليتم حذفها ");
                }
            

        }

        private void كشفحسابToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تقارير_الحسابات b = new تقارير_الحسابات(userID, username);
            b.ShowDialog();
        }

        private void سندقبضToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند قبض";
            السندات b = new السندات(userID, username, m);
            b.ShowDialog();
        }

        private void سندصرفToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند صرف";
            السندات b = new السندات(userID, username, m);
            b.ShowDialog();
        }

        private void قيدمزدوجToolStripMenuItem_Click(object sender, EventArgs e)
        {
            القيود_المزدوجه1 h = new القيود_المزدوجه1(userID, username, yearNumber);
            h.ShowDialog();
        }

        private void قيدمفردToolStripMenuItem_Click(object sender, EventArgs e)
        {
            القيود z = new القيود(userID, username);
            z.ShowDialog();
        }

        private void مردودمبيعاتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            مردود_المبيعات z = new مردود_المبيعات(userID, username, yearNumber);
            z.ShowDialog();
        }

        private void فاتورهشراءToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "فاتوره شراء";
            فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber, m);
            z.ShowDialog();
        }

        private void اغلاقالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void اقفالالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تسجيل_الدخول b = new تسجيل_الدخول();
            b.Show();
            this.Hide();
            Form1 j = new Form1(userID, username, yearNumber);
            j.Close();
        }


       



        private void LoadInvoices()
        {
            invoiceNumbers.Clear();
            try
            {
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    string query = @"
                SELECT 
                    B.BID,
                    B.PayType,
                     B.AmID,
                    B.BiStatut
                FROM 
                    BILL B
                WHERE 
                 B.DateAdd=@DateAdd AND B.BiType IN ('فاتوره بيع نقد', 'فاتوره بيع آجل')
                ORDER BY B.DateAdd ASC"; // يمكن تغيير ترتيب الفواتير حسب الحاجة

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@DateAdd", dateTimePicker1.Value.Date);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                invoiceNumbers.Add((reader["BID"].ToString(), Convert.ToInt32(reader["BiStatut"]), reader["PayType"].ToString(), reader["AmID"].ToString()));
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تحميل الفواتير: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void LoadInvoicespr()
        {
            invoiceNumbers1.Clear();

            try
            {
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    string query = @"
                SELECT 
                    B.BID,
                    B.PayType,
                     B.AmID,
                    B.BiStatut
                FROM 
                    BILL B
                WHERE 
                    B.BiType IN ('فاتوره شراء آجل', 'فاتوره شراء نقد')
                ORDER BY B.DateAdd ASC"; // يمكن تغيير ترتيب الفواتير حسب الحاجة

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                invoiceNumbers1.Add((reader["BID"].ToString(), Convert.ToInt32(reader["BiStatut"]), reader["PayType"].ToString(), reader["AmID"].ToString()));
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تحميل الفواتير: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadFirstInvoice()
        {
            if (invoiceNumbers.Count > 0)
            {
                currentInvoiceIndex = 0; // تعيين الفهرس إلى 0 (أول فاتورة) 
                var firstInvoice = invoiceNumbers[currentInvoiceIndex]; 
                FetchInvoiceDetails(firstInvoice.InvoiceNumber); 
                textBox10.Text = firstInvoice.InvoiceNumber;
                Amid = firstInvoice.amid;
                  Amlal();
                if (firstInvoice.BiStatut == 1)
                {
                    guna2TextBox4.Text = "غير مرحل";
                   

                }
                else
                {
                    guna2TextBox4.Text = "مرحل";
                }
               
                if (firstInvoice.PyType == "نقد")
                {
                    guna2RadioButton1.Checked = true;

                }
                else
                {
                    guna2RadioButton2.Checked = true;
                }

            }
        }

        private void FetchInvoiceDetails(string invoiceNumber)
        {
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                MessageBox.Show("الرجاء إدخال رقم الفاتورة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            DataTable invoiceDetails = new DataTable();
            invoiceDetails.Columns.Add("ParcNum", typeof(long));
            invoiceDetails.Columns.Add("رقم الصنف", typeof(long));
            invoiceDetails.Columns.Add("اسم الصنف", typeof(string));
            invoiceDetails.Columns.Add("الوحده", typeof(string));
            invoiceDetails.Columns.Add("سعر الوحدة", typeof(decimal));
            invoiceDetails.Columns.Add("الكمية", typeof(decimal));
            invoiceDetails.Columns.Add("إجمالي السعر", typeof(decimal));
            invoiceDetails.Columns.Add("نسبة الخصم", typeof(decimal));
            invoiceDetails.Columns.Add("مبلغ الخصم", typeof(decimal));
            invoiceDetails.Columns.Add("اجمالي المبلغ", typeof(decimal));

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
                    K.parcNum AS [ParcNum],
                    K.Unit AS [الوحده],
                    BD1.IDClass AS [رقم الصنف],
                    BD1.Quantity AS [الكمية],
                    BD1.UnitPrice AS [سعر الوحدة],
                    BD1.TotalAmou AS [إجمالي السعر],
                    K.DiscountRatio AS [نسبة الخصم],
                    BD1.FreeQuantity AS [مبلغ الخصم],
                    BD1.DiscountAmount AS [اجمالي المبلغ]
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
                                        reader["ParcNum"],
                                        reader["رقم الصنف"],
                                        reader["اسم الصنف"],
                                        reader["الوحده"],
                                        reader["سعر الوحدة"],
                                        reader["الكمية"],
                                        reader["إجمالي السعر"],
                                        reader["نسبة الخصم"],
                                        reader["مبلغ الخصم"],
                                        reader["اجمالي المبلغ"]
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

                dataGridView1.DataSource = invoiceDetails;
                UpdateTotalSum();
            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء استرجاع بيانات الفاتورة: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void guna2ButtonPrevious_Click(object sender, EventArgs e)
        {
            
        }

        private void guna2ButtonNext_Click(object sender, EventArgs e)
        {
           
        }
        private void guna2ButtonLoadInvoices_Click(object sender, EventArgs e)
        {
           
        }
      


        private void guna2Button7_Click(object sender, EventArgs e)
        {

        }

        private void guna2Button6_Click(object sender, EventArgs e)
        {

        }
       

        


        private void guna2Button8_Click(object sender, EventArgs e)
        {
           


        }

        private void guna2Button8_Click_1(object sender, EventArgs e)
        {
            long accid = 0;
            bool isValid = true;
            if (guna2RadioButton1.Checked)
            {
                if (comboBox3.SelectedValue != null)
                {
                    long.TryParse(comboBox3.SelectedValue.ToString(), out accid);
                }

                // CHECK ONLY FOR 0
                if (accid == 0)
                {
                    comboBox3.BackColor = Color.Blue; // Note: Red is usually better for errors
                    isValid = false;
                }
                else
                {
                    comboBox3.BackColor = Color.White;
                }

            }
            else if (guna2RadioButton2.Checked)
            {
                if (comboBox2.SelectedValue != null)
                {
                    long.TryParse(comboBox2.SelectedValue.ToString(), out accid);
                }

                // CHECK ONLY FOR 0
                if (accid == 0)
                {
                    comboBox2.BackColor = Color.Blue; // Note: Red is usually better for errors
                    isValid = false;
                }
                else
                {
                    comboBox2.BackColor = Color.White;
                }

            }
            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Safety Check: Don't try to add rows if columns are missing
            bool isEmpty = false;

            if (dataGridView1.Rows.Count == 0)
            {
                // It is completely empty
                isEmpty = true;
            }
            else if (dataGridView1.Rows.Count == 1 && dataGridView1.Rows[0].IsNewRow)
            {
                // It has 1 row, but it is just the empty placeholder (*)
                isEmpty = true;
            }

            if (isEmpty)
            {
                MessageBox.Show("يرجى إدخال اصناف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (m == "فاتوره بيع")
            {
                    long billid= SaveBill();
                    boxacoont(billid ,accid);
                    sellacoont(billid);
                    inacoont1(billid);
                    inacoont(billid);
                    SaveVendorSaleDetails(dataGridView1, billid);
                    UpdateSoldQuantities();
                textBox10.Text = billid.ToString();
                groupBox1.Enabled = false;
                dataGridView1.Enabled = false;
                guna2Button8.Enabled = false;
                guna2Button5.Enabled = false;
                guna2Button3.Enabled = false;
                guna2Button2.Enabled = true;
                    MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                long billid = SaveBill();
                boxacoont(billid, accid);
                inacoont1(billid);
                SaveVendorSaleDetails(dataGridView1, billid);
                UpdateSoldQuantities();
                Updatesellprice();
                textBox10.Text = billid.ToString();
                groupBox1.Enabled = false;
                dataGridView1.Enabled = false;
                guna2Button8.Enabled = false;
                guna2Button5.Enabled = false;
                guna2Button3.Enabled = false;
                guna2Button2.Enabled = true;
                MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        private bool CheckIfIdExists(long bID)
        {
            CON_1 db = new CON_1();

            string checkIdExistsQuery = "SELECT COUNT(*) FROM balanceM WHERE IDClass = @BID ";
        SqlConnection connection = null;
            try
            {
                connection = db.connect();
                using (SqlCommand command = new SqlCommand(checkIdExistsQuery, connection))
                {
                    command.Parameters.AddWithValue("@BID", bID);
                    int count = Convert.ToInt32(command.ExecuteScalar());
                    return count > 0; // If count > 0, the ID exists
                }
            }
            catch (Exception ex)
            {
                return false;
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        public void UpdateSillprice(long IDClass, decimal costprice, decimal sellprice)
        {
            SqlConnection connection = null;
            try
            {
                // إنشاء اتصال باستخدام الكلاس الخاص بالاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    // تحديث الحقل عن طريق إضافة القيمة الجديدة إلى القيمة الحالية
                    string  query = "UPDATE balanceM SET purPrice = @purPrice ,SelPrice=@SelPrice WHERE IDClass = @IDClass ";
                    string query1 = "UPDATE CATOGRAY SET purPrice = @purPrice ,SelPrice=@SelPrice WHERE IDClass = @IDClass ";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@purPrice", costprice);
                        command.Parameters.AddWithValue("@SelPrice", sellprice);
                        command.Parameters.AddWithValue("@IDClass", IDClass);


                        int rowsAffected = command.ExecuteNonQuery();
                        if (rowsAffected > 0)
                        {
                        }
                        else
                        {
                            MessageBox.Show("No matching records found to update.");
                        }
                    }
                    using (SqlCommand command = new SqlCommand(query1, connection))
                    {
                        command.Parameters.AddWithValue("@purPrice", costprice);
                        command.Parameters.AddWithValue("@SelPrice", sellprice);
                        command.Parameters.AddWithValue("@IDClass", IDClass);


                        int rowsAffected = command.ExecuteNonQuery();
                        if (rowsAffected > 0)
                        {
                        }
                        else
                        {
                            MessageBox.Show("No matching records found to update.");
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating sold quantity: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        public void UpdateSoldQuantity(long IDClass, decimal soldQuantity)
        {
            SqlConnection connection = null;
            try
            {
                // إنشاء اتصال باستخدام الكلاس الخاص بالاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    // تحديث الحقل عن طريق إضافة القيمة الجديدة إلى القيمة الحالية
                    string query = "";
                    if (m == "فاتوره بيع")
                    {
                        query = "UPDATE balanceM SET Quantity = Quantity - @SoldQuantity WHERE IDClass = @IDClass ";
                    }
                    else
                    {
                        query = "UPDATE balanceM SET Quantity = Quantity + @SoldQuantity WHERE IDClass = @IDClass ";
                    }
                        
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@SoldQuantity", soldQuantity);
                        command.Parameters.AddWithValue("@IDClass", IDClass);


                        int rowsAffected = command.ExecuteNonQuery();
                        if (rowsAffected > 0)
                        {
                        }
                        else
                        {
                            MessageBox.Show("No matching records found to update.");
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating sold quantity: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void UpdateSoldQuantities()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                // THIS LINE FIXES IT:
                // If this is the "New Row" (the blank one at the bottom), skip it.
                if (row.IsNewRow) continue;

                // Safety check: Ensure the cell is not null before converting
                if (row.Cells["رقم الصنف"].Value != null)
                {
                    long idclass = Convert.ToInt64(row.Cells["رقم الصنف"].Value); // Use ToInt64 for long
                    decimal soldQuantity = Convert.ToDecimal(row.Cells["الكمية"].Value);

                    UpdateSoldQuantity(idclass, soldQuantity);
                }
            }
        }
        private void Updatesellprice()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                // THIS LINE FIXES IT:
                // If this is the "New Row" (the blank one at the bottom), skip it.
                if (row.IsNewRow) continue;

                // Safety check: Ensure the cell is not null before converting
                if (row.Cells["رقم الصنف"].Value != null)
                {
                    long idclass = Convert.ToInt64(row.Cells["رقم الصنف"].Value); // Use ToInt64 for long
                    decimal costprice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                    decimal soldprice= Convert.ToDecimal(row.Cells["سعر البيع"].Value); 

                    UpdateSillprice(idclass, costprice, soldprice);
                }
            }
        }
        public void SaveVendorSaleDetails(DataGridView dataGridView, long BID)
        {
            SqlConnection connection = null;
            try
            {
                // إنشاء اتصال باستخدام الكلاس الخاص بالاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    foreach (DataGridViewRow row in dataGridView.Rows)
                    {
                        if (row.IsNewRow) continue;

                        // Safety check: Ensure the cell is not null before converting
                        if (row.Cells["رقم الصنف"].Value != null)
                        {

                            string query = @"INSERT INTO BILLDETAL1 (BID, IDClass, Quantity, UnitPrice, TotalAmou, FreeQuantity, DiscountRatio,DiscountAmount) 
                                         VALUES (@BID, @IDClass, @Quantity, @UnitPrice, @TotalAmount, @FreeQuantity, @DiscountRatio,@DiscountAmount)";

                            using (SqlCommand command = new SqlCommand(query, connection))
                            {
                                // تمرير القيم إلى المعلمات
                                command.Parameters.AddWithValue("@BID", BID); // استخدام رقم البيع من التكست بوكس
                                command.Parameters.AddWithValue("@IDClass", Convert.ToInt64(row.Cells["رقم الصنف"].Value));
                                command.Parameters.AddWithValue("@Quantity", Convert.ToDecimal(row.Cells["الكمية"].Value));
                                command.Parameters.AddWithValue("@UnitPrice", Convert.ToDecimal(row.Cells["سعر الوحدة"].Value));
                                command.Parameters.AddWithValue("@TotalAmount", Convert.ToDecimal(row.Cells["اجمالي المبلغ"].Value));
                                command.Parameters.AddWithValue("@FreeQuantity", 0);
                                command.Parameters.AddWithValue("@DiscountRatio", Convert.ToDecimal(row.Cells["نسبة الخصم"].Value));
                                command.Parameters.AddWithValue("@DiscountAmount", Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value));


                                // تنفيذ أمر الإدراج
                                command.ExecuteNonQuery();
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving data: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        private void boxacoont(long billnumber,long acnu)
        {

            long accountNumber = acnu; // سيتم جلب رقم الحساب بناءً على اسم الحساب
            decimal amount;
            amount = decimal.Parse(guna2TextBox1.Text);
            string type = "";
            if(guna2RadioButton1.Checked)
            {
                type = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                type = "آجل";
            }
            int a = 0;
            if(m == "فاتوره بيع")
            {
                a = 1;
            }
            else
            {
                a = 2;
            }
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                   

                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", accountNumber);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", a);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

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
        private void addtobalance(long id)
        {

            
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO balanceM (IDClass, Quantity, purPrice, SelPrice, Trtype)" +
                        "SELECT" +
                        "    IDClass," +
                        "    0," +
                        " purPrice, SelPrice,1 FROM CATOGRAY WHERE IDClass = @id; ";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@id", id);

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
        private void inacoont1(long billnumber)
        {

            // سيتم جلب رقم الحساب بناءً على اسم الحساب
            decimal amount;
            string type = "";
            if (guna2RadioButton1.Checked)
            {
                type = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                type = "آجل";
            }
            int a = 0;
            if (m == "فاتوره بيع")
            {
                a = 2;
                amount = decimal.Parse(guna2TextBox9.Text);
            }
            else
            {
                amount = decimal.Parse(guna2TextBox8.Text);
                a = 1;
            }
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 1105);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", a);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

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

        private void inacoont(long billnumber)
        {

            // سيتم جلب رقم الحساب بناءً على اسم الحساب
            decimal amount;
            amount = decimal.Parse(guna2TextBox9.Text);
            string type = "";
            if (guna2RadioButton1.Checked)
            {
                type = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                type = "آجل";
            }
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 32103001);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 1);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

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

        private void sellacoont(long billnumber)
        {

            
            decimal amount;
            amount = decimal.Parse(guna2TextBox1.Text);
            string type = "";
            if (guna2RadioButton1.Checked)
            {
                type = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                type = "آجل";
            }
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 41101001);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 2);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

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

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            if (guna2HtmlLabel16.Text == "بحث")
            {
                if (currentInvoiceIndex < invoiceNumbers.Count - 1)
                {
                    currentInvoiceIndex++; // زيادة الفهرس الحالي
                    var nextInvoice = invoiceNumbers[currentInvoiceIndex];
                    FetchInvoiceDetails(nextInvoice.InvoiceNumber);
                    textBox10.Text = nextInvoice.InvoiceNumber;
                    Amid = nextInvoice.amid;
                    Amlal();
                    if (nextInvoice.BiStatut == 1)
                    {
                        guna2TextBox4.Text = "غير مرحل";

                    }
                    else
                    {
                        guna2TextBox4.Text = " مرحل";
                    }
                    if (nextInvoice.PyType == "نقد")
                    {
                        guna2RadioButton1.Checked = true;

                    }
                    else
                    {
                        guna2RadioButton2.Checked = true;
                    }

                }
            }
            else
            {
                MessageBox.Show("لا يمكن استعاده اي بيانات العمليه في حاله فاتوره جديده اظغط على بحث ومن ثم اعد المحاوله...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            if (guna2HtmlLabel16.Text == "بحث")
            {
                if (currentInvoiceIndex > 0)
                {
                    currentInvoiceIndex--; // تقليل الفهرس الحالي
                    var previousInvoice = invoiceNumbers[currentInvoiceIndex];
                    FetchInvoiceDetails(previousInvoice.InvoiceNumber);
                    textBox10.Text = previousInvoice.InvoiceNumber;
                    Amid = previousInvoice.amid;
                    Amlal();
                    if (previousInvoice.BiStatut == 1)
                    {
                        guna2TextBox4.Text = "غير مرحل";

                    }
                    else
                    {
                        guna2TextBox4.Text = " مرحل";
                    }
                    if (previousInvoice.PyType == "نقد")
                    {
                        guna2RadioButton1.Checked = true;

                    }
                    else
                    {
                        guna2RadioButton2.Checked = true;
                    }

                }
            }
            else
            {
                MessageBox.Show("لا يمكن استعاده اي بيانات العمليه في حاله فاتوره جديده اظغط على بحث ومن ثم اعد المحاوله...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        private long SaveBill()
        {
            long billnumber = 0;
            string payType="";
            string biType = "";
            if (guna2RadioButton1.Checked)
            {
                payType = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                payType = "آجل";
            }
            if (m == "فاتوره بيع")
            {
                biType = $"فاتوره بيع {payType}";
            }
            else
            {
                biType = $"فاتوره شراء {payType}";
            }
            decimal amount = decimal.Parse(guna2TextBox1.Text);

            
            string note = textBox2.Text;
            
            // Assuming Note is nvarchar(100)
            DateTime datebi = DateTime.Now; // Assuming Datebi is date
            DateTime dateAdd = DateTime.Now; // Assuming DateAdd is date
            DateTime? dateModify = null; // Assuming DateModify is date
            string idUserAdd = userID; // Assuming IDUserAdd is int                                   
                                       // string amId = 2; // Assuming AmID is bigint
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "INSERT INTO BILL (BiType, Amount, PayType, BiStatut, note, Datebi, DateAdd, IDuserAdd, AmID,statue) VALUES (@BiType, @Amount, @PayType, 1, @note, @Datebi, @DateAdd,  @IDuserAdd, @AmID,1);SELECT SCOPE_IDENTITY();";
            long selectedamlaID = Convert.ToInt64(guna2ComboBox2.SelectedValue);
            SqlCommand command = new SqlCommand(query, connection);
            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@BiType", biType);
            command.Parameters.AddWithValue("@Amount", amount);
            command.Parameters.AddWithValue("@PayType", payType);
            command.Parameters.AddWithValue("@note", note);
            command.Parameters.AddWithValue("@Datebi", datebi);
            command.Parameters.AddWithValue("@DateAdd", dateAdd);
            command.Parameters.AddWithValue("@AmID", selectedamlaID);
            // command.Parameters.AddWithValue("@DateModify", dateModify.HasValue ? (object)dateModify.Value : DBNull.Value);
            command.Parameters.AddWithValue("@IDuserAdd", int.Parse(idUserAdd));
            //  command.Parameters.AddWithValue("@YerDate", 2);
            try
            {
                // تنفيذ الاستعلام واستعادة رقم الفاتورة المدخل
                object result = command.ExecuteScalar();
                if (result != null)
                {
                    string bid = result.ToString();
                    billnumber =Convert.ToInt64(bid); // عرض رقم الفاتورة في textBox10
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
            return billnumber;
        }

        private void upSaveBillDetails()
        {
            string invoiceNumber = textBox10.Text;
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                MessageBox.Show("الرجاء إدخال رقم الفاتورة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Assuming BiType is nvarchar(50)
            string mount = guna2TextBox11.Text; // Assuming Amount is decimal(18, 2)
            string payType;
            if (guna2RadioButton1.Checked)
            {
                payType = "نقد";
            }
            else
            {
                payType = "آجل";
            }
            string biType = $"فاتورة بيع {payType}";

            string note = $"فاتورة بيع {payType} ل {comboBox2.Text} ,, {textBox2.Text}"; // Assuming Note is nvarchar(100)
            DateTime datebi = DateTime.Now; // Assuming Datebi is date
           // Assuming DateAdd is date
            DateTime dateModify = DateTime.Now; // Assuming DateModify is date
             // Assuming IDUserAdd is int
                                       // Assuming IDUserModify is int
            string idUserModify = userID;
            // Assuming YerDate is bigint
            string amId = guna2ComboBox2.SelectedValue?.ToString(); // Assuming AmID is bigint

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "UPDATE BILL SET BiType = @BiType, Amount = @Amount, PayType = @PayType, note = @note, DateModify = @DateModify,  IDuserModify = @IDuserModify, YerDate = @YerDate, AmID = @AmID WHERE BID = @BID";

            SqlCommand command = new SqlCommand(query, connection);

            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@BiType", biType);
            command.Parameters.AddWithValue("@Amount", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
            command.Parameters.AddWithValue("@PayType", payType);

            command.Parameters.AddWithValue("@note", note);
           
            command.Parameters.AddWithValue("@DateModify", dateModify);
          
            command.Parameters.AddWithValue("@IDuserModify", int.Parse(idUserModify));
            command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value);
            command.Parameters.AddWithValue("@AmID", !string.IsNullOrWhiteSpace(amId) ? (object)long.Parse(amId) : DBNull.Value);
            command.Parameters.AddWithValue("@BID", invoiceNumber);

            try
            {
                // تنفيذ الاستعلام
                int rowsAffected = command.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("تم تحديث الفاتورة بنجاح.", "معلومات", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الفاتورة لتحديثها.", "معلومات", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private void UpdateInvoiceDetails()
        {
            string unitt = comboBox2.Text;
            string unitg = comboBox3.Text;
            string unith = guna2ComboBox2.Text;
            string unitf = comboBox5.Text;
            bool isValid = true;

            if (string.IsNullOrWhiteSpace(unith))
            {
                guna2ComboBox2.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                guna2ComboBox2.BackColor = Color.White;
            }

            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["رقم الصنف"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal totalWithoutDiscount = Convert.ToDecimal(row.Cells["إجمالي السعر"].Value);
                decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;
                decimal discountAmount = Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value);
                decimal finalTotal = Convert.ToDecimal(row.Cells["اجمالي المبلغ"].Value);

                if (string.IsNullOrWhiteSpace(idClass))
                {
                    return;
                }

                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "UPDATE BILLDETAL1 SET Quantity = @Quantity, UnitPrice = @UnitPrice, TotalAmou = @TotalAmou, FreeQuantity = @FreeQuantity, DiscountRatio = @DiscountRatio, DiscountAmount = @DiscountAmount WHERE BID = @BID AND IDClass = @IDClass";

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
                    MessageBox.Show("تم تحديث الفاتورة بنجاح.", "معلومات", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }
        }

        private void upAmountRat()
        {
            string biType = "فاتورة بيع "; // افترض أن BType هو nvarchar(50)
            string mount = guna2TextBox3.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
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

                    // تحديث البيانات في جدول BILLDETAILS
                    string query = "UPDATE BILLDETAILS SET  AcNu = @AcNu ,BType = @BType,Amuont = @Amuont,SarfPrice =@SarfPrice,AmoFor =@AmoFor WHERE BID = @BID  AND TRTYPE = 1";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNu", ACNU);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(resultt) ? (object)decimal.Parse(resultt) : DBNull.Value);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم تحديث البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم تحديث البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private DataTable GetInvoiceDetailsData(long itemId)
        {
            DataTable invoiceDetailsData = new DataTable();
            string query = @"
        SELECT 
            d.IDClass,
            d.Quantity,
            d.UnitPrice
        FROM 
            BILLDETAL1 d
        JOIN 
            BILL dd ON d.BID = dd.BID
        WHERE 
           (dd.BiType = 'فاتوره شراء نقد' OR dd.BiType = 'فاتوره شراء آجل') AND d.IDClass = @ItemId";
 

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

                long itemId = Convert.ToInt64(row.Cells["رقم الصنف"].Value);
                DataTable invoiceDetailsData = GetInvoiceDetailsData(itemId);

                var itemDetails = invoiceDetailsData.AsEnumerable();

                if (itemDetails.Any())
                {
                    decimal totalCost = itemDetails.Sum(r => r.Field<decimal>("Quantity") * r.Field<decimal>("purPrice"));
                    decimal totalQuantity = itemDetails.Sum(r => r.Field<decimal>("Quantity"));

                    if (totalQuantity != 0)
                    {
                        decimal averageCost = totalCost / totalQuantity;
                        row.Cells["سعر التكلفه"].Value = averageCost.ToString("0.##");
                    }
                    else
                    {
                        row.Cells["سعر التكلفه"].Value = row.Cells["سعر الوحدة"].Value; // يظهر القيمة في خلية سعر الوحدة
                    }
                }
                else
                {
                    row.Cells["سعر التكلفه"].Value = row.Cells["سعر الوحدة"].Value; // يظهر القيمة في خلية سعر الوحدة
                }
            }
        }

        private void upSillAc()
        {
            string biType = "فاتورة بيع "; // افترض أن BType هو nvarchar(50)
            string amount = guna2TextBox11.Text; // افترض أن Amount هو decimal(18, 2)
            string bid = textBox10.Text; // افترض أن BID هو nvarchar(50)
            string ACNU = "41101001"; // افترض أن رقم الحساب هو nvarchar(50)

            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                    if (connection.State == ConnectionState.Closed)
                    {
                        connection.Open();
                    }

                    // تحديث البيانات في جدول BILLDETAILS
                    string query = "UPDATE BILLDETAILS SET  AcNu = @AcNu, BType = @BType, Amuont = @Amuont,SarfPrice =@SarfPrice,AmoFor =@AmoFor WHERE BID = @BID AND TRTYPE = 2";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNu", ACNU);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(amount) ? (object)decimal.Parse(amount) : DBNull.Value);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox10.Text) ? (object)decimal.Parse(guna2TextBox10.Text) : DBNull.Value);
                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم تحديث البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم تحديث البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private void upAcAcAmil()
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

            string biType = "فاتورة بيع "; // افترض أن BType هو nvarchar(50)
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

                    // تحديث البيانات في جدول BILLDETAILS
                    string query = "UPDATE BILLDETAILS SET AcNu = @AcNu,  BType = @BType, Amuont = @Amuont,SarfPrice =@SarfPrice,AmoFor =@AmoFor WHERE BID = @BID  AND TRTYPE = 1";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNu", accountNumber);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox6.Text) ? (object)decimal.Parse(guna2TextBox6.Text) : DBNull.Value);
                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم تحديث البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم تحديث البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private void upAcAc()
        {
            string biType = "فاتورة بيع "; // افترض أن BType هو nvarchar(50)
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

                    // تحديث البيانات في جدول BILLDETAILS
                    string query = "UPDATE BILLDETAILS SET  AcNu = @AcNu, BType = @BType, Amuont = @Amuont,SarfPrice =@SarfPrice,AmoFor =@AmoFor WHERE BID = @BID  AND TRTYPE = 1";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", bid);
                        command.Parameters.AddWithValue("@AcNu", accountNumber);
                        command.Parameters.AddWithValue("@BType", biType);
                        command.Parameters.AddWithValue("@Amuont", !string.IsNullOrWhiteSpace(mount) ? (object)decimal.Parse(mount) : DBNull.Value);
                        command.Parameters.AddWithValue("@SarfPrice", !string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? (object)decimal.Parse(guna2TextBox5.Text) : DBNull.Value);
                        command.Parameters.AddWithValue("@AmoFor", !string.IsNullOrWhiteSpace(guna2TextBox6.Text) ? (object)decimal.Parse(guna2TextBox6.Text) : DBNull.Value);
                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم تحديث البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم تحديث البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                MessageBox.Show($"حدث خطأ أثناء التحديث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void guna2Button6_Click_1(object sender, EventArgs e)
        {

            if (currentInvoiceIndex < invoiceNumbers.Count - 1)
            {
                currentInvoiceIndex++; // زيادة الفهرس الحالي
                var nextInvoice = invoiceNumbers[currentInvoiceIndex];
                FetchInvoiceDetails(nextInvoice.InvoiceNumber);
                textBox10.Text = nextInvoice.InvoiceNumber;
                Amid = nextInvoice.amid;
                Amlal();
                if (nextInvoice.BiStatut == 1)
                {
                    guna2TextBox4.Text = "غير مرحل";

                }
                else
                {
                    guna2TextBox4.Text = " مرحل";
                }
                if (nextInvoice.PyType == "نقد")
                {
                    guna2RadioButton1.Checked = true;

                }
                else
                {
                    guna2RadioButton2.Checked = true;
                }
                
            }
        }
        private void Amla()
        {
            SqlConnection connection = null;
            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                // استرجاع تفاصيل الحساب من جدول AMLA
                string accountQuery = "SELECT SarfSar FROM AMLA WHERE AmID = @id";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@id",guna2ComboBox2.SelectedValue?.ToString());
                SqlDataReader reader = accountCommand.ExecuteReader();
                decimal accountAmount = 0;
                if (reader.Read())
                {
                    if (!reader.IsDBNull(reader.GetOrdinal("SarfSar")))
                    {
                        accountAmount = reader.GetDecimal(reader.GetOrdinal("SarfSar"));
                        guna2TextBox5.Text = accountAmount.ToString();
                        // التحقق من صحة النصوص قبل التحويل
                        if (decimal.TryParse(guna2TextBox11.Text, out decimal value1))
                        {
                            decimal resulttt = value1 * accountAmount;
                            guna2TextBox10.Text = Math.Round(resulttt, 2).ToString("N2");

                            decimal resultt = amounttt / accountAmount;
                            guna2TextBox11.Text = Math.Round(resultt, 2).ToString("N2");


                        }

                    }
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (accountAmount == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول AMLA.");
                }
            }
            catch (Exception ex)
            {
              
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void Amlal()
        {
            SqlConnection connection = null;
            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                // استرجاع تفاصيل الحساب من جدول AMLA
                string accountQuery = "SELECT Name FROM AMLA WHERE AmID = @id";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@id",Amid);
                SqlDataReader reader = accountCommand.ExecuteReader();
                string accountAmount ;
                if (reader.Read())
                {
                    if (!reader.IsDBNull(reader.GetOrdinal("Name")))
                    {
                        accountAmount = reader.GetString(reader.GetOrdinal("Name"));
                        guna2ComboBox2.Text = accountAmount.ToString();
                        // التحقق من صحة النصوص قبل التحويل
                        
                    }
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                
            }
            catch (Exception ex)
            {

            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox10.Text = "0";
                guna2TextBox6.Text = "0";
                guna2TextBox5.Text = "0";
                string c = guna2TextBox3.Text;
                string f = guna2TextBox11.Text;

                if (decimal.TryParse(f, out decimal valueF) && decimal.TryParse(c, out decimal valueC))
                {
                    decimal result = valueF - valueC;
                    guna2TextBox1.Text = result.ToString();
                }


                guna2TextBox11.Text = amounttt.ToString();
                guna2TextBox3.Text = guna2TextBox7.Text;
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر

                string c = guna2TextBox3.Text;
                string f = guna2TextBox11.Text;

                if (decimal.TryParse(f, out decimal valueF) && decimal.TryParse(c, out decimal valueC))
                {
                    decimal result = valueF - valueC;
                    guna2TextBox1.Text = result.ToString();
                }

                if (decimal.TryParse(guna2TextBox7.Text, out decimal value7) &&
      decimal.TryParse(guna2TextBox5.Text, out decimal value5) &&
      decimal.TryParse(guna2TextBox1.Text, out decimal value1))
                {
                    if (value5 != 0) // التأكد من عدم القسمة على الصفر
                    {
                        decimal resultt = value1 * value5;
                        guna2TextBox6.Text = Math.Round(resultt, 2).ToString("N2");

                        decimal result = value7 / value5;
                        guna2TextBox3.Text = Math.Round(result, 2).ToString("N2");  // تحويل الناتج إلى نص
                    }
                }
            }
        }

        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void guna2TextBox8_TextChanged(object sender, EventArgs e)
        {
           

            }

            private void guna2TextBox6_TextChanged(object sender, EventArgs e)
        {

        }
        public void SomeMethodToADDM()
        {             
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;
                string idClass = row.Cells["IDClass"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal finalTotal = Convert.ToDecimal(row.Cells["سعر التكلفه"].Value);
                CON_1 dbConnection = new CON_1();
                Mbalanc addAmountManager = new Mbalanc(dbConnection);
                addAmountManager.AddAmount(idClass, quantity, finalTotal);
            }
        }
        public void SomeMethodToM()
        {
          

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["رقم الصنف"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);                          
                CON_1 dbConnection = new CON_1();
                MbMuns addAmountManager = new MbMuns(dbConnection);
                addAmountManager.AddAmount(idClass, quantity);
            }
        }
        private void guna2TextBox2_TextChanged(object sender, EventArgs e)
        {

           
        }

        private void button5_Click(object sender, EventArgs e)
        {
           
            
                this.Hide();
                فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber, m);
                z.ShowDialog();
                this.Close();
           
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            if (dataGridView1.Rows.Count > 0)
            {
                DialogResult result = MessageBox.Show("لازالت الآن العملية هي " + guna2HtmlLabel16.Text + ". هل تريد الإلغاء؟", "تحذير", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.No)
                {
                    return;
                }
            }

            LoadInvoices();
            LoadFirstInvoice();
            guna2HtmlLabel16.Text = "بحث";
            guna2Button8.Visible = true;
            guna2Button4.Visible = false;
            MessageBox.Show("لاستعادة بيانات فاتورة من خلال الأسهم أو من خلال إدخال رقم الفاتورة...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void guna2HtmlLabel4_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            if (m == "فاتوره بيع")
            {
                guna2HtmlLabel10.Text = "العميل اسم";

                guna2TextBox11.Clear();
                textBox2.Clear();
                guna2TextBox3.Clear();
                textBox10.Clear();
                guna2TextBox1.Clear();
                // تفريغ جميع ComboBox 

                guna2Button8.Visible = false;
                comboBox2.SelectedIndex = -1;
                comboBox2.Text = string.Empty;


                comboBox5.SelectedIndex = -1;
                comboBox5.Text = string.Empty;

                // تفريغ DataGridView 

                dataGridView1.DataSource = null;
                dataGridView1.Rows.Clear();
                // TODO: This line of code loads data into the 'sAIDALIADataSet1.ACCOUNT' table. You can move, or remove it, as needed.
                // this.aCCOUNTTableAdapter.Fill(this.sAIDALIADataSet1.ACCOUNT);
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
            }
            else
            {
                guna2HtmlLabel10.Text = "المورد اسم";
                this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
                guna2RadioButton1.Checked = true;
                itemsDataTable = LoadItemsData();
                guna2Button8.Visible = false;
                guna2TextBox11.Clear();
                textBox2.Clear();
                guna2TextBox3.Clear();
                textBox10.Clear();
                guna2TextBox1.Clear();
                // تفريغ جميع ComboBox 
                comboBox2.SelectedIndex = -1;
                comboBox2.Text = string.Empty;
                comboBox5.SelectedIndex = -1;
                comboBox5.Text = string.Empty;
                // تفريغ DataGridView 
                dataGridView1.DataSource = null;
                dataGridView1.Rows.Clear();
                ShawNam();
                ShawNamBo();
                DataGridViewInitializer initializer = new DataGridViewInitializer(dataGridView1);
                initializer.Initialize();
            }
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

        private void dataGridView1_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
           
                if (dataGridView1.Columns[e.ColumnIndex].Name == "اسم الصنف")
                {
                    var editingControl = dataGridView1.EditingControl as DataGridViewComboBoxEditingControl;
                    if (editingControl != null)
                    {
                        editingControl.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                        editingControl.AutoCompleteSource = AutoCompleteSource.ListItems;
                    }
                }
            


        }

        private void dataGridView1_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {


            if (dataGridView1.CurrentCell.OwningColumn.Name == "اسم الصنف")
            {
                if (e.Control is ComboBox comboBox)
                {
                    comboBox.DropDownStyle = ComboBoxStyle.DropDown;
                    comboBox.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    comboBox.AutoCompleteSource = AutoCompleteSource.ListItems;

                    // إعداد خاصية AutoComplete لتعرض جميع الأصناف التي تحتوي على الأحرف المكتوبة
                    AutoCompleteStringCollection autoCompleteCollection = new AutoCompleteStringCollection();
                    foreach (DataRowView item in comboBox.Items)
                    {
                        autoCompleteCollection.Add(item["ClassName"].ToString());
                    }
                    comboBox.AutoCompleteCustomSource = autoCompleteCollection;
                }





            }
        }
                private void dataGridView1_KeyDown(object sender, KeyEventArgs e)
        {
          
                if (e.KeyCode == Keys.Enter)
                {
                AddItemToDataGridView();
                e.Handled = true; // منع الصوت الافتراضي لمفتاح Enter

                    int columnIndex = dataGridView1.CurrentCell.ColumnIndex;
                    int rowIndex = dataGridView1.CurrentCell.RowIndex + 1; // الانتقال للصف التالي

                    // تحقق من أن الصف التالي موجود
                    if (rowIndex < dataGridView1.Rows.Count)
                    {
                        dataGridView1.CurrentCell = dataGridView1.Rows[rowIndex].Cells[columnIndex];
                    }
                    else
                    {
                        MessageBox.Show("لقد وصلت إلى نهاية الجدول.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
            

        }

        private void dataGridView1_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            MessageBox.Show($"حدث خطأ أثناء تعيين قيمة في الخلية: {e.Exception.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            e.ThrowException = false; // منع إظهار رسالة الخطأ الافتراضية
        }

        private void guna2TextBox1_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
                {
                    guna2TextBox6.Text ="0";

                }
                else
                {
                    guna2TextBox6.Text = Math.Round(Convert.ToDecimal(guna2TextBox1.Text) * Convert.ToDecimal(guna2TextBox5.Text), 2).ToString("0.##");


                }
            }
            catch (Exception ex)
            {

            }
        }

        private void guna2TextBox11_TextChanged(object sender, EventArgs e)
        {

            try
            {
                if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
                {
                    guna2TextBox2.Text = Math.Round(Convert.ToDecimal(guna2TextBox11.Text), 2).ToString("0.##");
                }
                else
                {
                    guna2TextBox2.Text = Math.Round(Convert.ToDecimal(guna2TextBox11.Text) * Convert.ToDecimal(guna2TextBox5.Text), 2).ToString("0.##");
                }
            }
            catch (Exception ex)
            {
                
            }

        }

        private void ComboBox5_Enter_1(object sender, EventArgs e)
        {

        }
    }
}
