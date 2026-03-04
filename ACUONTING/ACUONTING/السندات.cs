using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Drawing.Printing;
using System.IO;

namespace ACUONTING
{
    public partial class السندات : Form
    {
        CON_1 dbconnection = new CON_1();
        private int selectedamlaID;
        private string IDGAID;
        private string userID;
        private string username;

        private string m;
        private long accountnumber;
        private string sandtype;
        private string amountwrite;
        private DateTime selectedDate;
        private int currentPosition = 0;

        public السندات(string userID, string username, string m)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.m = m;

            this.Text = "قائمة سندات الصندوق - مستخدم النظام   " + username;
        }
        private void sendWhatsApp(string phoneNumber, string name, string amount, string sandnumber, string type,string Amla)
        {
            try
            {
                if (string.IsNullOrEmpty(phoneNumber))
                {
                    MessageBox.Show("لا يوجد رقم هاتف حتى نتمكن من الإرسال.");
                    return;
                }

                if (!phoneNumber.StartsWith("+967"))
                {
                    phoneNumber = "+967" + phoneNumber.Trim();
                }

                string message = $"الأخ {name}. نود إشعاركم بأنه تم إضافة مبلغ {amount} {Amla} إلى حسابكم مقابل سند قبض رقم {sandnumber}.وشكرا  مركز ابو حبيب لاجود انواع القات   سوق حسين عبده .";
                string encodedMessage = Uri.EscapeDataString(message);
                string whatsAppUrl = $"https://api.whatsapp.com/send?phone={phoneNumber}&text={encodedMessage}";

                System.Diagnostics.Process.Start(whatsAppUrl);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"خطأ أثناء الإرسال: {ex.Message}");
            }
        }
        public void RetrieveCustomerAndSendMessage()
        {
            string name = comboBox2.Text;
            string amount = textBox1.Text;
            string sandnumber = textBox2.Text;
            string Amla = guna2ComboBox2.Text;
            string type = m;

            try
            {
                string query = "SELECT * FROM ACCOUNT WHERE AcNu = @ACNU";

                // استخدام الكلاس الخاص بكم للاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ACNU", accountnumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // استرجاع رقم الهاتف من قاعدة البيانات
                                string phoneNumber = reader["PhoneN"].ToString();

                                // استدعاء دالة sendWhatsApp لإرسال الرسالة
                                sendWhatsApp(phoneNumber, name, amount, sandnumber, type, Amla);
                            }
                            else
                            {
                                // إظهار رسالة إذا لم يتم العثور على العميل
                                MessageBox.Show("اسم المستخدم غير موجود في قاعدة البيانات.");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // التعامل مع الأخطاء وإظهار رسالة
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}");
            }
        }
        private void sendWhatsApp1(string phoneNumber, string name, string amount, string sandnumber, string type, string Amla)
        {
            try
            {
                if (string.IsNullOrEmpty(phoneNumber))
                {
                    MessageBox.Show("لا يوجد رقم هاتف حتى نتمكن من الإرسال.");
                    return;
                }

                if (!phoneNumber.StartsWith("+967"))
                {
                    phoneNumber = "+967" + phoneNumber.Trim();
                }

                string message = $"الأخ {name}. نود إشعاركم بأنه تم خصم مبلغ {amount} {Amla} من حسابكم مقابل سند صرف رقم {sandnumber}.وشكرا  مركز ابو حبيب لاجود انواع القات    .";
                string encodedMessage = Uri.EscapeDataString(message);
                string whatsAppUrl = $"https://api.whatsapp.com/send?phone={phoneNumber}&text={encodedMessage}";

                System.Diagnostics.Process.Start(whatsAppUrl);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"خطأ أثناء الإرسال: {ex.Message}");
            }
        }
        public void RetrieveCustomerAndSendMessage1()
        {
            string name = comboBox2.Text;
            string amount = textBox1.Text;
            string sandnumber = textBox2.Text;
            string Amla = guna2ComboBox2.Text;
            string type = m;

            try
            {
                string query = "SELECT * FROM ACCOUNT WHERE AcNu = @ACNU";

                // استخدام الكلاس الخاص بكم للاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@ACNU", accountnumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // استرجاع رقم الهاتف من قاعدة البيانات
                                string phoneNumber = reader["PhoneN"].ToString();

                                // استدعاء دالة sendWhatsApp لإرسال الرسالة
                                sendWhatsApp1(phoneNumber, name, amount, sandnumber, type, Amla);
                            }
                            else
                            {
                                // إظهار رسالة إذا لم يتم العثور على العميل
                                MessageBox.Show("اسم المستخدم غير موجود في قاعدة البيانات.");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // التعامل مع الأخطاء وإظهار رسالة
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}");
            }
        }

        public void SomeMethodToAddAmountofcoustomer()
        {
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = comboBox2.Text;
            decimal amount = Convert.ToDecimal(textBox5.Text);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodToAddAmountofbox()
        {
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(textBox5.Text);

            addAmountManager.AddAmount(accountName, amount);


        }
        public void SomeMethodToDeductAmountofcustomer()
        {
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox2.Text;
            decimal amount = Convert.ToDecimal(textBox5.Text);

            deductAmountManager.DeductAmount(accountName, amount);


        }
        public void SomeMethodToDeductAmountofbox()
        {
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(textBox5.Text);

            deductAmountManager.DeductAmount(accountName, amount);


        }
        private long SaveGAID()
        {
            long insertedGidID = -1; // متغير لحفظ رقم القيد المسترجع
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string query = "INSERT INTO SANADAT (SanType, Amount, note,dateadd, dateModify, usaerAdd, userModify,YerDate, AmID, SanadStatut) " +
                               "OUTPUT INSERTED.IDsan VALUES (@SanType, @Amount, @note,@dateadd, NULL, @usaerAdd,NULL,@YerDate, @AmID,1)";

                SqlCommand command = new SqlCommand(query, connection, transaction);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة وأنواع البيانات
                command.Parameters.AddWithValue("@SanType", "سند قبض");
                command.Parameters.AddWithValue("@Amount", decimal.TryParse(textBox1.Text, out decimal amount) ? (object)amount : DBNull.Value);
                command.Parameters.AddWithValue("@note", !string.IsNullOrWhiteSpace(textBox3.Text) ? (object)textBox3.Text : DBNull.Value);
                command.Parameters.AddWithValue("@dateadd", DateTime.Now);
                command.Parameters.AddWithValue("@usaerAdd", int.TryParse(userID, out int userAdd) ? (object)userAdd : DBNull.Value);
                command.Parameters.AddWithValue("@YerDate", 1);
                command.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);



                // تنفيذ الاستعلام واسترجاع رقم القيد بعد الإدخال
                var result = command.ExecuteScalar();

                if (result != null && long.TryParse(result.ToString(), out insertedGidID))
                {
                    textBox2.Text = insertedGidID.ToString();

                }
                else
                {
                    throw new Exception("حدث خطأ في استرجاع رقم القيد.");
                }

                transaction.Commit();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }

            return insertedGidID; // إعادة رقم القيد المسترجع
        }
        private void SaveGAIDDetails1()
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                // استرجاع تفاصيل الحساب من جدول ACOUNT
                string accountQuery = "SELECT AcNu, AcMD FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@AcName", comboBox3.Text);

                SqlDataReader reader = accountCommand.ExecuteReader();

                long accountNumber = 0;
                byte accountType = 0;

                if (reader.Read())
                {
                    accountNumber = reader.GetInt64(reader.GetOrdinal("AcNu"));
                    accountType = reader.GetByte(reader.GetOrdinal("AcMD"));
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (accountNumber == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول ACOUNT.");
                }

                // إغلاق الاتصال بعد القراءة
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }

                // إعادة فتح الاتصال لإدخال البيانات في جدول GAIDDITELS
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string detailsQuery = "INSERT INTO SANDDITEL (IDsan,AcNu,TRTYPE,SarfPrice,AmoFor) VALUES (@IDsan,@AcNu,1,@SarfPrice,@AmoFor)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@IDsan", textBox2.Text);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(textBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(textBox5.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
                SomeMethodToDeductAmountofbox();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء حفظ تفاصيل القيد: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void SaveGAIDDetails11()
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                // استرجاع تفاصيل الحساب من جدول ACOUNT
                string accountQuery = "SELECT AcNu, AcMD FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@AcName", comboBox2.Text);

                SqlDataReader reader = accountCommand.ExecuteReader();

                long accountNumber = 0;
                byte accountType = 0;

                if (reader.Read())
                {
                    accountNumber = reader.GetInt64(reader.GetOrdinal("AcNu"));
                    accountType = reader.GetByte(reader.GetOrdinal("AcMD"));
                    accountnumber = accountNumber;
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (accountNumber == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول ACOUNT.");
                }

                // إغلاق الاتصال بعد القراءة
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }

                // إعادة فتح الاتصال لإدخال البيانات في جدول GAIDDITELS
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string detailsQuery = "INSERT INTO SANDDITEL (IDsan, AcNu, TRTYPE,SarfPrice,AmoFor) VALUES (@IDsan, @AcNu,2,@SarfPrice,@AmoFor)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@IDsan", textBox2.Text);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(textBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(textBox5.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
                SomeMethodToAddAmountofcoustomer();

            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء حفظ تفاصيل القيد: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private long SaveGAID2()
        {
            long insertedGidID = -1; // متغير لحفظ رقم القيد المسترجع
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string query = "INSERT INTO SANADAT (SanType, Amount, note,dateadd, dateModify, usaerAdd, userModify,YerDate, AmID,  SanadStatut) " +
                               "OUTPUT INSERTED.IDsan VALUES (@SanType, @Amount, @note,@dateadd, NULL, @usaerAdd,NULL,@YerDate, @AmID,1)";

                SqlCommand command = new SqlCommand(query, connection, transaction);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة وأنواع البيانات
                command.Parameters.AddWithValue("@SanType", "سند صرف");
                command.Parameters.AddWithValue("@Amount", decimal.TryParse(textBox1.Text, out decimal amount) ? (object)amount : DBNull.Value);
                command.Parameters.AddWithValue("@note", !string.IsNullOrWhiteSpace(textBox3.Text) ? (object)textBox3.Text : DBNull.Value);
                command.Parameters.AddWithValue("@dateadd", DateTime.Now);
                command.Parameters.AddWithValue("@usaerAdd", int.TryParse(userID, out int userAdd) ? (object)userAdd : DBNull.Value);
                command.Parameters.AddWithValue("@YerDate", 1);
                command.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);



                // تنفيذ الاستعلام واسترجاع رقم القيد بعد الإدخال
                var result = command.ExecuteScalar();

                if (result != null && long.TryParse(result.ToString(), out insertedGidID))
                {
                    textBox2.Text = insertedGidID.ToString();

                }
                else
                {
                    throw new Exception("حدث خطأ في استرجاع رقم القيد.");
                }

                transaction.Commit();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }

            return insertedGidID; // إعادة رقم القيد المسترجع
        }
        private void SaveGAIDDetails2()
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                // استرجاع تفاصيل الحساب من جدول ACOUNT
                string accountQuery = "SELECT AcNu, AcMD FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@AcName", comboBox3.Text);

                SqlDataReader reader = accountCommand.ExecuteReader();

                long accountNumber = 0;
                byte accountType = 0;

                if (reader.Read())
                {
                    accountNumber = reader.GetInt64(reader.GetOrdinal("AcNu"));
                    accountType = reader.GetByte(reader.GetOrdinal("AcMD"));
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (accountNumber == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول ACOUNT.");
                }

                // إغلاق الاتصال بعد القراءة
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }

                // إعادة فتح الاتصال لإدخال البيانات في جدول GAIDDITELS
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string detailsQuery = "INSERT INTO SANDDITEL (IDsan, AcNu, TRTYPE,SarfPrice,AmoFor) VALUES (@IDsan, @AcNu,2,@SarfPrice,@AmoFor)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@IDsan", textBox2.Text);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(textBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(textBox5.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
                SomeMethodToAddAmountofbox();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء حفظ تفاصيل القيد: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void SaveGAIDDetails22()
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                // استرجاع تفاصيل الحساب من جدول ACOUNT
                string accountQuery = "SELECT AcNu, AcMD FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@AcName", comboBox2.Text);

                SqlDataReader reader = accountCommand.ExecuteReader();

                long accountNumber = 0;
                byte accountType = 0;

                if (reader.Read())
                {
                    accountNumber = reader.GetInt64(reader.GetOrdinal("AcNu"));
                    accountType = reader.GetByte(reader.GetOrdinal("AcMD"));
                    accountnumber = accountNumber;
                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (accountNumber == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول ACOUNT.");
                }

                // إغلاق الاتصال بعد القراءة
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }

                // إعادة فتح الاتصال لإدخال البيانات في جدول GAIDDITELS
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string detailsQuery = "INSERT INTO SANDDITEL (IDsan, AcNu, TRTYPE,SarfPrice,AmoFor) VALUES (@IDsan, @AcNu,1,@SarfPrice,@AmoFor)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@IDsan", textBox2.Text);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(textBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(textBox5.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
                SomeMethodToDeductAmountofcustomer();

            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء حفظ تفاصيل القيد: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void DisplaySavedData11()
        {

            try
            {
                DataTable displayTable;

                // إنشاء DataTable جديد إذا كان DataGridView فارغًا
                displayTable = new DataTable();
                displayTable.Columns.Add("المبلغ", typeof(decimal));
                displayTable.Columns.Add("العملة", typeof(string));
                displayTable.Columns.Add("رقم الحساب", typeof(string));
                displayTable.Columns.Add("اسم الحساب", typeof(string));
                displayTable.Columns.Add("نوع السند", typeof(string));
                displayTable.Columns.Add("رقم السند", typeof(string));
                displayTable.Columns.Add("البيان", typeof(string));
                displayTable.Columns.Add("تاريخ السند", typeof(DateTime));
                displayTable.Columns.Add("اسم الصندوق", typeof(string));
                displayTable.Columns.Add("اسم المستخدم", typeof(string));

                decimal totalDebit = 0;
                decimal totalCredit = 0;

                // إزالة صف الإجماليات القديم إذا كان موجودًا

                // استخراج البيانات من التكست بوكسات

                decimal debit = string.IsNullOrWhiteSpace(textBox1.Text) ? 0 : Convert.ToDecimal(textBox1.Text);
                string currency = guna2ComboBox2.Text;
                string accountName = comboBox2.Text;
                string journalID = textBox2.Text;

                string note = textBox3.Text;
                DateTime date = DateTime.Now;


                // إضافة البيانات إلى DataTable
                displayTable.Rows.Add(
                    debit,
                      currency,
                      accountnumber,
                    accountName,
                    m,
                    journalID,
                    note,
                    date,
                    comboBox3.Text,
                    username
                );

                dataGridView1.DataSource = displayTable;
            }
            // حساب الإجمالي من البيانات الحالية

            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {
            string unitg = comboBox3.Text;
            string amil = comboBox2.Text;
            string amils = textBox1.Text;
            bool isValid = true;
            if (string.IsNullOrWhiteSpace(amils))
            {
                textBox1.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox1.BackColor = Color.White;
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
            if (string.IsNullOrWhiteSpace(amil))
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
            try
            {
                if (m == "سند قبض")
                {

                    SaveGAID();
                    SaveGAIDDetails1();
                    SaveGAIDDetails11();
                    DisplaySavedData11();
                    RetrieveCustomerAndSendMessage();
                    comboBox2.SelectedIndex = -1;
                    comboBox2.Text = string.Empty;
                    textBox1.Clear();
                    MessageBox.Show("تم الحفظ بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    SaveGAID2();
                    SaveGAIDDetails2();
                    SaveGAIDDetails22();
                    DisplaySavedData11();
                    RetrieveCustomerAndSendMessage1();
                    comboBox2.SelectedIndex = -1;
                    comboBox2.Text = string.Empty;
                    textBox1.Clear();

                    MessageBox.Show("تم الحفظ بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                // حفظ القيد واسترجاع رقم القيد

            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء تنفيذ العملية: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank=5 ";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    string accountName = BoxReader["AcName"].ToString();
                    accountsCollection.Add(accountName);

                    // إضافة الأسماء إلى ComboBox
                    comboBox2.Items.Add(accountName);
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
                string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='صندوق'";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    string accountName = BoxReader["AcName"].ToString();
                    accountsCollection.Add(accountName);

                    // إضافة الأسماء إلى ComboBox
                    comboBox3.Items.Add(accountName);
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
        private void amladatasource()
        {
            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable farmsTable = new DataTable();



                string query = "SELECT AmID, Name FROM AMLA";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        farmsTable.Load(BoxReader);
                    }
                }


                guna2ComboBox2.DataSource = farmsTable;

                guna2ComboBox2.DisplayMember = "Name";
                guna2ComboBox2.ValueMember = "AmID";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in farmsTable.Rows)
                {
                    FarmsCollection.Add(row["Name"].ToString());
                }

                guna2ComboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                guna2ComboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                guna2ComboBox2.AutoCompleteCustomSource = FarmsCollection;
                guna2ComboBox2.SelectedIndex = -1;

            }
            catch (Exception ex)
            {

            }
            finally
            {
                dbconnection.disconnect();
            }
        }
        private void السندات_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'qat_KhadfDataSet.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.qat_KhadfDataSet.AMLA);

            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            if (m == "سند قبض")
            {
                sandtype = ": يقيد الى حساب";
            }
            else
            {
                sandtype = ": يقيد من حساب";
            }

                amladatasource();
            if (guna2ComboBox2.SelectedValue != null)
            {
                try
                {
                    selectedamlaID = Convert.ToInt32(guna2ComboBox2.SelectedValue);

                }
                catch
                {

                }
            }
            if (m == "سند قبض")
            {
                label2.Visible = true;
                label1.Visible = false;
            }
            else
            {
                label2.Visible = false;
                label1.Visible = true;
            }
            ShawNamBo();
            ShawNam();

        }
        private void Amla()
        {
            SqlConnection connection = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                // استرجاع تفاصيل الحساب من جدول AMLA
                string accountQuery = "SELECT SarfSar FROM AMLA WHERE AmID = @AmID";
                SqlCommand accountCommand = new SqlCommand(accountQuery, connection);
                accountCommand.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue);

                SqlDataReader reader = accountCommand.ExecuteReader();

                decimal accountAmount = 0;

                if (reader.Read())
                {
                    if (!reader.IsDBNull(reader.GetOrdinal("SarfSar")))
                    {
                        accountAmount = reader.GetDecimal(reader.GetOrdinal("SarfSar"));
                        textBox4.Text = accountAmount.ToString();

                        // التحقق من صحة النصوص قبل التحويل
                        if (decimal.TryParse(textBox1.Text, out decimal value1))
                        {
                            decimal result = value1 * accountAmount;
                            textBox5.Text = result.ToString();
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
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }


        private void guna2ComboBox2_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void guna2ComboBox2_SelectedValueChanged(object sender, EventArgs e)
        {


        }

        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null)
            {
                try
                {
                    selectedamlaID = Convert.ToInt32(guna2ComboBox2.SelectedValue);

                }
                catch
                {

                }
            }
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                textBox5.Text = textBox1.Text;
                textBox4.Text = "0";
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }

        }
        private string ConvertNumberToWords(int number)
        {
            string[] units = { "", "واحد", "اثنان", "ثلاثة", "أربعة", "خمسة", "ستة", "سبعة", "ثمانية", "تسعة" };
            string[] tens = { "", "عشرة", "عشرون", "ثلاثون", "أربعون", "خمسون", "ستون", "سبعون", "ثمانون", "تسعون" };
            string[] teens = { "عشرة", "أحد عشر", "اثنا عشر", "ثلاثة عشر", "أربعة عشر", "خمسة عشر", "ستة عشر", "سبعة عشر", "ثمانية عشر", "تسعة عشر" };

            if (number == 0)
                return "صفر";

            if (number < 0)
                return "سالب " + ConvertNumberToWords(Math.Abs(number));

            string words = "";

            if (number / 1000000 > 0)
            {
                words += ConvertNumberToWords(number / 1000000) + " مليون ";
                number %= 1000000;
            }

            if (number / 1000 > 0)
            {
                words += ConvertNumberToWords(number / 1000) + " ألف ";
                number %= 1000;
            }

            if (number / 100 > 0)
            {
                words += ConvertNumberToWords(number / 100) + " مائة ";
                number %= 100;
            }

            if (number > 0)
            {
                if (words != "")
                    words += "و";

                if (number < 10)
                    words += units[number];
                else if (number < 20)
                    words += teens[number - 10];
                else
                {
                    words += tens[number / 10];
                    if ((number % 10) > 0)
                        words += " و" + units[number % 10];
                }
            }

            return words.Trim();
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            
                try
                {
                    int number = int.Parse(textBox1.Text); // فرضًا أن هناك TextBox باسم txtNumber
                    string words = ConvertNumberToWords(number);
                amountwrite = words; // فرضًا أن هناك Label باسم lblResult
                }
                catch (FormatException)
                {
                    MessageBox.Show("الرجاء إدخال رقم صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            dataTable.Columns.Add("المبلغ", typeof(decimal));
            dataTable.Columns.Add("العملة", typeof(string));
            dataTable.Columns.Add("رقم الحساب", typeof(string));
            dataTable.Columns.Add("اسم الحساب", typeof(string));
            dataTable.Columns.Add("نوع السند", typeof(string));
            dataTable.Columns.Add("رقم السند", typeof(string));
            dataTable.Columns.Add("البيان", typeof(string));          
            dataTable.Columns.Add("تاريخ السند", typeof(DateTime));
            dataTable.Columns.Add("اسم الصندوق", typeof(string));
            dataTable.Columns.Add("اسم المستخدم", typeof(string));
            dataTable.Columns.Add("المبلغ كتابتا", typeof(string));

            dataTable.Columns.Add("نوع السند1", typeof(string));
            dataTable.Columns.Add("مستخدم الطباعه", typeof(string));


            foreach (DataGridViewRow dgv in dataGridView1.Rows)
            {
                if (dgv.IsNewRow) continue;
                dataTable.Rows.Add(
                    dgv.Cells[0].Value ?? DBNull.Value,
                    dgv.Cells[1].Value ?? DBNull.Value,
                    dgv.Cells[2].Value ?? DBNull.Value,
                    dgv.Cells[3].Value ?? DBNull.Value,
                    dgv.Cells[4].Value ?? DBNull.Value,
                     dgv.Cells[5].Value ?? DBNull.Value,
                    dgv.Cells[6].Value ?? DBNull.Value,
                    dgv.Cells[7].Value ?? DBNull.Value,
                    dgv.Cells[8].Value ?? DBNull.Value,
                    dgv.Cells[9].Value ?? DBNull.Value,
                    amountwrite,
                    sandtype,
                        username
                        );

            }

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

            ds.WriteXmlSchema("Sanadatreport.xml");
            طباعه_كشف_حساب xm = new طباعه_كشف_حساب();
            CrystalReport6 crm = new CrystalReport6();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();


        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                textBox5.Text = textBox1.Text;
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }

        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
                // التأكد من كون الإدخال رقمًا أو علامة التأشير العشرية أو زر الحذف
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
                {
                    e.Handled = true;
                }

                // السماح بإدخال علامة التأشير العشرية لمرة واحدة فقط
                if ((e.KeyChar == '.') && (sender as TextBox).Text.IndexOf('.') > -1)
                {
                    e.Handled = true;
                }
            

        }

        private void Button_search_Click(object sender, EventArgs e)
        {
            textBox2.ReadOnly = false;
            textBox2.Focus();
            textBox1.Enabled = false;
            comboBox2.Enabled = false;
            comboBox3.Enabled = false;
            textBox3.Enabled = false;
            textBox4.Enabled = false;
            textBox5.Enabled = false;
            guna2TextBox9.Enabled = false;
            guna2ComboBox2.Enabled = false;
            guna2Button4.Visible = false;
            btn_view_searched.Visible = true;
            checkBox1.Visible = true;

        }

        private void PictureBox1_Click(object sender, EventArgs e)
        {
            if (result2 != null && currentPosition > 0)
            {
                currentPosition--;
                ShowCurrentRecord();
            }
        }

        private void PictureBox2_Click(object sender, EventArgs e)
        {
            if (result2 != null && currentPosition < result2.Rows.Count - 1)
            {
                currentPosition++;
                ShowCurrentRecord();
            }
        }

        private void EnableNavigationButtons(bool enable)
        {
            pictureBox1.Visible = enable && currentPosition > 0;
            pictureBox2.Visible = enable && currentPosition < (result2?.Rows.Count ?? 0) - 1;
        }

        private void CheckBox1_CheckedChanged(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            if (checkBox1.Checked)
            {
                dateTimePicker1.Visible = true;
                textBox2.ReadOnly = true;
                pictureBox1.Visible = true;
                pictureBox2.Visible = true;
                btn_view_searched.Text = "عرض السندات";
            }
            else
            {
                dateTimePicker1.Visible =false;
                textBox2.ReadOnly = false;
                pictureBox1.Visible = false;
                pictureBox2.Visible = false;
                btn_view_searched.Text = "عرض السند";
            }
        }

        private DataTable result2 = null;
        private void ShowCurrentRecord()
        {
            if (result2 == null || result2.Rows.Count == 0) return;

            // Get the current row from the DataTable
            var currentRow = result2.Rows[currentPosition];

            // Create a new DataTable to hold only the current row
            DataTable singleRowTable = result2.Clone(); // Clone the structure of the original table
            singleRowTable.ImportRow(currentRow); // Import the current row into the new table

            // Bind the single-row DataTable to the DataGridView
            dataGridView1.DataSource = singleRowTable;

            // Update navigation button states
            EnableNavigationButtons(true);
        }

        private DataTable ExecuteQuery(string query, SqlParameter parameter)
        {
            DataTable result = new DataTable();
            SqlConnection connection = dbconnection.connect();
            
                try
                {
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        if (parameter != null)
                            command.Parameters.Add(parameter);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            result.Load(reader);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"خطأ أثناء تنفيذ الاستعلام: {ex.Message}");
                }
            
            return result;
        }
        


        private void getQabthSanad()
        {
            if (!checkBox1.Checked)
            {
                // Search by Sanad ID
                if (int.TryParse(textBox2.Text, out int sanadid) && !string.IsNullOrEmpty(textBox2.Text))
                {
                    string query = @"
                                    SELECT 
                                         s.Amount as 'المبلغ',
                                         am.name as 'العملة',
                                         (
                                            SELECT DISTINCT sd.AcNu
                                            FROM SANDDITEL sd
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'رقم حساب الصندوق',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'الصندوق',
                                        s.SanType as 'نوع السند',
                                        s.IDsan as 'رقم السند',
                                        s.Note as 'البيان',
                                        s.dateadd as 'تاريخ السند',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 2
                                        ) AS 'اسم الحساب',
                                        u.name as 'اسم المستخدم'
                                    FROM SANADAT s
                                    JOIN users u ON u.IDUSER = s.usaerAdd
                                    JOIN Amla am ON s.amID = am.AmID
                                    WHERE s.IDsan = @sanadid";

                    SqlParameter param = new SqlParameter("@sanadid", sanadid);
                    DataTable result = ExecuteQuery(query, param);

                    if (result.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = result;
                    }
                    else
                    {
                        MessageBox.Show("لم يتم العثور على سند بهذا الرقم.");
                    }
                }
                else
                {
                    MessageBox.Show("يرجى إدخال رقم سند صالح.");
                }
            }
            else
            {
                // Search by Date
                result2 = new DataTable();
                currentPosition = 0;

                string query = @"
                                SELECT 
                                     s.Amount as 'المبلغ',
                                         am.name as 'العملة',
                                         (
                                            SELECT DISTINCT sd.AcNu
                                            FROM SANDDITEL sd
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'رقم حساب الصندوق',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'الصندوق',
                                        s.SanType as 'نوع السند',
                                        s.IDsan as 'رقم السند',
                                        s.Note as 'البيان',
                                        s.dateadd as 'تاريخ السند',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 2
                                        ) AS 'اسم الحساب',
                                        u.name as 'اسم المستخدم'
                                FROM SANADAT s
                                JOIN users u ON u.IDUSER = s.usaerAdd
                                JOIN Amla am ON s.amID = am.AmID
                                WHERE s.dateadd = @date";

                SqlParameter param = new SqlParameter("@date", selectedDate);
                result2 = ExecuteQuery(query, param);

                if (result2.Rows.Count > 0)
                {
                    ShowCurrentRecord();
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على سندات لهذا التاريخ.");
                }
            }
        }

        private void getSarfSanad()
        {
            if (!checkBox1.Checked)
            {
                // Search by Sanad ID
                if (int.TryParse(textBox2.Text, out int sanadid) && !string.IsNullOrEmpty(textBox2.Text))
                {
                    string query = @"
                                    SELECT 
                                         s.Amount as 'المبلغ',
                                         am.name as 'العملة',
                                         (
                                            SELECT DISTINCT sd.AcNu
                                            FROM SANDDITEL sd
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'رقم الحساب',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'اسم الحساب',
                                        s.SanType as 'نوع السند',
                                        s.IDsan as 'رقم السند',
                                        s.Note as 'البيان',
                                        s.dateadd as 'تاريخ السند',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 2
                                        ) AS 'اسم الصندوق',
                                        u.name as 'اسم المستخدم'
                                    FROM SANADAT s
                                    JOIN users u ON u.IDUSER = s.usaerAdd
                                    JOIN Amla am ON s.amID = am.AmID
                                    WHERE s.IDsan = @sanadid";

                    SqlParameter param = new SqlParameter("@sanadid", sanadid);
                    DataTable result = ExecuteQuery(query, param);

                    if (result.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = result;
                    }
                    else
                    {
                        MessageBox.Show("لم يتم العثور على سند بهذا الرقم.");
                    }
                }
                else
                {
                    MessageBox.Show("يرجى إدخال رقم سند صالح.");
                }
            }
            else
            {
                // Search by Date
                result2 = new DataTable();
                currentPosition = 0;

                string query = @"
                                SELECT 
                                     s.Amount as 'المبلغ',
                                         am.name as 'العملة',
                                         (
                                            SELECT DISTINCT sd.AcNu
                                            FROM SANDDITEL sd
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'رقم الحساب',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 1
                                        ) AS 'اسم الحساب',
                                        s.SanType as 'نوع السند',
                                        s.IDsan as 'رقم السند',
                                        s.Note as 'البيان',
                                        s.dateadd as 'تاريخ السند',
                                        (
                                            SELECT DISTINCT a.AcName 
                                            FROM Account a
                                            JOIN SANDDITEL sd ON a.AcNu = sd.AcNu
                                            WHERE sd.IDsan = s.IDsan 
                                              AND sd.TRTYPE = 2
                                        ) AS 'اسم الصندوق',
                                        u.name as 'اسم المستخدم'
                                FROM SANADAT s
                                JOIN users u ON u.IDUSER = s.usaerAdd
                                JOIN Amla am ON s.amID = am.AmID
                                WHERE s.dateadd = @date";

                SqlParameter param = new SqlParameter("@date", selectedDate);
                result2 = ExecuteQuery(query, param);

                if (result2.Rows.Count > 0)
                {
                    ShowCurrentRecord();
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على سندات لهذا التاريخ.");
                }
            }
        }

        private void Btn_view_searched_Click(object sender, EventArgs e)
        {
            if (m == "سند قبض")
            {
                sandtype = ": يقيد الى حساب";
                getQabthSanad();
            }
            else
            {
                sandtype = ": يقيد من حساب";
                getSarfSanad();
            }

        }

        private void Button2_Click(object sender, EventArgs e)
        {
            textBox2.ReadOnly = true;
            textBox1.Focus();
            textBox1.Enabled = true;
            comboBox2.Enabled = true;
            comboBox3.Enabled = true;
            textBox3.Enabled = true;
            textBox4.Enabled = true;
            textBox5.Enabled = true;
            guna2TextBox9.Enabled = true;
            guna2ComboBox2.Enabled = true;
            guna2Button4.Visible = true;
            btn_view_searched.Visible = false;

            dataGridView1.DataSource = null;
            result2 = null;
            currentPosition = 0;
            EnableNavigationButtons(false);
            checkBox1.Visible = false;
            dateTimePicker1.Visible = false;
        }

        private void DateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            selectedDate = dateTimePicker1.Value.Date;
        }

        private void comboBox3_Validating(object sender, CancelEventArgs e)
        {

            // لو فاضي
            if (string.IsNullOrWhiteSpace(comboBox3.Text))
            {
                MessageBox.Show("الرجاء اختيار اسم الحساب");
                e.Cancel = true;              // يمنع الخروج
                comboBox3.Focus();
                return;
            }

            // لو الاسم غير موجود في الداتا
            if (comboBox3.SelectedIndex == -1 || comboBox3.SelectedValue == null)
            {
                MessageBox.Show("اسم الحساب غير صحيح، الرجاء اختيار اسم موجود");
                e.Cancel = true;              // يمنع الانتقال
                comboBox3.Focus();
            }

        }
        public (decimal Balance, string Status) GetAccountBalance(long accountNumber, string currency)
        {
            decimal totalDebit = 0;
            decimal totalCredit = 0;

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                // من الفواتير
                string billQuery = @"
            SELECT 
                SUM(CASE WHEN BD.TRTYPE = 1 THEN BD.Amount ELSE 0 END) AS Debit,
                SUM(CASE WHEN BD.TRTYPE = 2 THEN BD.Amount ELSE 0 END) AS Credit
            FROM BILLDETAILS BD
            INNER JOIN BILL B ON BD.BID = B.BID
            WHERE BD.AcNu = @AcNu AND B.AmID = @Currency";

                using (SqlCommand cmd = new SqlCommand(billQuery, connection))
                {
                    cmd.Parameters.AddWithValue("@AcNu", accountNumber);
                    cmd.Parameters.AddWithValue("@Currency", currency);

                    using (SqlDataReader r = cmd.ExecuteReader())
                    {
                        if (r.Read())
                        {
                            totalDebit += r.IsDBNull(0) ? 0 : r.GetDecimal(0);
                            totalCredit += r.IsDBNull(1) ? 0 : r.GetDecimal(1);
                        }
                    }
                }

                // من القيود
                string gaidQuery = @"
            SELECT 
                SUM(CASE WHEN Gtype = 1 THEN Amount ELSE 0 END) AS Debit,
                SUM(CASE WHEN Gtype = 2 THEN Amount ELSE 0 END) AS Credit
            FROM GAIDDITELS
            WHERE AcNu = @AcNu AND AmID = @Currency";

                using (SqlCommand cmd = new SqlCommand(gaidQuery, connection))
                {
                    cmd.Parameters.AddWithValue("@AcNu", accountNumber);
                    cmd.Parameters.AddWithValue("@Currency", currency);

                    using (SqlDataReader r = cmd.ExecuteReader())
                    {
                        if (r.Read())
                        {
                            totalDebit += r.IsDBNull(0) ? 0 : r.GetDecimal(0);
                            totalCredit += r.IsDBNull(1) ? 0 : r.GetDecimal(1);
                        }
                    }
                }

                // من السندات
                string sanadQuery = @"
            SELECT 
                SUM(CASE WHEN SD.TRTYPE = 1 THEN S.Amount ELSE 0 END) AS Debit,
                SUM(CASE WHEN SD.TRTYPE = 2 THEN S.Amount ELSE 0 END) AS Credit
            FROM SANDDITEL SD
            INNER JOIN SANADAT S ON SD.IDsan = S.IDsan
            WHERE SD.AcNu = @AcNu AND S.AmID = @Currency";

                using (SqlCommand cmd = new SqlCommand(sanadQuery, connection))
                {
                    cmd.Parameters.AddWithValue("@AcNu", accountNumber);
                    cmd.Parameters.AddWithValue("@Currency", currency);

                    using (SqlDataReader r = cmd.ExecuteReader())
                    {
                        if (r.Read())
                        {
                            totalDebit += r.IsDBNull(0) ? 0 : r.GetDecimal(0);
                            totalCredit += r.IsDBNull(1) ? 0 : r.GetDecimal(1);
                        }
                    }
                }
            }

            decimal balance = totalDebit - totalCredit;
            string status = balance >= 0 ? "عليكم" : "لكم";

            return (Math.Abs(balance), status);
        }
        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem == null)
                return;

            if (!(comboBox2.SelectedItem is DataRowView row))
                return;

            long accountNumber = Convert.ToInt64(row["AcNu"]);

            if (guna2ComboBox2.SelectedValue == null)
                return;

            string currency = guna2ComboBox2.SelectedValue.ToString();

            var result = GetAccountBalance(accountNumber, currency);

            //guna2TextBox10.Text = result.Balance.ToString("N2");
            //guna2HtmlLabel17.Text = result.Status; // لكم / عليكم
        }

        private void comboBox2_Validating(object sender, CancelEventArgs e)
        {

            // لو فاضي
            if (string.IsNullOrWhiteSpace(comboBox2.Text))
            {
                MessageBox.Show("الرجاء اختيار اسم الحساب");
                e.Cancel = true;              // يمنع الخروج
                comboBox2.Focus();
                return;
            }

            // لو الاسم غير موجود في الداتا
            if (comboBox2.SelectedIndex == -1 || comboBox2.SelectedValue == null)
            {
                MessageBox.Show("اسم الحساب غير صحيح، الرجاء اختيار اسم موجود");
                e.Cancel = true;              // يمنع الانتقال
                comboBox2.Focus();
            }

        }
    }
}
