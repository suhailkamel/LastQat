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

namespace ACUONTING
{
    public partial class القيود_المزدوجه1 : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        private string connectionString;
        public القيود_المزدوجه1(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمةالقيود  المزدوجة - مستخدم النظام   " + username;
        }

        private void القيود_المزدوجه1_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            SaveGAID();
            ShawNam();
            comboBox4.Text = "من ح";
        }
        private void DeleteGAID()
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                string query = "DELETE FROM GAID WHERE GidID = @GidID";

                SqlCommand command = new SqlCommand(query, connection, transaction);
                command.Parameters.AddWithValue("@GidID", guna2TextBox1.Text);

                command.ExecuteNonQuery();
                transaction.Commit();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء الحذف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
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

                string query = "INSERT INTO GAID (Amount, note, dateadd, datemodify, useradd, usermodfy, AmID, YerDate, GaidStatut, GaidType) " +
                               "OUTPUT INSERTED.GidID VALUES (NULL, NULL, @dateadd, NULL, @useradd, NULL,@AmID, @YerDate, 1, @GaidType)";

                SqlCommand command = new SqlCommand(query, connection, transaction);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة وأنواع البيانات


                command.Parameters.AddWithValue("@dateadd", DateTime.Now);
                command.Parameters.AddWithValue("@useradd", int.TryParse(userID, out int userAdd) ? (object)userAdd : DBNull.Value);
                 command.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);
                command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value);
                command.Parameters.AddWithValue("@GaidType", "قيد مزدوج");

                // تنفيذ الاستعلام واسترجاع رقم القيد بعد الإدخال
                var result = command.ExecuteScalar();

                if (result != null && long.TryParse(result.ToString(), out insertedGidID))
                {
                    guna2TextBox1.Text = insertedGidID.ToString();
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

                string detailsQuery = "INSERT INTO GAIDDITELS (GidID, Gtype, AcNu,Amount,note,SarfPrice, AmoFor, AmID) VALUES (@GidID, @Gtype, @AcNu,@Amont,@not,@SarfPrice, @AmoFor,@AmID)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@GidID", guna2TextBox1.Text);
                detailsCommand.Parameters.AddWithValue("@Gtype", 1);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@Amont", decimal.TryParse(guna2TextBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@not", !string.IsNullOrWhiteSpace(guna2TextBox3.Text) ? (object)guna2TextBox3.Text : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(guna2TextBox2.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(guna2TextBox5.Text, out decimal amounttt) ? (object)amounttt : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();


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

                string detailsQuery = "INSERT INTO GAIDDITELS (GidID, Gtype, AcNu,Amount,note,SarfPrice, AmoFor, AmID) VALUES (@GidID,@Gtype,@AcNu,@Amont,@not,@SarfPrice,@AmoFor,@AmID)";
                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@GidID", guna2TextBox1.Text);
                detailsCommand.Parameters.AddWithValue("@Gtype", 2);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);
                detailsCommand.Parameters.AddWithValue("@Amont", decimal.TryParse(guna2TextBox4.Text, out decimal amount) ? (object)amount : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@not", !string.IsNullOrWhiteSpace(guna2TextBox3.Text) ? (object)guna2TextBox3.Text : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@SarfPrice", decimal.TryParse(guna2TextBox2.Text, out decimal amountt) ? (object)amountt : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmoFor", decimal.TryParse(guna2TextBox5.Text, out decimal amounttt) ? (object)amounttt : DBNull.Value);
                detailsCommand.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);
                detailsCommand.ExecuteNonQuery();
                transaction.Commit();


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
        private void DisplaySavedData()
        {
            try
            {
                DataTable displayTable;

                // إذا كان DataGridView يحتوي بالفعل على بيانات، قم بنسخها إلى DataTable مؤقت
                if (dataGridView1.DataSource != null)
                {
                    displayTable = (DataTable)dataGridView1.DataSource;
                }
                else
                {
                    // إنشاء DataTable جديد إذا كان DataGridView فارغًا
                    displayTable = new DataTable();
                    displayTable.Columns.Add("مدين", typeof(decimal));
                    displayTable.Columns.Add("دائن", typeof(decimal));
                    displayTable.Columns.Add("القيد", typeof(string));
                    displayTable.Columns.Add("اسم الحساب", typeof(string));
                    displayTable.Columns.Add("رقم القيد", typeof(string));
                    displayTable.Columns.Add("العملة", typeof(string));
                    displayTable.Columns.Add("البيان", typeof(string));
                    displayTable.Columns.Add("تاريخ القيد", typeof(DateTime));
                    displayTable.Columns.Add("مستخدم النظام", typeof(string));
                }

                decimal totalDebit = 0;
                decimal totalCredit = 0;
               
                // إزالة صف الإجماليات القديم إذا كان موجودًا
                if (displayTable.Rows.Count > 0 && displayTable.Rows[displayTable.Rows.Count - 1]["البيان"].ToString() == "الإجمالي")
                {
                    displayTable.Rows.RemoveAt(displayTable.Rows.Count - 1);
                }

                // استخراج البيانات من التكست بوكسات
                if (comboBox4.Text == "من ح")
                {
                    decimal debit = string.IsNullOrWhiteSpace(guna2TextBox4.Text) ? 0 : Convert.ToDecimal(guna2TextBox4.Text);
                    decimal credit = 0;
                    string transactionType = comboBox4.Text;
                    string accountName = comboBox3.Text;
                    string journalID = guna2TextBox1.Text;
                    string currency = guna2ComboBox2.SelectedValue.ToString();
                    string note = guna2TextBox3.Text;
                    DateTime date = DateTime.Now;
                    string user = username;

                    // إضافة البيانات إلى DataTable
                    displayTable.Rows.Add(
                        debit,
                        credit,
                        transactionType,
                        accountName,
                        journalID,
                        currency,
                        note,
                        date,
                        user
                    );
                }
                else
                {
                    decimal debit = 0;
                    decimal credit = string.IsNullOrWhiteSpace(guna2TextBox4.Text) ? 0 : Convert.ToDecimal(guna2TextBox4.Text);
                    string transactionType = comboBox4.Text;
                    string accountName = comboBox3.Text;
                    string journalID = guna2TextBox1.Text;
                    string currency = guna2ComboBox2.SelectedValue.ToString();
                    string note = guna2TextBox3.Text;
                    DateTime date = DateTime.Now;
                    string user = username;

                    // إضافة البيانات إلى DataTable
                    displayTable.Rows.Add(
                        debit,
                        credit,
                        transactionType,
                        accountName,
                        journalID,
                        currency,
                        note,
                        date,
                        user
                    );
                }

                // حساب الإجمالي من البيانات الحالية
                foreach (DataRow row in displayTable.Rows)
                {
                    totalDebit += row.Field<decimal>("مدين");
                    totalCredit += row.Field<decimal>("دائن");
                }

                // إضافة صف الإجماليات الجديد
                DataRow totalRow = displayTable.NewRow();
                totalRow["مدين"] = totalDebit;
                totalRow["دائن"] = totalCredit;
                totalRow["البيان"] = "الإجمالي";
                guna2TextBox8.Text = totalDebit.ToString();
                guna2TextBox7.Text = totalCredit.ToString();
              
               
                displayTable.Rows.Add(totalRow);

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = displayTable;

                // تخصيص الألوان لتمييز صف الإجماليات
                foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
                {
                    if (gridViewRow.Cells["البيان"].Value.ToString() == "الإجمالي")
                    {
                        gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                        gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank =5 OR AcRank = 4";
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
       

        private void guna2Button5_Click(object sender, EventArgs e)
        {
            
        }

        private void guna2Button5_Click_1(object sender, EventArgs e)
        {

            string unith = comboBox3.Text;
            string unitf = guna2TextBox4.Text;
            bool isValid = true;

            if (string.IsNullOrWhiteSpace(unith))
            {
                comboBox3.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox3.BackColor = Color.White;
            }
            if (string.IsNullOrWhiteSpace(unitf))
            {
                guna2TextBox4.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                guna2TextBox4.BackColor = Color.White;
            }


            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }


            if (comboBox4.Text == "من ح")
                {

                    SaveGAIDDetails1();
                  
                SomeMethodToAddAmount();
                }
                else
                {
                    SaveGAIDDetails2();

                SomeMethodToDeductAmount();
                }
          
        }

        private void القيود_المزدوجه1_FormClosed(object sender, FormClosedEventArgs e)
        {
           
                // التحقق من إذا تم إدخال أي بيانات إلى جدول تفاصيل القيود
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    string query = "SELECT COUNT(*) FROM GAIDDITELS WHERE GidID = @GidID";
                    SqlCommand command = new SqlCommand(query, connection);
                    command.Parameters.AddWithValue("@GidID", guna2TextBox1.Text);

                    int count = (int)command.ExecuteScalar();

                    if (count == 0)
                    {
                        // لم يتم إدخال أي بيانات، حذف القيد
                        DeleteGAID();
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
                        guna2TextBox2.Text = accountAmount.ToString();

                        // التحقق من صحة النصوص قبل التحويل
                        if (decimal.TryParse(guna2TextBox4.Text, out decimal value1))
                        {
                            decimal result = value1 * accountAmount;
                            guna2TextBox5.Text = result.ToString();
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
        public void SomeMethodToAddAmount()
        {
            CON_1 dbConnection = new CON_1();
            AddAmountManager addAmountManager = new AddAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(guna2TextBox5.Text);

            addAmountManager.AddAmount(accountName, amount);


        }
       
        public void SomeMethodToDeductAmount()
        {
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox3.Text;
            decimal amount = Convert.ToDecimal(guna2TextBox5.Text);

            deductAmountManager.DeductAmount(accountName, amount);


        }

        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox5.Text = guna2TextBox4.Text;
                guna2TextBox2.Text = "0";
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }
        }

        private void guna2TextBox1_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void guna2TextBox4_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void guna2TextBox4_TextChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox5.Text = guna2TextBox4.Text;
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            DisplaySavedData();
        }

        private void guna2TextBox8_TextChanged(object sender, EventArgs e)
        {
            decimal value8 = Convert.ToDecimal(guna2TextBox8.Text);
            decimal value7 = Convert.ToDecimal(guna2TextBox7.Text);
            decimal result = value8 - value7;
            guna2TextBox6.Text = result.ToString();
        }

        private void guna2TextBox7_TextChanged(object sender, EventArgs e)
        {
            decimal value8 = Convert.ToDecimal(guna2TextBox8.Text);
            decimal value7 = Convert.ToDecimal(guna2TextBox7.Text);
            decimal result = value8 - value7;
            guna2TextBox6.Text = result.ToString();
        }

        private void القيود_المزدوجه1_FormClosing(object sender, FormClosingEventArgs e)
        {
            // التحقق من إذا تم إدخال أي بيانات إلى جدول تفاصيل القيود
            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                string query = "SELECT COUNT(*) FROM GAIDDITELS WHERE GidID = @GidID";
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@GidID", guna2TextBox1.Text);

                int count = (int)command.ExecuteScalar();

                if (count == 0)
                {
                    // لم يتم إدخال أي بيانات، حذف القيد
                    DeleteGAID();
                }
            }

        }
    }
}
