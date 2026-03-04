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
using System;

using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.Windows.Forms;


namespace ACUONTING
{
    public partial class الارصدة_الافتتاحية : Form
    {
        CON_1 dbconnection = new CON_1();
        private int selectedamlaID;
        private string IDGAID;
        private string m;
        private string userID;
        private string username;
        private int platformstatuse;

        private long numberam;
        private decimal AmontMM;
        public الارصدة_الافتتاحية(string userID, string username, string m)
        {
            this.m = m;
            this.userID = userID;
            this.username = username;
         
            this.Text = "/قائمه  "+ m+"  مستخدم النظام/  "+ username;
            InitializeComponent();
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


                guna2ComboBox1.DataSource = farmsTable;

                guna2ComboBox1.DisplayMember = "Name";
                guna2ComboBox1.ValueMember = "AmID";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in farmsTable.Rows)
                {
                    FarmsCollection.Add(row["Name"].ToString());
                }

                guna2ComboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                guna2ComboBox1.AutoCompleteSource = AutoCompleteSource.CustomSource;
                guna2ComboBox1.AutoCompleteCustomSource = FarmsCollection;
                guna2ComboBox1.SelectedIndex = -1;

            }
            catch (Exception ex)
            {

            }
            finally
            {
                dbconnection.disconnect();
            }
        }

        private void الارصدة_الافتتاحية_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'qat_KhadfDataSet.AMLA' table. You can move, or remove it, as needed.
            //       this.aMLATableAdapter.Fill(this.qat_KhadfDataSet.AMLA);
            platformstatuse =1;
            amladatasource();
            if (guna2ComboBox1.SelectedValue != null)
            {
                try
                {
                    selectedamlaID = Convert.ToInt32(guna2ComboBox1.SelectedValue);

                }
                catch
                {

                }
            }
            if (m == "رصيد افتتاحي")
            {
                label2.Visible = true;
                label1.Visible = false;
                SaveGAID();
               
                    guna2Button1.Visible = true;
                    guna2Button7.Visible = false;
                    guna2Button5.Text = "حفظ نهائي";
                
            }
            else
            {
                label3.Text = "اضافه مز";
                label2.Visible = false;
                label1.Visible = true;
                SaveGAID();
                
                   
                    guna2Button1.Visible = true;
                  //  guna2Button7.Visible = false;
                    guna2Button5.Text = "حفظ نهائي";
                
            }



            ShawNamforCustomer();
            comboBox4.Text = "من ح";

            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
           // this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);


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
                command.Parameters.AddWithValue("@AmID", guna2ComboBox1.SelectedValue != null && long.TryParse(guna2ComboBox1.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);
                command.Parameters.AddWithValue("@YerDate", 4);
                command.Parameters.AddWithValue("@GaidType", m);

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
      
        private void SaveInvoiceDetails()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;
                int Gtypee;
                decimal Amont;
                string GidID = row.Cells["رقم القيد"].Value?.ToString();
                string Gtype = row.Cells["القيد"].Value?.ToString();
                string AcNu = row.Cells["رقم الحساب"].Value?.ToString();
                string note = row.Cells["البيان"].Value?.ToString();
                decimal AmontttS;
                if (row.Cells["سعر الصرف"].Value == null || !decimal.TryParse(row.Cells["سعر الصرف"].Value.ToString(), out AmontttS))
                {
                    AmontttS = 0; // قيمة افتراضية في حالة عدم وجود قيمة أو عدم إمكانية التحويل
                }
                // التحقق من قيمة العملة
                if (row.Cells["العملة"].Value != null && int.TryParse(row.Cells["العملة"].Value.ToString(), out int Am))
                {
                    if (Am == 2) // العملة الأجنبية
                    {
                        if (Gtype == "من ح")
                        {
                            Gtypee = 1;
                            Amont = Convert.ToDecimal(row.Cells["مدين محلي"].Value);
                        }
                        else
                        {
                            Gtypee = 2;
                            Amont = Convert.ToDecimal(row.Cells["دائن محلي"].Value);
                        }
                    }
                    else // العملة المحلية
                    {
                        if (Gtype == "من ح")
                        {
                            Gtypee = 1;
                            Amont = Convert.ToDecimal(row.Cells["مدين اجنبي"].Value);
                            AmontMM = Convert.ToDecimal(row.Cells["مدين محلي"].Value);
                        }
                        else
                        {
                            Gtypee = 2;
                            Amont = Convert.ToDecimal(row.Cells["دائن اجنبي"].Value);
                            AmontMM = Convert.ToDecimal(row.Cells["دائن محلي"].Value);
                        }
                    }
                }
                else
                {                   
                    continue;
                }
                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();
                string query = "INSERT INTO GAIDDITELS (GidID, Gtype, AcNu, Amount, note, SarfPrice, AmoFor, AmID) VALUES (@GidID, @Gtype, @AcNu, @Amont, @not, @SarfPrice, @AmoFor, @AmID)";
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@GidID", GidID);
                command.Parameters.AddWithValue("@Gtype", Gtypee);
                command.Parameters.AddWithValue("@AcNu", AcNu);
                command.Parameters.AddWithValue("@Amont", Amont);
                command.Parameters.AddWithValue("@not", note);
                command.Parameters.AddWithValue("@SarfPrice", AmontttS);
                command.Parameters.AddWithValue("@AmoFor", AmontMM);
                command.Parameters.AddWithValue("@AmID", Am);
                try
                {
                    command.ExecuteNonQuery();
                    platformstatuse = 2;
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
        
        private void sercnu()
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



                if (reader.Read())
                {
                    numberam = reader.GetInt64(reader.GetOrdinal("AcNu"));

                }
                reader.Close();

                // التحقق من أن تفاصيل الحساب قد تم استرجاعها بنجاح
                if (numberam == 0)
                {
                    throw new Exception("فشل في استرجاع تفاصيل الحساب من جدول ACOUNT.");
                }
            }

            // إغلاق الاتصال بعد القراءة

            catch (Exception ex)
            {
                if (transaction != null)
                {
                    transaction.Rollback();
                }
                MessageBox.Show($"حدث خطأ أثناء استرجاع رقم الحساب: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                {
                    connection.Close();
                }
            }
            }
        private void LoadInvoiceDetails()
        {
            string GidID = guna2TextBox1.Text;
            if (string.IsNullOrEmpty(GidID))
            {
                MessageBox.Show("الرجاء إدخال رقم القيد.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            // تعديل الاستعلام ليشمل الانضمام لجدول ACCOUNT
            string query = "SELECT d.Gtype, d.AcNu, d.Amount, d.note, d.SarfPrice, d.AmoFor, d.AmID, a.AcName " +
                           "FROM GAIDDITELS d " +
                           "JOIN ACCOUNT a ON d.AcNu = a.AcNu " +
                           "WHERE d.GidID = @GidID";

            SqlCommand command = new SqlCommand(query, connection);
            command.Parameters.AddWithValue("@GidID", GidID);

            try
            {
                SqlDataReader reader = command.ExecuteReader();

                DataTable displayTable = new DataTable();
                displayTable.Columns.Add("مدين محلي", typeof(decimal));
                displayTable.Columns.Add("دائن محلي", typeof(decimal));
                displayTable.Columns.Add("مدين اجنبي", typeof(decimal));
                displayTable.Columns.Add("دائن اجنبي", typeof(decimal));
                displayTable.Columns.Add("سعر الصرف", typeof(decimal));
                displayTable.Columns.Add("القيد", typeof(string));
                displayTable.Columns.Add("رقم الحساب", typeof(string));
                displayTable.Columns.Add("اسم الحساب", typeof(string));
                displayTable.Columns.Add("رقم القيد", typeof(string));
                displayTable.Columns.Add("العملة", typeof(string));
                displayTable.Columns.Add("البيان", typeof(string));
                displayTable.Columns.Add("تاريخ القيد", typeof(DateTime));
                displayTable.Columns.Add("مستخدم النظام", typeof(string));

                decimal totalDebit = 0;
                decimal totalCredit = 0;

                while (reader.Read())
                {
                    string Gtype = reader["Gtype"].ToString();
                    string AcNu = reader["AcNu"].ToString();
                    string AcName = reader["AcName"].ToString(); // استعادة اسم الحساب
                    decimal Amount = Convert.ToDecimal(reader["Amount"]);
                    string note = reader["note"].ToString();
                    decimal SarfPrice = Convert.ToDecimal(reader["SarfPrice"]);
                    decimal AmoFor = Convert.ToDecimal(reader["AmoFor"]);
                    int AmID = Convert.ToInt32(reader["AmID"]);
                    string currency = AmID.ToString(); // تعديل حسب متطلباتك لعرض العملة

                    if (currency == "2")
                    {
                        if (Gtype == "1")
                        {
                            displayTable.Rows.Add(Amount, 0, 0, 0, SarfPrice, "من ح", AcNu, AcName, GidID, currency, note, DateTime.Now, username);
                        }
                        else
                        {
                            displayTable.Rows.Add(0, Amount, 0, 0, SarfPrice, "إلى ح", AcNu, AcName, GidID, currency, note, DateTime.Now, username);
                        }
                    }
                    else
                    {
                        if (Gtype == "1")
                        {
                            displayTable.Rows.Add(AmoFor, 0, Amount, 0, SarfPrice, "من ح", AcNu, AcName, GidID, currency, note, DateTime.Now, username);
                        }
                        else
                        {
                            displayTable.Rows.Add(0, AmoFor, 0, Amount, SarfPrice, "إلى ح", AcNu, AcName, GidID, currency, note, DateTime.Now, username);
                        }
                    }

                    totalDebit += (Gtype == "1") ? Amount : 0;
                    totalCredit += (Gtype == "2") ? Amount : 0;
                }

                // إضافة صف الإجماليات الجديد
                DataRow totalRow = displayTable.NewRow();
                totalRow["مدين محلي"] = totalDebit;
                totalRow["دائن محلي"] = totalCredit;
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

                reader.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }





        private void DisplaySavedData1()
        {
            sercnu();
            if (numberam == 0)
            {
                MessageBox.Show("قد يكون اسم الحساب خطاء ", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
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
                        displayTable.Columns.Add("مدين محلي", typeof(decimal));
                        displayTable.Columns.Add("دائن محلي", typeof(decimal));
                        displayTable.Columns.Add("مدين اجنبي", typeof(decimal));
                        displayTable.Columns.Add("دائن اجنبي", typeof(decimal));
                        displayTable.Columns.Add("سعر الصرف", typeof(decimal));
                        displayTable.Columns.Add("القيد", typeof(string));
                        displayTable.Columns.Add("رقم الحساب", typeof(string));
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
                        decimal debit = string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? 0 : Convert.ToDecimal(guna2TextBox5.Text);
                        decimal credit = 0;
                        decimal dammah = 0;
                        decimal mammah = 0;
                        decimal sarf = 0;
                        string transactionType = comboBox4.Text;
                        string accountName = comboBox3.Text;
                        string journalID = guna2TextBox1.Text;
                        string currency = guna2ComboBox1.SelectedValue.ToString();
                        string note = guna2TextBox3.Text;
                        DateTime date = DateTime.Now;
                        string user = username;

                        // إضافة البيانات إلى DataTable
                        displayTable.Rows.Add(
                            debit,
                            credit,
                            dammah,
                            mammah,
                            sarf,
                            transactionType,
                            numberam,
                            accountName,
                            journalID,
                            currency,
                            note,
                            date,
                            user
                        );
                        numberam = 0;
                    }
                    else
                    {
                        decimal debit = 0;
                        decimal credit = string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? 0 : Convert.ToDecimal(guna2TextBox5.Text);
                        decimal dammah = 0;
                        decimal mammah = 0;
                        decimal sarf = 0;
                        string transactionType = comboBox4.Text;
                        string accountName = comboBox3.Text;
                        string journalID = guna2TextBox1.Text;
                        string currency = guna2ComboBox1.SelectedValue.ToString();
                        string note = guna2TextBox3.Text;
                        DateTime date = DateTime.Now;
                        string user = username;

                        // إضافة البيانات إلى DataTable
                        displayTable.Rows.Add(
                            debit,
                            credit,
                            dammah,
                            mammah,
                            sarf,
                            transactionType,
                            numberam,
                            accountName,
                            journalID,
                            currency,
                            note,
                            date,
                            user
                        );
                        numberam = 0;
                    }

                    // حساب الإجمالي من البيانات الحالية
                    foreach (DataRow row in displayTable.Rows)
                    {
                        totalDebit += row.Field<decimal>("مدين محلي");
                        totalCredit += row.Field<decimal>("دائن محلي");
                    }

                    // إضافة صف الإجماليات الجديد
                    DataRow totalRow = displayTable.NewRow();
                    totalRow["مدين محلي"] = totalDebit;
                    totalRow["دائن محلي"] = totalCredit;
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
        }
        private void DisplaySavedData11()
        {
            sercnu();
            if (numberam == 0)
            {
                MessageBox.Show("قد يكون اسم الحساب خطاء ", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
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
                        displayTable.Columns.Add("مدين محلي", typeof(decimal));
                        displayTable.Columns.Add("دائن محلي", typeof(decimal));
                        displayTable.Columns.Add("مدين اجنبي", typeof(decimal));
                        displayTable.Columns.Add("دائن اجنبي", typeof(decimal));
                        displayTable.Columns.Add("سعر الصرف", typeof(decimal));
                        displayTable.Columns.Add("القيد", typeof(string));
                        displayTable.Columns.Add("رقم الحساب", typeof(string));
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
                        decimal debit = string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? 0 : Convert.ToDecimal(guna2TextBox5.Text);
                        decimal credit = 0;
                        decimal dammah = string.IsNullOrWhiteSpace(guna2TextBox4.Text) ? 0 : Convert.ToDecimal(guna2TextBox4.Text);
                        decimal mammah = 0;
                        decimal sarf = string.IsNullOrWhiteSpace(guna2TextBox2.Text) ? 0 : Convert.ToDecimal(guna2TextBox2.Text);
                        string transactionType = comboBox4.Text;
                        string accountName = comboBox3.Text;
                        string journalID = guna2TextBox1.Text;
                        string currency = guna2ComboBox1.SelectedValue.ToString();
                        string note = guna2TextBox3.Text;
                        DateTime date = DateTime.Now;
                        string user = username;

                        // إضافة البيانات إلى DataTable
                        displayTable.Rows.Add(
                            debit,
                            credit,
                            dammah,
                            mammah,
                            sarf,
                            transactionType,
                            numberam,
                            accountName,
                            journalID,
                            currency,
                            note,
                            date,
                            user
                        );
                        numberam = 0;
                    }
                    else
                    {
                        decimal debit = 0;
                        decimal credit = string.IsNullOrWhiteSpace(guna2TextBox5.Text) ? 0 : Convert.ToDecimal(guna2TextBox5.Text);
                        decimal dammah = 0;
                        decimal mammah = string.IsNullOrWhiteSpace(guna2TextBox4.Text) ? 0 : Convert.ToDecimal(guna2TextBox4.Text);
                        decimal sarf = string.IsNullOrWhiteSpace(guna2TextBox2.Text) ? 0 : Convert.ToDecimal(guna2TextBox2.Text);
                        string transactionType = comboBox4.Text;
                        string accountName = comboBox3.Text;
                        string journalID = guna2TextBox1.Text;
                        string currency = guna2ComboBox1.SelectedValue.ToString();
                        string note = guna2TextBox3.Text;
                        DateTime date = DateTime.Now;
                        string user = username;

                        // إضافة البيانات إلى DataTable
                        displayTable.Rows.Add(
                            debit,
                            credit,
                            dammah,
                            mammah,
                            sarf,
                            transactionType,
                            numberam,
                            accountName,
                            journalID,
                            currency,
                            note,
                            date,
                            user
                        );
                        numberam = 0;
                    }

                    // حساب الإجمالي من البيانات الحالية
                    foreach (DataRow row in displayTable.Rows)
                    {
                        totalDebit += row.Field<decimal>("مدين محلي");
                        totalCredit += row.Field<decimal>("دائن محلي");
                    }

                    // إضافة صف الإجماليات الجديد
                    DataRow totalRow = displayTable.NewRow();
                    totalRow["مدين محلي"] = totalDebit;
                    totalRow["دائن محلي"] = totalCredit;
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
        }
        private void RestoreAndDisplayData(long سندID)
        {
            try
            {
                // إنشاء اتصال مع قاعدة البيانات
                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();

                // استعلام لاسترجاع البيانات من الجداول بناءً على رقم السند
                string query = "SELECT G.Amount AS 'مدين محلي', G.note AS 'البيان', G.dateadd AS 'تاريخ القيد', " +
                               "GD.Amount AS 'دائن محلي', GD.SarfPrice AS 'سعر الصرف', GD.AmoFor AS 'مدين اجنبي', " +
                               "GD.Gtype AS 'القيد', GD.AcNu AS 'رقم الحساب', A.AccountName AS 'اسم الحساب', " +
                               "GD.GidID AS 'رقم القيد', GD.AmID AS 'العملة', G.useradd AS 'مستخدم النظام' " +
                               "FROM GAID G " +
                               "INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID " +
                               "INNER JOIN Accounts A ON GD.AcNu = A.AccountNumber " +
                               "WHERE G.GidID = @سندID";

                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@سندID", سندID);

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable displayTable = new DataTable();

                // ملء البيانات في DataTable
                adapter.Fill(displayTable);

                // إضافة الأعمدة المفقودة إذا كانت غير موجودة
                if (!displayTable.Columns.Contains("الإجمالي"))
                {
                    displayTable.Columns.Add("الإجمالي", typeof(string));
                }

                // حساب الإجمالي (مدين ودائن)
                decimal totalDebit = 0, totalCredit = 0;
                foreach (DataRow row in displayTable.Rows)
                {
                    if (row["مدين محلي"] != DBNull.Value)
                    {
                        totalDebit += Convert.ToDecimal(row["مدين محلي"]);
                    }

                    if (row["دائن محلي"] != DBNull.Value)
                    {
                        totalCredit += Convert.ToDecimal(row["دائن محلي"]);
                    }
                }

                // إضافة صف للإجمالي
                DataRow totalRow = displayTable.NewRow();
                totalRow["مدين محلي"] = totalDebit;
                totalRow["دائن محلي"] = totalCredit;
                totalRow["الإجمالي"] = "الإجمالي";
                displayTable.Rows.Add(totalRow);

                // تخصيص الألوان لتمييز صف الإجمالي
                dataGridView1.DataSource = displayTable;
                foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
                {
                    if (gridViewRow.Cells["الإجمالي"].Value != null && gridViewRow.Cells["الإجمالي"].Value.ToString() == "الإجمالي")
                    {
                        gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen;
                        gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                    }
                }

                // عرض البيانات المستعادة
                MessageBox.Show("تم استعادة البيانات بنجاح!", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استعادة البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                accountCommand.Parameters.AddWithValue("@AmID", guna2ComboBox1.SelectedValue);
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
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                // استخراج القيم من الصف الحالي
                decimal amount;
                string accountName = row.Cells["اسم الحساب"].Value?.ToString();

                // التحقق من أن اسم الحساب والمبلغ ليسا فارغين
                if (string.IsNullOrWhiteSpace(accountName) || row.Cells["دائن محلي"].Value == null || !decimal.TryParse(row.Cells["دائن محلي"].Value.ToString(), out amount))
                {
                    continue; // تجاهل الصف إذا كانت القيم فارغة
                }

                CON_1 dbConnection = new CON_1();
                AddAmountManager addAmountManager = new AddAmountManager(dbConnection);
                addAmountManager.AddAmount(accountName, amount);
            }
        }


        public void SomeMethodToDeductAmount()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                // استخراج القيم من الصف الحالي
                decimal amount;
                string accountName = row.Cells["اسم الحساب"].Value?.ToString();

                // التحقق من أن اسم الحساب والمبلغ ليسا فارغين
                if (string.IsNullOrWhiteSpace(accountName) || row.Cells["مدين محلي"].Value == null || !decimal.TryParse(row.Cells["مدين محلي"].Value.ToString(), out amount))
                {
                    continue; // تجاهل الصف إذا كانت القيم فارغة
                }

                CON_1 dbConnection = new CON_1();
                DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);
                deductAmountManager.DeductAmount(accountName, amount);
            }
        }


        private void ShawNamforCustomer()
        {



            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable employee = new DataTable();



                string query = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 ";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        employee.Load(BoxReader);
                    }
                }


                comboBox3.DataSource = employee;

                comboBox3.DisplayMember = "AcName";
                comboBox3.ValueMember = "AcNu";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in employee.Rows)
                {
                    FarmsCollection.Add(row["AcName"].ToString());
                }

                comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox3.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox3.AutoCompleteCustomSource = FarmsCollection;


            }
            catch (Exception ex)
            {
                MessageBox.Show("Error retreiving farms names: " + ex.Message);
            }
            finally
            {
                dbconnection.disconnect();
            }
        }
        private void guna2Button3_Click(object sender, EventArgs e)
        {
          
        }

        private void guna2Button5_Click(object sender, EventArgs e)
        {
            if (platformstatuse == 1)
            {
               
                if (guna2TextBox7.Text == guna2TextBox8.Text)
                {
                    if (m == "رصيد افتتاحي")
                    {


                        SaveInvoiceDetails();
                        SomeMethodToAddAmount();
                        SomeMethodToDeductAmount();

                    }
                    else
                    {
                        SaveInvoiceDetails();
                        SomeMethodToAddAmount();
                        SomeMethodToDeductAmount();
                    }
                    MessageBox.Show("تم الحفظ  بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("من الضروري ان يكون اجمالي المدين يساوي اجمالي الدائن.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else
            {
                MessageBox.Show("لقد تم حفظ هذه البيانات مسبقا يرجا الضغط على زر جديد لانشاء قيد جديد", "...", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox1.SelectedValue != null && guna2ComboBox1.SelectedValue.ToString() == "2")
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

        private void guna2TextBox4_TextChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox1.SelectedValue != null && guna2ComboBox1.SelectedValue.ToString() == "2")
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
           
                string unitg = comboBox3.Text;
                string amil = guna2TextBox4.Text;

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
                if (string.IsNullOrWhiteSpace(amil))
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
                if (guna2ComboBox1.SelectedValue.ToString() == "2")
                {
                    DisplaySavedData1();
                    MessageBox.Show("تم الاضافه  بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    guna2TextBox4.Focus();
                    guna2TextBox4.Clear();
                }
                else
                {
                    DisplaySavedData11();
                    MessageBox.Show("تم الاضافه  بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    guna2TextBox4.Focus();
                    guna2TextBox4.Clear();
                }

            
        }

        private void guna2TextBox8_TextChanged(object sender, EventArgs e)
        {
            try
            {
                // التحقق من القيم الفارغة أو غير الصالحة
                decimal value8 = string.IsNullOrWhiteSpace(guna2TextBox8.Text) ? 0 : Convert.ToDecimal(guna2TextBox8.Text);
                decimal value7 = string.IsNullOrWhiteSpace(guna2TextBox7.Text) ? 0 : Convert.ToDecimal(guna2TextBox7.Text);

                // حساب النتيجة
                decimal result = value8 - value7;

                // عرض النتيجة
                guna2TextBox6.Text = result.ToString();
            }
            catch (FormatException ex)
            {
                // معالجة الاستثناءات المتعلقة بالتنسيق
                MessageBox.Show($"هناك خطأ في التنسيق: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                // معالجة أي استثناءات أخرى
                MessageBox.Show($"حدث خطأ غير متوقع: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

            private void guna2TextBox7_TextChanged(object sender, EventArgs e)
        {
            try
            {
                // التحقق من القيم الفارغة أو غير الصالحة
                decimal value8 = string.IsNullOrWhiteSpace(guna2TextBox8.Text) ? 0 : Convert.ToDecimal(guna2TextBox8.Text);
                decimal value7 = string.IsNullOrWhiteSpace(guna2TextBox7.Text) ? 0 : Convert.ToDecimal(guna2TextBox7.Text);

                // حساب النتيجة
                decimal result = value8 - value7;

                // عرض النتيجة
                guna2TextBox6.Text = result.ToString();
            }
            catch (FormatException ex)
            {
                // معالجة الاستثناءات المتعلقة بالتنسيق
                MessageBox.Show($"هناك خطأ في التنسيق: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                // معالجة أي استثناءات أخرى
                MessageBox.Show($"حدث خطأ غير متوقع: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }

        private void guna2Button3_Click_1(object sender, EventArgs e)
        {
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
            dataTable.Columns.Add("مدين محلي", typeof(decimal));
            dataTable.Columns.Add("دائن محلي", typeof(decimal));
            dataTable.Columns.Add("مدين خارجي", typeof(decimal));
            dataTable.Columns.Add("دائن خارجي", typeof(decimal));
            dataTable.Columns.Add("القيد", typeof(string));         
            dataTable.Columns.Add("رقم الحساب", typeof(string));
            dataTable.Columns.Add("اسم الحساب", typeof(string));
            dataTable.Columns.Add("رقم القيد", typeof(string));
            dataTable.Columns.Add("العملة", typeof(string));
            dataTable.Columns.Add("البيان", typeof(string));
            dataTable.Columns.Add("التاريخ", typeof(DateTime));         
            dataTable.Columns.Add("مستخدم النظام", typeof(string));
            dataTable.Columns.Add("رقم القيد المزدوج", typeof(string));
            dataTable.Columns.Add("اجمالي الفارق", typeof(decimal));
            dataTable.Columns.Add("اجمالي مدين", typeof(decimal));
            dataTable.Columns.Add("اجمالي دائن", typeof(decimal));
            dataTable.Columns.Add("نوع القيد الرئيسي", typeof(string));


            // تعبئة DataTable بالبيانات من DataGridView
            foreach (DataGridViewRow dgv in dataGridView1.Rows)
            {
                if (dgv.IsNewRow) continue;
                dataTable.Rows.Add(
                    dgv.Cells[0].Value ?? DBNull.Value,
                    dgv.Cells[1].Value ?? DBNull.Value,
                    dgv.Cells[2].Value ?? DBNull.Value,
                    dgv.Cells[3].Value ?? DBNull.Value,
                    dgv.Cells[5].Value ?? DBNull.Value,
                    dgv.Cells[6].Value ?? DBNull.Value,
                    dgv.Cells[7].Value ?? DBNull.Value,
                    dgv.Cells[8].Value ?? DBNull.Value,
                    dgv.Cells[9].Value ?? DBNull.Value,
                     dgv.Cells[10].Value ?? DBNull.Value,
                      dgv.Cells[11].Value ?? DBNull.Value,
                      username,
                   dgv.Cells[8].Value ?? DBNull.Value,
                    guna2TextBox6.Text,
                     guna2TextBox8.Text,
                    guna2TextBox7.Text,
                    m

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

            ds.WriteXmlSchema("applicant13.xml");
            طباعه_الحركه_اليوميه xm = new طباعه_الحركه_اليوميه();
            CrystalReport4 crm = new CrystalReport4();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();
        }

        private void guna2Button4_Click(object sender, EventArgs e)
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

        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
           
        }
        //private void RestoreTransactionDetails(long GidID)
        //{
        //    try
        //    {
        //        // إنشاء اتصال مع قاعدة البيانات
        //        CON_1 dbConnection = new CON_1();
        //        SqlConnection connection = dbConnection.connect();

        //        // استعلام لاسترجاع البيانات من الجداول
        //        string query = @"SELECT 
        //                    GD.GidID AS 'رقم القيد', 
        //                    GD.Gtype AS 'القيد', 
        //                    GD.AcNu AS 'رقم الحساب', 
        //                    A.AcName AS 'اسم الحساب', 
        //                    GD.Amount AS 'المبلغ', 
        //                    GD.note AS 'الملاحظة', 
        //                    GD.SarfPrice AS 'سعر الصرف', 
        //                    GD.AmoFor AS 'مبلغ إضافي', 
        //                    GD.AmID AS 'العملة'
        //                 FROM GAIDDITELS GD
        //                 INNER JOIN ACCOUNT A ON GD.AcNu = A.AcNu
        //                 WHERE GD.GidID = @GidID";

        //        SqlCommand command = new SqlCommand(query, connection);
        //        command.Parameters.AddWithValue("@GidID", GidID);

        //        SqlDataAdapter adapter = new SqlDataAdapter(command);
        //        DataTable displayTable = new DataTable();

        //        // ملء البيانات في DataTable
        //        adapter.Fill(displayTable);

        //        // تخصيص البيانات حسب نوع القيد (مدين أو دائن)
        //        foreach (DataRow row in displayTable.Rows)
        //        {
        //            if (row["القيد"].ToString() == "1") // مدين
        //            {
        //                row["المبلغ"] = Convert.ToDecimal(row["Amount"]);
        //                row["مدين"] = row["المبلغ"];
        //                row["دائن"] = DBNull.Value;
        //            }
        //            else if (row["القيد"].ToString() == "2") // دائن
        //            {
        //                row["المبلغ"] = Convert.ToDecimal(row["Amount"]);
        //                row["دائن"] = row["المبلغ"];
        //                row["مدين"] = DBNull.Value;
        //            }

        //            // التعامل مع العملات الإضافية
        //            if (row["العملة"].ToString() != "2")
        //            {
        //                row["مبلغ إضافي"] = Convert.ToDecimal(row["AmoFor"]);
        //                row["سعر الصرف"] = Convert.ToDecimal(row["SarfPrice"]);
        //            }
        //        }

        //        // عرض البيانات في DataGridView
        //        dataGridView1.DataSource = displayTable;

        //        MessageBox.Show("تم استعادة البيانات بنجاح!", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show($"حدث خطأ أثناء استعادة البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //    }
        //}

        private void guna2Button7_Click(object sender, EventArgs e)
        {
           
                //// التأكد من أن المستخدم أدخل قيمة صحيحة
                //if (!string.IsNullOrWhiteSpace(guna2TextBox1.Text) && long.TryParse(guna2TextBox1.Text, out long gidID))
                //{
                //    try
                //    {
                //        // استدعاء الدالة لاستعادة البيانات بناءً على رقم القيد
                //        RestoreTransactionDetails(gidID);
                //    }
                //    catch (Exception ex)
                //    {
                //        MessageBox.Show($"حدث خطأ أثناء البحث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    }
                //}
                //else
                //{
                //    MessageBox.Show("الرجاء إدخال رقم قيد صالح.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                //}
            }

        

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {
            // تفريغ جميع TextBox 
            guna2TextBox2.Clear();
            guna2TextBox4.Clear();
            guna2TextBox3.Clear();
            guna2TextBox5.Clear();
            // تفريغ جميع ComboBox 
            comboBox3.SelectedIndex = -1;
            comboBox3.Text = string.Empty;
            // تفريغ DataGridView 
            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
        }
        private void ClearControls()
        {  // تفريغ جميع TextBox 
            guna2TextBox2.Clear();
            guna2TextBox4.Clear();
            guna2TextBox3.Clear();
            guna2TextBox5.Clear();
            // تفريغ جميع ComboBox 
            comboBox3.SelectedIndex = -1;
            comboBox3.Text = string.Empty;
            // تفريغ DataGridView 
            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("هل ترغب في اضافه قيد جديد هل انت متكد انه تم حفظ البيانات الحاله ؟", "تأكيد", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                ClearControls();
                // تنفيذ الوظيفة إذا اختار المستخدم "نعم"
                platformstatuse = 1;
                amladatasource();

                if (guna2ComboBox1.SelectedValue != null)
                {
                    try
                    {
                        selectedamlaID = Convert.ToInt32(guna2ComboBox1.SelectedValue);
                    }
                    catch
                    {
                        // معالجة الأخطاء هنا إذا لزم الأمر
                    }
                }

                if (m == "رصيد افتتاحي")
                {
                    label2.Visible = true;
                    label1.Visible = false;
                    SaveGAID();
                    guna2Button1.Visible = true;
                    guna2Button7.Visible = false;
                    guna2Button5.Text = "حفظ نهائي";
                }
                else
                {
                    label3.Text = "اضافه مز";
                    label2.Visible = false;
                    label1.Visible = true;
                    SaveGAID();
                    guna2Button1.Visible = true;
                    guna2Button7.Visible = false;
                    guna2Button5.Text = "حفظ نهائي";
                }

                ShawNamforCustomer();
                comboBox4.Text = "من ح";
            }
            else
            {
                // لا يتم تنفيذ أي شيء إذا اختار المستخدم "لا"
                MessageBox.Show("تم إلغاء العملية.", "إلغاء", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }



        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (m == "قيد مزدوج")
            {
                guna2Button7.Visible = true;
                guna2Button1.Visible = false;
                guna2Button5.Text = "حفظ التعديل";
                MessageBox.Show("تعليمات  لاستعاده القيود سجل رقم القيد واظغط على زر استعاده او قم بلاستعاده من خلال الاسهم ", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("لا يمكنك البحث هنا لقد تم استعاده جميع القيود تلقائيا", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
               
               
            }

          
            
          
        }

        private void comboBox3_KeyDown(object sender, KeyEventArgs e)
        {

           
            

        }

        private void guna2TextBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                string unitg = comboBox3.Text;
                string amil = guna2TextBox4.Text;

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
                if (string.IsNullOrWhiteSpace(amil))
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
                if (guna2ComboBox1.SelectedValue.ToString() == "2")
                {
                    DisplaySavedData1();
                    MessageBox.Show("تم الاضافه  بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    guna2TextBox4.Focus();
                    guna2TextBox4.Clear();
                }
                else
                {
                    DisplaySavedData11();
                    MessageBox.Show("تم الاضافه  بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    guna2TextBox4.Focus();
                    guna2TextBox4.Clear();
                }
            }
            }

        private void comboBox3_Enter(object sender, EventArgs e)
        {
        }

        private void guna2TextBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            // التحقق من أن المفتاح المدخل هو رقم أو علامة عشرية أو مفتاح تحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // السماح بإدخال العلامة العشرية لمرة واحدة فقط
            if ((e.KeyChar == '.') && ((sender as Guna.UI2.WinForms.Guna2TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }

        private void guna2TextBox5_KeyPress(object sender, KeyPressEventArgs e)
        {  // التحقق من أن المفتاح المدخل هو رقم أو علامة عشرية أو مفتاح تحكم
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // السماح بإدخال العلامة العشرية لمرة واحدة فقط
            if ((e.KeyChar == '.') && ((sender as Guna.UI2.WinForms.Guna2TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }

        private void guna2ComboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox1.SelectedValue != null && guna2ComboBox1.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox5.Text = guna2TextBox4.Text;
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }
        }

        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void الدليلالمحاسبيToolStripMenuItem_Click(object sender, EventArgs e)
        {
            دليل_الحسابات n = new دليل_الحسابات(userID, username);
            n.ShowDialog();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            ShawNamforCustomer();
        }

        private void كشفحسابToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تقارير_الحسابات b = new تقارير_الحسابات(userID, username);
            b.ShowDialog();
        }

        private void guna2TextBox4_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                comboBox4.Focus(); // الانتقال إلى textBox2
                comboBox4.BackColor = Color.LightBlue;
            }
        }

        private void تقاريرشراءالجربToolStripMenuItem_Click(object sender, EventArgs e)
        {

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

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox3.SelectedItem == null)
                return;

            if (!(comboBox3.SelectedItem is DataRowView row))
                return;

            long accountNumber = Convert.ToInt64(row["AcNu"]);

            if (guna2ComboBox1.SelectedValue == null)
                return;

            string currency = guna2ComboBox1.SelectedValue.ToString();

            var result = GetAccountBalance(accountNumber, currency);

            guna2TextBox10.Text = result.Balance.ToString("N2");
            guna2HtmlLabel17.Text = result.Status; // لكم / عليكم
        }
    }
}
