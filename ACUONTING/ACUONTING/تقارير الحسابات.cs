using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Drawing.Printing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.Windows.Forms;

namespace ACUONTING
{
    public partial class تقارير_الحسابات : Form
    {
        CON_1 dbconnection = new CON_1();

        private int selectedamlaID;

        private int selectedFarmID;





        private string amount;
        private string userID;
        private string username;
        private int yearNumber;
        private string connectionString;

        public تقارير_الحسابات(string userID, string username)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;

            this.Text = "قائمة تقارير الحسابات - مستخدم النظام   " + username;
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
        private void تقارير_الحسابات_Load(object sender, EventArgs e)
        {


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



            guna2ComboBox1.SelectedItem = "كشف تفصلي حسب التاريخ المحدد والعمله المحدده معا رصيد سابق";
            ShawNam();
            dateTimePicker1.Value = DateTime.Now;
            dateTimePicker2.Value = DateTime.Now;
        }


        private void guna2Button4_Click(object sender, EventArgs e)
        {
            showbalinceofaccount();
        }






        private void guna2Button1_Click(object sender, EventArgs e)
        {
            //if (checkBox1.Checked)
            //{

            //}
            //else
            //{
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
            dataTable.Columns.Add("مدين", typeof(decimal));
            dataTable.Columns.Add("دائن", typeof(decimal));
            dataTable.Columns.Add("الرصيد", typeof(decimal));
            dataTable.Columns.Add("له/عليه", typeof(string));
            dataTable.Columns.Add("رقم القيد", typeof(string));
            dataTable.Columns.Add("نوع القيد", typeof(string));
            dataTable.Columns.Add("البيان", typeof(string));
            dataTable.Columns.Add("التاريخ", typeof(DateTime));
            dataTable.Columns.Add("العملة", typeof(string));
            dataTable.Columns.Add("اسم الحساب", typeof(string));
            dataTable.Columns.Add("من تاريخ", typeof(DateTime));
            dataTable.Columns.Add("الى تاريخ", typeof(DateTime));
            dataTable.Columns.Add("اجمالي الرصيد", typeof(decimal));
            dataTable.Columns.Add("حاله الرصيد", typeof(string));
            dataTable.Columns.Add("مستخدم النظام", typeof(string));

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
                    guna2ComboBox2.Text,
                    comboBox2.Text,
                    dateTimePicker1.Value.Date,
                    dateTimePicker2.Value.Date,
                    guna2TextBox1.Text.ToString(),
                    guna2HtmlLabel8.Text.ToString(),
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

            ds.WriteXmlSchema("applicant1.xml");
            طباعه_كشف_حساب xm = new طباعه_كشف_حساب();
            CrystalReport2 crm = new CrystalReport2();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();


        }


        private void comboBox2_Enter(object sender, EventArgs e)
        {

        }

        private void comboBox2_DragEnter(object sender, DragEventArgs e)
        {

        }
        private void showbalinceofaccount()
        {






            if (guna2ComboBox1.SelectedItem.ToString() == "كشف بجميع العملات")
            {
                LoadTotalBalances();
            }
            else if (guna2ComboBox1.SelectedItem.ToString() == "كشف لجميع الحسابات حسب التاريخ المحدد")
            {
                searchforallaccountwithdatedetermin();
            }
            else if (guna2ComboBox1.SelectedItem.ToString() == "كشف لجميع الحسابات بدون تاريخ محدد")
            {
                searchforallaccountwithoutdatedetermin();
            }
            else if (guna2ComboBox1.SelectedItem.ToString() == "كشف حسب الحساب الرئيسي")
            {
                try
                {
                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = dateTimePicker1.Value.Date;
                    DateTime endDate = dateTimePicker2.Value.Date.AddDays(1).AddTicks(-1); ;
                    string accountName = comboBox2.Text;

                    // الاتصال بقاعدة البيانات لاستخراج رقم الحساب بناءً على الاسم
                    CON_1 dbConnection = new CON_1();
                    SqlConnection connection = dbConnection.connect();

                    string getAccountNumberQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AcName";
                    SqlCommand getAccountNumberCommand = new SqlCommand(getAccountNumberQuery, connection);
                    getAccountNumberCommand.Parameters.AddWithValue("@AcName", accountName);

                    object result = getAccountNumberCommand.ExecuteScalar();
                    if (result == null)
                    {
                        MessageBox.Show("اسم الحساب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        dbConnection.disconnect();
                        return;
                    }

                    string accountNumberPrefix = result.ToString(); // تحويل رقم الحساب إلى نص لاستخدامه مع LIKE
                    dbConnection.disconnect();

                    // التحقق من اختيار "كافة المستندات"

                    // استدعاء الدالة التي تحسب أرصدة الحسابات
                    CombinedSearch combinedSearch = new CombinedSearch(connectionString);
                    DataTable balances = combinedSearch.balanceofmainaccont(startDate, endDate, accountNumberPrefix);

                    // عرض النتائج في DataGridView مثلاً (لو موجود)
                    dataGridView1.DataSource = balances;
                }

                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

            }
            else if (guna2ComboBox1.SelectedItem.ToString() == "كشف تفصلي حسب التاريخ المحدد والعمله المحدده معا رصيد سابق")
            {


                try
                {

                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = dateTimePicker1.Value.Date;
                    DateTime endDate = dateTimePicker2.Value.Date.AddDays(1).AddTicks(-1); ;
                    string currency = guna2ComboBox2.SelectedValue.ToString();
                    string accountName = comboBox2.Text;

                    // الاتصال بقاعدة البيانات لاستخراج رقم الحساب بناءً على الاسم
                    CON_1 dbConnection = new CON_1();
                    SqlConnection connection = dbConnection.connect();

                    string getAccountNumberQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AcName";
                    SqlCommand getAccountNumberCommand = new SqlCommand(getAccountNumberQuery, connection);
                    getAccountNumberCommand.Parameters.AddWithValue("@AcName", accountName);

                    object result = getAccountNumberCommand.ExecuteScalar();
                    if (result == null)
                    {
                        MessageBox.Show("اسم الحساب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        dbConnection.disconnect();
                        return;
                    }

                    long accountNumber = Convert.ToInt64(result);
                    dbConnection.disconnect();

                    // التحقق من اختيار "كافة المستندات"

                    // استدعاء الكلاس لتنفيذ البحث
                    CombinedSearch combinedSearch = new CombinedSearch(connectionString);
                    DataTable combinedResults = combinedSearch.SearchAllDocuments(startDate, endDate, currency, accountNumber);

                    // استرجاع الرصيد السابق
                    decimal previousBalance = 0;
                    DataRow previousBalanceRow = null;
                    foreach (DataRow row in combinedResults.Rows)
                    {
                        if (row["البيان"].ToString() == "رصيد سابق")
                        {
                            previousBalance = Convert.ToDecimal(row["الرصيد"]);
                            previousBalanceRow = row;
                            break;
                        }
                    }

                    // إذا كان الرصيد السابق صفرًا، احذف الصف من DataTable
                    if (previousBalance == 0 && previousBalanceRow != null)
                    {
                        combinedResults.Rows.Remove(previousBalanceRow);
                    }

                    // تحديث الأعمدة "مدين" و"دائن" للرصيد السابق إذا كان موجودًا
                    if (previousBalanceRow != null && previousBalance != 0)
                    {
                        if (previousBalance > 0)
                        {
                            previousBalanceRow["مدين"] = previousBalance; // إذا كان الرصيد السابق عليه (مدين)
                        }
                        else if (previousBalance < 0)
                        {
                            previousBalanceRow["دائن"] = Math.Abs(previousBalance); // إذا كان الرصيد السابق له (دائن)
                        }
                    }

                    // دمج الرصيد السابق في الحسابات
                    decimal totalDebit = previousBalance > 0 ? previousBalance : 0;
                    decimal totalCredit = previousBalance < 0 ? Math.Abs(previousBalance) : 0;
                    decimal balance = previousBalance;

                    for (int i = previousBalanceRow != null && previousBalance != 0 ? 1 : 0; i < combinedResults.Rows.Count; i++) // البدء من الصف الثاني إذا كان هناك رصيد سابق لتجنب صف "الرصيد السابق"
                    {
                        decimal debit = Convert.ToDecimal(combinedResults.Rows[i]["مدين"]);
                        decimal credit = Convert.ToDecimal(combinedResults.Rows[i]["دائن"]);

                        totalDebit += debit;
                        totalCredit += credit;
                        balance += (debit - credit);

                        // تحديث الرصيد في الجدول
                        combinedResults.Rows[i]["الرصيد"] = balance;
                        combinedResults.Rows[i]["لكم/عليكم"] = balance >= 0 ? "عليكم" : "لكم";
                    }

                    // عرض البيانات في DataGridView
                    dataGridView1.DataSource = combinedResults;

                    // تحديث واجهة المستخدم بالإجماليات
                    guna2TextBox2.Text = totalDebit.ToString("N2");
                    guna2TextBox3.Text = totalCredit.ToString("N2");
                    guna2TextBox1.Text = Math.Abs(balance).ToString("N2");
                    guna2HtmlLabel8.Text = balance >= 0 ? "عليكم" : "لكم";

                    // تخصيص الألوان لتمييز صف الرصيد السابق إذا كان موجودًا
                    if (previousBalanceRow != null && previousBalance != 0)
                    {
                        foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
                        {
                            if (gridViewRow.Cells["البيان"].Value.ToString() == "رصيد سابق") // افتراض أن "البيان" يحتوي على "رصيد سابق"
                            {
                                gridViewRow.DefaultCellStyle.BackColor = Color.Yellow; // يمكنك اختيار اللون المناسب
                                break; // قم بتلوين الصف الأول الذي يحتوي على "رصيد سابق" فقط
                            }
                        }
                    }


                }
                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

            }

            else if (guna2ComboBox1.SelectedItem.ToString() == "كشف تفصيلي حسب التاريخ المحدد بدون رصيد سابق")
            {
                try
                {
                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = dateTimePicker1.Value.Date;
                    DateTime endDate = dateTimePicker2.Value.Date.AddDays(1).AddTicks(-5); // إضافة 1 يوم إلى النهاية
                    string currency = guna2ComboBox2.SelectedValue.ToString();
                    string accountName = comboBox2.Text;

                    // الاتصال بقاعدة البيانات لاستخراج رقم الحساب بناءً على الاسم
                    CON_1 dbConnection = new CON_1();
                    SqlConnection connection = dbConnection.connect();

                    string getAccountNumberQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AcName";
                    SqlCommand getAccountNumberCommand = new SqlCommand(getAccountNumberQuery, connection);
                    getAccountNumberCommand.Parameters.AddWithValue("@AcName", accountName);

                    object result = getAccountNumberCommand.ExecuteScalar();
                    if (result == null)
                    {
                        MessageBox.Show("اسم الحساب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        dbConnection.disconnect();
                        return;
                    }

                    long accountNumber = Convert.ToInt64(result);
                    dbConnection.disconnect();

                    // استدعاء الكلاس لتنفيذ البحث بدون رصيد سابق
                    CombinedSearch combinedSearch = new CombinedSearch(connectionString);
                    DataTable combinedResults = combinedSearch.SearchAllDocumentsWithoutPreviousBalance(startDate, endDate, currency, accountNumber);

                    // عرض البيانات في DataGridView
                    dataGridView1.DataSource = combinedResults;

                    // حساب الإجماليات
                    decimal totalDebit = 0;
                    decimal totalCredit = 0;

                    foreach (DataRow row in combinedResults.Rows)
                    {
                        totalDebit += Convert.ToDecimal(row["مدين"]);
                        totalCredit += Convert.ToDecimal(row["دائن"]);
                    }

                    decimal balance = totalDebit - totalCredit;

                    guna2TextBox2.Text = totalDebit.ToString("N2");
                    guna2TextBox3.Text = totalCredit.ToString("N2");
                    guna2TextBox1.Text = Math.Abs(balance).ToString("N2");
                    guna2HtmlLabel8.Text = balance >= 0 ? "عليكم" : "لكم";
                }
                catch (Exception ex)
                {
                    MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }


        }
        private void comboBox2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                showbalinceofaccount();
            }
        }


        private void dateTimePicker1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                showbalinceofaccount();
            }
        }

        private void dateTimePicker2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                showbalinceofaccount();
            }
        }

        private void LoadTotalBalances()
        {
            try
            {
                string accountName = comboBox2.Text;

                // الاتصال بقاعدة البيانات لاستخراج رقم الحساب بناءً على الاسم
                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();

                string getAccountNumberQuery = "SELECT AcNu FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand getAccountNumberCommand = new SqlCommand(getAccountNumberQuery, connection);
                getAccountNumberCommand.Parameters.AddWithValue("@AcName", accountName);

                object result = getAccountNumberCommand.ExecuteScalar();
                if (result == null)
                {
                    MessageBox.Show("اسم الحساب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dbConnection.disconnect();
                    return;
                }

                long accountNumber = Convert.ToInt64(result);
                dbConnection.disconnect();


                // long accountNumber = Convert.ToInt64(comboBoxAccountNumber.SelectedValue);

                CombinedSearch combinedSearch = new CombinedSearch(connectionString);
                DataTable totalBalances = combinedSearch.GetTotalBalancesByCurrency(accountNumber);

                if (totalBalances != null)
                {
                    dataGridView1.DataSource = totalBalances;
                }
                else
                {
                    MessageBox.Show("No data available.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading total balances: {ex.Message}");
            }
        }

        private void searchforallaccountwithoutdatedetermin()
        {
            try
            {
                // استدعاء الدالة من الكلاس الخاص بك
                CombinedSearch yourClassInstance = new CombinedSearch(connectionString);
                DataTable result = yourClassInstance.GetAllAccountBalancesByCurrency();

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = result;

                // تحسين عرض الأعمدة
                dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            }
            catch (Exception ex)
            {
                // التعامل مع الأخطاء
                MessageBox.Show("حدث خطأ: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }
        private void searchforallaccountwithdatedetermin()
        {
            try
            {

                // استرداد التواريخ من عناصر الواجهة (TextBox أو DatePicker)
                DateTime startDate = dateTimePicker1.Value.Date;
                DateTime endDate = dateTimePicker2.Value.Date.AddDays(1).AddTicks(-1); ;

                // استدعاء الدالة من الكلاس الخاص بك
                CombinedSearch yourClassInstance = new CombinedSearch(connectionString);
                DataTable result = yourClassInstance.GetAccountBalancesByDateRange(startDate, endDate);

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = result;

                // تحسين عرض الأعمدة
                dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            }
            catch (Exception ex)
            {
                // التعامل مع الأخطاء
                MessageBox.Show("حدث خطأ: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }
        private void guna2Button2_Click(object sender, EventArgs e)
        {


            printdataforalldata();


        }
        private void printdataforalldata()
        {
            //if (checkBox1.Checked)
            //{
            //    // التعامل مع حالة الاختيار (إذا كانت مطلوبة)
            //}
            //else
            //{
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
            dataTable.Columns.Add("رقم الحساب", typeof(long));
            dataTable.Columns.Add("اسم الحساب", typeof(string));
            dataTable.Columns.Add("العملة", typeof(string));
            dataTable.Columns.Add("مدين", typeof(decimal));
            dataTable.Columns.Add("دائن", typeof(decimal));
            dataTable.Columns.Add("الرصيد", typeof(decimal));
            dataTable.Columns.Add("لكم/عليكم", typeof(string));
            dataTable.Columns.Add("من تاريخ", typeof(DateTime));
            dataTable.Columns.Add("الى تاريخ", typeof(DateTime));

            decimal totalDebit = 0;
            decimal totalCredit = 0;
            decimal totalBalance = 0;

            // تعبئة DataTable بالبيانات من DataGridView
            foreach (DataGridViewRow dgv in dataGridView1.Rows)
            {
                if (dgv.IsNewRow) continue;

                decimal debit = Convert.ToDecimal(dgv.Cells["مدين"].Value ?? 0);
                decimal credit = Convert.ToDecimal(dgv.Cells["دائن"].Value ?? 0);
                decimal balance = Convert.ToDecimal(dgv.Cells["الرصيد"].Value ?? 0);

                totalDebit += debit;
                totalCredit += credit;
                totalBalance += balance;

                dataTable.Rows.Add(
                    dgv.Cells["رقم الحساب"].Value ?? DBNull.Value,
                    dgv.Cells["اسم الحساب"].Value ?? DBNull.Value,
                    dgv.Cells["العملة"].Value ?? DBNull.Value,
                    debit,
                    credit,
                    balance,
                    dgv.Cells["لكم/عليكم"].Value ?? DBNull.Value,
                    dateTimePicker1.Value.Date,
                    dateTimePicker2.Value.Date
                );
            }

            ds.Tables.Add(dataTable);

            // جدول ملخص الإجماليات
            DataTable summaryTable = new DataTable();
            summaryTable.Columns.Add("اجمالي_مدين", typeof(decimal));
            summaryTable.Columns.Add("اجمالي_دائن", typeof(decimal));
            summaryTable.Columns.Add("اجمالي_الرصيد", typeof(decimal));
            summaryTable.Rows.Add(totalDebit, totalCredit, totalBalance);
            ds.Tables.Add(summaryTable);

            // بيانات الشركة
            DataTable companyTable = new DataTable();
            companyTable.Columns.Add("اسم الشركة", typeof(string));
            companyTable.Columns.Add("الوصف العربي", typeof(string));
            companyTable.Columns.Add("الوصف الإنجليزي", typeof(string));
            companyTable.Columns.Add("الهاتف", typeof(string));
            companyTable.Columns.Add("الفاكس", typeof(string));
            companyTable.Columns.Add("الصورة", typeof(byte[]));
            companyTable.Rows.Add(companyName, arabicDesc, englishDesc, phone, fax, photoBytes);
            ds.Tables.Add(companyTable);

            ds.WriteXmlSchema("reportforallcounts.xml");

            طباعه_كشف_حساب xm = new طباعه_كشف_حساب();
            reportforallaccountsbalince crm = new reportforallaccountsbalince();
            crm.SetDataSource(ds);
            xm.crystalReportViewer1.ReportSource = crm;
            xm.crystalReportViewer1.Refresh();
            xm.Show();

        }


        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (guna2ComboBox2.SelectedValue != null)
            {
                try
                {
                    selectedFarmID = Convert.ToInt32(guna2ComboBox2.SelectedValue);

                }
                catch
                {

                }
            }
            else
            {
                MessageBox.Show("لم يتم تحديد أي جربة، يرجى تحديد الجربة ");
            }

        }

    }
}
