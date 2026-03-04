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

namespace ACUONTING
{
    public partial class القيود : Form
    {
        CON_1 dbconnection = new CON_1();
        private int selectedamlaID;
        private string userID;
        private string username;
        private int platformstatute;
              private long accountNumber22;

        private string connectionString;
        public القيود(string userID, string username)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
           
            this.Text = "قائمةالقيود اليومية - مستخدم النظام   " + username;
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
            comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox1.AutoCompleteSource = AutoCompleteSource.CustomSource;
            comboBox1.AutoCompleteCustomSource = accountsCollection;
        }
        private void ShawNam2()
        {
            AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();

                // التحقق من وجود الحساب في جدول العملاء
                string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank =5 OR AcRank= 4";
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
                               "OUTPUT INSERTED.GidID VALUES (NULL, @note, @dateadd, NULL, @useradd, NULL, @AmID, @YerDate, 1, @GaidType)";

                SqlCommand command = new SqlCommand(query, connection, transaction);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة وأنواع البيانات
               
                command.Parameters.AddWithValue("@note", !string.IsNullOrWhiteSpace(textBox3.Text) ? (object)textBox3.Text : DBNull.Value);
                command.Parameters.AddWithValue("@dateadd", DateTime.Now);
                command.Parameters.AddWithValue("@useradd", int.TryParse(userID, out int userAdd) ? (object)userAdd : DBNull.Value);
                command.Parameters.AddWithValue("@AmID", guna2ComboBox2.SelectedValue != null && long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID) ? (object)amID : DBNull.Value);
                command.Parameters.AddWithValue("@YerDate",4);
                command.Parameters.AddWithValue("@GaidType", "قيد بسيط");

                // تنفيذ الاستعلام واسترجاع رقم القيد بعد الإدخال
                var result = command.ExecuteScalar();

                if (result != null && long.TryParse(result.ToString(), out insertedGidID))
                {
                    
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
        //private void ProcessSupplierPayment()
        //{
        //    try
        //    {
        //        using (CON_1 db = new CON_1())
        //        {
        //            SqlConnection conn = db.connect();
        //            if (conn == null) return;

        //            // 1. الحصول على نوع الحساب من جدول ACCUONT
        //            string accountType = "";
        //            using (SqlCommand cmd = new SqlCommand("SELECT AcType FROM ACCOUNT WHERE AcNu = @AcNu", conn))
        //            {
        //                cmd.Parameters.AddWithValue("@AcNu", accountNumber22);
        //                object result = cmd.ExecuteScalar();

        //                if (result == null)
        //                {
        //                    MessageBox.Show("رقم الحساب غير موجود في جدول ACCUONT.");
        //                    return;
        //                }

        //                accountType = result.ToString();
        //            }

        //            // 2. تحقق إن نوع الحساب مورد
        //            if (accountType == "مورد")
        //            {
        //                // 3. أخذ المبلغ من TextBox
        //                if (!decimal.TryParse(guna2TextBox1.Text.Trim(), out decimal amount))
        //                {
        //                    MessageBox.Show("يرجى إدخال مبلغ صحيح.");
        //                    return;
        //                }

        //                // 4. استدعاء الدالة لإضافة المبلغ
        //              //  payforwonerfarmer obj = new payforwonerfarmer();
        //             //   bool success = obj.AddAmountToHarvestPaid(accountNumber22, amount);


        //                if (success)
        //                    MessageBox.Show("تمت العملية بنجاح ✅");
        //                else
        //                    MessageBox.Show("فشلت العملية ❌");
        //            }
        //            else
        //            {
        //                MessageBox.Show("نوع الحساب ليس مورد.");
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("حدث خطأ: " + ex.Message);
        //    }
        //}


        private void SaveGAIDDetails1(long gidID)
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                // رقم الحساب مأخوذ مباشرة من ComboBox1 (مضمون بالفالديشن)
                if (comboBox1.SelectedValue == null)
                    throw new Exception("رقم الحساب غير موجود");

                long accountNumber = Convert.ToInt64(comboBox1.SelectedValue);

                // لو كنت محتاجه في مكان ثاني
                accountNumber22 = accountNumber;

                string detailsQuery = @"
            INSERT INTO GAIDDITELS
            (GidID, Gtype, AcNu, Amount, note, SarfPrice, AmoFor, AmID)
            VALUES
            (@GidID, @Gtype, @AcNu, @Amount, @note, @SarfPrice, @AmoFor, @AmID)";

                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@GidID", gidID);
                detailsCommand.Parameters.AddWithValue("@Gtype", 1);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);

                detailsCommand.Parameters.AddWithValue(
                    "@Amount",
                    decimal.TryParse(guna2TextBox1.Text, out decimal amount)
                        ? (object)amount
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@note",
                    !string.IsNullOrWhiteSpace(textBox3.Text)
                        ? (object)textBox3.Text
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@SarfPrice",
                    decimal.TryParse(guna2TextBox4.Text, out decimal sarfPrice)
                        ? (object)sarfPrice
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@AmoFor",
                    decimal.TryParse(guna2TextBox3.Text, out decimal amoFor)
                        ? (object)amoFor
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@AmID",
                    guna2ComboBox2.SelectedValue != null &&
                    long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID)
                        ? (object)amID
                        : DBNull.Value);

                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                    transaction.Rollback();

                MessageBox.Show(
                    $"حدث خطأ أثناء حفظ تفاصيل القيد:\n{ex.Message}",
                    "خطأ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private void SaveGAIDDetails2(long gidID)
        {
            SqlConnection connection = null;
            SqlTransaction transaction = null;

            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();
                transaction = connection.BeginTransaction();

                // رقم الحساب مأخوذ مباشرة من الـ ComboBox (مضمون بالفالديشن)
                if (comboBox2.SelectedValue == null)
                    throw new Exception("رقم الحساب غير موجود");

                long accountNumber = Convert.ToInt64(comboBox2.SelectedValue);

                string detailsQuery = @"
            INSERT INTO GAIDDITELS
            (GidID, Gtype, AcNu, Amount, note, SarfPrice, AmoFor, AmID)
            VALUES
            (@GidID, @Gtype, @AcNu, @Amount, @note, @SarfPrice, @AmoFor, @AmID)";

                SqlCommand detailsCommand = new SqlCommand(detailsQuery, connection, transaction);

                detailsCommand.Parameters.AddWithValue("@GidID", gidID);
                detailsCommand.Parameters.AddWithValue("@Gtype", 2);
                detailsCommand.Parameters.AddWithValue("@AcNu", accountNumber);

                detailsCommand.Parameters.AddWithValue(
                    "@Amount",
                    decimal.TryParse(guna2TextBox1.Text, out decimal amount)
                        ? (object)amount
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@note",
                    !string.IsNullOrWhiteSpace(textBox4.Text)
                        ? (object)textBox4.Text
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@SarfPrice",
                    decimal.TryParse(guna2TextBox4.Text, out decimal sarfPrice)
                        ? (object)sarfPrice
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@AmoFor",
                    decimal.TryParse(guna2TextBox3.Text, out decimal amoFor)
                        ? (object)amoFor
                        : DBNull.Value);

                detailsCommand.Parameters.AddWithValue(
                    "@AmID",
                    guna2ComboBox2.SelectedValue != null &&
                    long.TryParse(guna2ComboBox2.SelectedValue.ToString(), out long amID)
                        ? (object)amID
                        : DBNull.Value);

                detailsCommand.ExecuteNonQuery();
                transaction.Commit();
            }
            catch (Exception ex)
            {
                if (transaction != null)
                    transaction.Rollback();

                MessageBox.Show(
                    $"حدث خطأ أثناء حفظ تفاصيل القيد:\n{ex.Message}",
                    "خطأ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                if (connection != null && connection.State == System.Data.ConnectionState.Open)
                    connection.Close();
            }
        }

        private void DisplaySavedData(long gidID)
        {
            // الاتصال بقاعدة البيانات باستخدام CON_1 لاسترجاع بيانات القيد المحفوظ
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            string query = @"
        SELECT 
            G.GidID, G.dateadd, G.note, G.useradd, 
            GD.AcNu, G.GaidType, GD.Amount, GD.Gtype,
            G.AmID, A.AcName
        FROM 
            GAID G
            INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
            INNER JOIN ACCOUNT A ON GD.AcNu = A.AcNu
        WHERE 
            G.GidID = @GidID
        ORDER BY GD.Gtype"; // ترتيب البيانات حسب نوع العملية

            SqlCommand command = new SqlCommand(query, connection);
            command.Parameters.AddWithValue("@GidID", gidID);

            SqlDataAdapter adapter = new SqlDataAdapter(command);
            DataTable result = new DataTable();
            adapter.Fill(result);

            // إضافة الأعمدة المطلوبة إلى DataGridView
            DataTable displayTable = new DataTable();
            displayTable.Columns.Add("مدين", typeof(decimal));
            displayTable.Columns.Add("دائن", typeof(decimal));
            displayTable.Columns.Add("القيد", typeof(string));
            displayTable.Columns.Add("اسم الحساب", typeof(string));
            displayTable.Columns.Add("رقم القيد", typeof(string));
            displayTable.Columns.Add("العملة", typeof(string));
            displayTable.Columns.Add("البيان", typeof(string));
            displayTable.Columns.Add("تاريخ القيد", typeof(DateTime));
            displayTable.Columns.Add("مستخدم النظام", typeof(string));

            foreach (DataRow row in result.Rows)
            {
                decimal debit = 0;
                decimal credit = 0;
                string transactionType = "";
                if (row["Gtype"].ToString() == "1") // مدين
                {
                    debit = Convert.ToDecimal(row["Amount"]);
                    transactionType = "/من ح";
                }
                else if (row["Gtype"].ToString() == "2") // دائن
                {
                    credit = Convert.ToDecimal(row["Amount"]);
                    transactionType = "/الى ح";
                }

                displayTable.Rows.Add(
                    debit,
                    credit,
                    transactionType,
                    row["AcName"],
                    row["GidID"],
                    row["AmID"],
                    row["note"],
                    Convert.ToDateTime(row["dateadd"]),
                    row["useradd"]
                );
            }

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = displayTable;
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

        private void القيود_Load(object sender, EventArgs e)
        {
            ShawNamforboxs();
            ShawNamforboxs1();
            guna2TextBox1.Focus();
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
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
          //  ShawNam2();
            //ShawNam();

        }
        private void cleare()
        {
            guna2TextBox1.Clear();
            guna2TextBox1.Focus();
            textBox3.Clear();
           

            // إعادة تعيين الكومبو بوكسات إلى الحالة الافتراضية
            comboBox1.SelectedIndex = -1;
           
            comboBox2.SelectedIndex = -1;
        }
        private void guna2Button1_Click(object sender, EventArgs e)
        {
            if (platformstatute == 0)
            {
                string unitg = comboBox1.Text;
                string amil = comboBox2.Text;
                string amount = guna2TextBox1.Text;
                bool isValid = true;
                if (string.IsNullOrWhiteSpace(amount))
                {
                    guna2TextBox1.BackColor = Color.Blue;
                    isValid = false;
                }
                else
                {
                    guna2TextBox1.BackColor = Color.White;
                }
                if (string.IsNullOrWhiteSpace(unitg))
                {
                    comboBox1.BackColor = Color.Blue;
                    isValid = false;
                }
                else
                {
                    comboBox1.BackColor = Color.White;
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
                long gidID = SaveGAID();

                // حفظ تفاصيل القيد باستخدام رقم القيد
                SaveGAIDDetails1(gidID);
                SaveGAIDDetails2(gidID);
                SomeMethodToDeductAmount();
                SomeMethodToAddAmount();
                DisplaySavedData(gidID);
                platformstatute = 1;
                cleare();
                MessageBox.Show("تم حفظ  القيد بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("تم حفظ هذه البيانات يرجى اختيار جديد لعمليه حفظ جديده", "", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {

            PrintDocument printDocument = new PrintDocument();

            // يمكن تمرير اسم المستخدم من الواجهة
                string headerTitle = "قيد بسيط"; // يمكن تمرير العنوان من الواجهة
                PrintHelper printHelper = new PrintHelper(dataGridView1, username, headerTitle);

                printDocument.PrintPage += new PrintPageEventHandler((sndr, args) => printHelper.PrintDocument(args));

                PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
                printPreviewDialog.Document = printDocument;
                printPreviewDialog.ShowDialog();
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
                        guna2TextBox4.Text = accountAmount.ToString();

                        // التحقق من صحة النصوص قبل التحويل
                        if (decimal.TryParse(guna2TextBox1.Text, out decimal value1))
                        {
                            decimal result = value1 * accountAmount;
                            guna2TextBox3.Text = result.ToString();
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

            string accountName = comboBox2.Text;
            decimal amount = Convert.ToDecimal(guna2TextBox3.Text);

            addAmountManager.AddAmount(accountName, amount);


        }

        public void SomeMethodToDeductAmount()
        {
            CON_1 dbConnection = new CON_1();
            DeductAmountManager deductAmountManager = new DeductAmountManager(dbConnection);

            string accountName = comboBox1.Text;
            decimal amount = Convert.ToDecimal(guna2TextBox3.Text);

            deductAmountManager.DeductAmount(accountName, amount);


        }

        private void guna2TextBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                comboBox1.Focus(); // الانتقال إلى textBox2

            }
        }

        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox3.Text = guna2TextBox1.Text;
                guna2TextBox4.Text = "0";
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }
        }

        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {
            if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
            {
                // استدعاء الدالة إذا كانت القيمة المختارة تساوي 1
                guna2TextBox3.Text = guna2TextBox1.Text;
            }
            else
            {
                Amla(); // يمكنك إضافة منطق آخر أو تركه فارغًا إذا لم ترغب في تنفيذ أي شيء آخر
            }
        }

        private void guna2TextBox1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void guna2TextBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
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

        private void guna2TextBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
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

        private void guna2TextBox1_Enter(object sender, EventArgs e)
        {

            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.LightBlue; // تغيير لون الخلفية إلى الأصفر عند التركيز
            }

        }

        private void guna2TextBox1_Leave(object sender, EventArgs e)
        {


            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.White; // إعادة لون الخلفية إلى الأبيض عند المغادرة
            }

        }

        private void comboBox1_Leave(object sender, EventArgs e)
        {

            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.White; // إعادة لون الخلفية إلى الأبيض عند المغادرة
            }

        }

        private void comboBox1_Enter(object sender, EventArgs e)
        {


            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.LightBlue; // تغيير لون الخلفية إلى الأصفر عند التركيز
            }

        }

        private void comboBox2_Enter(object sender, EventArgs e)
        {

            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.LightBlue; // تغيير لون الخلفية إلى الأصفر عند التركيز
            }

        }

        private void comboBox2_Leave(object sender, EventArgs e)
        {

            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.White; // إعادة لون الخلفية إلى الأبيض عند المغادرة
            }

        }

        private void guna2TextBox2_Enter(object sender, EventArgs e)
        {


            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.LightBlue; // تغيير لون الخلفية إلى الأصفر عند التركيز
            }

        }

        private void guna2TextBox2_Leave(object sender, EventArgs e)
        {

            TextBox textBox = sender as TextBox;
            if (textBox != null)
            {
                textBox.BackColor = Color.White; // إعادة لون الخلفية إلى الأبيض عند المغادرة
            }

        }
        private void ShawNamforboxs()
        {

            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable employee = new DataTable();



                string query = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        employee.Load(BoxReader);
                    }
                }


                comboBox2.DataSource = employee;

                comboBox2.DisplayMember = "AcName";
                comboBox2.ValueMember = "AcNu";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in employee.Rows)
                {
                    FarmsCollection.Add(row["AcName"].ToString());
                }

                comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox2.AutoCompleteCustomSource = FarmsCollection;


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
        private void ShawNamforboxs1()
        {

            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable employee = new DataTable();



                string query = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        employee.Load(BoxReader);
                    }
                }


                comboBox1.DataSource = employee;

                comboBox1.DisplayMember = "AcName";
                comboBox1.ValueMember = "AcNu";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in employee.Rows)
                {
                    FarmsCollection.Add(row["AcName"].ToString());
                }

                comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox1.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox1.AutoCompleteCustomSource = FarmsCollection;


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
        private void comboBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                textBox3.Focus(); // الانتقال إلى textBox2

            }
        }

        private void comboBox2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                textBox4.Focus(); // الانتقال إلى textBox2

            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            platformstatute = 0;
            cleare();
            MessageBox.Show("يمكنك الان اضافه قيد جديد بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void textBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                comboBox2.Focus(); // الانتقال إلى textBox2

            }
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


        private void comboBox1_Validating(object sender, CancelEventArgs e)
        {

            // لو فاضي
            if (string.IsNullOrWhiteSpace(comboBox1.Text))
            {
                MessageBox.Show("الرجاء اختيار اسم الحساب");
                e.Cancel = true;              // يمنع الخروج
                comboBox1.Focus();
                return;
            }

            // لو الاسم غير موجود في الداتا
            if (comboBox1.SelectedIndex == -1 || comboBox1.SelectedValue == null)
            {
                MessageBox.Show("اسم الحساب غير صحيح، الرجاء اختيار اسم موجود");
                e.Cancel = true;              // يمنع الانتقال
                comboBox1.Focus();
            }


        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox1.SelectedItem == null)
                return;

            if (!(comboBox1.SelectedItem is DataRowView row))
                return;

            long accountNumber = Convert.ToInt64(row["AcNu"]);

            if (guna2ComboBox2.SelectedValue == null)
                return;

            string currency = guna2ComboBox2.SelectedValue.ToString();

            var result = GetAccountBalance(accountNumber, currency);

            textBox1.Text = result.Balance.ToString("N2");
            label6.Text = result.Status; // لكم / عليكم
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

            textBox2.Text = result.Balance.ToString("N2");
            label7.Text = result.Status; // لكم / عليكم
        }
    }
}
