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
    public partial class حركه_الصندوق : Form
    {
        private string connectionString;
        private string amount;
        private string userID;
        private string username;
        private int yearNumber;
        public حركه_الصندوق()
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
                string BoxSql = "SELECT AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='صندوق'";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    string accountName = BoxReader["AcName"].ToString();
                    accountsCollection.Add(accountName);

                    // إضافة الأسماء إلى ComboBox
                    comboBox1.Items.Add(accountName);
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

        private void ShowTotals(DataTable dataTable)
        {
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحساب الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // حساب الإجماليات
            decimal totalDebit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين محلي"));
            decimal totalCredit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن محلي"));
            decimal totalDebitF = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين خارجي"));
            decimal totalCreditF = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن خارجي"));
            decimal balanceDifference = totalDebit - totalCredit;
            decimal balanceDifferenceF = totalDebitF - totalCreditF;

            // إنشاء صف الإجماليات
            DataRow totalRow = dataTable.NewRow();
            totalRow["نوع القيد"] = "الإجمالي";
            totalRow["مدين محلي"] = totalDebit;
            totalRow["دائن محلي"] = totalCredit;
            totalRow["مدين خارجي"] = totalDebitF;
            totalRow["دائن خارجي"] = totalCreditF;
            totalRow["العملة"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي
          
            // إضافة صف الإجماليات إلى DataTable
            dataTable.Rows.Add(totalRow);

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = dataTable;

            // تخصيص الألوان لتمييز صف الإجماليات
            foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
            {
                if (gridViewRow.Cells["نوع القيد"].Value != null && gridViewRow.Cells["نوع القيد"].Value.ToString() == "الإجمالي")
                {
                    gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                    gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                }
            }

            // تحديث TextBoxes بالإجماليات
            guna2TextBox2.Text = totalDebit.ToString("N2");
            guna2TextBox3.Text = totalCredit.ToString("N2");
            guna2TextBox1.Text = balanceDifference.ToString("N2");
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {
           
          
            try
            {
                dataGridView1.DataSource = null;
                dataGridView1.Columns.Clear();
                // استرجاع البيانات من عناصر واجهة المستخدم
                DateTime startDate = guna2DateTimePicker1.Value.Date;
                DateTime endDate = guna2DateTimePicker2.Value.Date;
                string accountName = comboBox1.Text;
                // التحقق من اختيار "كافة المستندات"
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

                // استدعاء الكلاس لتنفيذ البحث
                workday dailyActivitySearch = new workday(connectionString);
                DataTable dailyActivityResults = dailyActivitySearch.workdaybox(accountNumber,startDate, endDate.AddDays(1)); // إضافة يوم واحد إلى تاريخ النهاية

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = dailyActivityResults;

                // استدعاء الدالة لإظهار الإجماليات
                ShowTotals(dailyActivityResults);
            }



            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void حركه_الصندوق_Load(object sender, EventArgs e)
        {
            ShawNam();
            guna2DateTimePicker1.Value = DateTime.Now;
            guna2DateTimePicker2.Value = DateTime.Now;
        }
    }
}
