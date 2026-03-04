using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;


using System.Data.SqlClient;
using System.Windows.Forms;
using System.Threading.Tasks;


namespace ACUONTING
{
    public partial class ادارة_الاصناف : Form
    {
        public ادارة_الاصناف()
        {
            InitializeComponent();
        }
       



public void LoadExpiredMedicines(CON_1 dbConnection, DataGridView dataGridView)
    {
        SqlConnection connection = null;
        try
        {
            // الاتصال بقاعدة البيانات
            connection = dbConnection.connect();

            // جلب جميع الأدوية مع تواريخ انتهاء الصلاحية من الجدول
            string query = "SELECT ClassName, ExpirationDate FROM CATOGRAY";
            SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
            DataTable dataTable = new DataTable();
            adapter.Fill(dataTable);

            // تنظيف الأعمدة الموجودة في DataGridView وإضافة الأعمدة الجديدة
            dataGridView.Columns.Clear();
            dataGridView.Columns.Add("MedicineName", "اسم الصنف");
            dataGridView.Columns.Add("DaysExpired", "عدد الأيام منذ انتهاء الصلاحية");
            dataGridView.Columns.Add("ExpirationDate", "تاريخ الانتهاء");

            // الحصول على التاريخ الحالي
            DateTime currentDate = DateTime.Now;

            // تحليل البيانات وإضافة الصفوف إلى DataGridView
            foreach (DataRow row in dataTable.Rows)
            {
                string medicineName = row["ClassName"].ToString();
                DateTime expirationDate = Convert.ToDateTime(row["ExpirationDate"]);
                int daysExpired = (currentDate - expirationDate).Days;

                // عرض الأدوية التي انتهت صلاحيتها
                if (daysExpired > 0)
                {
                    dataGridView.Rows.Add(medicineName, daysExpired, expirationDate.ToString("yyyy-MM-dd"));
                }
            }

           
        }
        catch (Exception ex)
        {
            MessageBox.Show($"حدث خطأ أثناء تحميل الاصناف المنتهيها: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            // التأكد من إغلاق الاتصال بقاعدة البيانات
            if (connection != null && connection.State == ConnectionState.Open)
            {
                connection.Close();
            }
        }
    }


    public void LoadExpiringMedicines(CON_1 dbConnection, DataGridView dataGridView)
    {
        SqlConnection connection = null;
        try
        {
            // الاتصال بقاعدة البيانات
            connection = dbConnection.connect();

            // جلب جميع الأدوية مع تواريخ انتهاء الصلاحية من الجدول
            string query = "SELECT ClassName, ExpirationDate FROM CATOGRAY";
            SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
            DataTable dataTable = new DataTable();
            adapter.Fill(dataTable);

            // تنظيف الأعمدة الموجودة في DataGridView وإضافة الأعمدة الجديدة
            dataGridView.Columns.Clear();
            dataGridView.Columns.Add("MedicineName", "اسم الصنف");
            dataGridView.Columns.Add("DaysRemaining", "عدد الأيام المتبقية");
            dataGridView.Columns.Add("ExpirationDate", "تاريخ الانتهاء");

            // الحصول على التاريخ الحالي
            DateTime currentDate = DateTime.Now;

            // تحليل البيانات وإضافة الصفوف إلى DataGridView
            foreach (DataRow row in dataTable.Rows)
            {
                string medicineName = row["ClassName"].ToString();
                DateTime expirationDate = Convert.ToDateTime(row["ExpirationDate"]);
                int daysRemaining = (expirationDate - currentDate).Days;

                // عرض الأدوية التي تبقت لها 5 أشهر أو أقل
                if (daysRemaining <= 150)
                {
                    int rowIndex = dataGridView.Rows.Add(medicineName, daysRemaining, expirationDate.ToString("yyyy-MM-dd"));
                    DataGridViewRow dgvRow = dataGridView.Rows[rowIndex];

                    // تمييز الصف إذا كانت صلاحية الدواء منتهية
                    if (daysRemaining <= 0)
                    {
                        dgvRow.DefaultCellStyle.BackColor = Color.Red;
                        dgvRow.DefaultCellStyle.ForeColor = Color.White;
                    }
                }
            }

           
        }
        catch (Exception ex)
        {
            MessageBox.Show($"حدث خطأ أثناء تحميل الاصناف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            // التأكد من إغلاق الاتصال بقاعدة البيانات
            if (connection != null && connection.State == ConnectionState.Open)
            {
                connection.Close();
            }
        }
    }



    private void ادارة_الاصناف_Load(object sender, EventArgs e)
        {

        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            CON_1 dbConnection = new CON_1();
                LoadExpiringMedicines(dbConnection, dataGridView1);
            label1.Text = "اصناف  على وشك انتهاء صلاحيتها";

        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            CON_1 dbConnection = new CON_1();
                LoadExpiredMedicines(dbConnection, dataGridView1);
            label1.Text = "اصناف  تم انتها صلاحيتها";


        }
        private void ITMSWILLDONE()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
        d.IDClass,
        i.ClassName,
        d.Quantity
    
    FROM 
        balanceM d
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass
                WHERE Quantity<=5";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            // إضافة عمود الإجمالي إلى DataTable
          

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = invoiceDetailsWithItems;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["Quantity"].HeaderText = "الكمية";
           

            // حساب وإظهار الإجماليات
           
        }
        private void ITMSDONE()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
        d.IDClass,
        i.ClassName,
        d.Quantity
    
    FROM 
        balanceM d
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass
                WHERE Quantity=0";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            // إضافة عمود الإجمالي إلى DataTable


            // عرض البيانات في DataGridView
            dataGridView1.DataSource = invoiceDetailsWithItems;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["Quantity"].HeaderText = "الكمية";


            // حساب وإظهار الإجماليات

        }
        private void guna2Button2_Click(object sender, EventArgs e)
        {
            label1.Text = "اصناف على وشك نفاذ كميتها";
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            ITMSWILLDONE();
         
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {

            label1.Text = "اصناف تم نفاذ كميتها";
            dataGridView1.DataSource = null;
            dataGridView1.Columns.Clear();
            ITMSDONE();
           
        }
    }
}
