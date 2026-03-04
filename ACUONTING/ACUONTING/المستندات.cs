using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Threading.Tasks;
using System.Windows.Forms;
namespace ACUONTING
{
    public partial class المستندات : Form
    {
        private string connectionString;
        private string userID;
        private string username;
        private string m;
        private int yearNumber;
        public المستندات(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.m = m;
            this.yearNumber = yearNumber;
            this.Text = "قائمة فواتير البيع - مستخدم النظام   " + username;
        }

        private void المستندات_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            guna2DateTimePicker1.Value = DateTime.Now;
            guna2DateTimePicker2.Value = DateTime.Now;
        }
       
      
        private void guna2Button1_Click(object sender, EventArgs e)
        {
           
             
            }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
           
            }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            try
            {
                dataGridView1.DataSource = null;
                dataGridView1.Columns.Clear();
                // استرجاع البيانات من عناصر واجهة المستخدم
                DateTime startDate = guna2DateTimePicker1.Value.Date;
                DateTime endDate = guna2DateTimePicker2.Value.Date;

                // التحقق من اختيار "كافة المستندات"

                // استدعاء الكلاس لتنفيذ البحث
                SelInv dailyActivitySearch = new SelInv(connectionString);
                DataTable dailyActivityResults = dailyActivitySearch.SearchDailyActivity(startDate, endDate.AddDays(1)); // إضافة يوم واحد إلى تاريخ النهاية

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = dailyActivityResults;

                // استدعاء الدالة لإظهار الإجماليات
              

                // استدعاء الدالة لإظهار الإجماليات
                ShowTotals(dailyActivityResults);
            }



            catch (Exception ex)
            {
                MessageBox.Show("حدث خطأ أثناء تنفيذ العملية: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        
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
            totalRow["اسم الحساب"] = "الإجمالي";
            totalRow["مدين محلي"] = totalDebit;
            totalRow["دائن محلي"] = totalCredit;
            totalRow["مدين خارجي"] = totalDebitF;
            totalRow["دائن خارجي"] = totalCreditF;
            totalRow["العملة"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي
            totalRow["رقم الحساب"] = DBNull.Value; // ترك هذا الحقل فارغًا للإجمالي

            // إضافة صف الإجماليات إلى DataTable
            dataTable.Rows.Add(totalRow);

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = dataTable;

            // تخصيص الألوان لتمييز صف الإجماليات
            foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
            {
                if (gridViewRow.Cells["اسم الحساب"].Value != null && gridViewRow.Cells["اسم الحساب"].Value.ToString() == "الإجمالي")
                {
                    gridViewRow.DefaultCellStyle.BackColor = Color.LightGreen; // يمكنك اختيار اللون المناسب
                    gridViewRow.DefaultCellStyle.Font = new Font(dataGridView1.Font, FontStyle.Bold);
                }
            }

            // تحديث TextBoxes بالإجماليات
          
        }
    }
    
    }
