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
    public partial class الميزانيه_العموميه : Form
    {
        private string connectionString;
        private string userID;
        private string u;
        private string username;
        private int yearNumber;
        public الميزانيه_العموميه(string userID, string username, int yearNumber, string u)
        {
            InitializeComponent();
            this.userID = userID;
            this.u = u;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "/قائمه  " + u + "  مستخدم النظام/  " + username;
        }
        private void ShowTotalsd(DataTable dataTable)
        {
            if (dataTable == null || dataTable.Rows.Count == 0)
            {
                MessageBox.Show("لا توجد بيانات لحساب الإجماليات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // حساب الإجماليات
            decimal totalDebit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("مدين محلي"));
            decimal totalCredit = dataTable.AsEnumerable().Sum(row => row.Field<decimal>("دائن محلي"));

            decimal balanceDifference = totalDebit - totalCredit;


            // إنشاء صف الإجماليات
            DataRow totalRow = dataTable.NewRow();
            totalRow["اسم الحساب"] = "الإجمالي";
            totalRow["مدين محلي"] = totalDebit;
            totalRow["دائن محلي"] = totalCredit;

           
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
        private void guna2Button4_Click(object sender, EventArgs e)
        {
            int ms=0;
            if(comboBox1.Text=="مستوى اول")
            {
                ms = 1;
            }
            else if (comboBox1.Text == "مستوى ثاني")
            {
                ms = 2;
            }
            else if (comboBox1.Text == "مستوى ثالث")
            {
                ms = 3;
            }
            else if (comboBox1.Text == "مستوى رابع")
            {
                ms = 4;
            }
            else if (comboBox1.Text == "مستوى خامس")
            {
                ms = 5;
            }
            if (u== "المركز المالي")
            try
            {
                dataGridView1.DataSource = null;
                dataGridView1.Columns.Clear();
                // استرجاع الرتبة المحددة من ComboBox             
                // استدعاء الكلاس لتنفيذ البحث
                Amb SerchAmbb = new Amb(connectionString);
                DataTable SerchAmby = SerchAmbb.SerchAmb(ms);

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = SerchAmby;

                // تخصيص شكل الخلايا
                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.Cells["اسم الحساب"].Value.ToString().Contains("(رئيسي)"))
                    {
                        row.DefaultCellStyle.BackColor = Color.Yellow; // اللون الأزرق الفاتح للحسابات الرئيسية
                    }

                    // تحويل السالب إلى قوسين
                    for (int i = 2; i <= 3; i++)
                    {
                        if (decimal.TryParse(row.Cells[i].Value.ToString(), out decimal value))
                        {
                            if (value < 0)
                            {
                                row.Cells[i].Value = $"({Math.Abs(value)})";
                            }
                        }
                    }
                }

                // عرض المساواة في Label1
                SerchAmbb.DisplayEquality(label1);

                // استدعاء الدالة لإظهار الإجماليات
                ShowTotalsd(SerchAmby);
            }
            catch (Exception ex)
            {
               
            }
            else
            {
                try
                {
                    dataGridView1.DataSource = null;
                    dataGridView1.Columns.Clear();

                    // استرجاع الرتبة المحددة من ComboBox
                   

                    // استدعاء الكلاس لتنفيذ البحث
                    Amb SerchAmbb = new Amb(connectionString);
                    DataTable SerchAmby = SerchAmbb.IncSt(ms);

                    // عرض البيانات في DataGridView
                    dataGridView1.DataSource = SerchAmby;

                    // تخصيص شكل الخلايا
                    foreach (DataGridViewRow row in dataGridView1.Rows)
                    {
                        if (row.Cells["اسم الحساب"].Value.ToString().Contains("(رئيسي)"))
                        {
                            row.DefaultCellStyle.BackColor = Color.Yellow; // اللون الأزرق الفاتح للحسابات الرئيسية
                        }

                        // تحويل السالب إلى قوسين
                        for (int i = 2; i <= 3; i++)
                        {
                            if (decimal.TryParse(row.Cells[i].Value.ToString(), out decimal value))
                            {
                                if (value < 0)
                                {
                                    row.Cells[i].Value = $"({Math.Abs(value)})";
                                }
                            }
                        }
                    }

                    // عرض المساواة في Label1
                    SerchAmbb.DisplayEquality2(label1);

                    // استدعاء الدالة لإظهار الإجماليات
                    ShowTotalsd(SerchAmby);
                }
                catch (Exception ex)
                {

                }

            }
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
          
    }

        private void الميزانيه_العموميه_Load(object sender, EventArgs e)
        {
            label4.Text = u;
            comboBox1.Text = "مستوى اول";
        }
    }
}
