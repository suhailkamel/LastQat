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
    public partial class قائمة_المركز_المالي : Form
    {
        public قائمة_المركز_المالي()
        {
            InitializeComponent();
        }

        private void قائمة_المركز_المالي_Load(object sender, EventArgs e)
        {

        }
       
        private void guna2Button4_Click(object sender, EventArgs e)
        {// دالة مساعدة لتحديد نوع الحساب بناءً على AcMD



            try
                {
                    // استرجاع البيانات من عناصر واجهة المستخدم
                    DateTime startDate = guna2DateTimePicker1.Value;
                    DateTime endDate = guna2DateTimePicker2.Value;

                    // إنشاء DataTable لعرض قائمة المركز المالي
                    DataTable financialResults = new DataTable();
                    financialResults.Columns.Add("نوع الحساب", typeof(string));
                    financialResults.Columns.Add("رقم الحساب", typeof(string));
                    financialResults.Columns.Add("اسم الحساب", typeof(string));
                    financialResults.Columns.Add("رصيد مدين", typeof(decimal));
                    financialResults.Columns.Add("رصيد دائن", typeof(decimal));

                    decimal balance = 0;
                    decimal totalDebit = 0;
                    decimal totalCredit = 0;

                    // الاتصال بقاعدة البيانات باستخدام CON_1
                    CON_1 dbConnection = new CON_1();
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        string query = @"
                SELECT 
                    Ac.AcNu, Ac.AcName, Ac.ParAc, Ac.AcMD,
                    COALESCE(SUM(CASE WHEN B.DateAdd < @StartDate THEN BD.Amuont END), 0) AS PreviousDebit,
                    COALESCE(SUM(CASE WHEN B.DateAdd < @StartDate THEN BD.Amuont ELSE 0 END), 0) AS PreviousCredit,
                    COALESCE(SUM(CASE WHEN B.DateAdd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate) THEN BD.Amuont END), 0) AS PeriodDebit,
                    COALESCE(SUM(CASE WHEN B.DateAdd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate) THEN BD.Amuont ELSE 0 END), 0) AS PeriodCredit
                FROM ACCOUNT Ac
                LEFT JOIN BILLDETAILS BD ON Ac.AcNu = BD.AcNu
                LEFT JOIN BILL B ON BD.BID = B.BID
                WHERE Ac.AcMD IN (1, 2, 3, 4)
                GROUP BY Ac.AcNu, Ac.AcName, Ac.ParAc, Ac.AcMD";

                        using (SqlCommand command = new SqlCommand(query, connection))
                        {
                            command.Parameters.AddWithValue("@StartDate", startDate);
                            command.Parameters.AddWithValue("@EndDate", endDate);

                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                  //  string accountType = GetAccountType(reader["AcMD"].ToString());
                                    decimal previousDebit = Convert.ToDecimal(reader["PreviousDebit"]);
                                    decimal previousCredit = Convert.ToDecimal(reader["PreviousCredit"]);
                                    decimal periodDebit = Convert.ToDecimal(reader["PeriodDebit"]);
                                    decimal periodCredit = Convert.ToDecimal(reader["PeriodCredit"]);

                                    financialResults.Rows.Add(
                                     //   accountType,
                                        reader["AcNu"],
                                        reader["AcName"],
                                        previousDebit + periodDebit,
                                        previousCredit + periodCredit
                                    );
                                }
                            }
                        }
                    }

                    // حساب الإجماليات
                    totalDebit = financialResults.AsEnumerable().Sum(row => row.Field<decimal>("رصيد مدين"));
                    totalCredit = financialResults.AsEnumerable().Sum(row => row.Field<decimal>("رصيد دائن"));

                    // إضافة صف الإجماليات
                    DataRow totalRow = financialResults.NewRow();
                    totalRow["اسم الحساب"] = "الإجمالي";
                    totalRow["رصيد مدين"] = totalDebit;
                    totalRow["رصيد دائن"] = totalCredit;
                    financialResults.Rows.Add(totalRow);

                    // عرض البيانات في DataGridView
                    dataGridView1.DataSource = financialResults;

                    // تخصيص الألوان لتمييز صف الإجماليات
                    foreach (DataGridViewRow gridViewRow in dataGridView1.Rows)
                    {
                        if (gridViewRow.Cells["اسم الحساب"].Value.ToString() == "الإجمالي")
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
        // دالة مساعدة لتحديد نوع الحساب بناءً على AcMD




    }
