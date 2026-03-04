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
    public partial class تسوية_المخزون : Form
    {
        public تسوية_المخزون()
        {
            InitializeComponent();
        }

        private void تسوية_المخزون_Load(object sender, EventArgs e)
        {
            InitializeStockSettlementInterface();
        }
        private void InitializeStockSettlementInterface()
        {
            // DataGridView لعرض الفواتير والمخزون
            DataGridView dataGridView = new DataGridView
            {
                Name = "dataGridView1",
                Location = new Point(20, 20),
                Size = new Size(800, 400),
            };
            this.Controls.Add(dataGridView);

            // TextBox لإدخال الكميات الفعلية
            TextBox actualQuantityTextBox = new TextBox
            {
                Name = "actualQuantityTextBox",
                Location = new Point(850, 20),
                Size = new Size(100, 30),
            };
            this.Controls.Add(actualQuantityTextBox);

            // زر لحساب المخزون
            Button calculateStockButton = new Button
            {
                Text = "احسب المخزون",
                Location = new Point(850, 70),
                Size = new Size(100, 30),
            };
            calculateStockButton.Click += (sender, e) => CalculateStock(dataGridView);
            this.Controls.Add(calculateStockButton);

            // زر لتأكيد التسوية
            Button confirmSettlementButton = new Button
            {
                Text = "تأكيد التسوية",
                Location = new Point(850, 120),
                Size = new Size(100, 30),
            };
            confirmSettlementButton.Click += (sender, e) => ConfirmSettlement(dataGridView, actualQuantityTextBox);
            this.Controls.Add(confirmSettlementButton);

            // Label لعرض رسالة الخطأ
            Label errorLabel = new Label
            {
                Name = "errorLabel",
                Location = new Point(20, 450),
                Size = new Size(600, 30),
                ForeColor = Color.Red,
                Font = new Font("Arial", 10, FontStyle.Bold),
                Visible = false
            };
            this.Controls.Add(errorLabel);
        }



        private void CalculateStock(DataGridView dataGridView)
        {
            try
            {
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    // جلب البيانات الأساسية
                    string query = @"
                SELECT 
                    B.BiType AS 'نوع الفاتورة',
                    B.Amount AS 'المبلغ',
                    BD.Quantity AS 'الكمية'
                FROM BILL B
                JOIN BILLDETAL1 BD ON B.BID = BD.BID";

                    SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);

                    // حساب الإجماليات
                    decimal totalSales = CalculateTotalAmount(connection, "فاتورة بيع");
                    decimal totalPurchases = CalculateTotalAmount(connection, "فاتورة شراء");
                    decimal totalSalesReturns = CalculateTotalAmount(connection, "مردود مبيعات");
                    decimal totalPurchaseReturns = CalculateTotalAmount(connection, "مردود مشتريات");

                    decimal totalSoldQuantity = CalculateTotalQuantity(connection, "فاتورة بيع");
                    decimal totalPurchasedQuantity = CalculateTotalQuantity(connection, "فاتورة شراء");

                    // إضافة الإجماليات إلى DataTable
                    AddTotalRow(dataTable, "إجمالي المبيعات", totalSales);
                    AddTotalRow(dataTable, "إجمالي المشتريات", totalPurchases);
                    AddTotalRow(dataTable, "مردود المبيعات", totalSalesReturns);
                    AddTotalRow(dataTable, "مردود المشتريات", totalPurchaseReturns);
                    AddTotalRow(dataTable, "إجمالي الكمية المباعة", totalSoldQuantity, true);
                    AddTotalRow(dataTable, "إجمالي الكمية المشتراة", totalPurchasedQuantity, true);

                    // إضافة صف الخطأ بناءً على الاحتمالات
                    if (totalSoldQuantity > totalPurchasedQuantity)
                    {
                        AddErrorRow(dataTable, "خطأ في تسوية المخزون: الكمية المباعة أكبر من الكمية المشتراة");
                    }
                    else if (totalPurchasedQuantity > totalSoldQuantity)
                    {
                        AddErrorRow(dataTable, "خطأ في تسوية المخزون: الكمية المشتراة أكبر من الكمية المباعة");
                    }

                    dataGridView.DataSource = dataTable;

                    // تحديد الأخطاء في المخزون
                    foreach (DataGridViewRow row in dataGridView.Rows)
                    {
                        decimal amount;
                        if (row.Cells["المبلغ"].Value != DBNull.Value && decimal.TryParse(row.Cells["المبلغ"].Value.ToString(), out amount))
                        {
                            if (amount < 0)
                            {
                                row.DefaultCellStyle.BackColor = Color.Red;
                            }
                        }
                    }

                    // تغيير لون صف الإجماليات
                    foreach (DataGridViewRow row in dataGridView.Rows)
                    {
                        if (row.Cells["نوع الفاتورة"].Value.ToString().StartsWith("إجمالي"))
                        {
                            row.DefaultCellStyle.BackColor = Color.LightGreen;
                            row.DefaultCellStyle.Font = new Font(dataGridView.DefaultCellStyle.Font, FontStyle.Bold);
                        }
                    }

                    // تغيير لون صف الخطأ
                    foreach (DataGridViewRow row in dataGridView.Rows)
                    {
                        if (row.Cells["نوع الفاتورة"].Value.ToString().StartsWith("خطأ"))
                        {
                            row.DefaultCellStyle.BackColor = Color.LightCoral;
                            row.DefaultCellStyle.Font = new Font(dataGridView.DefaultCellStyle.Font, FontStyle.Bold);
                        }
                    }

                    MessageBox.Show($"إجمالي المبيعات: {totalSales}\nإجمالي المشتريات: {totalPurchases}\nمردود المبيعات: {totalSalesReturns}\nمردود المشتريات: {totalPurchaseReturns}\nإجمالي الكمية المباعة: {totalSoldQuantity}\nإجمالي الكمية المشتراة: {totalPurchasedQuantity}", "إجماليات", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حساب المخزون: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private decimal CalculateTotalAmount(SqlConnection connection, string billType)
        {
            string query = $@"
        SELECT SUM(B.Amount) 
        FROM BILL B
        JOIN BILLDETAL1 BD ON B.BID = BD.BID
        WHERE B.BiType = '{billType}'";
            SqlCommand command = new SqlCommand(query, connection);
            return (command.ExecuteScalar() != DBNull.Value) ? Convert.ToDecimal(command.ExecuteScalar()) : 0;
        }

        private decimal CalculateTotalQuantity(SqlConnection connection, string billType)
        {
            string query = $@"
        SELECT SUM(BD.Quantity) 
        FROM BILL B
        JOIN BILLDETAL1 BD ON B.BID = BD.BID
        WHERE B.BiType = '{billType}'";
            SqlCommand command = new SqlCommand(query, connection);
            return (command.ExecuteScalar() != DBNull.Value) ? Convert.ToDecimal(command.ExecuteScalar()) : 0;
        }
        private void AddTotalRow(DataTable dataTable, string columnName, decimal totalValue, bool isQuantity = false)
        {
            DataRow totalRow = dataTable.NewRow();
            totalRow["نوع الفاتورة"] = columnName;
            if (isQuantity)
            {
                totalRow["الكمية"] = totalValue;
                totalRow["المبلغ"] = DBNull.Value;
            }
            else
            {
                totalRow["المبلغ"] = totalValue;
                totalRow["الكمية"] = DBNull.Value;
            }
            dataTable.Rows.Add(totalRow);
        }

        // دالة لإضافة صف الخطأ
        private void AddErrorRow(DataTable dataTable, string errorMessage)
        {
            DataRow errorRow = dataTable.NewRow();
            errorRow["نوع الفاتورة"] = errorMessage;
            errorRow["المبلغ"] = DBNull.Value;
            errorRow["الكمية"] = DBNull.Value;
            dataTable.Rows.Add(errorRow);
        }
        private void ConfirmSettlement(DataGridView dataGridView, TextBox actualQuantityTextBox)
        {
            try
            {
                decimal actualQuantity = decimal.Parse(actualQuantityTextBox.Text);
                Label errorLabel = this.Controls.Find("errorLabel", true).FirstOrDefault() as Label;
                errorLabel.Text = ""; // تفريغ الرسالة القديمة
                errorLabel.Visible = false;

                foreach (DataGridViewRow row in dataGridView.Rows)
                {
                    decimal recordedQuantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                    string errorMessage = null;

                    if (actualQuantity > recordedQuantity)
                    {
                        errorMessage = "تسوية الكمية الزائدة: الكمية الفعلية أكبر من المسجلة";
                        row.Cells["الكمية"].Value = actualQuantity;
                    }
                    else if (actualQuantity < recordedQuantity)
                    {
                        errorMessage = "تسوية الكمية الناقصة: الكمية الفعلية أقل من المسجلة";
                        row.Cells["الكمية"].Value = actualQuantity;
                    }

                    if (errorMessage != null)
                    {
                        // عرض رسالة الخطأ
                        errorLabel.Text = errorMessage;
                        errorLabel.Visible = true;

                        // تغيير لون الصف ليكون مميزًا عن باقي الصفوف
                        row.DefaultCellStyle.BackColor = Color.LightCoral;
                        row.DefaultCellStyle.Font = new Font(dataGridView.DefaultCellStyle.Font, FontStyle.Bold);
                    }
                }

                MessageBox.Show("تم تأكيد التسوية.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء تأكيد التسوية: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }



        private void guna2Button1_Click(object sender, EventArgs e)
        {
          
           
        }
    }
}
