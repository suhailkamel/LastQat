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
    public partial class تقارير_المخزون : Form
    {
        public تقارير_المخزون()
        {
            InitializeComponent();
        }

        private void تقارير_المخزون_Load(object sender, EventArgs e)
        {
          
        }
        private void GetInvoiceDetailsWithItems1()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
        d.IDClass,
        i.ClassName,
        d.Quantity,
        i.SelPrice
    FROM 
        balanceM d
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            // إضافة عمود الإجمالي إلى DataTable
            invoiceDetailsWithItems.Columns.Add("Total", typeof(decimal), "Quantity * SelPrice");

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = invoiceDetailsWithItems;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["Quantity"].HeaderText = "الكمية";
            dataGridView1.Columns["SelPrice"].HeaderText = "السعر";
            dataGridView1.Columns["Total"].HeaderText = "الإجمالي";

            // حساب وإظهار الإجماليات
            CalculateTotals();
        }
        private void Makhzonwithhalfpr()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
        d.IDClass,
        i.ClassName,
        d.Quantity,
        i.TakPrice
    FROM 
        balanceM d
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            // إضافة عمود الإجمالي إلى DataTable
            invoiceDetailsWithItems.Columns.Add("Total", typeof(decimal), "Quantity * TakPrice");

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = invoiceDetailsWithItems;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["Quantity"].HeaderText = "الكمية";
            dataGridView1.Columns["TakPrice"].HeaderText = "السعر";
            dataGridView1.Columns["Total"].HeaderText = "الإجمالي";

            // حساب وإظهار الإجماليات
            CalculateTotals();
        }
        private void Makhzoninformationbytakpr()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
        d.IDClass,
        i.ClassName,
        d.Quantity,
        i.purPrice
    FROM 
        balanceM d
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            // إضافة عمود الإجمالي إلى DataTable
            invoiceDetailsWithItems.Columns.Add("Total", typeof(decimal), "Quantity * purPrice");

            // عرض البيانات في DataGridView
            dataGridView1.DataSource = invoiceDetailsWithItems;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["Quantity"].HeaderText = "الكمية";
            dataGridView1.Columns["purPrice"].HeaderText = "السعر";
            dataGridView1.Columns["Total"].HeaderText = "الإجمالي";

            // حساب وإظهار الإجماليات
            CalculateTotals();
        }

        private void CalculateTotals()
        {
            decimal totalAmount = 0;
            decimal totalQuantity = 0;

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                // إذا كانت القيم null، يتم استبدالها بصفر
                decimal rowTotal = row.Cells["Total"].Value != null ? Convert.ToDecimal(row.Cells["Total"].Value) : 0;
                decimal rowQuantity = row.Cells["Quantity"].Value != null ? Convert.ToDecimal(row.Cells["Quantity"].Value) : 0;

                totalAmount += rowTotal;
                totalQuantity += rowQuantity;
            }

            // عرض النتائج في TextBox
            textBox2.Text = totalAmount.ToString("0.00");
            textBox1.Text = totalQuantity.ToString("0.00");
        }


        private DataTable GetItemsData()
        {
            DataTable itemsData = new DataTable();
            string query = "SELECT * FROM CATOGRAY"; // استبدل بـ اسم جدول الأصناف الفعلي

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(itemsData);
            }

            return itemsData;
        }

        private DataTable GetInvoiceDetailsWithItems()
        {
            DataTable invoiceDetailsWithItems = new DataTable();
            string query = @"
    SELECT 
      
        d.IDClass,
        i.ClassName,
        d.Quantity,
         i.SelPrice,
         i.TakPrice,
       
    FROM 
        balanceM d
   
    JOIN 
        CATOGRAY i ON d.IDClass = i.IDClass";
            // تأكد من استخدام أسماء الجداول الصحيحة

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                adapter.Fill(invoiceDetailsWithItems);
            }

            return invoiceDetailsWithItems;
        }

        private DataTable CalculateStock(DataTable invoiceDetailsWithItems)
        {
            DataTable stockData = new DataTable();
            stockData.Columns.Add("رقم الصنف", typeof(long));
            stockData.Columns.Add("اسم الصنف", typeof(string));
            stockData.Columns.Add("إجمالي الكمية المتبقية", typeof(decimal));
            stockData.Columns.Add("إجمالي المبالغ", typeof(decimal));

            var groupedData = invoiceDetailsWithItems.AsEnumerable()
                .GroupBy(row => new
                {
                    ItemId = row.Field<long>("IDClass"),
                    ItemName = row.Field<string>("ClassName")
                })
                .Select(group => new
                {
                    ItemId = group.Key.ItemId,
                    ItemName = group.Key.ItemName,
                    TotalRemainingQuantity = group.Sum(row => CalculateRemainingQuantity(row)),
                    TotalAmount = group.Sum(row => CalculateAmount(row))
                });

            foreach (var item in groupedData)
            {
                stockData.Rows.Add(item.ItemId, item.ItemName, item.TotalRemainingQuantity, item.TotalAmount);
            }

            return stockData;
        }

        private decimal CalculateRemainingQuantity(DataRow row)
        {
            // احتساب الكمية المتبقية حسب نوع الفاتورة
            string invoiceType = row.Field<string>("BiType");
            decimal quantity = row.Field<decimal>("Quantity");

            switch (invoiceType)
            {
                case "فاتورة بيع نقد":
                case "PurchaseReturn":
                    return -quantity; // ناقص لفواتير البيع ومردودات المشتريات
                case "فاتورة شراء  نقد":
                case "رصيد افتتاحي مخزني":
                    return quantity; // زائد لفواتير الشراء ومردودات المبيعات
                default:
                    return 0;
            }
        }

        private decimal CalculateAmount(DataRow row)

        {
            decimal quantity = CalculateRemainingQuantity(row);
            decimal unitPrice = row.Field<decimal>("SelPrice");
            return quantity * unitPrice;
        }

        private void DisplayStockData(DataTable stockData)
        {
            dataGridView1.DataSource = stockData;

            // تخصيص الأعمدة حسب الحاجة
            dataGridView1.Columns["رقم الصنف"].HeaderText = "رقم الصنف";
            dataGridView1.Columns["اسم الصنف"].HeaderText = "اسم الصنف";
            dataGridView1.Columns["إجمالي الكمية المتبقية"].HeaderText = "إجمالي الكمية المتبقية";
            dataGridView1.Columns["إجمالي المبالغ"].HeaderText = "إجمالي المبالغ";
        }

        private void LoadStockData()
        {
            DataTable invoiceDetailsWithItems = GetInvoiceDetailsWithItems();
            DataTable stockData = CalculateStock(invoiceDetailsWithItems);
            DisplayStockData(stockData);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GetInvoiceDetailsWithItems1();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            Makhzoninformationbytakpr();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Makhzonwithhalfpr();
        }
    }
}
