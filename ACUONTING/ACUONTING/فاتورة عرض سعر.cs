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
    public partial class فاتورة_عرض_سعر : Form
    {
        private string manualText = "";

        private PrintDocument printDocument = new PrintDocument();
        private PrintPreviewDialog printPreviewDialog = new PrintPreviewDialog();
        private DataTable itemsDataTable;

        public فاتورة_عرض_سعر()
        {
            InitializeComponent();
        }
       
      

       
        private DataTable LoadItemsData()
        {
            DataTable dataTable = new DataTable();
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "SELECT * FROM CATOGRAY"; // تأكد من تعديل اسم الجدول وعموده حسب قاعدة البيانات
            SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
            adapter.Fill(dataTable);
            dbConnection.disconnect();
            return dataTable;
        }

        private void InitializeDataGridView()
        {
            dataGridView2.Columns.Clear();

            // عمود رقم الصنف (الكود)
            var barcodeColumn = dataGridView2.Columns.Add("Barcode", "Barcode");
            dataGridView2.Columns[barcodeColumn].ReadOnly = false; // السماح بالتعديل

            // عمود اسم الصنف
            var itemNameColumn = dataGridView2.Columns.Add("اسم الصنف", "اسم الصنف");
            dataGridView2.Columns[itemNameColumn].ReadOnly = true; // منع التعديل

            // عمود الوحدة
            var unitColumn = dataGridView2.Columns.Add("الوحدة", "الوحدة");
            dataGridView2.Columns[unitColumn].ReadOnly = true; // منع التعديل

            // عمود سعر الوحدة
            var unitPriceColumn = dataGridView2.Columns.Add("سعر الوحدة", "سعر الوحدة");
            dataGridView2.Columns[unitPriceColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود الكمية
            var quantityColumn = dataGridView2.Columns.Add("الكمية", "الكمية");
            dataGridView2.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
            dataGridView2.Columns[quantityColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود إجمالي السعر بدون خصم
            var totalWithoutDiscountColumn = dataGridView2.Columns.Add("إجمالي السعر بدون خصم", "إجمالي السعر بدون خصم");
            dataGridView2.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود نسبة الخصم
            var discountRatioColumn = dataGridView2.Columns.Add("نسبة الخصم", "نسبة الخصم");
            dataGridView2.Columns[discountRatioColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود مبلغ الخصم
            var discountAmountColumn = dataGridView2.Columns.Add("مبلغ الخصم", "مبلغ الخصم");
            dataGridView2.Columns[discountAmountColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[discountAmountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود إجمالي السعر بالخصم
            var totalWithDiscountColumn = dataGridView2.Columns.Add("إجمالي السعر بالخصم", "إجمالي السعر بالخصم");
            dataGridView2.Columns[totalWithDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[totalWithDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود الإجمالي النهائي
            var finalTotalColumn = dataGridView2.Columns.Add("الإجمالي النهائي", "الإجمالي النهائي");
            dataGridView2.Columns[finalTotalColumn].ReadOnly = true; // منع التعديل
            dataGridView2.Columns[finalTotalColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
        }



        private void CalculateTotals(int rowIndex)
        {
            decimal quantity = Convert.ToDecimal(dataGridView2.Rows[rowIndex].Cells["الكمية"].Value);
            decimal unitPrice = Convert.ToDecimal(dataGridView2.Rows[rowIndex].Cells["سعر الوحدة"].Value);

            decimal totalWithoutDiscount = unitPrice * quantity;

            dataGridView2.Rows[rowIndex].Cells["إجمالي السعر بدون خصم"].Value = totalWithoutDiscount;
            dataGridView2.Rows[rowIndex].Cells["مبلغ الخصم"].Value = 0;
            dataGridView2.Rows[rowIndex].Cells["إجمالي السعر بالخصم"].Value = totalWithoutDiscount;
            dataGridView2.Rows[rowIndex].Cells["الإجمالي النهائي"].Value = totalWithoutDiscount;
            UpdateTotalSum();
        }

        private void buttonCalculateDiscount_Click(object sender, EventArgs e)
        {

        }


      

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
           

        }
        private void UpdateTotalSum()
        {
            decimal totalSum = 0;
            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                totalSum += Convert.ToDecimal(row.Cells["الإجمالي النهائي"].Value);
              
            }

            // إزالة الصف الإجمالي القديم إن وجد
            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                if (row.Tag != null && row.Tag.ToString() == "TotalRow")
                {
                    dataGridView2.Rows.Remove(row);
                    break;
                }
            }

            // إضافة الصف الإجمالي الجديد
            int rowIndex = dataGridView2.Rows.Add();
            DataGridViewRow totalRow = dataGridView2.Rows[rowIndex];
            totalRow.Cells["Barcode"].Value = "الإجمالي النهائي";
            totalRow.Cells["الإجمالي النهائي"].Value = totalSum.ToString("0.##");
            totalRow.DefaultCellStyle.BackColor = Color.LightGray;
            totalRow.ReadOnly = true;
            totalRow.Tag = "TotalRow";
        }

       
        private void AddItemToDataGridView()
        {
            string itemName = comboBox1.Text;
            MessageBox.Show($"محاولة إضافة الصنف: {itemName}");

            DataRow[] rows = itemsDataTable.Select($"ClassName = '{itemName}'");

            if (rows.Length > 0)
            {
                DataRow row = rows[0];
                MessageBox.Show($"تم العثور على الصنف: {row["ClassName"]}");

                int rowIndex = dataGridView2.Rows.Add();
                DataGridViewRow dataGridViewRow = dataGridView2.Rows[rowIndex];
                dataGridViewRow.Cells["Barcode"].Value = row["IDClass"]; // Assuming IDClass is the barcode or identifier
                dataGridViewRow.Cells["اسم الصنف"].Value = row["ClassName"];
                dataGridViewRow.Cells["الوحدة"].Value = row["Unit"];
                dataGridViewRow.Cells["سعر الوحدة"].Value = Convert.ToDecimal(row["SelPrice"]).ToString("0.##");
                dataGridViewRow.Cells["نسبة الخصم"].Value = Convert.ToDecimal(row["DiscountRatio"]).ToString("0.##");

                // حساب الإجمالي بعد إضافة الصف
                UpdateTotalSum();

                MessageBox.Show("تمت إضافة الصنف بنجاح إلى DataGridView.");
            }
            else
            {
                MessageBox.Show("لم يتم العثور على الصنف.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }



        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
            AddItemToDataGridView();
        }

        private void comboBox5_Enter(object sender, EventArgs e)
        {
            AddItemToDataGridView();
        }

      
        




        private void printDocument1_EndPrint(object sender, PrintEventArgs e)
        {

        }

        private void printDocument1_BeginPrint(object sender, PrintEventArgs e)
        {

        }

      

        

       

       

      
       
      

        private void guna2Button3_Click(object sender, EventArgs e)
        {

        }

        private void printPreviewDialog1_Load(object sender, EventArgs e)
        {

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
        private void فاتورة_عرض_سعر_Load(object sender, EventArgs e)
        {

           
            itemsDataTable = LoadItemsData();
            InitializeDataGridView();
            AutoCompleteStringCollection accountsCollection = new AutoCompleteStringCollection();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();

                // التحقق من وجود الحساب في جدول العملاء
                string BoxSql = "SELECT ClassName FROM CATOGRAY";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataReader BoxReader = BoxCmd.ExecuteReader();

                while (BoxReader.Read())
                {
                    accountsCollection.Add(BoxReader["ClassName"].ToString());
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

        private void dataGridView2_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == dataGridView2.Columns["Barcode"].Index)
            {
                string barcode = dataGridView2.Rows[e.RowIndex].Cells["Barcode"].Value.ToString();
                DataRow[] rows = itemsDataTable.Select($"IDClass = '{barcode}'"); // تأكد من تعديل عمود الباركود هنا
                if (rows.Length > 0)
                {
                    DataRow row = rows[0];
                    dataGridView2.Rows[e.RowIndex].Cells["اسم الصنف"].Value = row["ClassName"];
                    dataGridView2.Rows[e.RowIndex].Cells["الوحدة"].Value = row["Unit"];
                    dataGridView2.Rows[e.RowIndex].Cells["سعر الوحدة"].Value = row["SelPrice"];
                    dataGridView2.Rows[e.RowIndex].Cells["نسبة الخصم"].Value = row["DiscountRatio"];
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على الصنف.");
                }
            }
            else if (e.ColumnIndex == dataGridView2.Columns["الكمية"].Index)
            {
                CalculateTotals(e.RowIndex);
            }
        }

        private void guna2Button3_Click_1(object sender, EventArgs e)
        {
            decimal totalDiscountAmount = 0; // متغير لتجميع ناتج الخصم لكل الصفوف

            foreach (DataGridViewRow row in dataGridView2.Rows)
            {
                if (row.IsNewRow) continue;

                decimal unitPrice = Convert.ToDecimal(row.Cells["سعر الوحدة"].Value);
                decimal quantity = Convert.ToDecimal(row.Cells["الكمية"].Value);
                decimal discountRatio = row.Cells["نسبة الخصم"].Value != null ? Convert.ToDecimal(row.Cells["نسبة الخصم"].Value) : 0;

                decimal totalWithoutDiscount = unitPrice * quantity;
                decimal discountAmount = totalWithoutDiscount * (discountRatio / 100);

                decimal totalWithDiscount = totalWithoutDiscount - discountAmount;
                decimal finalTotal = totalWithDiscount;

                row.Cells["مبلغ الخصم"].Value = discountAmount;
                row.Cells["إجمالي السعر بالخصم"].Value = totalWithDiscount;
                row.Cells["الإجمالي النهائي"].Value = finalTotal;

                totalDiscountAmount += discountAmount; // تجميع مبلغ الخصم
            }

           
            UpdateTotalSum();
        }

        private void printDocument2_PrintPage(object sender, PrintPageEventArgs e)
        {

                // إعداد الفونت وتنسيق الطباعة
                Font headerFont = new Font("Arial", 18, FontStyle.Bold);
                Font subHeaderFont = new Font("Arial", 12, FontStyle.Bold);
                Font font = new Font("Arial", 12);
                float fontHeight = font.GetHeight();
                int startX = 10;
                int startY = 10;
                int offset = 40;

                // عنوان الفاتورة
                e.Graphics.DrawString("فاتورة المبيعات", headerFont, Brushes.Black, startX, startY);
                offset += (int)fontHeight + 20;

                // رسم خط أفقي
                e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
                offset += 10;

                // طباعة رأس الجدول
                string header = "اسم الصنف\t\tالكمية\t\tسعر الوحدة\t\tالإجمالي";
                e.Graphics.DrawString(header, subHeaderFont, Brushes.Black, startX, startY + offset);
                offset += (int)fontHeight + 15;

                // رسم خط أفقي
                e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
                offset += 10;

                // طباعة تفاصيل الفاتورة
                foreach (DataGridViewRow row in dataGridView2.Rows)
                {
                    if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                    string itemName = row.Cells["اسم الصنف"].Value?.ToString() ?? "";
                    string quantity = row.Cells["الكمية"].Value?.ToString() ?? "";
                    string unitPrice = row.Cells["سعر الوحدة"].Value?.ToString() ?? "";
                    string finalTotal = row.Cells["الإجمالي النهائي"].Value?.ToString() ?? "";

                    string rowDetails = $"{itemName}\t\t{quantity}\t\t{unitPrice}\t\t{finalTotal}";
                    e.Graphics.DrawString(rowDetails, font, Brushes.Black, startX, startY + offset);
                    offset += (int)fontHeight + 10;
                }

                // المسافات للفاصل
                offset += (int)fontHeight + 20;

                // رسم خط أفقي
                e.Graphics.DrawLine(new Pen(Color.Black), startX, startY + offset, startX + 800, startY + offset);
                offset += 10;

                // إجمالي المبالغ
                decimal totalAmount = 0;
                decimal totalDiscount = 0;

                foreach (DataGridViewRow row in dataGridView2.Rows)
                {
                    if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                    totalAmount += Convert.ToDecimal(row.Cells["الإجمالي النهائي"].Value ?? 0);
                    totalDiscount += Convert.ToDecimal(row.Cells["مبلغ الخصم"].Value ?? 0);
                }

                // طباعة إجمالي الفاتورة بعد الخصم وإجمالي الخصم
                e.Graphics.DrawString($"إجمالي مبلغ الفاتورة بعد الخصم: {totalAmount:C}", subHeaderFont, Brushes.Black, startX, startY + offset);
                offset += (int)fontHeight + 10;
                e.Graphics.DrawString($"إجمالي المبلغ المخصوم: {totalDiscount:C}", subHeaderFont, Brushes.Black, startX, startY + offset);
            
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            printPreviewDialog2.Document = printDocument2;
            printPreviewDialog2.ShowDialog();
        }

        private void comboBox1_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.Enter)
            {
                AddItemToDataGridView();
                e.Handled = true; // لمنع الصفارة عند الضغط على "Enter"
            }
        }
    }
}
