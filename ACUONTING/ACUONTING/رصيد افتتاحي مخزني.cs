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
    public partial class رصيد_افتتاحي_مخزني : Form
    {
        private DataTable itemsDataTable;
        private string BID;
        private string userID;
        private string username;
        private int yearNumber;
        private string manualText = "";
        private int currentRowIndex = 0; // لتتبع الصفوف الحالية أثناء الطباعة
        private bool isHeaderPrinted = false; // للتحكم في طباعة رأس الجدول مرة واحدة فقط
        private List<int> columnWidths = new List<int>(); // لتخزين عرض الأعمدة

        public رصيد_افتتاحي_مخزني(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة رصيد افتتاحي مخزني - مستخدم النظام   " + username;
        }
        private void DataGridView()
        {
            // إعداد الأعمدة مع الأسماء باللغة العربية
            dataGridView1.Columns.Clear();

           
            dataGridView1.Columns.Add("IDClass", "رقم الصنف");
            dataGridView1.Columns.Add("ClassName", "اسم الصنف");           
            dataGridView1.Columns.Add("Unit", "الوحدة");          
            dataGridView1.Columns.Add("purPrice", "سعر التكلفه");
         
           
            dataGridView1.Columns.Add("Quantity", "الكميه");
            dataGridView1.Columns.Add("TotalAmount", "الإجمالي");
          

            // يمكنك إضافة أعمدة أخرى هنا إذا كنت ترغب في عرضها
        }
        private void UpdateTotalSum()
        {
            decimal totalSum = 0;
            decimal totalSumoutr = 0;
            decimal totalSumwith = 0;
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                totalSum += Convert.ToDecimal(row.Cells["TotalAmount"].Value);
                totalSumoutr += Convert.ToDecimal(row.Cells["Quantity"].Value);
              
                guna2TextBox3.Text = totalSumoutr.ToString();
              
                guna2TextBox1.Text = totalSum.ToString();
            }



        }
       
     
        private void SearchItems()
        {
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            // تعديل الاستعلام لاستبعاد الأعمدة غير المرغوب فيها
            string query = "SELECT  IDClass, ClassName, Unit, purPrice FROM CATOGRAY";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                dataGridView1.Rows.Clear(); // مسح البيانات الحالية في DataGridView

                foreach (DataRow row in dataTable.Rows)
                {
                    int rowIndex = dataGridView1.Rows.Add();
                    DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];

                    for (int i = 0; i < dataTable.Columns.Count; i++)
                    {
                        if (row[i] == DBNull.Value)
                        {
                            dataGridViewRow.Cells[i].Value = string.Empty; // تعيين قيمة فارغة
                        }
                        
                           
                            else
                            {
                                dataGridViewRow.Cells[i].Value = row[i];
                            }
                        }
                    }

                UpdateTotalSum();
                MessageBox.Show("تم البحث وعرض البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء البحث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }
        private void guna2Button2_Click(object sender, EventArgs e)
        {
          
                // إنشاء مثيل من كلاس DataRetrieverMQ وتمرير الاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                DataRetrieverMQ dataRetriever = new DataRetrieverMQ(dbConnection);

                // استخدم الدالة GetAllData لاسترجاع البيانات
                DataTable dataTable = dataRetriever.GetAllData();

                if (dataTable.Rows.Count > 0)
                {
                guna2Button1.Visible = true;
                guna2Button3.Visible = false;
                // إعداد الأعمدة مع الأسماء المطلوبة
                dataGridView1.Columns.Clear();
                    dataGridView1.DataSource = dataTable;

                    // إضافة الأعمدة المطلوبة فقط
                    dataGridView1.Columns["IDClass"].HeaderText = "رقم الصنف";
                    dataGridView1.Columns["ClassName"].HeaderText = "اسم الصنف";
                dataGridView1.Columns["Unit"].HeaderText = "الوحده";
                dataGridView1.Columns["Quantity"].HeaderText = "الكميه";
                    dataGridView1.Columns["purPrice"].HeaderText = "سعر التكلفه";
                    dataGridView1.Columns.Add("TotalAmount", "الإجمالي");

                    // حساب الإجمالي لكل صنف
                    foreach (DataGridViewRow row in dataGridView1.Rows)
                    {
                        if (row.Cells["Quantity"].Value != null && row.Cells["purPrice"].Value != null)
                        {
                            decimal quantity = Convert.ToDecimal(row.Cells["Quantity"].Value);
                            decimal sellPrice = Convert.ToDecimal(row.Cells["purPrice"].Value);
                            row.Cells["TotalAmount"].Value = quantity * sellPrice;
                        }
                    }
                }
                else
                {
                DataGridView();
                    // إذا لم توجد بيانات، نفذ الدالة SearchItems
                    SearchItems();
                guna2Button1.Visible = false;
                guna2Button3.Visible = true;
            }

            int rowIndex = dataGridView1.CurrentCell.RowIndex; // استدعاء الدالة CalculateTotals وتمرير الفهرس المناسب 
            CalculateTotals(rowIndex);


        }

        private void رصيد_افتتاحي_مخزني_Load(object sender, EventArgs e)
        {
            guna2Button1.Visible = false;
            comboBox5.KeyDown += new KeyEventHandler(comboBox1_KeyDown);
           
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
            comboBox5.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox5.AutoCompleteSource = AutoCompleteSource.CustomSource;
            comboBox5.AutoCompleteCustomSource = accountsCollection;
        }
        private void CalculateTotals(int rowIndex)
        {
            decimal quantity = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["Quantity"].Value);
            decimal unitPrice = Convert.ToDecimal(dataGridView1.Rows[rowIndex].Cells["purPrice"].Value);

            decimal total = unitPrice * quantity;

            dataGridView1.Rows[rowIndex].Cells["TotalAmount"].Value = total;

            UpdateTotalSum();
        }

        private void guna2Button5_Click(object sender, EventArgs e)
        {

            // تحقق مما إذا كان هناك صف محدد
            if (dataGridView1.SelectedRows.Count > 0)
            {
                // الحصول على الصف المحدد
                DataGridViewRow selectedRow = dataGridView1.SelectedRows[0];

                // حذف الصف من الـ DataGridView
                dataGridView1.Rows.Remove(selectedRow);
            }   
        }

        private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

            int rowIndex = dataGridView1.CurrentCell.RowIndex; // استدعاء الدالة CalculateTotals وتمرير الفهرس المناسب 
            CalculateTotals(rowIndex);
        }
       
       
        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {

        }
        private void SearchItems(string itemName)
        {
            // إعداد الأعمدة مع الأسماء المطلوبة
            if (dataGridView1.Columns.Count == 0)
            {
                MessageBox.Show("هذه القائمه لا تسمح باضافه صنف واحد يرجى استعاده الاصناف التي تم ادخالها ومن ثم اظف الصنف  .", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {

                CON_1 dbConnection = new CON_1();
                SqlConnection connection = dbConnection.connect();

                // تعديل الاستعلام لاستبعاد الأعمدة غير المرغوب فيها وللبحث عن اسم الصنف
                string query = "SELECT IDClass, ClassName,Unit, purPrice FROM CATOGRAY WHERE ClassName LIKE @ItemName";

                try
                {
                    SqlCommand command = new SqlCommand(query, connection);
                    command.Parameters.AddWithValue("@ItemName", "%" + itemName + "%");
                    SqlDataAdapter adapter = new SqlDataAdapter(command);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);

                    foreach (DataRow row in dataTable.Rows)
                    {
                        bool itemExists = false;

                        // التحقق إذا كان الصنف موجود بالفعل في DataGridView
                        foreach (DataGridViewRow existingRow in dataGridView1.Rows)
                        {
                            if (existingRow.Cells["IDClass"].Value != null && existingRow.Cells["IDClass"].Value.ToString() == row["IDClass"].ToString())
                            {
                                itemExists = true;
                                break;
                            }
                        }

                        if (itemExists)
                        {
                            MessageBox.Show("لا يمكن إضافة الصنف لأنه موجود بالفعل  .", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                        else
                        {
                            int rowIndex = dataGridView1.Rows.Add();
                            DataGridViewRow dataGridViewRow = dataGridView1.Rows[rowIndex];

                            dataGridViewRow.Cells["IDClass"].Value = row["IDClass"];
                            dataGridViewRow.Cells["ClassName"].Value = row["ClassName"];
                            dataGridViewRow.Cells["Unit"].Value = row["Unit"];
                            dataGridViewRow.Cells["purPrice"].Value = row["purPrice"];
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء البحث: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }
        }

        private void comboBox1_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        // ربط الحدث في الكود الخاص بك
       


        private void guna2Button1_Click(object sender, EventArgs e)
        {
           
        }

        private void comboBox5_KeyDown(object sender, KeyEventArgs e)
        {

            //if (e.KeyCode == Keys.Enter)
            //{
            //    string itemName = comboBox5.Text;
            //    if (!string.IsNullOrWhiteSpace(itemName))
            //    {
            //        SearchItems(itemName);
            //    }
            //}
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;

                string itemName = comboBox5.Text.Trim();
                if (string.IsNullOrEmpty(itemName))
                    return;

                bool found = false;

                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (row.IsNewRow) continue;

                    if (row.Cells["ClassName"].Value != null &&
                        row.Cells["ClassName"].Value.ToString()
                        .Equals(itemName, StringComparison.OrdinalIgnoreCase))
                    {
                        dataGridView1.ClearSelection();
                        row.Selected = true;
                        dataGridView1.CurrentCell = row.Cells["Quantity"];
                        dataGridView1.FirstDisplayedScrollingRowIndex = row.Index;

                        found = true;
                        break;
                    }
                }

                if (!found)
                {
                    MessageBox.Show("الصنف غير موجود في الجدول",
                        "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }
        public void UpdateQuantity1()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["IDClass"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["Quantity"].Value);
            
                CON_1 dbConnection = new CON_1();
                Mbalanc addAmountManager = new Mbalanc(dbConnection);
                addAmountManager.UpdateQuantity(idClass, quantity);
            }
        }
        public void SomeMethodToAddAmount()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow || (row.Tag != null && row.Tag.ToString() == "TotalRow")) continue;

                string idClass = row.Cells["IDClass"].Value?.ToString();
                decimal quantity = Convert.ToDecimal(row.Cells["Quantity"].Value);
                decimal finalTotal = Convert.ToDecimal(row.Cells["purPrice"].Value);
                CON_1 dbConnection = new CON_1();
                Mbalanc addAmountManager = new Mbalanc(dbConnection);
                addAmountManager.AddAmount(idClass, quantity, finalTotal);
            }
        }
        private void guna2Button3_Click(object sender, EventArgs e)
        {
            SomeMethodToAddAmount();
            MessageBox.Show("تم الحفظ بنجاح شكرا", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        private void SetPageToLandscape()
        {
            printDocument1.DefaultPageSettings.Landscape = true;
            if (printDialog1.ShowDialog() == DialogResult.OK)
            {
                printPreviewDialog1.ShowDialog();
            }
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {
            SetPageToLandscape();
        }

        private void printDocument1_PrintPage(object sender, PrintPageEventArgs e)
        {
            // إعداد الفونت وتنسيق الطباعة
            Font headerFont = new Font("Arial", 18, FontStyle.Bold);
            Font subHeaderFont = new Font("Arial", 12, FontStyle.Bold);
            Font font = new Font("Arial", 10);
            float fontHeight = font.GetHeight();
            int startX = 10;
            int startY = 20; // ضبط المسافة العلوية
            int offset = 40;
            int rowsPerPage = 15; // عدد الصفوف في كل صفحة
            int rowsPrinted = 0; // عداد عدد الصفوف المطبوعة في الصفحة

            // الاتصال بقاعدة البيانات واستدعاء البيانات من جدول CompanyInform
            CON_1 dbConnection = new CON_1();
            string companyName = "";
            string arabicDesc = "";
            string englishDesc = "";
            string phone = "";
            string fax = "";
            byte[] photoBytes = null;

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

                if (connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }

            // طباعة الوصف بالعربية في يمين الصفحة في رأس الصفحة
            e.Graphics.DrawString(arabicDesc, subHeaderFont, Brushes.Black, e.PageBounds.Width - (e.PageBounds.Width - startX) / 2 - e.Graphics.MeasureString(arabicDesc, subHeaderFont).Width / 2, startY);

            // طباعة الوصف بالإنجليزية في يسار الصفحة في رأس الصفحة
            e.Graphics.DrawString(englishDesc, subHeaderFont, Brushes.Black, startX, startY);

            // طباعة أرقام الهاتف والفاكس تحت الوصف
            int contactInfoY = startY + (int)fontHeight + 5;
            e.Graphics.DrawString($"الهاتف: {phone}", font, Brushes.Black, startX, contactInfoY);
            e.Graphics.DrawString($"فاكس: {fax}", font, Brushes.Black, e.PageBounds.Width - (e.PageBounds.Width - startX) / 2 - e.Graphics.MeasureString($"فاكس: {fax}", font).Width / 2, contactInfoY);

            // طباعة الصورة في رأس الصفحة في الوسط
            if (photoBytes != null && photoBytes.Length > 0)
            {
                try
                {
                    using (MemoryStream ms = new MemoryStream(photoBytes))
                    {
                        Image companyLogo = Image.FromStream(ms);
                        int centerX = (int)(e.PageBounds.Width / 2 - companyLogo.Width / 2);
                        e.Graphics.DrawImage(companyLogo, centerX, startY + 50, 100, 100); // رسم الصورة بحجم محدد
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"حدث خطأ أثناء تحميل الصورة: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            // طباعة اسم الشركة تحت الصورة في الوسط
            int nameY = startY + (photoBytes != null ? 160 : 50);
            SizeF nameSize = e.Graphics.MeasureString(companyName, headerFont);
            int nameX = (int)(e.PageBounds.Width / 2 - nameSize.Width / 2);
            e.Graphics.DrawString(companyName, headerFont, Brushes.Black, nameX, nameY);

            // طباعة "بيانات الأصناف" تحت اسم الشركة
            int dataY = nameY + (int)nameSize.Height + 10;
            SizeF dataSize = e.Graphics.MeasureString("بيانات الأصناف", headerFont);
            int dataX = (int)(e.PageBounds.Width / 2 - dataSize.Width / 2);
            e.Graphics.DrawString("بيانات الأصناف", headerFont, Brushes.Black, dataX, dataY);

            offset = dataY + (int)dataSize.Height + 20;

            // رسم خط تحت المعلومات الرئيسية في رأس الصفحة
            e.Graphics.DrawLine(new Pen(Color.Black, 2), startX, offset, e.PageBounds.Width - startX, offset);
            offset += 10;

            // إعدادات طباعة DataGridView
            int cellHeight = 30;
            int totalWidth = e.MarginBounds.Width; // عرض الصفحة المتاحة للطباعة
            List<int> columnWidths = new List<int>(); // لتخزين عرض الأعمدة

            // حساب عرض كل عمود بناءً على أكبر محتوى في العمود وزيادته بشكل إضافي
            if (!isHeaderPrinted)
            {
                columnWidths.Clear(); // تصفية قائمة عرض الأعمدة في كل مرة
                for (int i = 0; i < dataGridView1.Columns.Count; i++)
                {
                    int columnWidth = (int)e.Graphics.MeasureString(dataGridView1.Columns[i].HeaderText, font).Width + 10;
                    foreach (DataGridViewRow row in dataGridView1.Rows)
                    {
                        int cellWidth = (int)e.Graphics.MeasureString(row.Cells[i].Value?.ToString() ?? "", font).Width + 10;
                        if (cellWidth > columnWidth)
                        {
                            columnWidth = cellWidth;
                        }
                    }
                    columnWidths.Add(columnWidth);
                }

                // توزيع العرض الكلي للصفحة على الأعمدة بحيث تملأ الصفحة
                int totalColumnWidth = columnWidths.Sum();
                if (totalColumnWidth < totalWidth)
                {
                    float extraSpace = (totalWidth - totalColumnWidth) / columnWidths.Count;
                    for (int i = 0; i < columnWidths.Count; i++)
                    {
                        columnWidths[i] += (int)extraSpace;
                    }
                }

                // طباعة رؤوس الأعمدة
                startX = 10;
                for (int i = 0; i < dataGridView1.Columns.Count; i++)
                {
                    e.Graphics.FillRectangle(Brushes.LightGray, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawString(dataGridView1.Columns[i].HeaderText, font, Brushes.Black, startX, offset);
                    startX += columnWidths[i];
                }
                isHeaderPrinted = true;
                offset += cellHeight;
            }

            // طباعة الصفوف
            startX = 10;
            while (currentRowIndex < dataGridView1.Rows.Count)
            {
                for (int j = 0; j < dataGridView1.Columns.Count; j++)
                {
                    if (columnWidths.Count > j) // التحقق من أن الفهرس ضمن نطاق الحجم
                    {
                        string cellValue = dataGridView1.Rows[currentRowIndex].Cells[j].Value != null ? dataGridView1.Rows[currentRowIndex].Cells[j].Value.ToString() : string.Empty;
                        e.Graphics.FillRectangle(Brushes.White, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawString(cellValue, font, Brushes.Black, new RectangleF(startX, offset, columnWidths[j], cellHeight), new StringFormat(StringFormatFlags.LineLimit));
                        startX += columnWidths[j];
                    }
                }

                startX = 10;
                offset += cellHeight;
                rowsPrinted++;

                if (rowsPrinted >= rowsPerPage || offset + cellHeight > e.MarginBounds.Bottom)
                {
                    e.HasMorePages = true;
                    currentRowIndex++;
                    return;
                }

                currentRowIndex++;
            }

            // إعادة تعيين القيم عند الانتهاء من الطباعة
            if (currentRowIndex < dataGridView1.Rows.Count)
            {
                e.HasMorePages = true;
            }
            else
            {
                e.HasMorePages = false;
                currentRowIndex = 0;
                isHeaderPrinted = false;
            }

            // إضافة اسم المستخدم وتاريخ الطباعة في التذييل في اليسار
            string printDate = DateTime.Now.ToString("dd/MM/yyyy");
            e.Graphics.DrawString($"اسم المستخدم: {username}", font, Brushes.Black, startX, e.PageBounds.Height - 50);
            e.Graphics.DrawString($"تاريخ الطباعة: {printDate}", font, Brushes.Black, startX, e.PageBounds.Height - 30);
        }

        private void guna2Button1_Click_1(object sender, EventArgs e)
        {
            UpdateQuantity1();
            MessageBox.Show("تم حفظ التعديلات بنجاح بنجاح شكرا", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
