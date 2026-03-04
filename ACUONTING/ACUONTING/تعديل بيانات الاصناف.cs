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
    public partial class تعديل_بيانات_الاصناف : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        public تعديل_بيانات_الاصناف(string userID, string username, int yearNumber)
        {
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة تعديل بيانات الاصناف  - مستخدم النظام   " + username;
            InitializeComponent();
          
        }
       
       

        // إعداد الصفحة للطباعة أفقياً
        private void SetPageToLandscape()
        {
            printDocument1.DefaultPageSettings.Landscape = true; 
            if (printDialog1.ShowDialog() == DialogResult.OK)
            { printPreviewDialog1.ShowDialog(); 
            }
        }

        // حدث الطباعة
       

        private void تعديل_بيانات_الاصناف_Load(object sender, EventArgs e)
        {
         
           
            DataGridView();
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

        private void guna2Button4_Click(object sender, EventArgs e)
        {
            UpdateItem();
            ClearTextBoxes();
            SearchItems();
        }
        private void UpdateItem()
        {
            // تعيين القيم من التكست بوكسات
            string idClass = textBox1.Text; // Assuming IDClass is nvarchar
            string className = textBox9.Text;
            string unit = comboBox1.Text;
            string discountRatio = textBox4.Text;
            string purPrice = textBox8.Text;
            string selPrice = textBox7.Text;
            string topPriceSel = textBox6.Text;
            string lessPriceSel = textBox5.Text;
            string category = comboBox2.Text;
           
            string note = textBox3.Text;

            // التحقق من القيم الفارغة
            bool isValid = true;

            if (string.IsNullOrWhiteSpace(idClass))
            {
                textBox1.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox1.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(className))
            {
                textBox9.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox9.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(unit))
            {
                comboBox1.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox1.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(discountRatio))
            {
                textBox4.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox4.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(purPrice))
            {
                textBox8.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox8.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(selPrice))
            {
                textBox7.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox7.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(topPriceSel))
            {
                textBox6.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox6.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(lessPriceSel))
            {
                textBox5.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                textBox5.BackColor = Color.White;
            }

            if (string.IsNullOrWhiteSpace(category))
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

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "UPDATE CATOGRAY SET ClassName = @ClassName, Unit = @Unit, DiscountRatio = @DiscountRatio, purPrice = @purPrice, SelPrice = @SelPrice, topPriceSel = @topPriceSel, lessPriceSel = @lessPriceSel, Category = @Category, note = @note, dateModify = @dateModify, IDUserModify = @IDUserModify,Dateproudect = @Dateproudect, ExpirationDate = @ExpirationDate WHERE IDClass = @IDClass";

            SqlCommand command = new SqlCommand(query, connection);

            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@IDClass", idClass);
            command.Parameters.AddWithValue("@ClassName", className);
            command.Parameters.AddWithValue("@Unit", unit);
            command.Parameters.AddWithValue("@DiscountRatio", decimal.Parse(discountRatio));
            command.Parameters.AddWithValue("@purPrice", decimal.Parse(purPrice));
            command.Parameters.AddWithValue("@SelPrice", decimal.Parse(selPrice));
            command.Parameters.AddWithValue("@topPriceSel", decimal.Parse(topPriceSel));
            command.Parameters.AddWithValue("@lessPriceSel", decimal.Parse(lessPriceSel));
            command.Parameters.AddWithValue("@Category", category);
            command.Parameters.AddWithValue("@parcNum", string.IsNullOrEmpty(textBox10.Text) ? (object)DBNull.Value : long.Parse(textBox10.Text));
            command.Parameters.AddWithValue("@note", note);
            command.Parameters.AddWithValue("@dateModify", DateTime.Now);
            command.Parameters.AddWithValue("@IDUserModify", int.Parse(userID)); // استخدم القيمة المناسبة لمعرف المستخدم المعدل
            command.Parameters.AddWithValue("@Dateproudect", guna2DateTimePicker1.Value);
            command.Parameters.AddWithValue("@ExpirationDate", guna2DateTimePicker2.Value);
            try
            {
                int rowsAffected = command.ExecuteNonQuery();
                if (rowsAffected > 0)
                {
                    MessageBox.Show("تم التعديل بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SearchItems(); // إعادة تحميل البيانات إلى DataGridView
                    ClearTextBoxes(); // مسح الحقول النصية بعد التعديل
                }
                else
                {
                    MessageBox.Show("لم يتم العثور على السجل لتعديله.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء التعديل: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        // دالة مسح الحقول النصية
        private void ClearTextBoxes()
        {
            textBox1.Clear();
            textBox9.Clear();
            comboBox1.SelectedIndex = -1;
            textBox4.Clear();
            textBox8.Clear();
            textBox7.Clear();
            textBox6.Clear();
            textBox5.Clear();
            comboBox2.SelectedIndex = -1;
            textBox10.Clear();
            textBox3.Clear();
        }

        // دالة البحث الشاملة التي تحدثنا عنها سابقًا
       


        private void guna2Button3_Click(object sender, EventArgs e)
        {
            SearchItems();
        }
       



        private void DataGridView()
        {
            // إعداد الأعمدة مع الأسماء باللغة العربية
            dataGridView1.Columns.Clear();
           
            dataGridView1.Columns.Add("parcNum", "الباركود");
            dataGridView1.Columns.Add("IDClass", "رقم الصنف");
            dataGridView1.Columns.Add("ClassName", "اسم الصنف");
            dataGridView1.Columns.Add("Category", "الفئة");
            dataGridView1.Columns.Add("Unit", "الوحدة");
            dataGridView1.Columns.Add("Dateproudect", "تاريخ الانتاج");
            dataGridView1.Columns.Add("ExpirationDate", "تاريخ الانتهاء");
            dataGridView1.Columns.Add("purPrice", "سعر الشراء");
            dataGridView1.Columns.Add("SelPrice", "سعر البيع");
            dataGridView1.Columns.Add("topPriceSel", "أعلى سعر بيع");
            dataGridView1.Columns.Add("lessPriceSel", "أدنى سعر بيع");
            dataGridView1.Columns.Add("DiscountRatio", "نسبة الخصم");
            dataGridView1.Columns.Add("note", "ملاحظة");
            dataGridView1.Columns.Add("DateAdd", "تاريخ الإضافة");
            dataGridView1.Columns.Add("dateModify", "تاريخ التعديل");
            dataGridView1.Columns.Add("IDUserAdd", "مستخدم النظام-الاظافة");
            dataGridView1.Columns.Add("IDUserModify", "مستخدم النظام - التعديل");
            // يمكنك إضافة أعمدة أخرى هنا إذا كنت ترغب في عرضها
        }

        private void SearchItems()
        {
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            // تعديل الاستعلام لاستبعاد الأعمدة غير المرغوب فيها
            string query = "SELECT parcNum, IDClass, ClassName, Category, Unit, Dateproudect, ExpirationDate, purPrice, SelPrice, topPriceSel, lessPriceSel, DiscountRatio, note, DateAdd, dateModify, IDUserAdd, IDUserModify FROM CATOGRAY";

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
                            if (dataTable.Columns[i].ColumnName == "Dateproudect" || dataTable.Columns[i].ColumnName == "ExpirationDate" || dataTable.Columns[i].ColumnName == "DateAdd" || dataTable.Columns[i].ColumnName == "dateModify")
                            {
                                // تنسيق التاريخ لعرض التاريخ فقط بدون الوقت
                                dataGridViewRow.Cells[i].Value = Convert.ToDateTime(row[i]).ToString("yyyy-MM-dd");
                            }
                            else
                            {
                                dataGridViewRow.Cells[i].Value = row[i];
                            }
                        }
                    }
                }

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

        private void SearchItemsWithConditions()
        {
            string className = comboBox5.Text; // أخذ القيمة من ComboBox الخاص باسم الصنف
            string unit = comboBox4.Text; // أخذ القيمة من ComboBox الخاص بالوحدة
            string category = comboBox3.Text; // أخذ القيمة من ComboBox الخاص بالفئة

            // تحقق من إدخال على الأقل شرط واحد
            if (string.IsNullOrWhiteSpace(className) && string.IsNullOrWhiteSpace(unit) && string.IsNullOrWhiteSpace(category))
            {
                MessageBox.Show("يرجى إدخال على الأقل شرط واحد للبحث.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            // بناء جملة الاستعلام بناءً على الشروط المدخلة
            string query = "SELECT  parcNum, IDClass, ClassName, Category, Unit, Dateproudect, ExpirationDate, purPrice, SelPrice, topPriceSel, lessPriceSel, DiscountRatio, note, DateAdd, dateModify, IDUserAdd, IDUserModify FROM CATOGRAY WHERE 1=1";

            if (!string.IsNullOrWhiteSpace(className))
            {
                query += " AND ClassName = @ClassName";
            }

            if (!string.IsNullOrWhiteSpace(unit))
            {
                query += " AND Unit = @Unit";
            }

            if (!string.IsNullOrWhiteSpace(category))
            {
                query += " AND Category = @Category";
            }

            try
            {
                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام بناءً على القيم المدخلة
                if (!string.IsNullOrWhiteSpace(className))
                {
                    command.Parameters.AddWithValue("@ClassName", className);
                }

                if (!string.IsNullOrWhiteSpace(unit))
                {
                    command.Parameters.AddWithValue("@Unit", unit);
                }

                if (!string.IsNullOrWhiteSpace(category))
                {
                    command.Parameters.AddWithValue("@Category", category);
                }

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                // تهيئة الأعمدة في DataGridView
                dataGridView1.Columns.Clear();

                dataGridView1.Columns.Add("parcNum", "الباركود");
                dataGridView1.Columns.Add("IDClass", "رقم الصنف");
                dataGridView1.Columns.Add("ClassName", "اسم الصنف");
                dataGridView1.Columns.Add("Category", "الفئة");
                dataGridView1.Columns.Add("Unit", "الوحدة");
                dataGridView1.Columns.Add("Dateproudect", "تاريخ الانتاج");
                dataGridView1.Columns.Add("ExpirationDate", "تاريخ الانتهاء");
                dataGridView1.Columns.Add("purPrice", "سعر الشراء");
                dataGridView1.Columns.Add("SelPrice", "سعر البيع");
                dataGridView1.Columns.Add("topPriceSel", "أعلى سعر بيع");
                dataGridView1.Columns.Add("lessPriceSel", "أدنى سعر بيع");
                dataGridView1.Columns.Add("DiscountRatio", "نسبة الخصم");
                dataGridView1.Columns.Add("note", "ملاحظة");
                dataGridView1.Columns.Add("DateAdd", "تاريخ الإضافة");
                dataGridView1.Columns.Add("dateModify", "تاريخ التعديل");
                dataGridView1.Columns.Add("IDUserAdd", "مستخدم النظام-الإضافة");
                dataGridView1.Columns.Add("IDUserModify", "مستخدم النظام - التعديل");

                dataGridView1.Rows.Clear(); // مسح البيانات الحالية في DataGridView

                // ملء DataGridView بالبيانات
                foreach (DataRow row in dataTable.Rows)
                {
                    int rowIndex = dataGridView1.Rows.Add();
                    for (int i = 0; i < dataTable.Columns.Count; i++)
                    {
                        if (row[i] == DBNull.Value)
                        {
                            dataGridView1.Rows[rowIndex].Cells[i].Value = string.Empty; // تعيين قيمة فارغة
                        }
                        else
                        {
                            if (dataTable.Columns[i].ColumnName == "Dateproudect" || dataTable.Columns[i].ColumnName == "ExpirationDate" || dataTable.Columns[i].ColumnName == "DateAdd" || dataTable.Columns[i].ColumnName == "dateModify")
                            {
                                // تنسيق التاريخ لعرض التاريخ فقط بدون الوقت
                                dataGridView1.Rows[rowIndex].Cells[i].Value = Convert.ToDateTime(row[i]).ToString("yyyy-MM-dd");
                            }
                            else
                            {
                                dataGridView1.Rows[rowIndex].Cells[i].Value = row[i];
                            }
                        }
                    }
                }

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


        private void guna2Button5_Click(object sender, EventArgs e)
        {
            SearchItemsWithConditions();
        }

        private void dataGridView1_SelectionChanged(object sender, EventArgs e)
        {
          
            }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            
                if (e.RowIndex >= 0) // التأكد من أن الصف صحيح (ليس رأس الجدول)
                {
                    DataGridViewRow selectedRow = dataGridView1.Rows[e.RowIndex];
                textBox1.Text = selectedRow.Cells["IDClass"].Value?.ToString() ?? string.Empty;
                textBox10.Text = selectedRow.Cells["parcNum"].Value?.ToString() ?? string.Empty;
                    textBox9.Text = selectedRow.Cells["ClassName"].Value?.ToString() ?? string.Empty;
                    comboBox1.Text = selectedRow.Cells["Unit"].Value?.ToString() ?? string.Empty;
                    textBox4.Text = selectedRow.Cells["DiscountRatio"].Value?.ToString() ?? string.Empty;
                    textBox8.Text = selectedRow.Cells["purPrice"].Value?.ToString() ?? string.Empty;
                    textBox7.Text = selectedRow.Cells["SelPrice"].Value?.ToString() ?? string.Empty;
                    textBox6.Text = selectedRow.Cells["topPriceSel"].Value?.ToString() ?? string.Empty;
                    textBox5.Text = selectedRow.Cells["lessPriceSel"].Value?.ToString() ?? string.Empty;
                    comboBox2.Text = selectedRow.Cells["Category"].Value?.ToString() ?? string.Empty;
                    textBox3.Text = selectedRow.Cells["note"].Value?.ToString() ?? string.Empty;
                if (selectedRow.Cells["Dateproudect"].Value != null && DateTime.TryParse(selectedRow.Cells["Dateproudect"].Value.ToString(), out DateTime dateProuduct))
                {
                    guna2DateTimePicker1.Value = dateProuduct;
                }
                else
                {
                    guna2DateTimePicker1.Value = DateTime.Now; // تعيين التاريخ الحالي في حالة عدم وجود قيمة صالحة
                }

                if (selectedRow.Cells["ExpirationDate"].Value != null && DateTime.TryParse(selectedRow.Cells["ExpirationDate"].Value.ToString(), out DateTime expirationDate))
                {
                    guna2DateTimePicker2.Value = expirationDate;
                }
                else
                {
                    guna2DateTimePicker2.Value = DateTime.Now; // تعيين التاريخ الحالي في حالة عدم وجود قيمة صالحة
                }

            }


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
                e.Graphics.DrawString(arabicDesc, subHeaderFont, Brushes.Black, startX, startY);

                // طباعة الوصف بالإنجليزية في يسار الصفحة في رأس الصفحة
                SizeF englishDescSize = e.Graphics.MeasureString(englishDesc, subHeaderFont);
                e.Graphics.DrawString(englishDesc, subHeaderFont, Brushes.Black, e.PageBounds.Width - englishDescSize.Width - startX, startY);

                // طباعة أرقام الهاتف والفاكس تحت الوصف
                int contactInfoY = startY + (int)fontHeight + 5;
                e.Graphics.DrawString($"الهاتف: {phone}", font, Brushes.Black, startX, contactInfoY);
                e.Graphics.DrawString($"فاكس: {fax}", font, Brushes.Black, e.PageBounds.Width - englishDescSize.Width - startX, contactInfoY);

                // طباعة الصورة في رأس الصفحة في الوسط
                if (photoBytes != null && photoBytes.Length > 0)
                {
                    try
                    {
                        using (MemoryStream ms = new MemoryStream(photoBytes))
                        {
                            Image companyLogo = Image.FromStream(ms);
                            int centerX = (int)(e.PageBounds.Width / 2 - companyLogo.Width / 2);
                            e.Graphics.DrawImage(companyLogo, centerX, startY, 100, 100); // رسم الصورة بحجم محدد
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"حدث خطأ أثناء تحميل الصورة: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }

                // طباعة اسم الشركة تحت الصورة في الوسط
                int nameY = startY + (photoBytes != null ? 110 : 0);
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
                List<int> columnWidths = new List<int>();

                // حساب عرض كل عمود بناءً على أكبر محتوى في العمود وزيادته بشكل إضافي
                for (int i = 0; i < dataGridView1.Columns.Count - 2; i++) // تقليل عدد الأعمدة المطبوعة باثنين
                {
                    int columnWidth = (int)e.Graphics.MeasureString(dataGridView1.Columns[i].HeaderText, font).Width + 10; // تقليل عرض العمود
                    foreach (DataGridViewRow row in dataGridView1.Rows)
                    {
                        int cellWidth = (int)e.Graphics.MeasureString(row.Cells[i].Value?.ToString() ?? "", font).Width + 10; // تقليل عرض العمود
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
                for (int i = 0; i < dataGridView1.Columns.Count - 2; i++) // تقليل عدد الأعمدة المطبوعة باثنين
                {
                    e.Graphics.FillRectangle(Brushes.LightGray, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[i], cellHeight));
                    e.Graphics.DrawString(dataGridView1.Columns[i].HeaderText, font, Brushes.Black, startX, offset);
                    startX += columnWidths[i];
                }

                // طباعة الصفوف
                startX = 10;
                for (int i = 0; i < dataGridView1.Rows.Count; i++)
                {
                    offset += cellHeight;
                    for (int j = 0; j < dataGridView1.Columns.Count - 2; j++) // تقليل عدد الأعمدة المطبوعة باثنين
                    {
                        string cellValue = dataGridView1.Rows[i].Cells[j].Value != null ? dataGridView1.Rows[i].Cells[j].Value.ToString() : string.Empty;
                        e.Graphics.FillRectangle(Brushes.White, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawRectangle(Pens.Black, new Rectangle(startX, offset, columnWidths[j], cellHeight));
                        e.Graphics.DrawString(cellValue, font, Brushes.Black, new RectangleF(startX, offset, columnWidths[j], cellHeight), new StringFormat(StringFormatFlags.LineLimit));
                        startX += columnWidths[j];
                    }
                    startX = 10;
                }

                // إضافة اسم المستخدم وتاريخ الطباعة في التذييل في اليسار
                string username = "خليل";
                string printDate = DateTime.Now.ToString("dd/MM/yyyy");

                e.Graphics.DrawString($"اسم المستخدم: {username}", font, Brushes.Black, startX, e.PageBounds.Height - 50);
                e.Graphics.DrawString($"تاريخ الطباعة: {printDate}", font, Brushes.Black, startX, e.PageBounds.Height - 30);
            }







            private void guna2Button2_Click(object sender, EventArgs e)
        {
            SetPageToLandscape();
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            ClearTextBoxes();
        }
    }
}
