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
    public partial class مردود_بيع : Form
    {
        private decimal oldpaynow;
        private long oldacnubcus;
        private string amount;
        private decimal amounttt;
        private decimal amounttt1;
        private decimal cost = 0m;
        private decimal costtotalam = 0m;

        private string userID;
        private string username;
        private int yearNumber;
       
        private long oldacnubox;

        public مردود_بيع(string userID, string username, int yearNumber)
        {
           
            InitializeComponent();
            //this.amount = amount;
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة فواتير البيع - مستخدم النظام   " + username;
        }
       
     private void ShawNam()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();  
                try
                {
                    db.conn.Open();
                    string BoxSql = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='عميل'";
                    using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                    {

                        using (SqlDataReader BoxReader1 = command.ExecuteReader())
                        {
                            acc.Load(BoxReader1);
                        }
                    }
                    comboBox2.DataSource = acc;
                    comboBox2.DisplayMember = "AcName";
                    comboBox2.ValueMember = "AcNu";
                    AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                    foreach (DataRow row in acc.Rows)
                    {
                        catCollection.Add(row["AcName"].ToString());
                    }

                    comboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    comboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                    comboBox2.AutoCompleteCustomSource = catCollection;
                    comboBox2.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
                finally
                {
                    db.conn.Close();
                }
               
            
            
        }
        private void ShawNamBo()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT AcNu, AcName FROM ACCOUNT WHERE AcRank=5 AND AcType='صندوق'";
                using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                {

                    using (SqlDataReader BoxReader1 = command.ExecuteReader())
                    {
                        acc.Load(BoxReader1);
                    }
                }
                comboBox3.DataSource = acc;
                comboBox3.DisplayMember = "AcName";
                comboBox3.ValueMember = "AcNu";
                AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in acc.Rows)
                {
                    catCollection.Add(row["AcName"].ToString());
                }

                comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox3.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox3.AutoCompleteCustomSource = catCollection;
                comboBox3.SelectedIndex = -1;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }
        }
        private void ShawAmal()
        {
            CON_1 db = new CON_1();
            DataTable acc = new DataTable();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT AmID, Name FROM AMLA";
                using (SqlCommand command = new SqlCommand(BoxSql, db.conn))
                {

                    using (SqlDataReader BoxReader1 = command.ExecuteReader())
                    {
                        acc.Load(BoxReader1);
                    }
                }
              
                guna2ComboBox2.DataSource = acc;
                guna2ComboBox2.DisplayMember = "Name";
                guna2ComboBox2.ValueMember = "AmID";
                AutoCompleteStringCollection catCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in acc.Rows)
                {
                    catCollection.Add(row["Name"].ToString());
                }

                guna2ComboBox2.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                guna2ComboBox2.AutoCompleteSource = AutoCompleteSource.CustomSource;
                guna2ComboBox2.AutoCompleteCustomSource = catCollection;
                guna2ComboBox2.SelectedIndex = 0;// تأكد من إغلاق SqlDataReader قبل استخدامه مرة أخرى
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }
        }

        private void فواتير_البيع_Load(object sender, EventArgs e)
        {
            ShawAmal();
            ShawNam();
            ShawNamBo();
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
        private BindingSource GetItems()
        {
            DataTable items = new DataTable();
            BindingSource bindingSource = new BindingSource();
            CON_1 db = new CON_1();
            try
            {
                db.conn.Open();
                string BoxSql = "SELECT IDClass, ClassName FROM CATOGRAY";
                SqlCommand BoxCmd = new SqlCommand(BoxSql, db.conn);
                SqlDataAdapter adapter = new SqlDataAdapter(BoxCmd);
                adapter.Fill(items);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
            finally
            {
                db.conn.Close();
            }

            bindingSource.DataSource = items;
            return bindingSource;
        }

        private void InitializeDataGridView(DataTable dataTable)
        {
            // عمود رقم الصنف (الكود)
            var barcodeColumn = dataGridView1.Columns.Add("ParcNum", "ParcNum");
            dataGridView1.Columns[barcodeColumn].ReadOnly = true; // السماح بالتعديل

            // عمود رقم الصنف (IDClass) - يتم إضافته بعد العمود الأول
            var idClassColumn = dataGridView1.Columns.Add("رقم الصنف", "رقم الصنف");
            dataGridView1.Columns[idClassColumn].ReadOnly = true; // السماح بالتعديل
            dataGridView1.Columns[idClassColumn].DisplayIndex = 1; // تأكيد العرض بعد العمود الأول

            // عمود "اسم الصنف" من نوع ComboBox
            DataGridViewComboBoxColumn comboBoxColumn = new DataGridViewComboBoxColumn();
            comboBoxColumn.Name = "اسم الصنف";
            comboBoxColumn.HeaderText = "اسم الصنف";
            comboBoxColumn.DataSource = GetItems(); // طريقة لجلب البيانات التي ستظهر في الـ ComboBox
            comboBoxColumn.ValueMember = "ClassName"; // القيمة التي سيتم عرضها في الـ ComboBox
            comboBoxColumn.DisplayMember = "ClassName"; // القيمة التي سيتم عرضها
            comboBoxColumn.ReadOnly = true;
            comboBoxColumn.Width = 180;
            dataGridView1.Columns.Add(comboBoxColumn);

            // إضافة حدث EditingControlShowing لتفعيل AutoComplete
          
            // باقي الأعمدة
            // عمود الوحدة
            var unitColumn = dataGridView1.Columns.Add("الوحدة", "الوحدة");
            dataGridView1.Columns[unitColumn].ReadOnly = true; // منع التعديل

            // عمود الكمية
            var quantityColumn = dataGridView1.Columns.Add("الكمية", "الكمية");
            dataGridView1.Columns[quantityColumn].ReadOnly = false; // السماح بالتعديل
            dataGridView1.Columns[quantityColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
         
            // عمود سعر الوحدة
            var unitPriceColumn = dataGridView1.Columns.Add("سعر الوحدة", "سعر الوحدة");
            dataGridView1.Columns[unitPriceColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[unitPriceColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            var selprice = dataGridView1.Columns.Add("سعر البيع", "سعر البيع");
            dataGridView1.Columns[selprice].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[selprice].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[selprice].Visible = false;

            var Taklufapr = dataGridView1.Columns.Add("سعر التكلفه", "سعر التكلفه");
            dataGridView1.Columns[Taklufapr].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[Taklufapr].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[Taklufapr].Visible = false;
          
            var totalpricetaklfa = dataGridView1.Columns.Add("اجمالي سعر التكلفه", "اجمالي سعر التكلفه");
            dataGridView1.Columns[totalpricetaklfa].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalpricetaklfa].DefaultCellStyle.Format = "N2";
            dataGridView1.Columns[totalpricetaklfa].Visible = false;
            // عمود إجمالي السعر بدون خصم
            var totalWithoutDiscountColumn = dataGridView1.Columns.Add("إجمالي السعر", "إجمالي السعر");
            dataGridView1.Columns[totalWithoutDiscountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[totalWithoutDiscountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود نسبة الخصم
            var discountRatioColumn = dataGridView1.Columns.Add("نسبة الخصم", "نسبة الخصم");
            dataGridView1.Columns[discountRatioColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[discountRatioColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            dataGridView1.Columns[discountRatioColumn].Visible = false; // جعل العمود مخفيًا


            // عمود مبلغ الخصم
            var discountAmountColumn = dataGridView1.Columns.Add("مبلغ الخصم", "مبلغ الخصم");
            dataGridView1.Columns[discountAmountColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[discountAmountColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة

            // عمود الإجمالي النهائي
            var finalTotalColumn = dataGridView1.Columns.Add("اجمالي المبلغ", "اجمالي المبلغ");
            dataGridView1.Columns[finalTotalColumn].ReadOnly = true; // منع التعديل
            dataGridView1.Columns[finalTotalColumn].DefaultCellStyle.Format = "N2"; // تحديد التنسيق لإزالة الأصفار الزائدة
            foreach (DataRow row in dataTable.Rows)
            {
                // Create a new row in the DataGridView
                int rowIndex = dataGridView1.Rows.Add();

                // Set values for each cell in the new row
                dataGridView1.Rows[rowIndex].Cells["ParcNum"].Value = row["parcNum"];
                dataGridView1.Rows[rowIndex].Cells["رقم الصنف"].Value = row["IDClass"];
                dataGridView1.Rows[rowIndex].Cells["اسم الصنف"].Value = row["ClassName"];
                dataGridView1.Rows[rowIndex].Cells["الوحدة"].Value = row["Unit"];
                dataGridView1.Rows[rowIndex].Cells["الكمية"].Value = row["Quantity"];
                dataGridView1.Rows[rowIndex].Cells["سعر الوحدة"].Value = row["UnitPrice"];
                dataGridView1.Rows[rowIndex].Cells["إجمالي السعر"].Value = row["TotalAmou"];
                dataGridView1.Rows[rowIndex].Cells["مبلغ الخصم"].Value = row["DiscountAmount"];
                dataGridView1.Rows[rowIndex].Cells["اجمالي المبلغ"].Value = row["TotalAmou"];
                // Set values for other columns as needed
            }
        }


       




        private void buttonCalculateDiscount_Click(object sender, EventArgs e)
        {

        }

       

        private void dataGridView1_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {}
  
        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {

        }
        private decimal GetCurrentStock(long BID)
        {
            decimal stock = 0;
            CON_1 dbConnection = new CON_1();

            // TODO: Update "YourConnectionString" to your actual connection variable
            using (SqlConnection connection = dbConnection.connect())
            {
                try
                {
                    //connection.Open();
                    // Optional: If you have multiple stores, add "AND StoreID = ..."
                    string query = "SELECT Amount FROM BILLDETAILS WHERE BID = @BID and AcNu =1105";

                    using (SqlCommand cmd = new SqlCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@BID", BID);

                        object result = cmd.ExecuteScalar();

                        if (result != null && result != DBNull.Value)
                        {
                            stock = Convert.ToDecimal(result);
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Log error or show message if database fails
                    MessageBox.Show("خطأ في الاتصال بقاعدة البيانات: " + ex.Message);
                    return 0; // Return 0 on error so item isn't added
                }
            }

            return stock;
        }
      



        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
          
        }

        private void comboBox5_Enter(object sender, EventArgs e)
        {
            
        }

        private void comboBox5_KeyDown(object sender, KeyEventArgs e)
        {
            
          
        }


        private void button3_Click(object sender, EventArgs e)
        {

        }

        private void printDocument1_PrintPage(object sender, System.Drawing.Printing.PrintPageEventArgs e)
        {
           
            }

            private void printDocument1_EndPrint(object sender, PrintEventArgs e)
        {

        }

        private void printDocument1_BeginPrint(object sender, PrintEventArgs e)
        {

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            comboBox2.Enabled = !checkBox1.Checked;
            comboBox2.BackColor = checkBox1.Checked ? Color.LightGray : Color.White;


        }

        private void checkBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void comboBox2_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (checkBox1.Checked)
            {
                e.Handled = true; // منع الكتابة
            }

        }

        private void comboBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (checkBox2.Checked)
            {
                e.Handled = true; // منع الكتابة
            }
        }

        private void checkBox2_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox2.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
         

        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {}
       private void guna2Button3_Click(object sender, EventArgs e)
        {
            
        }


        private void printPreviewDialog1_Load(object sender, EventArgs e)
        {

        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            comboBox3.Enabled = !checkBox2.Checked;
            comboBox3.BackColor = checkBox2.Checked ? Color.LightGray : Color.White;
        }

        private void checkBox2_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (checkBox2.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            
        }

        private void checkBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (checkBox1.Checked)
            { // منع الكتابة في ComboBox عندما يكون CheckBox محدد 
                e.SuppressKeyPress = true;
            }
        }

        private void comboBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {}
     
        private void guna2Button1_Click_1(object sender, EventArgs e)
        {
                }

        private void guna2RadioButton1_CheckedChanged(object sender, EventArgs e)
        {
            if (guna2RadioButton1.Checked)
            {
                comboBox2.Enabled = false; // تعطيل الـ ComboBox3
            }
            else
            {
                comboBox2.Enabled = true; // تمكين الـ ComboBox3
            }
        }

        private void UpdateComboBox3Stateee()
        {
            if (guna2RadioButton2.Checked)
            {
                comboBox3.Enabled = false; // تعطيل الـ ComboBox3
            }
            else
            {
                comboBox3.Enabled = true; // تمكين الـ ComboBox3
            }
        }

        private void guna2RadioButton2_CheckedChanged(object sender, EventArgs e)
        {
            UpdateComboBox3Stateee();
        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }

        private void guna2Button5_Click(object sender, EventArgs e)
        {

        }

        private void كشفحسابToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تقارير_الحسابات b = new تقارير_الحسابات(userID, username);
            b.ShowDialog();
        }

        private void سندقبضToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند قبض";
            السندات b = new السندات(userID, username, m);
            b.ShowDialog();
        }

        private void سندصرفToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند صرف";
            السندات b = new السندات(userID, username, m);
            b.ShowDialog();
        }

        private void قيدمزدوجToolStripMenuItem_Click(object sender, EventArgs e)
        {
            القيود_المزدوجه1 h = new القيود_المزدوجه1(userID, username, yearNumber);
            h.ShowDialog();
        }

        private void قيدمفردToolStripMenuItem_Click(object sender, EventArgs e)
        {
            القيود z = new القيود(userID, username);
            z.ShowDialog();
        }

        private void مردودمبيعاتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            مردود_المبيعات z = new مردود_المبيعات(userID, username, yearNumber);
            z.ShowDialog();
        }

        private void فاتورهشراءToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //string m = "فاتوره شراء";
            //مردود_بيع z = new مردود_بيع(userID, username, yearNumber, m);
            //z.ShowDialog();
        }

        private void اغلاقالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void اقفالالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تسجيل_الدخول b = new تسجيل_الدخول();
            b.Show();
            this.Hide();
            Form1 j = new Form1(userID, username, yearNumber);
            j.Close();
        }


       



        private DataTable RetrieveBillDetails(long bid)
        {
            DataTable dataTable = new DataTable();
            SqlConnection connection = null;

            try
            {
                // Replace CON_1 with your actual connection class if different
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    // SQL Query: Joins BILLDETAL1 with CATOGRAY using IDClass
                    string query = @"
                SELECT 
                    c.parcNum, 
                    bd.IDClass, 
                    c.ClassName, 
                    c.Unit, 
                    bd.Quantity, 
                    bd.UnitPrice, 
                    bd.TotalAmou, 
                    bd.DiscountAmount
                FROM 
                    dbo.BILLDETAL1 bd
                JOIN 
                    dbo.CATOGRAY c ON bd.IDClass = c.IDClass
                WHERE 
                    bd.BID = @BID";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Add the parameter for the Bill ID
                        command.Parameters.AddWithValue("@BID", bid);

                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            adapter.Fill(dataTable);
                            return dataTable;
                        }
                    }
                }
                else
                {
                    return dataTable;
                }
            }
            catch (Exception ex)
            {
                // Optional: Log the error
                // MessageBox.Show($"Error retrieving data: {ex.Message}");
                return dataTable;
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
      
     private void guna2ButtonPrevious_Click(object sender, EventArgs e)
        {
            
        }

        private void guna2ButtonNext_Click(object sender, EventArgs e)
        {
           
        }
        private void guna2ButtonLoadInvoices_Click(object sender, EventArgs e)
        {
           
        }
      


        private void guna2Button7_Click(object sender, EventArgs e)
        {

        }

        private void guna2Button6_Click(object sender, EventArgs e)
        {

        }
       

        


        private void guna2Button8_Click(object sender, EventArgs e)
        {
           


        }

        private void guna2Button8_Click_1(object sender, EventArgs e)
        {
            long accid = 0;
            if (guna2RadioButton1.Checked)
            {
                 long.TryParse(comboBox3.SelectedValue.ToString(), out accid);
             
            }
            else if (guna2RadioButton2.Checked)
            {
               
                    long.TryParse(comboBox2.SelectedValue.ToString(), out accid);
            }
            

                    long oldbillid;
                    long billid;
                    long.TryParse(textBox10.Text.ToString(), out oldbillid);
                    billid =SaveBill();
                     decimal costamount = GetCurrentStock(oldbillid);
                    BILLClass bILLClass = new BILLClass();
                    bILLClass.UpdateBill(oldbillid);
                     boxacoont(billid ,accid);
                    sellacoont(billid);
                    inacoont1(billid,costamount);
                    inacoont(billid,costamount);
                    UpdateSoldQuantities();
                    MessageBox.Show("تم حفظ الفاتورة  بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
            
           
        }

        public void UpdateSoldQuantity(long IDClass, decimal soldQuantity)
        {
            SqlConnection connection = null;
            try
            {
                // إنشاء اتصال باستخدام الكلاس الخاص بالاتصال بقاعدة البيانات
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    // تحديث الحقل عن طريق إضافة القيمة الجديدة إلى القيمة الحالية
                    string query = "";
              
                  
                        query = "UPDATE balanceM SET Quantity = Quantity + @SoldQuantity WHERE IDClass = @IDClass ";
                    
                        
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@SoldQuantity", soldQuantity);
                        command.Parameters.AddWithValue("@IDClass", IDClass);


                        int rowsAffected = command.ExecuteNonQuery();
                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("Sold quantity updated successfully.");
                        }
                        else
                        {
                            MessageBox.Show("No matching records found to update.");
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating sold quantity: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }
        private void UpdateSoldQuantities()
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                // THIS LINE FIXES IT:
                // If this is the "New Row" (the blank one at the bottom), skip it.
                if (row.IsNewRow) continue;

                // Safety check: Ensure the cell is not null before converting
                if (row.Cells["رقم الصنف"].Value != null)
                {
                    long idclass = Convert.ToInt64(row.Cells["رقم الصنف"].Value); // Use ToInt64 for long
                    decimal soldQuantity = Convert.ToDecimal(row.Cells["الكمية"].Value);

                    UpdateSoldQuantity(idclass, soldQuantity);
                }
            }
        }
        private void boxacoont(long billnumber,long acnu)
        {

            long accountNumber = acnu; // سيتم جلب رقم الحساب بناءً على اسم الحساب
            decimal amount;
            amount = decimal.Parse(guna2TextBox1.Text);
            string type = "";
           
                type = "مردود";
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                   

                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", accountNumber);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 2);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            // MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private long SaveBill()
        {
            long billnumber = 0;
            string payType = "";
            if (guna2RadioButton1.Checked)
            {
                payType = "نقد";
            }
            else if (guna2RadioButton2.Checked)
            {
                payType = "آجل";
            }
            decimal amount = decimal.Parse(guna2TextBox1.Text);

            string biType = $"مردود بيع {payType}";
            string note = textBox2.Text;

            // Assuming Note is nvarchar(100)
            DateTime datebi = DateTime.Now; // Assuming Datebi is date
            DateTime dateAdd = DateTime.Now; // Assuming DateAdd is date
            DateTime? dateModify = null; // Assuming DateModify is date
            string idUserAdd = userID; // Assuming IDUserAdd is int                                   
                                       // string amId = 2; // Assuming AmID is bigint
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "INSERT INTO BILL (BiType, Amount, PayType, BiStatut, note, Datebi, DateAdd, IDuserAdd, AmID,statue) VALUES (@BiType, @Amount, @PayType, 1, @note, @Datebi, @DateAdd,  @IDuserAdd, @AmID,3);SELECT SCOPE_IDENTITY();";
            long selectedamlaID = Convert.ToInt64(guna2ComboBox2.SelectedValue);
            SqlCommand command = new SqlCommand(query, connection);
            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@BiType", biType);
            command.Parameters.AddWithValue("@Amount", amount);
            command.Parameters.AddWithValue("@PayType", payType);
            command.Parameters.AddWithValue("@note", note);
            command.Parameters.AddWithValue("@Datebi", datebi);
            command.Parameters.AddWithValue("@DateAdd", dateAdd);
            command.Parameters.AddWithValue("@AmID", selectedamlaID);
            // command.Parameters.AddWithValue("@DateModify", dateModify.HasValue ? (object)dateModify.Value : DBNull.Value);
            command.Parameters.AddWithValue("@IDuserAdd", int.Parse(idUserAdd));
            //  command.Parameters.AddWithValue("@YerDate", 2);
            try
            {
                // تنفيذ الاستعلام واستعادة رقم الفاتورة المدخل
                object result = command.ExecuteScalar();
                if (result != null)
                {
                    string bid = result.ToString();
                    billnumber = Convert.ToInt64(bid); // عرض رقم الفاتورة في textBox10
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {

                dbConnection.disconnect();

            }
            return billnumber;
        }

        private void inacoont1(long billnumber,decimal amount)
        {
           
            string type = "مردود";

            
          
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 1105);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 1);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            // MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void inacoont(long billnumber, decimal amount)
        {

           
            string type = "مردود";
          
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 32103001);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 2);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            // MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void sellacoont(long billnumber)
        {

            
            decimal amount;
            amount = decimal.Parse(guna2TextBox1.Text);
            string type = "مردود";
            
            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {


                    // إدخال البيانات في جدول BILLDETAILS
                    string query = "INSERT INTO BILLDETAILS (BID, AcNu, BType, Amount,TRTYPE,SarfPrice,AmoFor) VALUES (@BID, @AcNu, @BType, @Amuont,@TRTYPE,@SarfPrice,@AmoFor)";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                        command.Parameters.AddWithValue("@BID", billnumber);
                        command.Parameters.AddWithValue("@AcNU", 41101001);
                        command.Parameters.AddWithValue("@BType", type);
                        command.Parameters.AddWithValue("@Amuont", amount);
                        command.Parameters.AddWithValue("@TRTYPE", 1);
                        command.Parameters.AddWithValue("@SarfPrice", 0);
                        command.Parameters.AddWithValue("@AmoFor", 0);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            // MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم حفظ البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

      
    
        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void guna2Button6_Click_1(object sender, EventArgs e)
        {

            
        }
        private void guna2ComboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void guna2TextBox8_TextChanged(object sender, EventArgs e)
        {
           

            }

            private void guna2TextBox6_TextChanged(object sender, EventArgs e)
        {

        }
       
       
        private void guna2TextBox2_TextChanged(object sender, EventArgs e)
        {

           
        }

    
        private void button1_Click_1(object sender, EventArgs e)
        {

            button1.Enabled = false;
            if (textBox10.Text == "")
            {
                MessageBox.Show("الرجاء ادخال رقم الفاتورة");
                button1.Enabled = true;
                return;
            }
            BILLClass bILLClass = new BILLClass();
            bool sucsses;
            long billid = Convert.ToInt64(textBox10.Text);
            sucsses = bILLClass.CheckIfIdExists(billid);
            if (!sucsses)
            {
                MessageBox.Show("لا يوجد فاتورة بهذا الرقم ");
                button1.Enabled = true;
                return;
            }
            bILLClass = bILLClass.SelectBill(billid);
            string oldPayType = bILLClass.PayType;
            int am = Convert.ToInt32(bILLClass.AmID);
            guna2ComboBox2.SelectedValue = am;
            Accountclass accountclass = new Accountclass();

            if (oldPayType == "نقد")
            {
                guna2RadioButton1.Checked = true;
                oldacnubox = accountclass.getacidboxbybillid(billid);
                comboBox3.SelectedValue = Convert.ToInt32(oldacnubox);
                oldpaynow = bILLClass.Amount;
                guna2TextBox11.Text = oldpaynow.ToString();
                guna2TextBox1.Text = oldpaynow.ToString();
                comboBox2.Visible = false;
                guna2HtmlLabel10.Visible = false;
                textBox10.Enabled = false;

            }
            else if (oldPayType == "آجل")
            {
                guna2RadioButton2.Checked = true;
                oldacnubcus = accountclass.getacidcustomerbybillid(billid);
                comboBox2.SelectedValue = Convert.ToInt32(oldacnubcus);
                oldpaynow = bILLClass.Amount;
                guna2TextBox11.Text = oldpaynow.ToString();
                guna2TextBox1.Text = oldpaynow.ToString();
                comboBox3.Visible = false;
                guna2HtmlLabel5.Visible = false;
                textBox10.Enabled = false;
            }
            DataTable dataTable = new DataTable();
            dataTable = RetrieveBillDetails(billid);
            InitializeDataGridView(dataTable);
          
        }

        private void guna2HtmlLabel4_Click(object sender, EventArgs e)
        {

        }

    
        private void dataGridView1_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {

        }

        private void dataGridView1_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {


          



            
        }
                private void dataGridView1_KeyDown(object sender, KeyEventArgs e)
        {
          
               
            

        }

        private void dataGridView1_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            MessageBox.Show($"حدث خطأ أثناء تعيين قيمة في الخلية: {e.Exception.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            e.ThrowException = false; // منع إظهار رسالة الخطأ الافتراضية
        }

        private void guna2TextBox1_TextChanged_1(object sender, EventArgs e)
        {
           
            
        }

        private void guna2TextBox11_TextChanged(object sender, EventArgs e)
        {

            try
            {
                if (guna2ComboBox2.SelectedValue != null && guna2ComboBox2.SelectedValue.ToString() == "2")
                {
                    guna2TextBox2.Text = Math.Round(Convert.ToDecimal(guna2TextBox11.Text), 2).ToString("0.##");
                }
                else
                {
                    guna2TextBox2.Text = Math.Round(Convert.ToDecimal(guna2TextBox11.Text) * Convert.ToDecimal(guna2TextBox5.Text), 2).ToString("0.##");
                }
            }
            catch (Exception ex)
            {
                
            }

        }

        private void ComboBox5_Enter_1(object sender, EventArgs e)
        {

        }

        private void TextBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            // Allow digits, control keys (backspace), and the decimal point (.)
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && (e.KeyChar != '.'))
            {
                e.Handled = true;
            }

            // Only allow one decimal point
            if ((e.KeyChar == '.') && ((sender as TextBox).Text.IndexOf('.') > -1))
            {
                e.Handled = true;
            }
        }

        private void Button5_Click(object sender, EventArgs e)
        {
            guna2TextBox1.Text = "";
            guna2TextBox11.Text = "";
            textBox10.Enabled = true;
            comboBox2.Visible = true;
            guna2HtmlLabel10.Visible = true;
            comboBox3.Visible = true;
            guna2HtmlLabel5.Visible = true;
            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear(); // Clears all rows
            dataGridView1.Columns.Clear(); // Clears all columns
            button1.Enabled = true;
            
        }
    }
}
