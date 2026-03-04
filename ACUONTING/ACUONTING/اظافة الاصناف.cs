using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ACUONTING
{
    public partial class اظافة_الاصناف : Form
    {
        private Color originalColor;
        private string connectionString;
        CON_1 dbconnection = new CON_1();
        private BackgroundChanger backgroundChanger;
        private string userID;
        private string username;
        private int yearNumber;
        public اظافة_الاصناف(string userID, string username, int yearNumber)
        {
           
            InitializeComponent();
            backgroundChanger = new BackgroundChanger();
            originalColor = guna2Button4.BackColor;
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة اظافة الاصناف   - مستخدم النظام   " + username;
        }
        private void SaveItem()
        {
            // تعيين القيم من التكست بوكسات
            string className = textBox9.Text; // Assuming ClassName is nvarchar(50)
            string unit = comboBox1.Text; // Assuming Unit is nvarchar(50)
            string discountRatio = textBox4.Text; // Assuming DiscountRatio is decimal(5, 2)
            string purPrice = textBox8.Text; // Assuming purPrice is decimal(18, 2)
            string selPrice = textBox7.Text; // Assuming SelPrice is decimal(18, 2)
            string topPriceSel = textBox6.Text; // Assuming topPriceSel is decimal(18, 0)
            string lessPriceSel = textBox5.Text; // Assuming lessPriceSel is decimal(18, 0)
            string category = comboBox3.Text; // Assuming Category is nvarchar(50)
            string parcNum = textBox10.Text; // Assuming parcNum is bigint
            string note = textBox3.Text; // Assuming Note is nvarchar(50)

            // التحقق من القيم الفارغة
            bool isValid = true;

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
                comboBox3.BackColor = Color.Blue;
                isValid = false;
            }
            else
            {
                comboBox3.BackColor = Color.White;
            }

            if (!isValid)
            {
                MessageBox.Show("يرجى إدخال جميع البيانات المطلوبة.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            try
            {
                // التحقق من وجود الصنف بالفعل
                string checkQuery = "SELECT COUNT(*) FROM CATOGRAY WHERE ClassName = @ClassName";
                SqlCommand checkCommand = new SqlCommand(checkQuery, connection);
                checkCommand.Parameters.AddWithValue("@ClassName", className);

                int count = (int)checkCommand.ExecuteScalar();
                if (count > 0)
                {
                    MessageBox.Show("الصنف موجود بالفعل.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string query = "INSERT INTO CATOGRAY (ClassName, Unit, DiscountRatio, purPrice, SelPrice, topPriceSel, lessPriceSel, Category, parcNum, note, DateAdd, dateModify, IDUserAdd, IDUserModify, YerDate,Dateproudect,ExpirationDate) VALUES (@ClassName, @Unit, @DiscountRatio, @purPrice, @SelPrice, @topPriceSel, @lessPriceSel, @Category, @parcNum, @note, @DateAdd, NULL, @IDUserAdd,NULL, @YerDate,@Dateproudect,@ExpirationDate)";

                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
                command.Parameters.AddWithValue("@ClassName", className);
                command.Parameters.AddWithValue("@Unit", unit);
                command.Parameters.AddWithValue("@DiscountRatio", decimal.Parse(discountRatio));
                command.Parameters.AddWithValue("@purPrice", decimal.Parse(purPrice));
                command.Parameters.AddWithValue("@SelPrice", decimal.Parse(selPrice));
                command.Parameters.AddWithValue("@topPriceSel", decimal.Parse(topPriceSel));
                command.Parameters.AddWithValue("@lessPriceSel", decimal.Parse(lessPriceSel));
                command.Parameters.AddWithValue("@Category", category);
                command.Parameters.AddWithValue("@parcNum", string.IsNullOrEmpty(parcNum) ? (object)DBNull.Value : long.Parse(parcNum));
                command.Parameters.AddWithValue("@note", note);
                command.Parameters.AddWithValue("@DateAdd", DateTime.Now);
                command.Parameters.AddWithValue("@IDUserAdd", int.Parse(userID));
                command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value);
                command.Parameters.AddWithValue("@Dateproudect", dateTimePicker2.Value);
                command.Parameters.AddWithValue("@ExpirationDate", dateTimePicker1.Value);

                command.ExecuteNonQuery();

                // استرجاع رقم IDClass الذي تم إدخاله
                string retrieveQuery = "SELECT IDClass FROM CATOGRAY WHERE ClassName = @ClassName";
                SqlCommand retrieveCommand = new SqlCommand(retrieveQuery, connection);
                retrieveCommand.Parameters.AddWithValue("@ClassName", className);

                object result = retrieveCommand.ExecuteScalar();
                string idClass = result != null ? result.ToString() : string.Empty;

                if (!string.IsNullOrEmpty(idClass))
                {
                    // إضافة البيانات إلى DataGridView بعد استرجاع IDClass
                    dataGridView1.Rows.Add(idClass, parcNum, className, category, unit, dateTimePicker2.Value, dateTimePicker1.Value, purPrice, selPrice, topPriceSel, lessPriceSel, discountRatio, note, DateTime.Now, userID);
                }

                MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                textBox9.Clear();
                // إعادة تعيين ComboBox
                textBox4.Clear();
                textBox8.Clear();
                textBox7.Clear();
                textBox6.Clear();
                textBox5.Clear();
                // إعادة تعيين ComboBox
                textBox10.Clear();
                textBox3.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحفظ: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }


        private void button4_Click(object sender, EventArgs e)
        {
           
        }
        private void DataGridView()
        {
            // إعداد الأعمدة مع الأسماء باللغة العربية
            dataGridView1.Columns.Clear();
            dataGridView1.Columns.Add("IDClass", "رقم الصنف");
            dataGridView1.Columns.Add("parcNum", "الباركود");
           
            dataGridView1.Columns.Add("ClassName", "اسم الصنف");
            dataGridView1.Columns.Add("Category", "الفئة");
            dataGridView1.Columns.Add("Unit", "الوحدة");
            dataGridView1.Columns.Add("Dateproudect", "تاريخ الانتاج");
            dataGridView1.Columns.Add("ExpirationDate", "تاريخ الانتهاء");
            dataGridView1.Columns.Add("purPrice", "سعر الشراء");
            dataGridView1.Columns.Add("SelPrice", "سعر البيع");
            dataGridView1.Columns.Add("topPriceSel", "أعلى سعر بيع");
            dataGridView1.Columns.Add("lessPriceSel", "اقل سعر بيع");
            dataGridView1.Columns.Add("DiscountRatio", "نسبة الخصم");
            dataGridView1.Columns.Add("note", "البيان");
            dataGridView1.Columns.Add("DateAdd", "تاريخ الاظافة");
            dataGridView1.Columns.Add("IDUserAdd", "مستخدم النظام");
            // يمكنك إضافة أعمدة أخرى هنا إذا كنت ترغب في عرضها
        }
        private void اظافة_الاصناف_Load(object sender, EventArgs e)
        {
            DataGridView();
            searchrorcatogry();
            searchforunit();
            // تعيين صورة الخلفية للفورم عند تحميله
          

        }
        private void searchrorcatogry()
        {



            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable employee = new DataTable();



                string query = "SELECT name FROM maincatogry where name IS NOT NULL";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        employee.Load(BoxReader);
                    }
                }


                comboBox3.DataSource = employee;

                comboBox3.DisplayMember = "name";
                //comboBox1.ValueMember = "AcId";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in employee.Rows)
                {
                    FarmsCollection.Add(row["name"].ToString());
                }

                comboBox3.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox3.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox3.AutoCompleteCustomSource = FarmsCollection;


            }
            catch (Exception ex)
            {
               // MessageBox.Show("Error retreiving farms names: " + ex.Message);
            }
            finally
            {
                dbconnection.disconnect();
            }
        }
        private void searchforunit()
        {



            SqlConnection connection = dbconnection.connect();

            try
            {
                DataTable employee = new DataTable();



                string query = "SELECT unitname FROM maincatogry  where unitname IS NOT NULL";
                using (SqlCommand command = new SqlCommand(query, connection))
                {

                    using (SqlDataReader BoxReader = command.ExecuteReader())
                    {
                        employee.Load(BoxReader);
                    }
                }


                comboBox1.DataSource = employee;

                comboBox1.DisplayMember = "unitname";
                //comboBox1.ValueMember = "AcId";

                AutoCompleteStringCollection FarmsCollection = new AutoCompleteStringCollection();
                foreach (DataRow row in employee.Rows)
                {
                    FarmsCollection.Add(row["unitname"].ToString());
                }

                comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                comboBox1.AutoCompleteSource = AutoCompleteSource.CustomSource;
                comboBox1.AutoCompleteCustomSource = FarmsCollection;


            }
            catch (Exception ex)
            {
              //  MessageBox.Show("Error retreiving farms names: " + ex.Message);
            }
            finally
            {
                dbconnection.disconnect();
            }
        }
        private void guna2Button4_Click(object sender, EventArgs e)
        {
            SaveItem();
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {

        }

        private void guna2DateTimePicker1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {
            تعديل_بيانات_الاصناف g = new تعديل_بيانات_الاصناف(userID, username, yearNumber);
            g.ShowDialog();
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {

            if (e.RowIndex >= 0) // التأكد من أن الصف صحيح (ليس رأس الجدول)
            {
                DataGridViewRow selectedRow = dataGridView1.Rows[e.RowIndex];
               
                textBox10.Text = selectedRow.Cells["parcNum"].Value?.ToString() ?? string.Empty;
                textBox9.Text = selectedRow.Cells["ClassName"].Value?.ToString() ?? string.Empty;
                comboBox1.Text = selectedRow.Cells["Unit"].Value?.ToString() ?? string.Empty;
                textBox4.Text = selectedRow.Cells["DiscountRatio"].Value?.ToString() ?? string.Empty;
                textBox8.Text = selectedRow.Cells["purPrice"].Value?.ToString() ?? string.Empty;
                textBox7.Text = selectedRow.Cells["SelPrice"].Value?.ToString() ?? string.Empty;
                textBox6.Text = selectedRow.Cells["topPriceSel"].Value?.ToString() ?? string.Empty;
                textBox5.Text = selectedRow.Cells["lessPriceSel"].Value?.ToString() ?? string.Empty;
                comboBox3.Text = selectedRow.Cells["Category"].Value?.ToString() ?? string.Empty;
                textBox3.Text = selectedRow.Cells["note"].Value?.ToString() ?? string.Empty;
                if (selectedRow.Cells["Dateproudect"].Value != null && DateTime.TryParse(selectedRow.Cells["Dateproudect"].Value.ToString(), out DateTime dateProuduct))
                {
                    dateTimePicker2.Value = dateProuduct;
                }
                else
                {
                    dateTimePicker2.Value = DateTime.Now; // تعيين التاريخ الحالي في حالة عدم وجود قيمة صالحة
                }

                if (selectedRow.Cells["ExpirationDate"].Value != null && DateTime.TryParse(selectedRow.Cells["ExpirationDate"].Value.ToString(), out DateTime expirationDate))
                {
                    dateTimePicker1.Value = expirationDate;
                }
                else
                {
                    dateTimePicker1.Value = DateTime.Now; // تعيين التاريخ الحالي في حالة عدم وجود قيمة صالحة
                }

            }
        }

        private void guna2Button4_MouseEnter(object sender, EventArgs e)
        {
            guna2Button4.BackColor = Color.Red;
        }

        private void guna2Button4_MouseLeave(object sender, EventArgs e)
        {
            guna2Button4.BackColor = originalColor;
        }

        private void comboBox1_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (e.KeyCode == Keys.Tab)
                {
                    e.SuppressKeyPress = true; // لمنع الصوت الافتراضي لمفتاح Tab

                    int currentIndex = comboBox1.SelectedIndex;

                    // التنقل إلى العنصر التالي
                    if (currentIndex < comboBox1.Items.Count - 1)
                    {
                        comboBox1.SelectedIndex = currentIndex + 1;
                    }
                    else
                    {
                        // إعادة التعيين إلى العنصر الأول إذا كان في النهاية
                        comboBox1.SelectedIndex = 0;
                    }
                }
            

           
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            //// تنقل التركيز إلى العنصر التالي
            //comboBox1.DroppedDown = true;
            //comboBox1.Focus();
        }

        private void comboBox2_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void guna2Button4_Enter(object sender, EventArgs e)
        {
            guna2Button4.BackColor = Color.Red;
        }

        private void guna2Button4_Leave(object sender, EventArgs e)
        {
            guna2Button4.BackColor = originalColor;
        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            //comboBox3.DroppedDown = true;
            //comboBox3.Focus();
        }

        private void comboBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // لمنع الصوت الافتراضي لمفتاح Tab

                int currentIndex = comboBox3.SelectedIndex;

                // التنقل إلى العنصر التالي
                if (currentIndex < comboBox3.Items.Count - 1)
                {
                    comboBox3.SelectedIndex = currentIndex + 1;
                }
                else
                {
                    // إعادة التعيين إلى العنصر الأول إذا كان في النهاية
                    comboBox3.SelectedIndex = 0;
                }
            }
        }

        private void textBox4_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (e.KeyCode == Keys.Tab)
                {
                    e.SuppressKeyPress = true; // لمنع السلوك الافتراضي لمفتاح Tab
                    comboBox3.Focus(); // نقل التركيز إلى ComboBox3
                }
            

        }

        private void textBox10_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                dateTimePicker1.Focus(); // الانتقال إلى textBox2
                dateTimePicker1.BackColor = Color.LightBlue;
            }
        }

        private void dateTimePicker1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                dateTimePicker2.Focus(); // الانتقال إلى textBox2
                dateTimePicker2.BackColor = Color.LightBlue;
            }
        }

        private void dateTimePicker2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                textBox3.Focus(); // الانتقال إلى textBox2
                textBox3.BackColor = Color.LightBlue;
            }
        }

        private void textBox3_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                guna2Button4.Focus(); // الانتقال إلى textBox2
                guna2Button4.BackColor = Color.LightBlue;
            }
        }

        private void guna2Button4_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Tab)
            {
                SaveItem();
                e.SuppressKeyPress = true; // منع إصدار الصوت الافتراضي لمفتاح Enter أو Tab
                textBox9.Focus(); // الانتقال إلى textBox2
                textBox9.BackColor = Color.LightBlue;
            }
        }
    }
}
