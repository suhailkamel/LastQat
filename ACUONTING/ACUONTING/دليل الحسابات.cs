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
    public partial class دليل_الحسابات : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        private TreeViewExample treeViewExample;
        private string selectedNodeName;
        private  CON_1 dbConnection;

        public دليل_الحسابات(string userID, string username)
        {
            InitializeComponent();
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة الدليل المحاسبي - مستخدم النظام   " + username;

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label10_Click(object sender, EventArgs e)
        {

        }

        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

    private void دليل_الحسابات_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            // TODO: This line of code loads data into the 'acountSyDataSet.AMLA' table. You can move, or remove it, as needed.
            // this.aMLATableAdapter.Fill(this.acountSyDataSet.AMLA);

            CON_1 dbConnection = new CON_1(); 
            treeViewExample = new TreeViewExample(treeView1, dbConnection);
            treeViewExample.LoadTreeView();
          
            button3.Visible = false;
            button4.Visible = false;
        }


        // التأكد من إضافة المراجع اللازمة

        private void RetrieveData(string nodeName)
        {
            CON_1 dbConnection = new CON_1();
            string query = "SELECT * FROM ACCOUNT WHERE AcName = @name"; // تعديل الشرط بناءً على اسم العمود الذي يحتوي على الاسم

            SqlConnection connection = null;
            SqlDataReader reader = null;

            try
            {
                connection = dbConnection.connect();
                if (connection == null)
                {
                    MessageBox.Show("فشل في فتح الاتصال بقاعدة البيانات.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@name", nodeName); // استخدام نص العنصر كمعلمة

                reader = command.ExecuteReader();
                if (reader.HasRows)
                {
                    reader.Read();
                    long acId = reader.GetInt64(0);
                    long acNu = reader.GetInt64(1);
                    long parAc = reader.IsDBNull(reader.GetOrdinal("ParAc")) ? 0 : reader.GetInt64(reader.GetOrdinal("ParAc")); // التعامل مع قيم NULL كصفر
                    byte acRank = reader.IsDBNull(reader.GetOrdinal("AcRank")) ? (byte)0 : reader.GetByte(reader.GetOrdinal("AcRank")); // التعامل مع قيم NULL كصفر 
                    byte acMD = reader.IsDBNull(reader.GetOrdinal("AcMD")) ? (byte)0 : reader.GetByte(reader.GetOrdinal("AcMD"));
                    byte AcSt = reader.IsDBNull(reader.GetOrdinal("AcStatute")) ? (byte)0 : reader.GetByte(reader.GetOrdinal("AcStatute"));
                    long amId = reader.IsDBNull(reader.GetOrdinal("AmID")) ? 0 : reader.GetInt64(reader.GetOrdinal("AmID"));
                    byte tpe = reader.IsDBNull(reader.GetOrdinal("Atype")) ? (byte)0 : reader.GetByte(reader.GetOrdinal("Atype"));
                    string phoneNumber = reader.IsDBNull(reader.GetOrdinal("PhoneN")) ? string.Empty : reader.GetString(reader.GetOrdinal("PhoneN"));
                    string Adress = reader.IsDBNull(reader.GetOrdinal("Address")) ? string.Empty : reader.GetString(reader.GetOrdinal("Address"));
                    string ty = reader.IsDBNull(reader.GetOrdinal("AcType")) ? string.Empty : reader.GetString(reader.GetOrdinal("AcType"));
                    decimal salary = reader.IsDBNull(reader.GetOrdinal("Salary")) ? 0 : reader.GetDecimal(reader.GetOrdinal("Salary"));
                    
                    int ra = acRank;
                    int raa;
                    if (label16.Text == "اضافه")
                    {
                        raa = ra + 1;
                        if (raa > 5 )
                        {
                            textBox1.Clear();
                            textBox2.Clear();
                            textBox3.Clear();
                            textBox5.Clear();
                            textBox6.Clear();
                            textBox7.Clear();
                            textBox8.Clear();
                            textBox9.Clear();
                            // إعادة تعيين الكومبو بوكسات إلى الحالة الافتراضية
                            comboBox1.SelectedIndex = -1;
                            textBox4.Clear();
                            comboBox3.SelectedIndex = -1;
                          //  comboBox4.SelectedIndex = -1;

                            MessageBox.Show("لا يمكن اضافه حساب تكون رتبته اكبر من 5 يرجى التاكد من رتبه حساب الاب ...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        else
                        {
                            textBox4.Text = raa.ToString();
                        }
                        comboBox3.SelectedItem = acMD == 1 ? "مدين" : "دائن";
                        // إعداد ComboBox5
                        comboBox5.SelectedItem = AcSt == 1 ? "مستمر" : "منقطع";
                        // إعداد باقي الحقول
                        textBox1.Text = acId.ToString();
                        textBox5.Text = acNu.ToString();
                        textBox3.Text = parAc.ToString();
                        textBox2.Text = nodeName;
                      //  comboBox4.Text = amId.ToString();
                        // إعداد ComboBox1
                        comboBox1.SelectedItem = tpe == 2 ? "فرعي" : "رئيسي";
                        textBox8.Text = phoneNumber;
                        textBox9.Text = Adress;
                        comboBox6.Text = ty;
                        textBox7.Text = salary.ToString();
                    }
                    else
                    {
                        // إعداد ComboBox3
                        comboBox3.SelectedItem = acMD == 1 ? "مدين" : "دائن";
                        // إعداد ComboBox5
                        comboBox5.SelectedItem = AcSt == 1 ? "مستمر" : "منقطع";
                        // إعداد باقي الحقول
                        textBox1.Text = acId.ToString();
                        textBox5.Text = acNu.ToString();
                        textBox3.Text = parAc.ToString();
                        textBox4.Text = acRank.ToString();
                        textBox2.Text = nodeName;
                     //   comboBox4.Text = amId.ToString();
                        // إعداد ComboBox1
                        comboBox1.SelectedItem = tpe == 2 ? "فرعي" : "رئيسي";
                        textBox8.Text = phoneNumber;
                        textBox9.Text = Adress;
                        comboBox6.Text = ty;
                        textBox7.Text = salary.ToString();
                    }
                }
                else
                {
                    if (nodeName== "الشجره المحاسبيه")
                    {

                    }
                    else
                    {
                        MessageBox.Show("لم يتم العثور على بيانات", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                reader?.Close();
                dbConnection.disconnect();
            }
        }

        private void treeView1_NodeMouseClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            if (button4.Visible == true)
            {
                string selectedNodeName = e.Node.Text;
                RetrieveData(selectedNodeName);
                textBox2.Clear();

            }
            else
            {
                string selectedNodeName = e.Node.Text;
                RetrieveData(selectedNodeName);
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
           
                // مسح محتويات الـTextBoxes
                textBox1.Clear();
                textBox2.Clear();
                textBox3.Clear();               
                textBox5.Clear();
                textBox6.Clear();
                textBox7.Clear();
                textBox8.Clear();
                textBox9.Clear();
                // إعادة تعيين الكومبو بوكسات إلى الحالة الافتراضية
                comboBox1.SelectedIndex = -1;
            textBox4.Clear();
            comboBox3.SelectedIndex = -1;
             //   comboBox4.SelectedIndex = -1;

                // يمكنك أيضًا مسح أي عناصر أخرى إذا لزم الأمر
            

        }


        private void SaveData()
        {
            if (treeView1.SelectedNode == null)
            {
                MessageBox.Show("يجب أولًا تحديد الحساب من شجرة الحسابات.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            try
            {
                // استخراج رقم الأب من TextBox3
                if (!long.TryParse(textBox5.Text, out long parentAccountNumber))
                {
                    MessageBox.Show("رقم الأب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // التحقق من وجود الاسم مسبقًا
                string checkNameQuery = "SELECT COUNT(*) FROM ACCOUNT WHERE AcName = @AcName";
                SqlCommand checkNameCommand = new SqlCommand(checkNameQuery, connection);
                checkNameCommand.Parameters.AddWithValue("@AcName", textBox2.Text.Trim());
                int nameExists = (int)checkNameCommand.ExecuteScalar();

                if (nameExists > 0)
                {
                    MessageBox.Show("الاسم موجود بالفعل، لا يمكن حفظ الحساب بنفس الاسم.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // التحقق من عدد الحسابات تحت رقم الأب المحدد
                string countQuery = "SELECT COUNT(*) FROM ACCOUNT WHERE ParAc = @ParAc";
                SqlCommand countCommand = new SqlCommand(countQuery, connection);
                countCommand.Parameters.AddWithValue("@ParAc", parentAccountNumber);
                int count = (int)countCommand.ExecuteScalar();

                // عرض عدد الحسابات الموجودة
                MessageBox.Show($"عدد الحسابات تحت رقم الأب {parentAccountNumber}: {count}");

                // إنشاء الرقم الجديد بناءً على عدد الحسابات الموجودة
                long newAccountNumber = parentAccountNumber * 100 + (count + 1);

                string ty = comboBox1.Text == "رئيسي" ? "1" : "2";
                string AcSs = comboBox5.Text == "مستمر" ? "1" : "2";
                string MD = comboBox3.Text == "مدين" ? "1" : "2";

                string query = "INSERT INTO ACCOUNT (AcNu, AcName, ParAc, AcRank, AcMD, AmID, OpBalance, AcStatute, YerDate, Note, DateAdd, DateModify, IDuserAdd, IDuserModify, Address, PhoneN, Salary, Atype, AcType) " +
                               "VALUES (@AcNu, @AcName, @ParAc, @AcRank, @AcMD, NULL, NULL, @AcStatute, @YerDate, @Note, @DateAdd, NULL, @IDuserAdd, NULL, @Address, @PhoneN, @Salary, @Atype, @AcType)";

                SqlCommand command = new SqlCommand(query, connection);

                command.Parameters.AddWithValue("@AcNu", newAccountNumber);
                command.Parameters.AddWithValue("@AcName", textBox2.Text.Trim());
                command.Parameters.AddWithValue("@ParAc", parentAccountNumber);
                command.Parameters.AddWithValue("@AcRank", byte.Parse(textBox4.Text.Trim()));
                command.Parameters.AddWithValue("@AcMD", byte.Parse(MD));
                command.Parameters.AddWithValue("@AcStatute", long.Parse(AcSs));
                command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value);
                command.Parameters.AddWithValue("@Note", textBox6.Text.Trim());
                command.Parameters.AddWithValue("@DateAdd", DateTime.Now);
                command.Parameters.AddWithValue("@IDuserAdd", byte.Parse(userID));
                command.Parameters.AddWithValue("@Address", textBox9.Text.Trim());
                command.Parameters.AddWithValue("@PhoneN", textBox8.Text.Trim());
                command.Parameters.AddWithValue("@Salary", decimal.Parse(textBox7.Text.Trim()));
                command.Parameters.AddWithValue("@Atype", byte.Parse(ty));
                command.Parameters.AddWithValue("@AcType", comboBox6.Text.Trim());

                command.ExecuteNonQuery();
                LoadDataIntoGrid();
                ClearAndFocusTextBoxes();
                MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
        private void ClearAndFocusTextBoxes()
        {
            // تصفية البيانات من TextBox 2, 6, 9, 8, و7
            textBox2.Clear();
            textBox6.Clear();
            textBox9.Clear();
            textBox8.Clear();
           

            // تحديد التركيز (Focus) على TextBox2
            textBox2.Focus();
        }


        private void LoadDataIntoGrid()
        {
            if (treeView1.SelectedNode == null)
            {
                MessageBox.Show("يجب أولًا تحديد الحساب من شجرة الحسابات.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            try
            {
                long parentAccountNumber;

                if (!long.TryParse(textBox5.Text, out parentAccountNumber))
                {
                    MessageBox.Show("رقم الأب غير صحيح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                // الحصول على تاريخ النظام
                DateTime currentDate = DateTime.Now.Date;

                // استعلام SQL لجلب البيانات
                string query = "SELECT AcNu, AcName, ParAc, AcRank, Atype, AcType, AcMD, Note, DateAdd, Address, PhoneN " +
                               "FROM ACCOUNT WHERE ParAc = @ParAc AND CONVERT(date, DateAdd) = @DateAdd";
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@ParAc", parentAccountNumber);
                command.Parameters.AddWithValue("@DateAdd", currentDate);

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                // عرض البيانات في DataGridView
                dataGridView1.DataSource = dataTable;

                // تغيير أسماء الأعمدة إلى العربية
                dataGridView1.Columns["AcNu"].HeaderText = "رقم الحساب";
                dataGridView1.Columns["AcName"].HeaderText = "اسم الحساب";
                dataGridView1.Columns["ParAc"].HeaderText = "رقم الأب";
                dataGridView1.Columns["AcRank"].HeaderText = "الرتبة";
                dataGridView1.Columns["Atype"].HeaderText = "نوع الحساب";
                dataGridView1.Columns["AcType"].HeaderText = "تصنيف الحساب";
                dataGridView1.Columns["AcMD"].HeaderText = "مدين/دائن";
                dataGridView1.Columns["Note"].HeaderText = "ملاحظات";
                dataGridView1.Columns["DateAdd"].HeaderText = "تاريخ الإضافة";
                dataGridView1.Columns["Address"].HeaderText = "العنوان";
                dataGridView1.Columns["PhoneN"].HeaderText = "رقم الهاتف";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء تحميل البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }


        private void UpdateData()
        {
            //if (treeView1.SelectedNode == null)
            //{
            //    MessageBox.Show("يجب أولًا تحديد الحساب من شجرة الحسابات.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            //    return;
            //}

            // عرض رسالة تأكيد للمستخدم
            DialogResult result = MessageBox.Show("هل أنت متأكد أنك تريد تعديل بيانات الحساب؟", "تأكيد التعديل", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.No)
            {
                return;
            }

            // الحصول على القيمة من TextBox5 وإضافة الرقم 1
            string ty = comboBox1.Text == "رئيسي" ? "1" : "2";
            string AcSs = comboBox5.Text == "مستمر" ? "1" : "2";
            string MD = comboBox3.Text == "مدين" ? "1" : "2";

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "UPDATE ACCOUNT SET AcNu = @AcNu, AcName = @AcName, ParAc = @ParAc, AcRank = @AcRank, AcMD = @AcMD,  AcStatute = @AcStatute, YerDate = @YerDate, Note = @Note, DateModify = @DateModify, IDuserModify = @IDuserModify, Address = @Address, PhoneN = @PhoneN, Salary = @Salary, Atype = @Atype, AcType = @AcType WHERE AcId = @AcId";

            SqlCommand command = new SqlCommand(query, connection);

            // إضافة المعلمات إلى الاستعلام مع التحقق من القيم الفارغة
            command.Parameters.AddWithValue("@AcId", textBox1.Text); // Assuming AcId is stored in the Tag property of the TreeNode
            command.Parameters.AddWithValue("@AcNu", !string.IsNullOrWhiteSpace(textBox5.Text) ? (object)long.Parse(textBox5.Text) : DBNull.Value);
            command.Parameters.AddWithValue("@AcName", !string.IsNullOrWhiteSpace(textBox2.Text) ? (object)textBox2.Text : DBNull.Value); // Assuming AcName is nvarchar
            command.Parameters.AddWithValue("@ParAc", !string.IsNullOrWhiteSpace(textBox3.Text) ? (object)long.Parse(textBox3.Text) : DBNull.Value);
            command.Parameters.AddWithValue("@AcRank", !string.IsNullOrWhiteSpace(textBox4.Text) ? (object)byte.Parse(textBox4.Text) : DBNull.Value); // Assuming AcRank is tinyint
            command.Parameters.AddWithValue("@AcMD", !string.IsNullOrWhiteSpace(MD) ? (object)byte.Parse(MD) : DBNull.Value); // Assuming AcMD is tinyint
           // command.Parameters.AddWithValue("@AmID", !string.IsNullOrWhiteSpace(comboBox4.SelectedValue?.ToString()) ? (object)long.Parse(comboBox4.SelectedValue.ToString()) : DBNull.Value);
           // Assuming OpBalance is decimal
            command.Parameters.AddWithValue("@AcStatute", !string.IsNullOrWhiteSpace(AcSs) ? (object)long.Parse(AcSs) : DBNull.Value);
            command.Parameters.AddWithValue("@YerDate", yearNumber != 0 ? (object)yearNumber : DBNull.Value); // Assuming a constant value
            command.Parameters.AddWithValue("@Note", !string.IsNullOrWhiteSpace(textBox6.Text) ? (object)textBox6.Text : DBNull.Value); // Assuming Note is nvarchar
            command.Parameters.AddWithValue("@DateModify", DateTime.Now); // استخدام التاريخ الحالي
            command.Parameters.AddWithValue("@IDuserModify", !string.IsNullOrWhiteSpace(userID) ? (object)long.Parse(userID) : DBNull.Value); // Assuming a constant value
            command.Parameters.AddWithValue("@Address", !string.IsNullOrWhiteSpace(textBox9.Text) ? (object)textBox9.Text : DBNull.Value); // Assuming Address is nvarchar
            command.Parameters.AddWithValue("@PhoneN", !string.IsNullOrWhiteSpace(textBox8.Text) ? (object)textBox8.Text : DBNull.Value); // Assuming PhoneN is a string
            command.Parameters.AddWithValue("@Salary", !string.IsNullOrWhiteSpace(textBox7.Text) ? (object)decimal.Parse(textBox7.Text) : DBNull.Value); // Assuming Salary is decimal
            command.Parameters.AddWithValue("@Atype", !string.IsNullOrWhiteSpace(ty) ? (object)byte.Parse(ty) : DBNull.Value); // Assuming Atype is tinyint
            command.Parameters.AddWithValue("@AcType", !string.IsNullOrWhiteSpace(comboBox6.Text) ? (object)comboBox6.Text : DBNull.Value);
            try
            {
                command.ExecuteNonQuery();
                MessageBox.Show("تم التعديل بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void button4_Click(object sender, EventArgs e)
        {
            if ((textBox4.Text == "5" && comboBox1.Text == "فرعي") || (textBox4.Text == "4" && comboBox1.Text == "رئيسي"))
            {
                SaveData();
            }
            else
            {
                MessageBox.Show(" يرجى التاكد اذا كان رتبه الحساب 4 سوف يكون رئيسي واذا كان رتبته 5 سوف يكون فرعي تاكد من صحه المعلومات وحاول مجددا...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

        }

        private void button3_Click(object sender, EventArgs e)
        {
            UpdateData();
        }

        private void guna2ComboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void treeView1_AfterSelect_1(object sender, TreeViewEventArgs e)
        {
            if(button4.Visible == true)
            {
                string selectedNodeName = e.Node.Text;
                RetrieveData(selectedNodeName);
                textBox2.Clear();

            }
            else
            {
                string selectedNodeName = e.Node.Text;
                RetrieveData(selectedNodeName);
            }
           
        }
        private void DeleteData()
        {
            if (treeView1.SelectedNode == null)
            {
                MessageBox.Show("يجب أولًا تحديد الحساب من شجرة الحسابات.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // عرض رسالة تأكيد للمستخدم
            DialogResult result = MessageBox.Show("هل أنت متأكد أنك تريد حذف بيانات الحساب؟", "تأكيد الحذف", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (result == DialogResult.No)
            {
                return;
            }

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "DELETE FROM ACCOUNT WHERE AcId = @AcId";

            SqlCommand command = new SqlCommand(query, connection);
            command.Parameters.AddWithValue("@AcId", textBox1.Text); // Assuming AcId is stored in a TextBox

            try
            {
                command.ExecuteNonQuery();
                MessageBox.Show("تم الحذف بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
              
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء الحذف: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            DeleteData();
        }

        private void button6_Click(object sender, EventArgs e)
        {
            label16.Text = "بحث";
            MessageBox.Show("للبحث عن اي حساب حدد على الحساب في شجره الحسابات وسوف يتم ارجاع البيانات الى الحقول الازمه شكرا.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
          //  button2.Visible = true;
            button3.Visible = true;
            button4.Visible = false;
        }

        private void button5_Click(object sender, EventArgs e)
        {
            textBox1.Clear();
            textBox2.Clear();
            textBox3.Clear();
            textBox5.Clear();
            textBox6.Clear();
            textBox7.Clear();
            textBox8.Clear();
            textBox9.Clear();
            // إعادة تعيين الكومبو بوكسات إلى الحالة الافتراضية
            comboBox1.SelectedIndex = -1;
            textBox4.Clear();
            comboBox3.SelectedIndex = -1;
           // comboBox4.SelectedIndex = -1;
            CON_1 dbConnection = new CON_1();
            treeViewExample = new TreeViewExample(treeView1, dbConnection);
            treeViewExample.LoadTreeView();
            MessageBox.Show("تم تحديث البيانات بنجاح شكرا...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void button9_Click(object sender, EventArgs e)
        {
            label16.Text = "اضافه";
            textBox1.Clear();
            textBox2.Clear();
            textBox3.Clear();

            textBox5.Clear();
            textBox6.Clear();
            textBox7.Text ="0";

            textBox8.Clear();
            textBox9.Clear();

            // إعادة تعيين الكومبو بوكسات إلى الحالة الافتراضية
            comboBox1.SelectedIndex = -1;
            textBox4.Clear();
            comboBox3.SelectedIndex = -1;
          //  comboBox4.SelectedIndex = -1;
          //  button2.Visible = false;
            button3.Visible = false;
            button4.Visible = true;
            MessageBox.Show(" تعليمات 1- حدد الحساب الاب للحساب الذي تريد ادخاله 2- ادخل اسم الحساب الجديد وبقيه البيانات   3-احفظ الحساب...", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem == null)
            {
                MessageBox.Show("يرجى اختيار نوع البحث!");
                return;
            }

        }





        private void button2_Click_1(object sender, EventArgs e)
        {
            if(label16.Text!="بحث")
            {
                MessageBox.Show("يرجى اولا استعاده البيانات الى الحقوق المخصصه لها ثم عدل البيانات.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Information);
                //  button2.Visible = true;
            }
            label16.Text = "بحث";
           
            button3.Visible = true;
            button4.Visible = false;
            // الحصول على الاتصال من كلاس CON_1
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();

            try
            {
                if (comboBox2.SelectedItem == null)
                {
                    MessageBox.Show("يرجى اختيار نوع البحث!");
                    return;
                }

                string selectedOption = comboBox2.SelectedItem.ToString();

                if (selectedOption == "اسم الحساب")
                {
                    // التحقق مما إذا كان هناك نص في مربع النص قبل البحث
                    if (!string.IsNullOrWhiteSpace(textBox2.Text))
                    {
                        SearchByName(connection, textBox2.Text);
                    }
                    else
                    {
                        MessageBox.Show("يرجى إدخال اسم الحساب للبحث!");
                        // يمكنك هنا اختيار عرض الكل أو عدم فعل أي شيء
                        // إذا كنت تريد عرض الكل عند عدم إدخال نص، قم باستدعاء SearchAll هنا
                        // SearchAll(connection);
                    }
                }
                else if (selectedOption == "رقم الحساب")
                {
                    SearchByNumber(connection, textBox5.Text);
                }
                else if (selectedOption == "الكل")
                {
                    SearchAll(connection);
                }
                else
                {
                    MessageBox.Show("يرجى اختيار نوع البحث!");
                }
            }
            finally
            {
                connection.Close();
            }
        }

        // البحث عن الاسم
        private void SearchByName(SqlConnection connection, string name)
        {
            string query = "SELECT AcId, AcNu, AcName, ParAc, AcRank, Atype, AcType, AcMD, Note FROM ACCOUNT WHERE AcName LIKE @AcName";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@AcName", "%" + name + "%");

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                // ربط DataTable بعنصر DataGridView المسمى dataGridView1
                dataGridView1.DataSource = dataTable;

                // تخصيص عناوين وترتيب الأعمدة
                CustomizeDataGridViewColumns();

                if (dataTable.Rows.Count == 0)
                {
                    MessageBox.Show("لم يتم العثور على أي حسابات بالاسم المحدد.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء البحث: {ex.Message}");
            }
        }

        // البحث عن الرقم
        private void SearchByNumber(SqlConnection connection, string number)
        {
            string query = "SELECT AcId, AcNu, AcName, ParAc, AcRank, Atype, AcType, AcMD, Note FROM ACCOUNT WHERE AcNu = @AcNu";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@AcNu", number);

                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                // ربط DataTable بعنصر DataGridView المسمى dataGridView1
                dataGridView1.DataSource = dataTable;

                // تخصيص عناوين وترتيب الأعمدة
                CustomizeDataGridViewColumns();

                if (dataTable.Rows.Count == 0)
                {
                    MessageBox.Show("لم يتم العثور على أي حساب بالرقم المحدد.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء البحث: {ex.Message}");
            }
        }

        // عرض الكل
        private void SearchAll(SqlConnection connection)
        {
            string query = "SELECT AcId,AcNu,AcName,ParAc,Atype,AcRank,AcMD,Note,AcType FROM ACCOUNT";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                SqlDataAdapter adapter = new SqlDataAdapter(command);
                DataTable dataTable = new DataTable();
                adapter.Fill(dataTable);

                // ربط DataTable بعنصر DataGridView المسمى dataGridView1
                dataGridView1.DataSource = dataTable;

                // تخصيص عناوين وترتيب الأعمدة
                CustomizeDataGridViewColumns();

                if (dataTable.Rows.Count == 0)
                {
                    MessageBox.Show("لا توجد حسابات لعرضها.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء عرض الكل: {ex.Message}");
            }
        }

        // دالة لتخصيص عناوين وترتيب الأعمدة في DataGridView
        private void CustomizeDataGridViewColumns()
        {
            // التأكد من أن هناك أعمدة في DataGridView
            if (dataGridView1.Columns.Count > 0)
            {
                // تعيين العناوين حسب الترتيب المطلوب
                dataGridView1.Columns["AcId"].HeaderText = "الرقم التسلسلي";
                dataGridView1.Columns["AcNu"].HeaderText = "رقم الحساب";
                dataGridView1.Columns["AcName"].HeaderText = "اسم الحساب";
                dataGridView1.Columns["ParAc"].HeaderText = "رقم حساب الاب";
                dataGridView1.Columns["Atype"].HeaderText = "نوع الحساب";
                dataGridView1.Columns["AcRank"].HeaderText = "الرتبة";
                dataGridView1.Columns["AcMD"].HeaderText = "طبيعة الحساب";
                dataGridView1.Columns["Note"].HeaderText = "البيان";
                dataGridView1.Columns["AcType"].HeaderText = "تصنيف الحساب"; // تم الربط مع AcMD بناءً على الحقول المتاحة

                // تحديد ترتيب الأعمدة
                dataGridView1.Columns["AcId"].DisplayIndex = 0;
                dataGridView1.Columns["AcNu"].DisplayIndex = 1;
                dataGridView1.Columns["AcName"].DisplayIndex = 2;
                dataGridView1.Columns["ParAc"].DisplayIndex = 3;
                dataGridView1.Columns["Atype"].DisplayIndex = 4;
                dataGridView1.Columns["AcRank"].DisplayIndex = 5;
                dataGridView1.Columns["AcMD"].DisplayIndex = 6;
                dataGridView1.Columns["Note"].DisplayIndex = 7;
                dataGridView1.Columns["AcType"].DisplayIndex = 8;

                // إخفاء الأعمدة غير المطلوبة إذا لزم الأمر
                // مثال: dataGridView1.Columns["DateAdd"].Visible = false;
                // مثال: dataGridView1.Columns["Address"].Visible = false;
                // مثال: dataGridView1.Columns["PhoneN"].Visible = false;
            }
        }







        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox5_TextChanged(object sender, EventArgs e)
        {

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {


                        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {


          
                // التأكد من أن المستخدم لم ينقر على صف الرأس
                if (e.RowIndex >= 0)
                {
                    // الحصول على الصف الذي تم النقر عليه
                    DataGridViewRow row = dataGridView1.Rows[e.RowIndex];

                    // قم بتكرار جميع خلايا الصف وملء مربعات النصوص المقابلة
                    foreach (DataGridViewCell cell in row.Cells)
                    {
                        string columnName = dataGridView1.Columns[cell.ColumnIndex].Name;
                        string cellValue = cell.Value?.ToString() ?? string.Empty; // استخدام عامل الدمج الخالي للتعامل مع القيم الفارغة

                        // بناءً على اسم العمود، قم بتعيين النص لمربع النص المناسب
                        switch (columnName)
                        {
                            case "AcId":
                                textBox1.Text = cellValue;
                                break;
                            case "AcNu":
                                textBox5.Text = cellValue;
                                break;
                            case "AcName":
                            
                                textBox2.Text = cellValue;
                                break;
                            case "ParAc":
                            textBox3.Text = cellValue;
                                break;
                            case "Atype":
                            if (cellValue == "1")
                            {
                                comboBox1.SelectedItem ="رئيسي";
                            }
                            else
                            {
                                comboBox1.SelectedItem = "فرعي";
                            }

                            
                                break;
                            case "AcRank":
                                textBox4.Text = cellValue;
                                break;
                            case "AcMD":
                            if (cellValue == "1")
                            {
                                comboBox3.SelectedItem = "مدين";
                            }
                            else
                            {
                                comboBox3.SelectedItem = "دائن";
                            }
                            break;
                            case "Note":
                                textBox6.Text = cellValue;
                                break;
                            case "AcType":
                                comboBox5.Text = cellValue;
                                break;
                            // أضف المزيد من الحالات هنا لكل عمود تريد عرضه في مربع نص
                            // وهكذا لبقية الأعمدة ومربعات النصوص
                            default:
                                // يمكنك إضافة منطق افتراضي هنا إذا لزم الأمر،
                                // مثل مسح مربع نص إذا لم يكن هناك تطابق لاسم العمود.
                                break;
                        
                    }
                }
            }


        }
    }
                }
            
        



