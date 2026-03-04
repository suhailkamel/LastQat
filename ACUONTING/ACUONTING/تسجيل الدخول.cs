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
    public partial class تسجيل_الدخول : Form
    {
        private CON_1 dbConnection;

        public تسجيل_الدخول()
        {
            InitializeComponent();
            dbConnection = new CON_1();
        }




        private int GetYearNumber()
        {
            string yearName = guna2ComboBox1.Text;

            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "SELECT YerDate FROM YEAr WHERE Year = @yearName";
            int yearNumber = -1;

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@yearName", yearName);

                SqlDataReader reader = command.ExecuteReader();

                if (reader.Read())
                {
                    yearNumber = Convert.ToInt32(reader["YerDate"]);
                }
                else
                {
                    MessageBox.Show("اسم السنة غير موجود.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ: {ex.Message}");
            }
            finally
            {
                dbConnection.disconnect();
            }

            return yearNumber;
        }


        private void select()
        {

            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                    if (connection.State == ConnectionState.Closed)
                    {
                        connection.Open();
                    }

                    string query = "SELECT Name, photo FROM CompanyInform";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        SqlDataReader reader = command.ExecuteReader();
                        if (reader.Read())
                        {
                            label1.Text = reader["Name"].ToString();


                            byte[] photoBytes = reader["photo"] as byte[];
                            if (photoBytes != null && photoBytes.Length > 0)
                            {
                                using (MemoryStream ms = new MemoryStream(photoBytes))
                                {
                                    guna2CirclePictureBox1.Image = Image.FromStream(ms);
                                }
                            }
                        }
                        reader.Close();
                    }

                    if (connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء استرجاع البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }

        }
        private void تسجيل_الدخول_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet.YEAr' table. You can move, or remove it, as needed.
            this.yEArTableAdapter.Fill(this.sAIDALIADataSet.YEAr);
            // TODO: This line of code loads data into the 'acountSyDataSet.YEAr' table. You can move, or remove it, as needed.
            //  this.yEArTableAdapter.Fill(this.acountSyDataSet.YEAr);
            select();
        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            string username = guna2TextBox1.Text;
            string password = guna2TextBox4.Text;

            // استخدام الكلاس الخاص بالاتصال بقاعدة البيانات
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "SELECT * FROM USERS WHERE username = @username AND password = @password";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@username", username);
                command.Parameters.AddWithValue("@password", password);

                SqlDataReader reader = command.ExecuteReader();

                if (reader.Read())
                {
                    string userID = reader["IDUSER"].ToString();
                    string userType = reader["usertype"].ToString();
                   

                    // استرجاع رقم السنة من الكومبو بوكس
                    int yearNumber = GetYearNumber(guna2ComboBox1.Text);

                    // التحقق من نوع المستخدم وتوجيهه إلى الواجهة المناسبة مع تمرير البيانات
                    if (userType == "Admin")
                    {
                        Form1 mainForm = new Form1(userID, username, yearNumber);
                        mainForm.Show();
                    }
                    else if (userType == "مستخدم")
                    {
                        string m = "فاتوره بيع";
                        فواتير_البيع salesForm = new فواتير_البيع(userID, username, yearNumber,m);
                        salesForm.Show();
                    }

                    this.Hide(); // إخفاء واجهة تسجيل الدخول
                }
                else
                {
                    MessageBox.Show("اسم المستخدم أو كلمة المرور غير صحيحة.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ: {ex.Message}");
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        private int GetYearNumber(string yearName)
        {
            CON_1 dbConnection = new CON_1();
            SqlConnection connection = dbConnection.connect();
            string query = "SELECT YerDate FROM YEAr WHERE Year = @yearName";
            int yearNumber = -1;

            try
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@yearName", yearName);

                SqlDataReader reader = command.ExecuteReader();

                if (reader.Read())
                {
                    yearNumber = Convert.ToInt32(reader["YerDate"]);
                }
                else
                {
                    MessageBox.Show("اسم السنة غير موجود.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ: {ex.Message}");
            }
            finally
            {
                dbConnection.disconnect();
            }

            return yearNumber;
        }

        private void guna2TextBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true; // لمنع الصوت الناتج عن الضغط على زر 
                guna2TextBox4.Focus(); 
                // الانتقال إلى 
                }
            }

        private void guna2TextBox4_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true; // لمنع الصوت الناتج عن الضغط على زر 
                guna2Button2.Focus();
                // الانتقال إلى 
            }
        }
    }

    }
