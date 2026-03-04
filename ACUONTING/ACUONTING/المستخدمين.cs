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
    public partial class المستخدمين : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        private CON_1 dbConnection;
        public المستخدمين(string userID, string username, int yearNumber)
        {
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة ادارة مستخدمين النظام - مستخدم النظام   " + username;
            InitializeComponent();
            dbConnection = new CON_1();
        }

        private void guna2HtmlLabel1_Click(object sender, EventArgs e)
        {

        }







        public void SaveUserData()
        {
            string name = guna2TextBox1.Text;
            string username = guna2TextBox5.Text;
            string password = guna2TextBox4.Text;
            string email = guna2TextBox2.Text;
            string phone = guna2TextBox3.Text;
            string usertype = guna2ComboBox1.Text;
            string userstatute ="مستمر";
            string note = guna2TextBox6.Text;
            DateTime dateadd = DateTime.Now;
          
            string useradd = userID;
           

            SqlConnection connection = dbConnection.connect();

            string query = "INSERT INTO USERS (name,username, password, email, phone, usertype, userstatute, dateadd, datemodify, usseradd, usermodify) VALUES (@name,@username, @password, @Email, @Phone, @Usertype, @Userstatute, @Dateadd, NULL, @Useradd, NULL)";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام
                command.Parameters.AddWithValue("@name", string.IsNullOrEmpty(name) ? (object)DBNull.Value : name);
                command.Parameters.AddWithValue("@username", string.IsNullOrEmpty(username) ? (object)DBNull.Value : username);
                command.Parameters.AddWithValue("@password", string.IsNullOrEmpty(password) ? (object)DBNull.Value : password);
                command.Parameters.AddWithValue("@Email", string.IsNullOrEmpty(email) ? (object)DBNull.Value : email);
                command.Parameters.AddWithValue("@Phone", string.IsNullOrEmpty(phone) ? (object)DBNull.Value : phone);
                command.Parameters.AddWithValue("@Usertype", string.IsNullOrEmpty(usertype) ? (object)DBNull.Value : usertype);
                command.Parameters.AddWithValue("@Userstatute", string.IsNullOrEmpty(userstatute) ? (object)DBNull.Value : userstatute);
                command.Parameters.AddWithValue("@Dateadd", dateadd.ToString("yyyy-MM-dd"));
               
                command.Parameters.AddWithValue("@Useradd", string.IsNullOrEmpty(useradd.ToString()) ? (object)DBNull.Value : useradd);
               
                command.ExecuteNonQuery();
                MessageBox.Show("تم حفظ البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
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




        private void guna2Button2_Click(object sender, EventArgs e)
        {
            SaveUserData();
        }

        private void المستخدمين_Load(object sender, EventArgs e)
        {

        }
    }
}
