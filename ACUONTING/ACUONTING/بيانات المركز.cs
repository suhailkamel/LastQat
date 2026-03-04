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
    public partial class بيانات_المركز : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        public بيانات_المركز(string userID, string username, int yearNumber)
        {
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة بيانات الصيدلية - مستخدم النظام   " + username;
            InitializeComponent();
        }

        private void guna2HtmlLabel7_Click(object sender, EventArgs e)
        {
           
        }
        private void SaveData()
        {
            string name = guna2TextBox1.Text;
            string address = guna2TextBox5.Text;
            string disc = guna2TextBox6.Text;
            string phone = guna2TextBox3.Text;
            string fax = guna2TextBox2.Text;
            byte[] photo = Convert.FromBase64String(guna2CirclePictureBox1.Text); // Assuming photo is in Base64 string format
            DateTime datadd = DateTime.Now;
            DateTime datemodify = DateTime.Now;
            string englidhdisc = guna2TextBox4.Text;

            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                    if (connection.State == ConnectionState.Closed)
                    {
                        connection.Open();
                    }

                    string query = "INSERT INTO CompanyInform (Name, Address,Disc, phone, fax, photo, note, dateadd, datemodify, iduseradd, idusermodify, Englidhdisc) " +
                                   "VALUES (@Name, @Address,@Disc @phone, @fax, @photo,NULL, @datadd, @datemodify, @iduseradd, @idusermodify, @Englidhdisc)";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@Name", name);
                        command.Parameters.AddWithValue("@Address", address);
                        command.Parameters.AddWithValue("@Disc", disc);
                        command.Parameters.AddWithValue("@phone", phone);
                        command.Parameters.AddWithValue("@fax", fax);
                        command.Parameters.AddWithValue("@photo", photo);
                       
                        command.Parameters.AddWithValue("@datadd", datadd);
                        command.Parameters.AddWithValue("@datemodify", datemodify);
                        command.Parameters.AddWithValue("@iduseradd", "1");
                        command.Parameters.AddWithValue("@idusermodify", "1");
                        command.Parameters.AddWithValue("@Englidhdisc", englidhdisc);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم الحفظ بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
            finally
            {
                dbConnection.disconnect();
            }
        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            UpdateData();
        }

        private void guna2Button3_Click(object sender, EventArgs e)
        {

            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.InitialDirectory = "c:\\";
                openFileDialog.Filter = "Image Files (*.jpg; *.jpeg; *.png)|*.jpg; *.jpeg; *.png";
                openFileDialog.FilterIndex = 1;
                openFileDialog.RestoreDirectory = true;

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string selectedFileName = openFileDialog.FileName;
                    guna2CirclePictureBox1.Image = Image.FromFile(selectedFileName);
                }
            }

        }

        private void guna2Button1_Click(object sender, EventArgs e)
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

                    string query = "SELECT Name, Address, Disc, phone, fax, photo, Englidhdisc FROM CompanyInform";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        SqlDataReader reader = command.ExecuteReader();
                        if (reader.Read())
                        {
                            guna2TextBox1.Text = reader["Name"].ToString();
                            guna2TextBox5.Text = reader["Address"].ToString();
                            guna2TextBox6.Text = reader["Disc"].ToString();
                            guna2TextBox3.Text = reader["phone"].ToString();
                            guna2TextBox2.Text = reader["fax"].ToString();
                            guna2TextBox4.Text = reader["Englidhdisc"].ToString();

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
        private void UpdateData()
        {
            string name = guna2TextBox1.Text;
            string address = guna2TextBox5.Text;
            string disc = guna2TextBox6.Text;
            string phone = guna2TextBox3.Text;
            string fax = guna2TextBox2.Text;
            byte[] photo = null;

            if (guna2CirclePictureBox1.Image != null)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    guna2CirclePictureBox1.Image.Save(ms, guna2CirclePictureBox1.Image.RawFormat);
                    photo = ms.ToArray();
                }
            }

            DateTime datemodify = DateTime.Now;
            string englidhdisc = guna2TextBox4.Text;

            CON_1 dbConnection = new CON_1();

            try
            {
                using (SqlConnection connection = dbConnection.connect())
                {
                    if (connection.State == ConnectionState.Closed)
                    {
                        connection.Open();
                    }

                    // تحديث البيانات بدون شرط ID
                    string query = "UPDATE CompanyInform SET Name = @Name, Address = @Address, Disc = @Disc, phone = @phone, fax = @fax, photo = @photo, datemodify = @datemodify, Englidhdisc = @Englidhdisc";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@Name", name);
                        command.Parameters.AddWithValue("@Address", address);
                        command.Parameters.AddWithValue("@Disc", disc);
                        command.Parameters.AddWithValue("@phone", phone);
                        command.Parameters.AddWithValue("@fax", fax);
                        if (photo != null)
                        {
                            command.Parameters.AddWithValue("@photo", photo);
                        }
                        else
                        {
                            command.Parameters.AddWithValue("@photo", DBNull.Value);
                        }
                        command.Parameters.AddWithValue("@datemodify", datemodify);
                        command.Parameters.AddWithValue("@Englidhdisc", englidhdisc);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("تم التعديل بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("لم يتم تعديل البيانات. يرجى المحاولة مرة أخرى.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
                MessageBox.Show($"حدث خطأ أثناء التعديل: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                dbConnection.disconnect();
            }
        }

        private void بيانات_المركز_Load(object sender, EventArgs e)
        {

        }
    }
}
