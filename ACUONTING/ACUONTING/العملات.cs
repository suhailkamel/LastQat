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
    public partial class العملات : Form
    {
        private string userID;
        private string username;
        private int yearNumber;
        private CON_1 dbConnection;
        string id;
        DataTable dataTable = new DataTable();
        public العملات(string userID, string username, int yearNumber)
        {
            this.userID = userID;
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "قائمة ادارة مستخدمين النظام - مستخدم النظام   " + username;
            InitializeComponent();
            dbConnection = new CON_1();
        }
    

        public void SaveUserData()
        {

            DateTime dateadd = DateTime.Now;

            string useradd = userID;


            SqlConnection connection = dbConnection.connect();

            string query = "INSERT INTO AMLA (Ramz,Name, SarfSar, dateOflast, Contury, AmlaIFtra) VALUES (@Ramz,@Name, @SarfSar,NULL, @Contury,NULL)";

            try
            {
                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام
                command.Parameters.AddWithValue("@Ramz", string.IsNullOrEmpty(textBox3.Text) ? (object)DBNull.Value : textBox3.Text);
                command.Parameters.AddWithValue("@Name", string.IsNullOrEmpty(textBox1.Text) ? (object)DBNull.Value : textBox1.Text);
                command.Parameters.AddWithValue("@SarfSar", decimal.TryParse(textBox2.Text, out decimal amount) ? (object)amount : DBNull.Value);
                command.Parameters.AddWithValue("@Contury", string.IsNullOrEmpty(textBox4.Text) ? (object)DBNull.Value : textBox4.Text);

                command.ExecuteNonQuery();
                MessageBox.Show("تم حفظ البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
                العملات n = new العملات(userID, username, yearNumber);
                n.Show();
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
        public void update(string userID)
        {
            string useradd = userID;
            SqlConnection connection = dbConnection.connect();
            string query = "UPDATE AMLA SET Ramz = @Ramz, Name = @Name, SarfSar = @SarfSar, Contury = @Contury WHERE AmID = @AmID";
            try
            {
                SqlCommand command = new SqlCommand(query, connection);

                // إضافة المعلمات إلى الاستعلام
                command.Parameters.AddWithValue("@AmID", useradd);
                command.Parameters.AddWithValue("@Ramz", string.IsNullOrEmpty(textBox3.Text) ? (object)DBNull.Value : textBox3.Text);
                command.Parameters.AddWithValue("@Name", string.IsNullOrEmpty(textBox1.Text) ? (object)DBNull.Value : textBox1.Text);
                command.Parameters.AddWithValue("@SarfSar", decimal.TryParse(textBox2.Text, out decimal amount) ? (object)amount : DBNull.Value);
                command.Parameters.AddWithValue("@Contury", string.IsNullOrEmpty(textBox4.Text) ? (object)DBNull.Value : textBox4.Text);

                command.ExecuteNonQuery();
                MessageBox.Show("تم حفظ البيانات بنجاح", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
                العملات n = new العملات(userID, username, yearNumber);
                n.Show();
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
        private void العملات_Load(object sender, EventArgs e)
        {
            // TODO: This line of code loads data into the 'sAIDALIADataSet1.AMLA' table. You can move, or remove it, as needed.
            this.aMLATableAdapter.Fill(this.sAIDALIADataSet1.AMLA);
            dataGridView1.DataSource = getBabies();
        }

        private void guna2Button4_Click(object sender, EventArgs e)
        {
            SaveUserData();
        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {

        }

        private void guna2Button4_Click_1(object sender, EventArgs e)
        {
            if (guna2Button4.Text == "اضافة")
            {
                dataGridView1.Enabled = false;
                guna2Button4.Text = "حفظ";
                guna2Button1.Enabled = false;
                guna2Button2.Text = "الغاء";
                textBox1.Text = "";
                textBox2.Text = "";
                textBox3.Text = "";
                textBox4.Text = "";
                id = "";
            }
            else
            {
                SaveUserData();
                dataGridView1.Enabled = true;
                guna2Button4.Text = "اضافة";
                guna2Button1.Enabled = true;
                guna2Button2.Text = "تعديل";
                textBox1.Text = "";
                textBox2.Text = "";
                textBox3.Text = "";
                textBox4.Text = "";
                id = "";
            }
        }
            public DataTable getBabies()
            {
                CON_1 dbConnection = new CON_1();
                string query = "SELECT Ramz, SarfSar, Name, Contury, AmID FROM AMLA";
                SqlConnection connection = dbConnection.connect();
                SqlCommand command = new SqlCommand(query, connection);
                SqlDataAdapter adapter = new SqlDataAdapter(command);
                adapter.Fill(dataTable);

                return dataTable;
            }
        

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0) // التأكد من أن الصف صحيح (ليس رأس الجدول)
            {
                DataGridViewRow selectedRow = dataGridView1.Rows[e.RowIndex];
                textBox1.Text = selectedRow.Cells["Ramz"].Value?.ToString() ?? string.Empty;
                textBox2.Text = selectedRow.Cells["SarfSar"].Value?.ToString() ?? string.Empty;
                textBox3.Text = selectedRow.Cells["Name"].Value?.ToString() ?? string.Empty;
                textBox4.Text = selectedRow.Cells["Contury"].Value?.ToString() ?? string.Empty;
                id = selectedRow.Cells["AmID"].Value?.ToString() ?? string.Empty;
            }
        }

        private void guna2Button2_Click_1(object sender, EventArgs e)
        {

            if (guna2Button2.Text == "الغاء")
            {
                dataGridView1.Enabled = true;
                guna2Button4.Text = "اضافة";
                guna2Button1.Enabled = true;
                guna2Button2.Text = "تعديل";
                textBox1.Text = "";
                textBox2.Text = "";
                textBox3.Text = "";
                textBox4.Text = "";
                id = "";
            }
            else
            {
                if (id == "")
                {
                    MessageBox.Show("الرجاء اختيار عملة");
                }
                else
                {
                    update(id);
                    textBox1.Text = "";
                    textBox2.Text = "";
                    textBox3.Text = "";
                    textBox4.Text = "";
                    id = "";
                }
            }
        }
    }
}
