using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ACUONTING
{
    public partial class اضافة_الفائت : Form
    {
        private int m;
        private string username;
        public اضافة_الفائت(int m , string username)
        {
            InitializeComponent();

            this.m = m;
            this.username = username;
        
            this.Text = "قائمة اظافة    - مستخدم النظام   " + username;
        }

        private void textBox9_TextChanged(object sender, EventArgs e)
        {

        }

        private void اضافة_الفائت_Load(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void guna2Button1_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox2.Text))
            {
                MessageBox.Show("الرجاء اختيار أو كتابة اسم قبل الحفظ.");
                return;
            }

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                string checkQuery = (m == 1) ? "SELECT COUNT(*) FROM maincatogry WHERE name = @name"
                                             : "SELECT COUNT(*) FROM maincatogry WHERE unitname = @name";

                using (SqlCommand checkCmd = new SqlCommand(checkQuery, connection))
                {
                    checkCmd.Parameters.AddWithValue("@name", textBox2.Text.Trim());
                    int count = (int)checkCmd.ExecuteScalar();

                    if (count > 0)
                    {
                        MessageBox.Show("هذا الاسم موجود بالفعل، يرجى اختيار اسم آخر.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }

                string insertQuery = (m == 1) ? "INSERT INTO maincatogry (name) VALUES (@name)"
                                              : "INSERT INTO maincatogry (unitname) VALUES (@name)";

                using (SqlCommand insertCmd = new SqlCommand(insertQuery, connection))
                {
                    try
                    {
                        insertCmd.Parameters.AddWithValue("@name", textBox2.Text.Trim());
                        insertCmd.ExecuteNonQuery();

                        MessageBox.Show("تم حفظ البيانات بنجاح.", "حفظ", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("حدث خطأ أثناء الحفظ: " + ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }



        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
