using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace ACUONTING
{
    public partial class تغيير_كلمه_المرور : Form
    {
        string userid;
        public تغيير_كلمه_المرور(string userid)
        {
            InitializeComponent();
            this.userid = userid;
            label1.Text = "";
            label2.Text = "";
        }
        public bool passwordcorect(string userid, string pass)
        {
            CON_1 db = new CON_1();
            db.conn.Open();
            string query = "select count(*) from USERS where IDUSER=@IDUSER and password=@password";
            using (SqlCommand command = new SqlCommand(query, db.conn))
            {
                command.Parameters.AddWithValue("@IDUSER", userid);
                command.Parameters.AddWithValue("@password", pass);
                int count = Convert.ToInt32(command.ExecuteScalar());
                db.conn.Close();
                return count > 0;
            }

        }
        public bool restorepasswordbyid(string UserID, string newpass)
        {
            int rows;
            string restorepasswordsbyid = "update users set password=@password where IDUSER=@IDUSER";
            CON_1 db = new CON_1();
            db.conn.Open();
            SqlCommand command = new SqlCommand(restorepasswordsbyid, db.conn);
            command.Parameters.AddWithValue("@IDUSER", UserID);
            command.Parameters.AddWithValue("@password", newpass);
            rows = command.ExecuteNonQuery();
            db.conn.Close();
            return (rows > 0) ? true : false;

        }
        private void تغيير_كلمه_المرور_Load(object sender, EventArgs e)
        {

        }

        private void guna2TextBox1_TextChanged(object sender, EventArgs e)
        {
            bool scsess;
            string o = guna2TextBox1.Text;
            scsess = passwordcorect(userid, o);
            if (scsess)
            {
                label1.Text = "كلمة مرور صحيحة";
                label1.ForeColor = Color.Green;
                guna2TextBox2.Enabled = true;
                guna2TextBox3.Enabled = true;
            }
            else
            {
                label1.Text = "كلمة مرور غير صحيحة";
                label1.ForeColor = Color.Red;
                guna2TextBox2.Enabled = false;
                guna2TextBox3.Enabled = false;
            }
        }

        private void guna2TextBox3_TextChanged(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(guna2TextBox2.Text) || string.IsNullOrWhiteSpace(guna2TextBox3.Text))
            {
                guna2Button2.Enabled = false;
                label2.Text = "";
            }
            else
            {
                if (guna2TextBox2.Text == guna2TextBox3.Text)
                {
                    label2.Text = "مطابقة";
                    label2.ForeColor = Color.Green;
                    if (guna2TextBox2.Text == guna2TextBox1.Text)
                    {
                        label2.Text = "كلمة المرور السابقة";
                        label2.ForeColor = Color.Red;
                        guna2Button2.Enabled = false;
                    }
                    else
                    {
                        guna2Button2.Enabled = true;
                    }

                }

                else
                {
                    label2.Text = "غير مطابقة";
                    label2.ForeColor = Color.Red;
                    guna2Button2.Enabled = false;
                }
            }
        }

        private void guna2Button2_Click(object sender, EventArgs e)
        {
            bool scsess;
            scsess = restorepasswordbyid(userid, guna2TextBox2.Text);
            if (scsess)
            {
                MessageBox.Show("تم تغيير كلمة المرور");
                Hide();
            }
        }

        private void guna2HtmlLabel1_Click(object sender, EventArgs e)
        {

        }
    }
}
