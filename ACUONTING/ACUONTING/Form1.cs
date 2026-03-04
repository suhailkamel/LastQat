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
using System.Drawing.Printing;
using System.IO;

namespace ACUONTING
{
    public partial class Form1 : Form
    {
        private BackgroundChanger backgroundChanger;
        private string userID; 
        private string username;
        private int yearNumber;
        public Form1(string userID, string username, int yearNumber)
        {
            InitializeComponent();
            backgroundChanger = new BackgroundChanger();
            this.userID = userID; 
            this.username = username;
            this.yearNumber = yearNumber;
            this.Text = "القائمة الرئيسي - مستخدم النظام   " + username;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            int formWidth = this.ClientSize.Width;
            int formHeight = this.ClientSize.Height;
        }

        private void اظافةحسابToolStripMenuItem_Click(object sender, EventArgs e)
        {
            دليل_الحسابات n = new دليل_الحسابات(userID, username);
            n.ShowDialog();
        }

        private void اظافةاصنافجديدهToolStripMenuItem_Click(object sender, EventArgs e)
        {
            اظافة_الاصناف n = new اظافة_الاصناف(userID, username, yearNumber);
            n.Show();
        }

        private void كشفعروضالاسعارToolStripMenuItem_Click(object sender, EventArgs e)
        {
            مردود_المبيعات z = new مردود_المبيعات(userID, username, yearNumber);
            z.ShowDialog();
        }

        private void فواتيرمبيعاتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "فاتوره بيع";
            فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber,m);
            z.ShowDialog();
        }

        private void فاتورةعرضسعرToolStripMenuItem_Click(object sender, EventArgs e)
        {
            فاتورة_عرض_سعر b = new فاتورة_عرض_سعر();
            b.ShowDialog();
        }

        private void فاتورةشراءToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "فاتوره شراء";
            فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber, m);
            z.ShowDialog();
        }

        private void تعديلبياناتالاصنافToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تعديل_بيانات_الاصناف g = new تعديل_بيانات_الاصناف(userID, username, yearNumber);
            g.ShowDialog();
        }

        private void toolStripMenuItem28_Click(object sender, EventArgs e)
        {
            بيانات_المركز n = new بيانات_المركز(userID, username, yearNumber);
            n.ShowDialog();
        }

        private void مركزالاصنافToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void ادارةمستخدمينالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
           
        }

        private void بياناتالصيطليةToolStripMenuItem_Click(object sender, EventArgs e)
        {
          
        }

        private void الارصدةالافتتاحيةToolStripMenuItem_Click(object sender, EventArgs e)
        {
           
        }

        private void تغييرخلفيةالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            backgroundChanger.ChooseBackgroundImage();
        }

        private void سندقبضToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند قبض";
            السندات b = new السندات(userID, username,m);
            b.ShowDialog();
        }

        private void صندصرفToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "سند صرف";
            السندات b = new السندات(userID, username, m);
            b.ShowDialog();
        }

        private void ارصدةالحساباتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تقارير_الحسابات b = new تقارير_الحسابات(userID, username);
            b.ShowDialog();
        }

        private void قيديوميToolStripMenuItem_Click(object sender, EventArgs e)
        {
            القيود z = new القيود(userID, username);
            z.ShowDialog();
        }

        private void ملفاكسلToolStripMenuItem_Click(object sender, EventArgs e)
        {
            استيراد_وتصدير_ملفات_الاكسل g = new استيراد_وتصدير_ملفات_الاكسل();
            g.ShowDialog();
        }

        private void تقريرالاصنافToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ادارة_الاصناف g = new ادارة_الاصناف();
            g.ShowDialog();
        }

        private void قيودمزدوجهToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "قيد مزدوج";
            الارصدة_الافتتاحية b = new الارصدة_الافتتاحية(userID, username, m);
            b.ShowDialog();
        }

        private void الحركهاليوميهToolStripMenuItem_Click(object sender, EventArgs e)
        {
            الحركه_اليوميه v = new الحركه_اليوميه(userID, username, yearNumber);
            v.ShowDialog();
        }
        private void BackupDatabase(string databaseName, string backupPath)
        {
            string backupQuery = $"BACKUP DATABASE [{databaseName}] TO DISK = '{backupPath}' WITH INIT, NAME = 'Full Backup of {databaseName}';";

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                using (SqlCommand command = new SqlCommand(backupQuery, connection))
                {
                    try
                    {
                        command.ExecuteNonQuery();
                        MessageBox.Show("تمت عملية النسخ الاحتياطي بنجاح!", "نسخ احتياطي", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"حدث خطأ أثناء النسخ الاحتياطي: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
        private void RestoreDatabase(string databaseName, string backupPath)
        {
            string restoreQuery = $@"
        USE master;
        ALTER DATABASE [{databaseName}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
        RESTORE DATABASE [{databaseName}] FROM DISK = '{backupPath}' WITH REPLACE;
        ALTER DATABASE [{databaseName}] SET MULTI_USER;
    ";

            CON_1 dbConnection = new CON_1();
            using (SqlConnection connection = dbConnection.connect())
            {
                using (SqlCommand command = new SqlCommand(restoreQuery, connection))
                {
                    try
                    {
                        connection.Open();
                        command.ExecuteNonQuery();
                        MessageBox.Show("تمت عملية استيراد النسخة الاحتياطية بنجاح!", "استيراد النسخة الاحتياطية", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"حدث خطأ أثناء استيراد النسخة الاحتياطية: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void النسخهالاحتياطيهToolStripMenuItem_Click(object sender, EventArgs e)
        {
           
                using (SaveFileDialog saveFileDialog = new SaveFileDialog())
                {
                    saveFileDialog.Title = "اختيار مكان حفظ النسخة الاحتياطية";
                    saveFileDialog.Filter = "Backup Files (*.bak)|*.bak";
                    saveFileDialog.DefaultExt = "bak";
                    saveFileDialog.AddExtension = true;
                    saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

                    if (saveFileDialog.ShowDialog() == DialogResult.OK)
                    {
                        string backupPath = saveFileDialog.FileName; // مسار النسخ الاحتياطي الذي حدده المستخدم
                        BackupDatabase("SAIDALIA", backupPath);
                    }
                }
            

        }

        private void استيرادقاعدهالبياناتToolStripMenuItem_Click(object sender, EventArgs e)
        {
           
                using (OpenFileDialog openFileDialog = new OpenFileDialog())
                {
                    openFileDialog.Title = "اختيار ملف النسخة الاحتياطية";
                    openFileDialog.Filter = "Backup Files (*.bak)|*.bak";
                    openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

                    if (openFileDialog.ShowDialog() == DialogResult.OK)
                    {
                        string backupPath = openFileDialog.FileName;
                        RestoreDatabase("YourDatabaseName", backupPath);
                    }
                }
            

        }

        private void ادارةالمخزونToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تقارير_المخزون n = new تقارير_المخزون();
            n.ShowDialog();
        }

        private void رصيدافتتاحيمخزنيToolStripMenuItem_Click(object sender, EventArgs e)
        {
            رصيد_افتتاحي_مخزني z = new رصيد_افتتاحي_مخزني(userID, username, yearNumber);
            z.ShowDialog();
        }

        private void العملاتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            العملات v = new العملات(userID, username, yearNumber);
                v.ShowDialog();
        }

        private void مركزالمشترياتToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void حركةالاصنافToolStripMenuItem_Click(object sender, EventArgs e)
        {
            المستندات v = new المستندات(userID, username, yearNumber);
            v.ShowDialog();
        }

        private void السنهالماليهToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "رصيد افتتاحي";
            الارصدة_الافتتاحية b = new الارصدة_الافتتاحية(userID, username, m);
            b.ShowDialog();
        }

        private void رصيدافتتاحيمخزنيكمياتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            رصيد_افتتاحي_مخزني z = new رصيد_افتتاحي_مخزني(userID, username, yearNumber);
            z.ShowDialog();
        }

        private void فاتورةشراءToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string m = "فاتوره شراء";
            فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber, m);
            z.ShowDialog();
        }

        private void فاتورةبيعToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string m = "فاتوره بيع";
            فواتير_البيع z = new فواتير_البيع(userID, username, yearNumber, m);
            z.ShowDialog();
        }

        private void العملاتToolStripMenuItem1_Click(object sender, EventArgs e)
        {
           
        }

        private void اظافةسنةماليةToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void المركزالماليToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string u = "المركز المالي";
            الميزانيه_العموميه m = new الميزانيه_العموميه(userID, username, yearNumber,u);
            m.ShowDialog();

        }

        private void ترحيلالمستنداتToolStripMenuItem_Click(object sender, EventArgs e)
        {
          
        }

        private void قائمةالدخلToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string u = "قائمه الدخل";
            الميزانيه_العموميه m = new الميزانيه_العموميه(userID, username, yearNumber, u);
            m.ShowDialog();
        }

        private void الاشعاراتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            العملات v = new العملات(userID, username, yearNumber);
            v.ShowDialog();
        }

        private void toolStripMenuItem52_Click(object sender, EventArgs e)
        {

        }

        private void بياناتالمركزToolStripMenuItem_Click(object sender, EventArgs e)
        {
            بيانات_المركز n = new بيانات_المركز(userID, username, yearNumber);
            n.Show();
        }

        private void مستخدمينالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            المستخدمين n = new المستخدمين(userID, username, yearNumber);
            n.Show();
        }

        private void تغييرخلفيهالنظامToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ترحيل_المستندات m = new ترحيل_المستندات();
            m.ShowDialog();
        }

        private void حركةالصندوقToolStripMenuItem_Click(object sender, EventArgs e)
        {
            حركه_الصندوق b = new حركه_الصندوق();
            b.ShowDialog();
        }

        private void تغييركلمهالمرورToolStripMenuItem_Click(object sender, EventArgs e)
        {
            تغيير_كلمه_المرور v = new تغيير_كلمه_المرور(userID);
            v.ShowDialog();
        }

        private void اظافةقسمToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int m = 1;
            اضافة_الفائت l = new اضافة_الفائت(  m, username);
            l.ShowDialog();
        }

        private void اضافةالوحداتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int m = 2;
            اضافة_الفائت z = new اضافة_الفائت(m, username);
            z.ShowDialog();
        }

        private void فاتورةمردودمبيعاتToolStripMenuItem_Click(object sender, EventArgs e)
        {
            
           مردود_بيع z = new مردود_بيع(userID, username, yearNumber);
            z.ShowDialog();
        }
    }
}
