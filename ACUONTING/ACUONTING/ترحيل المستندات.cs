using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ACUONTING
{
    public partial class ترحيل_المستندات : Form
    {
        private string connectionString;
        public ترحيل_المستندات()
        {
            InitializeComponent();
        }

        private void ترحيل_المستندات_Load(object sender, EventArgs e)
        {
            button4.Visible = false;
            button1.Visible = false;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (dataGridView1.SelectedRows.Count > 0)
            {
                try
                {
                    foreach (DataGridViewRow row in dataGridView1.SelectedRows)
                    {
                        if (row.Cells["رقم العملية"].Value != null && row.Cells["نوع السند الافتراضي"].Value != null)
                        {
                            string transactionNumber = row.Cells["رقم العملية"].Value.ToString();
                            string defaultType = row.Cells["نوع السند الافتراضي"].Value.ToString();

                            DocumentStatusRetriever transactionRetrieverr = new DocumentStatusRetriever(connectionString);
                            transactionRetrieverr.UpdateDocumentStatus(transactionNumber, defaultType);

                            // حذف الصف بعد الترحيل
                            dataGridView1.Rows.Remove(row);
                        }
                        else
                        {
                            // تجاهل الصف الفارغ
                            continue;
                        }
                    }

                    // تحديث البيانات بعد التعديل
                    MessageBox.Show("تم إلغاء الترحيل بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    // معالجة الأخطاء
                    MessageBox.Show($"حدث خطأ أثناء إلغاء الترحيل: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                MessageBox.Show("يرجى تحديد العملية التي ترغب في تعديل حالتها.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

        }

        private void button3_Click(object sender, EventArgs e)
        {
            button4.Visible = true;
            button1.Visible = false;

            TransactionRetriever transactionRetriever = new TransactionRetriever(connectionString);
            DataTable transactions = transactionRetriever.RetrieveTransactions(); // عرض البيانات في 
            dataGridView1.DataSource = transactions;

        }

        private void button4_Click(object sender, EventArgs e)
        {

            if (dataGridView1.SelectedRows.Count > 0)
            {
                try
                {
                    foreach (DataGridViewRow row in dataGridView1.SelectedRows)
                    {
                        if (row.Cells["رقم العملية"].Value != null && row.Cells["نوع السند الافتراضي"].Value != null)
                        {
                            string transactionNumber = row.Cells["رقم العملية"].Value.ToString();
                            string defaultType = row.Cells["نوع السند الافتراضي"].Value.ToString();

                            TransactionRetriever transactionRetriever = new TransactionRetriever(connectionString);
                            transactionRetriever.UpdateDocumentStatus(transactionNumber, defaultType);

                            // حذف الصف بعد الترحيل
                            dataGridView1.Rows.Remove(row);
                        }
                        else
                        {
                            // تجاهل الصف الفارغ
                            continue;
                        }
                    }

                    // تحديث البيانات بعد التعديل
                    MessageBox.Show("تم الترحيل بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    // معالجة الأخطاء
                    MessageBox.Show($"حدث خطأ أثناء الترحيل: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                MessageBox.Show("يرجى تحديد العملية التي ترغب في تعديل حالتها.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }


        }

        private void button2_Click(object sender, EventArgs e)
        {
            button1.Visible = true;
            button4.Visible = false;
            DocumentStatusRetriever transactionRetriever = new DocumentStatusRetriever(connectionString);
            DataTable transactions = transactionRetriever.RetrievePendingTransactions(); // عرض البيانات في 
            dataGridView1.DataSource = transactions;

        }
    }
}
