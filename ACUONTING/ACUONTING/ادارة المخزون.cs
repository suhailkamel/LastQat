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

namespace ACUONTING
{
    public partial class ادارة_المخزون : Form
    {
        public ادارة_المخزون()
        {
            InitializeComponent();
        }

        private void ادارة_المخزون_Load(object sender, EventArgs e)
        {

            // DataGridView لعرض المخزون
            DataGridView dataGridView1 = new DataGridView
            {
                Name = "dataGridView1",
                Location = new Point(20, 20),
                Size = new Size(800, 400),
            };
            this.Controls.Add(dataGridView1);

            // TextBox للبحث في المخزون
            TextBox searchTextBox = new TextBox
            {
                Name = "searchTextBox",
                Location = new Point(850, 20),
                Size = new Size(150, 30),
            };
            this.Controls.Add(searchTextBox);

            // زر لإضافة منتجات جديدة
            Button addButton = new Button
            {
                Text = "إضافة منتج",
                Location = new Point(850, 70),
                Size = new Size(100, 30),
            };
          //  addButton.Click += (sender, e) => AddProduct();
            this.Controls.Add(addButton);

            // زر لتعديل المنتجات الحالية
            Button editButton = new Button
            {
                Text = "تعديل منتج",
                Location = new Point(850, 120),
                Size = new Size(100, 30),
            };
        //    editButton.Click += (sender, e) => EditProduct(dataGridView1);
            this.Controls.Add(editButton);

            // زر لحذف المنتجات
            Button deleteButton = new Button
            {
                Text = "حذف منتج",
                Location = new Point(850, 170),
                Size = new Size(100, 30),
            };
          //  deleteButton.Click += (sender, e) => DeleteProduct(dataGridView1);
            this.Controls.Add(deleteButton);

            // زر للبحث في المخزون
            Button searchButton = new Button
            {
                Text = "بحث",
                Location = new Point(850, 220),
                Size = new Size(100, 30),
            };
          //  searchButton.Click += (sender, e) => SearchProduct(dataGridView1, searchTextBox);
            this.Controls.Add(searchButton);

            // Label لعرض الرسائل
            Label messageLabel = new Label
            {
                Name = "messageLabel",
                Location = new Point(20, 450),
                Size = new Size(600, 30),
                ForeColor = Color.Blue,
                Font = new Font("Arial", 10, FontStyle.Bold),
                Visible = false
            };
            this.Controls.Add(messageLabel);
        }


        private void DisplayData(DataGridView dataGridView1)
        {
            try
            {
                CON_1 dbConnection = new CON_1();
                using (SqlConnection connection = dbConnection.connect())
                {
                    string query = "SELECT * FROM Inventory"; // استبدل Inventory باسم جدول المخزون الخاص بك
                    SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                    DataTable dataTable = new DataTable();
                    adapter.Fill(dataTable);

                    dataGridView1.DataSource = dataTable;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء عرض البيانات: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void AddProduct()
        {
            try
            {
                // نافذة جديدة لإدخال تفاصيل المنتج الجديد
                AddProductForm addForm = new AddProductForm();
                if (addForm.ShowDialog() == DialogResult.OK)
                {
                    DisplayData(this.Controls.Find("dataGridView1", true).FirstOrDefault() as DataGridView);
                    MessageBox.Show("تم إضافة المنتج بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء إضافة المنتج: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void EditProduct(DataGridView dataGridView1)
        {
            try
            {
                if (dataGridView1.SelectedRows.Count > 0)
                {
                    // الحصول على تفاصيل المنتج المحدد
                    DataGridViewRow selectedRow = dataGridView1.SelectedRows[0];
                    EditProductForm editForm = new EditProductForm(selectedRow);
                    if (editForm.ShowDialog() == DialogResult.OK)
                    {
                        DisplayData(dataGridView1);
                        MessageBox.Show("تم تعديل المنتج بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    MessageBox.Show("يرجى اختيار منتج لتعديله.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء تعديل المنتج: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void DeleteProduct(DataGridView dataGridView1)
        {
            try
            {
                if (dataGridView1.SelectedRows.Count > 0)
                {
                    // تأكيد عملية الحذف
                    DialogResult result = MessageBox.Show("هل أنت متأكد من حذف المنتج المحدد؟", "تحذير", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (result == DialogResult.Yes)
                    {
                        // حذف المنتج
                        DataGridViewRow selectedRow = dataGridView1.SelectedRows[0];
                        int productId = Convert.ToInt32(selectedRow.Cells["ProductID"].Value); // استبدل ProductID باسم الحقل المفتاح الأساسي
                        CON_1 dbConnection = new CON_1();
                        using (SqlConnection connection = dbConnection.connect())
                        {
                            string query = $"DELETE FROM Inventory WHERE ProductID = {productId}"; // استبدل Inventory باسم جدول المخزون و ProductID بالحقل المفتاح الأساسي
                            SqlCommand command = new SqlCommand(query, connection);
                            command.ExecuteNonQuery();
                        }

                        DisplayData(dataGridView1);
                        MessageBox.Show("تم حذف المنتج بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    MessageBox.Show("يرجى اختيار منتج لحذفه.", "تحذير", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"حدث خطأ أثناء حذف المنتج: {ex.Message}", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void SearchProduct(DataGridView dataGridView1, TextBox searchTextBox)
        {
            try
            {
                string searchTerm = searchTextBox.Text.Trim();
                if (!string.IsNullOrEmpty(searchTerm))
                {
                    CON_1 dbConnection = new CON_1();
                    using (SqlConnection connection = dbConnection.connect())
                    {
                        string query = $@"
                    SELECT * FROM Inventory 
                    WHERE ProductName LIKE '%{searchTerm}%' 
                    OR ProductDescription LIKE '%{searchTerm}%'
                    OR ProductCategory LIKE '%{searchTerm}%'"; // استبدل Inventory وحقول البحث بأسماء الجدول والحقول الخاصة بك
                        SqlDataAdapter adapter = new SqlDataAdapter(query, connection);
                        DataTable dataTable = new DataTable();
                        adapter.Fill(dataTable);

                        dataGridView1.DataSource = dataTable;
                    }
                }
                else
                {
                    DisplayData(dataGridView1);
                }
            }
            catch (Exception ex)
            {
            }

        }
    }
}
