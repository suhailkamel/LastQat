using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data;

namespace ACUONTING
{
    public class TreeViewExample
    {
        private TreeView treeView;
        private CON_1 dbConnection;

        public TreeViewExample(TreeView treeViewControl, CON_1 dbConnection)
        {
            this.treeView = treeViewControl;
            this.dbConnection = dbConnection;
            InitializeTreeView();
        }

        private void InitializeTreeView()
        {
            treeView.Nodes.Clear();
            TreeNode rootNode = new TreeNode("الشجره المحاسبيه");
            treeView.Nodes.Add(rootNode);
        }

        public void LoadTreeView()
        {
            using (SqlConnection connection = dbConnection.connect())
            {
                try
                {
                    string query = "SELECT AcNu, ParAc, AcName FROM ACCOUNT";
                    SqlCommand command = new SqlCommand(query, connection);
                    SqlDataReader reader = command.ExecuteReader();

                    Dictionary<long, TreeNode> nodesDict = new Dictionary<long, TreeNode>
                {
                    { 0, treeView.Nodes[0] }
                };

                    while (reader.Read())
                    {
                        long AcNu = reader.GetInt64(0);
                        long ParAc = reader.IsDBNull(1) ? 0 : reader.GetInt64(1); // التعامل مع قيم NULL كصفر
                        string AcName = reader.GetString(2);

                        TreeNode node = new TreeNode(AcName);
                        node.Tag = AcNu;

                        if (nodesDict.ContainsKey(ParAc))
                        {
                            nodesDict[ParAc].Nodes.Add(node);
                            nodesDict.Add(AcNu, node);
                        }
                        else
                        {
                           
                        }
                    }

                    treeView.Nodes[0].Expand(); // توسيع العقد الجذرية فقط
                    treeView.NodeMouseClick += TreeView_NodeMouseClick; // تسجيل الحدث للنقر على العقد
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"An error occurred: {ex.Message}");
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }
        }

        private void TreeView_NodeMouseClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            if (e.Node.Nodes.Count == 0)
            {
                LoadChildNodes((long)e.Node.Tag, e.Node);
            }
        }

        private void LoadChildNodes(long parentAcNu, TreeNode parentNode)
        {
            using (SqlConnection connection = dbConnection.connect())
            {
                try
                {
                    string query = "SELECT AcNu, AcName FROM ACCOUNT WHERE ParAc = @ParAc";
                    SqlCommand command = new SqlCommand(query, connection);
                    command.Parameters.AddWithValue("@ParAc", parentAcNu);
                    SqlDataReader reader = command.ExecuteReader();

                    while (reader.Read())
                    {
                        long AcNu = reader.GetInt64(0);
                        string AcName = reader.GetString(1);

                        TreeNode node = new TreeNode(AcName);
                        node.Tag = AcNu;
                        node.Nodes.Add("Loading...");

                        parentNode.Nodes.Add(node);
                    }
                    parentNode.Expand(); // توسيع العقدة الأم بعد إضافة الأبناء
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"An error occurred: {ex.Message}");
                }
                finally
                {
                    dbConnection.disconnect();
                }
            }
        }
    }
}