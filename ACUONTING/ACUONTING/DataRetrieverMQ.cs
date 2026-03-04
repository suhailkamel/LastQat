using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace ACUONTING
{
    public class DataRetrieverMQ
    {
        private readonly CON_1 _dbConnection;

        public DataRetrieverMQ(CON_1 dbConnection)
        {
            _dbConnection = dbConnection;
        }

        public DataTable GetAllData()
        {
            DataTable dataTable = new DataTable();

            using (SqlConnection connection = _dbConnection.connect())
            {
                string query = @"
                    SELECT b.IDClass, c.ClassName,c.Unit, b.Quantity, c.purPrice
                    FROM balanceM b
                    INNER JOIN CATOGRAY c ON b.IDClass = c.IDClass";

                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    SqlDataAdapter adapter = new SqlDataAdapter(command);
                    adapter.Fill(dataTable);
                }
                _dbConnection.disconnect();
            }

            return dataTable;
        }

        public void BindDataToGrid(DataGridView grid)
        {
            DataTable dataTable = GetAllData();

            if (dataTable.Rows.Count > 0)
            {
              
               
            }
            else
            {
                MessageBox.Show("لا توجد بيانات لعرضها.");
            }
        }
    }
}
