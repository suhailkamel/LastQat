using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ACUONTING
{
    class Accountclass
    {
        public long getacidboxbybillid(long id)
        {
            long empid = 0;
            SqlConnection connection = null;
            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    string query = @"SELECT a.AcNu
FROM Account a
JOIN BILLDETAILS b ON a.AcNu = b.AcNu
WHERE a.AcType = 'صندوق'
AND b.BID = @BID
AND a.AcRank=5;";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@BID", id);
                        object result = command.ExecuteScalar();
                        if (result != null && result != DBNull.Value)
                        {
                            empid = Convert.ToInt32(result);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error retrieving last distribution ID: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
            return empid;
        }
        public long getacidcustomerbybillid(long id)
        {
            long empid = 0;
            SqlConnection connection = null;
            try
            {
                CON_1 dbConnection = new CON_1();
                connection = dbConnection.connect();

                if (connection != null)
                {
                    string query = @"SELECT a.AcNu
FROM Account a
JOIN BILLDETAILS b ON a.AcNu = b.AcNu
WHERE a.AcType = 'عميل'
AND b.BID = @BID
AND a.AcRank=5;";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@BID", id);
                        object result = command.ExecuteScalar();
                        if (result != null && result != DBNull.Value)
                        {
                            empid = Convert.ToInt32(result);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Failed to connect to the database.");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error retrieving last distribution ID: {ex.Message}");
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
            return empid;
        }
    }
}
