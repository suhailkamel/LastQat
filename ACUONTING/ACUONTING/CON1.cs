using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace ACUONTING
{
    public class CON_1
    {
        public SqlConnection conn;

        public CON_1()
        {
            try
            {
                conn = new SqlConnection(@"Data Source=.;Initial Catalog=SAIDALIA;Integrated Security=True");
            }
            catch (Exception ex)
            {
              
            }
        }

        public SqlConnection connect()
        {
            try
            {
                if (conn.State == ConnectionState.Closed || conn.State == ConnectionState.Broken)
                {
                    conn.Open();
                }
                return conn;
            }
            catch (Exception ex)
            {
              
                return null;
            }
        }

        public void disconnect()
        {
            try
            {
                if (conn.State == ConnectionState.Open)
                {
                    conn.Close();
                }
            }
            catch (Exception ex)
            {
              
            }
        }
    }
}
