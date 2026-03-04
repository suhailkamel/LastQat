using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace ACUONTING
{
    class BILLClass
    {
        CON_1 db = new CON_1();

        public string BType { get; set; }
        public decimal Amount { get; set; }
        public string PayType { get; set; }
        public byte BiStatut { get; set; }
        public string Note { get; set; }
        public DateTime Datebi { get; set; }
        public DateTime DateAdd { get; set; }
        public DateTime DateModify { get; set; }
        public int IDuserAdd { get; set; }
        public int IDuserModify { get; set; }
        public long VerDate { get; set; }
        public long AmID { get; set; }
        public int Sale_id { get; set; }
        public long BID { get; set; }

        private const string insertQuery =
            "INSERT INTO BILL (BType, Amount, PayType, BiStatut, note, Datebi, DateAdd, DateModify, IDuserAdd, IDuserModify, VerDate, AmID, sale_id, BID) " +
            "VALUES (@BType, @Amount, @PayType, @BiStatut, @Note, @Datebi, @DateAdd, @DateModify, @IDuserAdd, @IDuserModify, @VerDate, @AmID, @Sale_id, @BID)";

        private const string updateQuery =
            "UPDATE BILL SET  statue = @statue WHERE BID = @BID";

        private const string deleteQuery =
            "DELETE FROM BILL WHERE BID = @BID";

        private const string checkIdExistsQuery = "SELECT COUNT(*) FROM BILL WHERE BID = @BID AND statue=1";

        // Method to check if the ID exists
        public bool CheckIfIdExists(long bID)
        {

            SqlConnection connection = null;
            try
            {
                connection = db.connect();
                using (SqlCommand command = new SqlCommand(checkIdExistsQuery, connection))
                {
                    command.Parameters.AddWithValue("@BID", bID);
                    int count = Convert.ToInt32(command.ExecuteScalar());
                    return count > 0; // If count > 0, the ID exists
                }
            }
            catch (Exception ex)
            {
                return false;
            }
            finally
            {
                if (connection != null && connection.State == ConnectionState.Open)
                {
                    connection.Close();
                }
            }
        }

        // Insert method with ID existence check
        public bool InsertBill(BILLClass bill)
        {
           

            int rows;
            SqlConnection connection = null;
            connection = db.connect();
            using (SqlCommand command = new SqlCommand(insertQuery, connection))
            {
                command.Parameters.AddWithValue("@BType", bill.BType);
                command.Parameters.AddWithValue("@Amount", bill.Amount);
                command.Parameters.AddWithValue("@PayType", bill.PayType);
                command.Parameters.AddWithValue("@BiStatut", bill.BiStatut);
                command.Parameters.AddWithValue("@Note", bill.Note);
                command.Parameters.AddWithValue("@Datebi", bill.Datebi);
                command.Parameters.AddWithValue("@DateAdd", bill.DateAdd);
                command.Parameters.AddWithValue("@DateModify", bill.DateModify);
                command.Parameters.AddWithValue("@IDuserAdd", bill.IDuserAdd);
                command.Parameters.AddWithValue("@IDuserModify", bill.IDuserModify);
                command.Parameters.AddWithValue("@VerDate", bill.VerDate);
                command.Parameters.AddWithValue("@AmID", bill.AmID);
                command.Parameters.AddWithValue("@Sale_id", bill.Sale_id);
                command.Parameters.AddWithValue("@BID", bill.BID);
                rows = command.ExecuteNonQuery();
            }
            return rows > 0;
        }

        // Update method with ID existence check
        public bool UpdateBill(long billid)
        {
          

            int rows;
            SqlConnection connection = null;
            connection = db.connect();
            using (SqlCommand command = new SqlCommand(updateQuery, connection))
            {
               
                command.Parameters.AddWithValue("@statue",2);
                command.Parameters.AddWithValue("@BID", billid);
                rows = command.ExecuteNonQuery();
            }
            return rows > 0;
        }

        // Delete method with ID existence check
        public bool DeleteBill(long bID)
        {
          

            int rows;
            SqlConnection connection = null;
            connection = db.connect();
            using (SqlCommand command = new SqlCommand(deleteQuery, connection))
            {
                command.Parameters.AddWithValue("@BID", bID);
                rows = command.ExecuteNonQuery();
            }
            return rows > 0;
        }

        // Select method
        public BILLClass SelectBill(long bID)
        {
            BILLClass bill = new BILLClass();
            string selectQuery = "SELECT * FROM BILL WHERE BID = @BID";
            SqlConnection connection = null;
            connection = db.connect();
            using (SqlCommand cmd = new SqlCommand(selectQuery, connection))
            {
                cmd.Parameters.AddWithValue("@BID", bID);
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.HasRows)
                    {
                        reader.Read();
                        bill.BType = reader.GetString(reader.GetOrdinal("BiType"));
                        bill.Amount = reader.GetDecimal(reader.GetOrdinal("Amount"));
                        bill.PayType = reader.GetString(reader.GetOrdinal("PayType"));
                        bill.BiStatut = reader.GetByte(reader.GetOrdinal("BiStatut"));
                        bill.Note = reader.GetString(reader.GetOrdinal("note"));
                        bill.Datebi = reader.GetDateTime(reader.GetOrdinal("Datebi"));
                        bill.DateAdd = reader.GetDateTime(reader.GetOrdinal("DateAdd"));
                        bill.IDuserAdd = reader.GetInt32(reader.GetOrdinal("IDuserAdd"));
                        bill.AmID = reader.GetInt64(reader.GetOrdinal("AmID"));
                        bill.BID = reader.GetInt64(reader.GetOrdinal("BID"));
                    }
                }
            }
            return bill;
        }
    }
}