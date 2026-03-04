using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

public class DocumentStatusRetriever
{
    private readonly string connectionString;

    public DocumentStatusRetriever(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable RetrievePendingTransactions()
    {
        DataTable result = new DataTable();
        result.Columns.Add("رقم العملية", typeof(string));
        result.Columns.Add("نوع العملية", typeof(string));
        result.Columns.Add("تاريخ العملية", typeof(DateTime));
        result.Columns.Add("البيان", typeof(string));
        result.Columns.Add("نوع السند الافتراضي", typeof(string));

        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // استعادة البيانات من جدول الفواتير والتي حالتها 2
            string invoiceQuery = @"
                SELECT 
                    B.BID AS TransactionNumber, 
                    B.BiType AS TransactionType, 
                    B.DateAdd AS TransactionDate, 
                    B.note AS Description,
                    'فاتورة' AS DefaultType
                FROM BILL B
                WHERE B.BiStatut = 2";

            using (SqlCommand invoiceCommand = new SqlCommand(invoiceQuery, connection))
            {
                using (SqlDataReader reader = invoiceCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Rows.Add(reader["TransactionNumber"], reader["TransactionType"], reader["TransactionDate"], reader["Description"], reader["DefaultType"]);
                    }
                }
            }

            // استعادة البيانات من جدول القيود والتي حالتها 2
            string gaidQuery = @"
                SELECT 
                    G.GidID AS TransactionNumber, 
                    G.GaidType AS TransactionType, 
                    G.dateadd AS TransactionDate, 
                    G.note AS Description,
                    'قيد' AS DefaultType
                FROM GAID G
                WHERE G.GaidStatut = 2";

            using (SqlCommand gaidCommand = new SqlCommand(gaidQuery, connection))
            {
                using (SqlDataReader reader = gaidCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Rows.Add(reader["TransactionNumber"], reader["TransactionType"], reader["TransactionDate"], reader["Description"], reader["DefaultType"]);
                    }
                }
            }

            // استعادة البيانات من جدول السندات والتي حالتها 2
            string sanadQuery = @"
                SELECT 
                    S.IDsan AS TransactionNumber, 
                    S.SanType AS TransactionType, 
                    S.dateadd AS TransactionDate, 
                    S.note AS Description,
                    'سند' AS DefaultType
                FROM SANADAT S
                WHERE S.SanadStatut = 2";

            using (SqlCommand sanadCommand = new SqlCommand(sanadQuery, connection))
            {
                using (SqlDataReader reader = sanadCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Rows.Add(reader["TransactionNumber"], reader["TransactionType"], reader["TransactionDate"], reader["Description"], reader["DefaultType"]);
                    }
                }
            }
        }

        return result;
    }

    public void UpdateDocumentStatus(string transactionNumber, string defaultType)
    {
        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            string updateQuery = "";

            // تحديد جدول التحديث بناءً على نوع السند الافتراضي
            if (defaultType == "فاتورة")
            {
                updateQuery = "UPDATE BILL SET BiStatut = 1 WHERE BID = @TransactionNumber";
            }
            else if (defaultType == "قيد")
            {
                updateQuery = "UPDATE GAID SET GaidStatut = 1 WHERE GidID = @TransactionNumber";
            }
            else if (defaultType == "سند")
            {
                updateQuery = "UPDATE SANADAT SET SanadStatut = 1 WHERE IDsan = @TransactionNumber";
            }

            using (SqlCommand updateCommand = new SqlCommand(updateQuery, connection))
            {
                updateCommand.Parameters.AddWithValue("@TransactionNumber", transactionNumber);
                updateCommand.ExecuteNonQuery();
            }
        }
    }
}
