using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

public class SelInv
{
    private string connectionString;

    public SelInv(string connectionString)
    {
        this.connectionString = connectionString;
    }

    public DataTable SearchDailyActivity(DateTime startDate, DateTime endDate)
    {
        DataTable result = new DataTable();
        result.Columns.Add("مدين محلي", typeof(decimal));
        result.Columns.Add("دائن محلي", typeof(decimal));
        result.Columns.Add("مدين خارجي", typeof(decimal));
        result.Columns.Add("دائن خارجي", typeof(decimal));
        result.Columns.Add("سعر الصرف", typeof(decimal));
        result.Columns.Add("العملة", typeof(string));
        result.Columns.Add("رقم الحساب", typeof(long));
        result.Columns.Add("اسم الحساب", typeof(string));

        result.Columns.Add("نوع القيد", typeof(string));
        result.Columns.Add("التاريخ", typeof(DateTime));
        result.Columns.Add("البيان", typeof(string));

        result.Columns.Add("مستخدم النظام", typeof(string));

        decimal balance = 0;
        decimal totalDebit = 0;
        decimal totalCredit = 0;
        decimal totalDebitF = 0;
        decimal totalCreditF = 0;
        decimal Sa = 0;
        // الاتصال بقاعدة البيانات باستخدام CON_1
        CON_1 dbConnection = new CON_1();
        using (SqlConnection connection = dbConnection.connect())
        {
            // البحث في جدول الفواتير
            string invoiceQuery = @"
                SELECT 
                    B.BID, B.DateAdd, B.note, B.IDuserAdd, 
                    BD.AcNu, BD.Amuont,BD.SarfPrice, BD.AmoFor, BD.TRTYPE,
                    B.AmID, B.BiType,
                    A.AcNu, A.AcName AS AccountName
                FROM BILL B
                INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                INNER JOIN ACCOUNT A ON BD.AcNu = A.AcNu
                WHERE
                      B.DateAdd BETWEEN @StartDate AND DATEADD(day, 1, @EndDate)
                          AND B.BiType ='فاتوره بيع نقد'OR B.BiType ='فاتوره بيع آجل'";

            using (SqlCommand invoiceCommand = new SqlCommand(invoiceQuery, connection))
            {
                invoiceCommand.Parameters.AddWithValue("@StartDate", startDate);
                invoiceCommand.Parameters.AddWithValue("@EndDate", endDate);

                using (SqlDataReader reader = invoiceCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        decimal debitF = 0;
                        decimal creditF = 0;
                        if (reader["TRTYPE"].ToString() == "1") // مدين
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                debit = Convert.ToDecimal(reader["AmoFor"]);
                                debitF = Convert.ToDecimal(reader["Amuont"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amuont"]);
                                debitF = 0;
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                        }
                        else if (reader["TRTYPE"].ToString() == "2") // دائن
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                credit = Convert.ToDecimal(reader["AmoFor"]);
                                creditF = Convert.ToDecimal(reader["Amuont"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amuont"]);
                                creditF = 0;
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += debit;
                            }
                        }


                        string typeAndNumber = $"{reader["BiType"]} - {reader["BID"]}";

                        result.Rows.Add(
                            debit,
                            credit,
                            debitF,
                            creditF,
                            reader["SarfPrice"],
                            reader["AmID"],
                            reader["AcNu"],
                            reader["AccountName"],

                            typeAndNumber,
                            Convert.ToDateTime(reader["DateAdd"]),
                            reader["note"],

                            reader["IDuserAdd"]
                        );
                    }
                }
            }




            dbConnection.disconnect();
            return result;
        }
    }
}
