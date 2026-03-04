using ACUONTING;
using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

public class workday
{
    private string connectionString;

    public workday(string connectionString)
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
                    BD.AcNu, BD.Amount,BD.SarfPrice, BD.AmoFor, BD.TRTYPE,
                    B.AmID, B.BiType,
                    A.AcNu, A.AcName AS AccountName
                FROM BILL B
               JOIN BILLDETAILS BD ON B.BID = BD.BID
                JOIN ACCOUNT A ON BD.AcNu = A.AcNu
                WHERE B.DateAdd BETWEEN @StartDate AND  @EndDate";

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
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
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
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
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

            // البحث في جدول القيود
            string gaidQuery = @"
                SELECT 
                    G.GidID, G.dateadd, GD.note, G.useradd, 
                    GD.AcNu, G.GaidType, GD.Amount,GD.SarfPrice,GD.AmoFor, GD.Gtype,
                    GD.AmID, 
                    A.AcNu, A.AcName AS AccountName
                FROM GAID G
                INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                INNER JOIN ACCOUNT A ON GD.AcNu = A.AcNu
                WHERE G.dateadd BETWEEN @StartDate AND  @EndDate";

            using (SqlCommand gaidCommand = new SqlCommand(gaidQuery, connection))
            {
                gaidCommand.Parameters.AddWithValue("@StartDate", startDate);
                gaidCommand.Parameters.AddWithValue("@EndDate", endDate);

                using (SqlDataReader reader = gaidCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        decimal debitF = 0;
                        decimal creditF = 0;
                        if (reader["Gtype"].ToString() == "1") // مدين
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                debit = Convert.ToDecimal(reader["AmoFor"]);
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
                                debitF = 0;
                                  totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                        }
                        else if (reader["Gtype"].ToString() == "2") // دائن
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                credit = Convert.ToDecimal(reader["AmoFor"]);
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
                                creditF = 0;
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += debit;
                            }
                        }

                        
                        string typeAndNumber = $"{reader["GaidType"]} - {reader["GidID"]}";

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
                             Convert.ToDateTime(reader["dateadd"]),
                            reader["note"],
                           
                            reader["useradd"]
                        );
                    }
                }
            }

            // البحث في جدول السندات
            string sanadQuery = @"
                SELECT 
                    S.IDsan, S.dateadd, S.note, S.usaerAdd, 
                    SD.AcNu,SD.SarfPrice,SD.AmoFor, S.SanType, S.Amount, SD.TRTYPE,
                    S.AmID,
                    A.AcNu, A.AcName AS AccountName
                FROM SANADAT S
                INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                INNER JOIN ACCOUNT A ON SD.AcNu = A.AcNu
                WHERE S.dateadd BETWEEN @StartDate AND  @EndDate";

            using (SqlCommand sanadCommand = new SqlCommand(sanadQuery, connection))
            {
                sanadCommand.Parameters.AddWithValue("@StartDate", startDate);
                sanadCommand.Parameters.AddWithValue("@EndDate", endDate);

                using (SqlDataReader reader = sanadCommand.ExecuteReader())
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
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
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
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
                                creditF = 0;
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += debit;
                            }
                        }

                      
                        string typeAndNumber = $"{reader["SanType"]} - {reader["IDsan"]}";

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
                             Convert.ToDateTime(reader["dateadd"]),
                            reader["note"],
                           
                            reader["usaerAdd"]
                        );
                    }
                }
            }
        }

        dbConnection.disconnect();

        // ترتيب النتيجة حسب التاريخ تصاعدياً
        DataView view = result.DefaultView;
        view.Sort = "التاريخ ASC";
        result = view.ToTable();

        return result;
    }
    public DataTable workdaybox(long accountNumber,DateTime startDate, DateTime endDate)
    {
        DataTable result = new DataTable();
        result.Columns.Add("مدين محلي", typeof(decimal));
        result.Columns.Add("دائن محلي", typeof(decimal));
        result.Columns.Add("مدين خارجي", typeof(decimal));
        result.Columns.Add("دائن خارجي", typeof(decimal));
        result.Columns.Add("سعر الصرف", typeof(decimal));
        result.Columns.Add("العملة", typeof(string));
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
                    BD.AcNu, BD.Amount,BD.SarfPrice, BD.AmoFor, BD.TRTYPE,
                    B.AmID, B.BiType,
                    A.AcNu, A.AcName AS AccountName
                FROM BILL B
                INNER JOIN BILLDETAILS BD ON B.BID = BD.BID
                INNER JOIN ACCOUNT A ON BD.AcNu = A.AcNu
                WHERE B.DateAdd BETWEEN @StartDate AND  @EndDate
                AND BD.AcNu = @AccountNumber";

            using (SqlCommand invoiceCommand = new SqlCommand(invoiceQuery, connection))
            {
                invoiceCommand.Parameters.AddWithValue("@StartDate", startDate);
                invoiceCommand.Parameters.AddWithValue("@EndDate", endDate);
                invoiceCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);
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
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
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
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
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
                            typeAndNumber,
                            Convert.ToDateTime(reader["DateAdd"]),
                            reader["note"],

                            reader["IDuserAdd"]
                        );
                    }
                }
            }

            // البحث في جدول القيود
            string gaidQuery = @"
                SELECT 
                    G.GidID, G.dateadd, G.note, G.useradd, 
                    GD.AcNu, G.GaidType, GD.Amount,GD.SarfPrice,GD.AmoFor, GD.Gtype,
                    GD.AmID, 
                    A.AcNu, A.AcName AS AccountName
                FROM GAID G
                INNER JOIN GAIDDITELS GD ON G.GidID = GD.GidID
                INNER JOIN ACCOUNT A ON GD.AcNu = A.AcNu
                WHERE G.dateadd BETWEEN @StartDate AND  @EndDate
                      AND GD.AcNu = @AccountNumber";

            using (SqlCommand gaidCommand = new SqlCommand(gaidQuery, connection))
            {
                gaidCommand.Parameters.AddWithValue("@StartDate", startDate);
                gaidCommand.Parameters.AddWithValue("@EndDate", endDate);
                gaidCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);
                using (SqlDataReader reader = gaidCommand.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        decimal debit = 0;
                        decimal credit = 0;
                        decimal debitF = 0;
                        decimal creditF = 0;
                        if (reader["Gtype"].ToString() == "1") // مدين
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                debit = Convert.ToDecimal(reader["AmoFor"]);
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
                                debitF = 0;
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                        }
                        else if (reader["Gtype"].ToString() == "2") // دائن
                        {
                            if (reader["AmID"].ToString() != "2")
                            {
                                credit = Convert.ToDecimal(reader["AmoFor"]);
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
                                creditF = 0;
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += debit;
                            }
                        }


                        string typeAndNumber = $"{reader["GaidType"]} - {reader["GidID"]}";

                        result.Rows.Add(
                            debit,
                            credit,
                             debitF,
                            creditF,

                              reader["SarfPrice"],
                            reader["AmID"],
                            typeAndNumber,
                             Convert.ToDateTime(reader["dateadd"]),
                            reader["note"],

                            reader["useradd"]
                        );
                    }
                }
            }

            // البحث في جدول السندات
            string sanadQuery = @"
                SELECT 
                    S.IDsan, S.dateadd, S.note, S.usaerAdd, 
                    SD.AcNu,SD.SarfPrice,SD.AmoFor, S.SanType, S.Amount, SD.TRTYPE,
                    S.AmID,
                    A.AcNu, A.AcName AS AccountName
                FROM SANADAT S
                INNER JOIN SANDDITEL SD ON S.IDsan = SD.IDsan
                INNER JOIN ACCOUNT A ON SD.AcNu = A.AcNu
                WHERE S.dateadd BETWEEN @StartDate AND @EndDate
                   AND SD.AcNu = @AccountNumber";

            using (SqlCommand sanadCommand = new SqlCommand(sanadQuery, connection))
            {
                sanadCommand.Parameters.AddWithValue("@StartDate", startDate);
                sanadCommand.Parameters.AddWithValue("@EndDate", endDate);
                sanadCommand.Parameters.AddWithValue("@AccountNumber", accountNumber);
                using (SqlDataReader reader = sanadCommand.ExecuteReader())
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
                                debitF = Convert.ToDecimal(reader["Amount"]);
                                totalDebit += debit;
                                totalDebitF += debitF;
                                balance += debit;
                            }
                            else
                            {
                                debit = Convert.ToDecimal(reader["Amount"]);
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
                                creditF = Convert.ToDecimal(reader["Amount"]);
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += credit;
                            }
                            else
                            {
                                credit = Convert.ToDecimal(reader["Amount"]);
                                creditF = 0;
                                totalCredit += credit;
                                totalCreditF += creditF;
                                balance += debit;
                            }
                        }


                        string typeAndNumber = $"{reader["SanType"]} - {reader["IDsan"]}";

                        result.Rows.Add(
                              debit,
                            credit,
                             debitF,
                            creditF,

                              reader["SarfPrice"],
                            reader["AmID"],
                            typeAndNumber,
                             Convert.ToDateTime(reader["dateadd"]),
                            reader["note"],

                            reader["usaerAdd"]
                        );
                    }
                }
            }
        }

        dbConnection.disconnect();
        return result;
    }
}
