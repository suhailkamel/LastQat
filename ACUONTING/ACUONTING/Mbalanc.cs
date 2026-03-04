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
using System.IO;

namespace ACUONTING
{
    public class Mbalanc
    {
        private readonly CON_1 _dbConnection;

        public Mbalanc(CON_1 dbConnection)
        {
            _dbConnection = dbConnection;
        }

        public void UpdateQuantity(string idClass, decimal newQuantity)
        {
            using (SqlConnection connection = _dbConnection.connect())
            {
                string updateQuantityQuery = "UPDATE balanceM SET Quantity = @NewQuantity WHERE IDClass = @IDClass";
                using (SqlCommand updateQuantityCommand = new SqlCommand(updateQuantityQuery, connection))
                {
                    updateQuantityCommand.Parameters.AddWithValue("@NewQuantity", newQuantity);
                    updateQuantityCommand.Parameters.AddWithValue("@IDClass", idClass);

                    updateQuantityCommand.ExecuteNonQuery();
                }
                _dbConnection.disconnect();
            }
        }
        

        public void AddAmount(string idClass, decimal quantity, decimal finalTotal)
        {
            using (SqlConnection connection = _dbConnection.connect())
            {
                // استرداد رقم الحساب من اسم الحساب
             
                // تحقق من وجود الحساب في جدول balanceAm
                string checkAccountQuery = "SELECT COUNT(*) FROM balanceM WHERE IDClass = @IDClass";
                using (SqlCommand checkAccountCommand = new SqlCommand(checkAccountQuery, connection))
                {
                    checkAccountCommand.Parameters.AddWithValue("@IDClass", idClass);
                    int count = (int)checkAccountCommand.ExecuteScalar();
                    if (count == 0)
                    {
                        // إذا لم يتم العثور على الحساب، قم بإدخال حساب جديد
                        string insertAccountQuery = "INSERT INTO balanceM (IDClass,Quantity,purPrice,SelPrice,Taklufaprice,Trtype) VALUES (@IDClass,@Quantity,NULL,NULL,NULL,@Trtype)";
                        using (SqlCommand insertAccountCommand = new SqlCommand(insertAccountQuery, connection))
                        {
                            insertAccountCommand.Parameters.AddWithValue("@IDClass", idClass);
                            insertAccountCommand.Parameters.AddWithValue("@Quantity", quantity);
                        
                            insertAccountCommand.Parameters.AddWithValue("@Trtype",1);
                            insertAccountCommand.ExecuteNonQuery();
                        }
                    }
                    else
                    {
                        // إذا كان الحساب موجودًا، قم بالتحديث
                        string updateAmountQuery = "UPDATE balanceM SET Quantity = Quantity + @Quantity,Taklufaprice =@Taklufaprice  WHERE IDClass = @IDClass";
                        using (SqlCommand updateAmountCommand = new SqlCommand(updateAmountQuery, connection))
                        {
                            updateAmountCommand.Parameters.AddWithValue("@IDClass", idClass);
                            updateAmountCommand.Parameters.AddWithValue("@Quantity", quantity);
                            updateAmountCommand.Parameters.AddWithValue("@Taklufaprice", finalTotal);

                            updateAmountCommand.ExecuteNonQuery();
                        }
                    }
                }

                _dbConnection.disconnect();
            }
        }
    }

}
