using System;
using System.Windows.Forms;

namespace ACUONTING
{
    internal class EditProductForm
    {
        private DataGridViewRow selectedRow;

        public EditProductForm(DataGridViewRow selectedRow)
        {
            this.selectedRow = selectedRow;
        }

        internal DialogResult ShowDialog()
        {
            throw new NotImplementedException();
        }
    }
}