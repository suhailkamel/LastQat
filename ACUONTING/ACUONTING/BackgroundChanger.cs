using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ACUONTING
{
    class BackgroundChanger
    {
        
        // دالة لتعيين الخلفية لجميع النوافذ
        public void SetBackgroundImage(Image backgroundImage)
        {
            foreach (Form form in Application.OpenForms)
            {
                SetBackgroundForForm(form, backgroundImage);
            }
        }

        // دالة لتعيين الخلفية لنموذج فردي
        private void SetBackgroundForForm(Form form, Image backgroundImage)
        {
            form.BackgroundImage = backgroundImage;
            form.BackgroundImageLayout = ImageLayout.Stretch; // ضبط تخطيط الخلفية ليكون استريتش
        }

        // دالة لاختيار صورة الخلفية
        public void ChooseBackgroundImage()
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Title = "اختر صورة الخلفية";
                openFileDialog.Filter = "Images|*.bmp;*.jpg;*.jpeg;*.png;*.gif";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    Image backgroundImage = Image.FromFile(openFileDialog.FileName);
                    SetBackgroundImage(backgroundImage);
                }
            }
        }

        internal void SetBackgroundForForm(الارصدة_الافتتاحية الارصدة_الافتتاحية, Image backgroundImage)
        {
            throw new NotImplementedException();
        }

        internal void SetBackgroundForForm(اظافة_الاصناف اظافة_الاصناف, Image backgroundImage)
        {
            throw new NotImplementedException();
        }
    }


}
