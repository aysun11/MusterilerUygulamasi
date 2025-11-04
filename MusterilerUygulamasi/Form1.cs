using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Net.Configuration;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MusterilerUygulamasi
{
    public partial class Form1 : Form
    {
        //   Data Source = DESKTOP - JMUED9G; Initial Catalog = musterilerDB; Integrated Security = True; Encrypt=False

        SqlConnection baglanti = new SqlConnection(@"Data Source=DESKTOP-JMUED9G;Initial Catalog=musterilerDB;Integrated Security=True;Encrypt=False");
        public Form1()
        {
            InitializeComponent();
        }
        void Listele()
        {

            baglanti.Open();
            string sorgu = "select * from Musteriler";
            // adapter ile verileri çektik
            SqlDataAdapter adapter = new SqlDataAdapter(sorgu, baglanti);
            // sanal toblo oluşturduk dataTable ile
            DataTable sanalTablo = new DataTable();
            adapter.Fill(sanalTablo); // fill doldur demek


            dgVeriler.DataSource = sanalTablo;


            baglanti.Close();
        }
        void temizle()
        {

            txtID.Clear();
            txtAd.Clear();
            txtSoyad.Clear();
            txtSehir.Clear();
            txtTelefon.Clear();
            txtTc.Clear();
            txtMeslek.Clear();
            rdBekar.Checked = false;
            rdEvli.Checked = false;
        }
        private void Form1_Load(object sender, EventArgs e)
        {
            string tarih = DateTime.Now.ToString("dd.MM.yyyy");
            string saat = DateTime.Now.ToString("HH:mm");
            lblTarih.Text = tarih;
            lblSaat.Text = saat;
            Listele();
        }

        private void dgVeriler_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            baglanti.Open();
            var id = dgVeriler.Rows[e.RowIndex].Cells[0].Value;

            string sorgu = "select * from Musteriler where id=@id";
            SqlDataAdapter adpter = new SqlDataAdapter(sorgu, baglanti);
            adpter.SelectCommand.Parameters.AddWithValue("@id", id);

            DataTable dt = new DataTable();
            adpter.Fill(dt);
            if (dt.Rows.Count > 0)
            {
                txtID.Text = dt.Rows[0]["id"].ToString();
                txtAd.Text = dt.Rows[0]["Ad"].ToString();
                txtSoyad.Text = dt.Rows[0]["Soyad"].ToString();
                txtSehir.Text = dt.Rows[0]["Sehir"].ToString();
                txtTelefon.Text = dt.Rows[0]["Telefon"].ToString();
                txtTc.Text = dt.Rows[0]["tc"].ToString();
                txtMeslek.Text = dt.Rows[0]["Meslek"].ToString();

                if (dt.Rows[0]["MedeniDurum"].ToString() == "True")
                {
                    rdEvli.Checked = true;
                }
                else
                {
                    rdBekar.Checked = true;
                }

            }



            baglanti.Close();

        }

        private void button5_Click(object sender, EventArgs e)
        {
            txtID.Clear();
            txtAd.Clear();
            txtSoyad.Clear();
            txtSehir.Clear();
            txtTelefon.Clear();
            txtTc.Clear();
            txtMeslek.Clear();
            rdBekar.Checked = false;
            rdEvli.Checked = false;
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            if (txtAd.Text != "" && txtSoyad.Text != "" && txtSehir.Text != "")
            {
              baglanti.Open();
                string ad = txtAd.Text;
                string soyad = txtSoyad.Text;
                string sehir = txtSehir.Text;
                string telefon = txtTelefon.Text;
                string tc = txtTc.Text;
                string meslek = txtMeslek.Text;
                bool durum = rdEvli.Checked;

                string sorgum = "insert into Musteriler (Ad, Soyad, Sehir, Telefon, Tc, MedeniDurum, Meslek) values(@Ad,@Soyad,@Sehir,@Telefon,@Tc,@MedeniDurum,@Meslek)";

                SqlCommand cmd = new SqlCommand(sorgum, baglanti);
                cmd.Parameters.AddWithValue("@Ad", ad);
                cmd.Parameters.AddWithValue("@Soyad", soyad);
                cmd.Parameters.AddWithValue("@Sehir", sehir);
                cmd.Parameters.AddWithValue("@Telefon", telefon);
                cmd.Parameters.AddWithValue("@Tc", tc);
                cmd.Parameters.AddWithValue("@MedeniDurum", durum);
                cmd.Parameters.AddWithValue("@Meslek", meslek);
                cmd.ExecuteNonQuery();// sorguyu çalıştır
                MessageBox.Show("Kayıt Başarıyla Eklendi.");


                baglanti.Close();
            }
            else
            {
                MessageBox.Show("tüm alanları doldrunuz");
            }
                Listele();



        }

        private void button2_Click(object sender, EventArgs e)
        {


            if (txtID.Text != "") {

            baglanti.Open();
                            
            string sorgu = "delete from Musteriler where id=@id";
            SqlCommand silSorgu = new SqlCommand(sorgu,baglanti);
            silSorgu.Parameters.AddWithValue("@id",txtID.Text);

            silSorgu.ExecuteNonQuery();

            baglanti.Close();
                MessageBox.Show("Kayıt başarı ile Silindi.");
            Listele();
            temizle();
            
            }
            else
            {
                MessageBox.Show("Listeden bir müşteri seçin");
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            Listele();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (txtID.Text != "")
            {
                baglanti.Open();

                string sorgu = "update Musteriler set Ad=@Ad,Soyad=@Soyad,Sehir=@Sehir,Telefon=@Telefon,Tc=@Tc,MedeniDurum=@MedeniDurum,Meslek=@Meslek where id=@id";

                string id = txtID.Text;
                string ad = txtAd.Text;
                string soyad = txtSoyad.Text;
                string sehir = txtSehir.Text;
                string telefon = txtTelefon.Text;
                string tc = txtTc.Text;
                bool durum = rdEvli.Checked;
                string meslek = txtMeslek.Text;
                SqlCommand cmd = new SqlCommand(sorgu, baglanti);
                cmd.Parameters.AddWithValue("@id", id);
                cmd.Parameters.AddWithValue("@Ad", ad);
                cmd.Parameters.AddWithValue("@Soyad", soyad);
                cmd.Parameters.AddWithValue("@Sehir", sehir);
                cmd.Parameters.AddWithValue("@Telefon", telefon);
                cmd.Parameters.AddWithValue("@Tc", tc);
                cmd.Parameters.AddWithValue("@MedeniDurum", durum);
                cmd.Parameters.AddWithValue("@Meslek", meslek);

                cmd.ExecuteNonQuery();
                baglanti.Close();
                MessageBox.Show("güncelleme başarıyla yapıldı");
                Listele();
            }
            else
            {
                MessageBox.Show("Listeden bir kayıt seçiniz");
            }



        }
    }
}
