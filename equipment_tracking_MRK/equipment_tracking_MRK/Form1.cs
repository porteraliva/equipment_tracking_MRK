using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Data.OleDb;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Учёт_оборудования_МРК
{
    public partial class Form1 : Form
    {

        static string connectString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source =Пользователи.mdb;";
        static OleDbConnection myConnection;

        public Form1()
        {
            InitializeComponent();
            pictureBox1.Image = Image.FromFile("Замокзакрытый.png");
            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            pictureBox2.Image = Image.FromFile("зачёркнутыйглаз.png");
            pictureBox2.SizeMode = PictureBoxSizeMode.StretchImage;
            textBox2.UseSystemPasswordChar = true;

            myConnection = new OleDbConnection(connectString);
            myConnection.Open();
        }


        public string name;
        public string surname;
        public string fathername;
        public string access;
        async private void button1_Click(object sender, EventArgs e)
        {
            string password = "'"+textBox2.Text+ "'";
            string login = "'" + textBox1.Text + "'";
            string zapros = "SELECT Имя,Фамилия,Отчество,[Уровень доступа] FROM Пользователи WHERE Пароль = "+password +" AND Логин =" + login + ";";
            OleDbCommand comand = new OleDbCommand(zapros,myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            if (reader.Read())
            {
                name = reader[0].ToString();
                surname = reader[1].ToString();
                fathername = reader[2].ToString();
                access = reader[3].ToString();
                pictureBox1.Image = Image.FromFile("ЗамокОткрытый.png");
                await Task.Delay(500);
                myConnection.Close();
                Hide();
                Form2 a = new Form2(name, surname, fathername, access);
                a.ShowDialog();
                Close();
            }
            else
            {
                MessageBox.Show("Неверный пароль или логин", "Ошибка авторизации", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            myConnection.Close();
        }
        
        public bool click = true;
        private void pictureBox2_Click(object sender, EventArgs e)
        {
            if (click)
            {
                pictureBox2.Image = Image.FromFile("глаз.png");
                textBox2.UseSystemPasswordChar = false;
                click = false;
            }
            else
            {
                pictureBox2.Image = Image.FromFile("зачёркнутыйглаз.png");
                textBox2.UseSystemPasswordChar = true;
                click = true;
            }
            
        }
    }
}
