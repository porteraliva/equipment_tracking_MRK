using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Runtime.InteropServices.WindowsRuntime;

namespace Учёт_оборудования_МРК
{
    public partial class Form7 : Form
    {
        public OleDbConnection myConnection;
        public string opt;
        public string name;
        public int number;

        public Form7(OleDbConnection connect, string nm, int num, string option)
        {
            InitializeComponent();
            myConnection = connect;
            name = nm;
            number = num;
            opt = option;
            comboBox1.Items.Clear();
            string query = "SELECT [Номер кабинета] FROM Кабинеты ORDER BY [Номер кабинета]";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            int shchet = 0;
            while (reader.Read())
            {
                comboBox1.Items.Add(reader[0].ToString());
                shchet++;
            }
            reader.Close();
            if (opt == "Добавление стульев")
            {
                this.Text = opt;
                button1.Text = "Создать";
            }
            if (opt.Contains("Изменение записи : "))
            {
                this.Text = opt;
                button1.Text = "Изменить";
                textBox9.ReadOnly = true;
                comboBox1.Enabled = false;
                string query1 = "SELECT * FROM Стулья WHERE Название = '"+name+ "' AND [Номер кабинета] = "+number+" ORDER BY Название";
                OleDbCommand comand1 = new OleDbCommand(query1, myConnection);
                OleDbDataReader reader1 = comand1.ExecuteReader();
                while (reader1.Read())
                {
                    textBox9.Text = reader1[0].ToString();
                    textBox8.Text = reader1[2].ToString();
                    comboBox1.Text = reader1[1].ToString();
                }
                reader1.Close();
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            clear();
            this.Close();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (opt == "Добавление стульев")
                {
                    if (comboBox1.Text == "" || textBox8.Text == "" || textBox9.Text == "")
                    {
                        MessageBox.Show("Не все поля заполнены", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    string query = "INSERT INTO Стулья(Название, [Номер кабинета],Количество) VALUES ('" + textBox9.Text + "'," + Convert.ToInt32(comboBox1.Text) + "," + Convert.ToInt32(textBox8.Text) + ")";
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    clear();
                    this.Close();
                }
                if (opt.Contains("Изменение записи : "))
                {
                    if (comboBox1.Text == ""  || textBox8.Text == "" || textBox9.Text == "")
                    {
                        MessageBox.Show("Не все поля заполнены", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    string query = "UPDATE Стулья SET Количество =" + Convert.ToInt32(textBox8.Text) + " WHERE Название ='"+name+ "' AND [Номер кабинета] = "+number;
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    clear();
                    this.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void clear()
        {
            comboBox1.Text = "";
            textBox8.Text = "";
            textBox9.Text = "";
        }
    }
}
