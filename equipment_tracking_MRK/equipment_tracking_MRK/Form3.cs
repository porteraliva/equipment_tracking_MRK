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

namespace Учёт_оборудования_МРК
{
    public partial class Form3 : Form
    {
        public OleDbConnection myConnection;
        string opt;
        int id;
        public Form3(OleDbConnection connect,int iq, string option)
        {
            InitializeComponent();
            id = iq;
            myConnection = connect;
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
            if (opt == "Добавление компьютера")
            {
                this.Text = opt;
                button1.Text = "Создать";
            }
            if (opt.Contains("Изменение записи : "))
            {
                this.Text = opt;
                button1.Text = "Изменить";
                textBox9.ReadOnly = true;
                string query1 = "SELECT * FROM Компьютер WHERE ID = " + id;
                OleDbCommand comand1 = new OleDbCommand(query1, myConnection);
                OleDbDataReader reader1 = comand1.ExecuteReader();
                while (reader1.Read())
                {
                    textBox9.Text = reader1[0].ToString();
                    textBox8.Text = reader1[1].ToString();
                    textBox7.Text = reader1[2].ToString();
                    textBox2.Text = reader1[3].ToString();
                    textBox3.Text = reader1[4].ToString();
                    textBox4.Text = reader1[5].ToString();
                    textBox6.Text = reader1[6].ToString();
                    textBox5.Text = reader1[7].ToString();
                    textBox1.Text = reader1[8].ToString();
                    comboBox1.Text = reader1[9].ToString();
                }
                reader1.Close();
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (opt == "Добавление компьютера")
                {
                    int ID = Convert.ToInt32(textBox9.Text);
                    string query = "SELECT * FROM Компьютер WHERE ID =" + ID;
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    OleDbDataReader reader = comand.ExecuteReader();
                    int kol = 0;
                    while (reader.Read())
                    {
                        kol++;
                    }
                    reader.Close();
                    if (kol > 0)
                    {
                        textBox9.BackColor = Color.Red;
                        MessageBox.Show("Данный ID занят!", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    if (textBox1.Text == "" || textBox2.Text == "" || textBox3.Text == "" || textBox4.Text == "" || textBox5.Text == "" || textBox6.Text == "" || textBox7.Text == "" || textBox8.Text == "" || textBox9.Text == "" || comboBox1.Text == "")
                    {
                        MessageBox.Show("Не все поля заполнены", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    query = "INSERT INTO Компьютер(ID, [Инвентарный номер],[Заводской номер],[Блок питания],[Материнская плата],Процессор,Видеокарта,[Жёсткий диск],ОЗУ,[Номер кабинета]) VALUES (" + Convert.ToInt32(textBox9.Text) + "," + Convert.ToInt32(textBox8.Text) + "," + Convert.ToInt32(textBox7.Text) + ",'" + textBox2.Text + "','" + textBox3.Text + "','" + textBox4.Text + "','" + textBox6.Text + "','" + textBox5.Text + "','" + textBox1.Text + "'," + Convert.ToInt32(comboBox1.Text) + ")";
                    comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    clear();
                    this.Close();
                }
                if (opt.Contains("Изменение записи : "))
                {
                    if (textBox2.Text == "" || textBox3.Text == "" || textBox4.Text == "" || textBox5.Text == "" || textBox6.Text == "" || textBox7.Text == "" || textBox8.Text == "" || textBox9.Text == "" || comboBox1.Text == "")
                    {
                        MessageBox.Show("Не все поля заполнены", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    string query = "UPDATE Компьютер SET ID ="+ Convert.ToInt32(textBox9.Text) + ", [Инвентарный номер] =" + Convert.ToInt32(textBox8.Text) + ", [Заводской номер] ="+ Convert.ToInt32(textBox7.Text) + ", [Блок питания] ='"+ textBox2.Text + "', [Материнская плата] ='"+ textBox3.Text + "', Процессор ='"+ textBox4.Text + "', Видеокарта ='"+ textBox6.Text + "', [Жёсткий диск] ='"+ textBox5.Text + "', ОЗУ ='"+ textBox1.Text + "', [Номер кабинета] ="+ Convert.ToInt32(comboBox1.Text) + " WHERE ID = "+id;
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    clear();
                    this.Close();
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            
        }

        public void clear()
        {
            textBox1.Text = "";
            textBox2.Text = "";
            textBox3.Text = "";
            textBox4.Text = "";
            textBox5.Text = "";
            textBox6.Text = "";
            textBox7.Text = "";
            textBox8.Text = "";
            textBox9.Text = "";
            comboBox1.Text = "";
        }
        private void button2_Click(object sender, EventArgs e)
        {
            clear();
            this.Close();
        }

        private void textBox9_Click(object sender, EventArgs e)
        {
            textBox9.BackColor = Color.White;
        }

    }
}
