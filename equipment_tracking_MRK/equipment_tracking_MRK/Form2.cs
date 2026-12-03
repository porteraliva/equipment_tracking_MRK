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
using System.Data.SqlClient;

namespace Учёт_оборудования_МРК
{
    public partial class Form2 : Form
    {
        public string name;
        public string access;

        static string connectString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source =Оборудование.mdb;";
        static OleDbConnection myConnection = new OleDbConnection(connectString);


        public Form2(string n, string fur, string fath, string acc)
        {
            InitializeComponent();
            dataGridView1.ReadOnly = true;
            изменитьToolStripMenuItem.Enabled = false;
            dataGridView1.AllowUserToAddRows = false;
            dataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dataGridView1.MultiSelect = false;
            dataGridView1.AutoGenerateColumns = false;
            myConnection.Open();
            comp();
            if (acc == "U") 
            {
                access ="Пользователь";
            }
            else if (acc == "A")
            {
                access = "Администратор";
            }
            name = fur + " " + n[0] + "." + fath[0] + ". ";
            toolStripStatusLabel1.Text = "Вы зашли как ";
            toolStripStatusLabel2.ForeColor = Color.Red;
            toolStripStatusLabel2.Text = name;
            toolStripStatusLabel3.Text = " с уровнем доступа ";
            toolStripStatusLabel4.ForeColor = Color.Red;
            toolStripStatusLabel4.Text = access;
        }

        public void clear()
        {
            toolStripButton1.BackColor = Color.White;
            toolStripButton2.BackColor = Color.White;
            toolStripButton3.BackColor = Color.White;
            toolStripButton4.BackColor = Color.White;
            toolStripButton5.BackColor = Color.White;
            toolStripButton6.BackColor = Color.White;
        }
        public void comp()
        {
            clear();
            toolStripButton1.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 10;
            dataGridView1.Columns[0].HeaderText = "ID";
            dataGridView1.Columns[1].HeaderText = "Инвентарный номер";
            dataGridView1.Columns[2].HeaderText = "Заводской номер";
            dataGridView1.Columns[3].HeaderText = "Блок питания";
            dataGridView1.Columns[4].HeaderText = "Материнская плата";
            dataGridView1.Columns[5].HeaderText = "Процессор";
            dataGridView1.Columns[6].HeaderText = "Видеокарта";
            dataGridView1.Columns[7].HeaderText = "Жёсткий диск";
            dataGridView1.Columns[8].HeaderText = "ОЗУ";
            dataGridView1.Columns[9].HeaderText = "Номер кабинета";
            string query = "SELECT * FROM Компьютер ORDER BY ID";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            List<string[]> data = new List<string[]>();
            while (reader.Read())
            {
                data.Add(new string[10]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
                data[data.Count - 1][3] = reader[3].ToString();
                data[data.Count - 1][4] = reader[4].ToString();
                data[data.Count - 1][5] = reader[5].ToString();
                data[data.Count - 1][6] = reader[6].ToString();
                data[data.Count - 1][7] = reader[7].ToString();
                data[data.Count - 1][8] = reader[8].ToString();
                data[data.Count - 1][9] = reader[9].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        public void mon()
        {
            List<string[]> data = new List<string[]>();

            clear();
            toolStripButton2.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 7;
            dataGridView1.Columns[0].HeaderText = "ID";
            dataGridView1.Columns[1].HeaderText = "Инвентарный номер";
            dataGridView1.Columns[2].HeaderText = "Заводской номер";
            dataGridView1.Columns[3].HeaderText = "Название";
            dataGridView1.Columns[4].HeaderText = "Диагональ";
            dataGridView1.Columns[5].HeaderText = "Разрешение";
            dataGridView1.Columns[6].HeaderText = "ID компьютера";
            string query = "SELECT * FROM Монитор ORDER BY ID";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            
            while (reader.Read())
            {
                data.Add(new string[7]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
                data[data.Count - 1][3] = reader[3].ToString();
                data[data.Count - 1][4] = reader[4].ToString();
                data[data.Count - 1][5] = reader[5].ToString();
                data[data.Count - 1][6] = reader[6].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        public void prin()
        {
            clear();
            toolStripButton3.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 7;
            dataGridView1.Columns[0].HeaderText = "ID";
            dataGridView1.Columns[1].HeaderText = "Инвентарный номер";
            dataGridView1.Columns[2].HeaderText = "Заводской номер";
            dataGridView1.Columns[3].HeaderText = "Название";
            dataGridView1.Columns[4].HeaderText = "Технология печати";
            dataGridView1.Columns[5].HeaderText = "Цветность печати";
            dataGridView1.Columns[6].HeaderText = "ID компьютера"; 
            string query = "SELECT * FROM Принтеры ORDER BY ID";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            List<string[]> data = new List<string[]>();
            while (reader.Read())
            {
                data.Add(new string[7]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
                data[data.Count - 1][3] = reader[3].ToString();
                data[data.Count - 1][4] = reader[4].ToString();
                data[data.Count - 1][5] = reader[5].ToString();
                data[data.Count - 1][6] = reader[6].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        public void other()
        {
            clear();
            toolStripButton4.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 6;
            dataGridView1.Columns[0].HeaderText = "ID";
            dataGridView1.Columns[1].HeaderText = "Инвентарный номер";
            dataGridView1.Columns[2].HeaderText = "Заводской номер";
            dataGridView1.Columns[3].HeaderText = "Название";
            dataGridView1.Columns[4].HeaderText = "Типо устройства";
            dataGridView1.Columns[5].HeaderText = "Номер кабинета";
            string query = "SELECT * FROM [Другие устройства] ORDER BY ID";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            List<string[]> data = new List<string[]>();
            while (reader.Read())
            {
                data.Add(new string[6]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
                data[data.Count - 1][3] = reader[3].ToString();
                data[data.Count - 1][4] = reader[4].ToString();
                data[data.Count - 1][5] = reader[5].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        public void table()
        {
            clear();
            toolStripButton5.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 3;
            dataGridView1.Columns[0].HeaderText = "Название";
            dataGridView1.Columns[1].HeaderText = "Номер кабинета";
            dataGridView1.Columns[2].HeaderText = "Количество";
            string query = "SELECT * FROM Столы ORDER BY Название";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            List<string[]> data = new List<string[]>();
            while (reader.Read())
            {
                data.Add(new string[3]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        public void chaire()
        {
            clear();
            toolStripButton6.BackColor = Color.Orange;
            dataGridView1.ColumnCount = 3;
            dataGridView1.Columns[0].HeaderText = "Название";
            dataGridView1.Columns[1].HeaderText = "Номер кабинета";
            dataGridView1.Columns[2].HeaderText = "Количество";
            string query = "SELECT * FROM Стулья ORDER BY Название";
            OleDbCommand comand = new OleDbCommand(query, myConnection);
            OleDbDataReader reader = comand.ExecuteReader();
            List<string[]> data = new List<string[]>();
            while (reader.Read())
            {
                data.Add(new string[3]);
                data[data.Count - 1][0] = reader[0].ToString();
                data[data.Count - 1][1] = reader[1].ToString();
                data[data.Count - 1][2] = reader[2].ToString();
            }
            reader.Close();
            foreach (string[] i in data)
                dataGridView1.Rows.Add(i);
        }

        private void Form2_FormClosed(object sender, FormClosedEventArgs e)
        {
            
            myConnection.Close();
        }

        private void toolStripButton1_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Компьютер";
            dataGridView1.Rows.Clear();
            comp();
        }

        private void toolStripButton2_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Монитор";
            dataGridView1.Rows.Clear();
            mon();
        }

        private void toolStripButton3_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Принтеры";
            dataGridView1.Rows.Clear();
            prin();
        }

        private void toolStripButton4_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Другие устройства";
            dataGridView1.Rows.Clear();
            other();
        }

        private void toolStripButton5_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Столы";
            dataGridView1.Rows.Clear();
            table();
        }

        private void toolStripButton6_Click(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            vkladka = "Стулья";
            dataGridView1.Rows.Clear();
            chaire();
        }

        private void выходToolStripMenuItem_Click(object sender, EventArgs e)
        {
            myConnection.Close();
            this.Close();
        }

        public string vkladka = "Компьютер";
        private void удалитьToolStripMenuItem_Click(object sender, EventArgs e)
        {
            try
            {
                int index = dataGridView1.CurrentCell.RowIndex;
                if (vkladka != "Стулья" && vkladka != "Столы")
                {
                    int id = Convert.ToInt32(dataGridView1[0, index].Value);
                    string query = "DELETE FROM [" + vkladka + "] WHERE ID =" + id;
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    dataGridView1.Rows.RemoveAt(index);
                }
                else
                {
                    string name = Convert.ToString(dataGridView1[0, index].Value);
                    int number = Convert.ToInt32(dataGridView1[1, index].Value);
                    string query = "DELETE FROM [" + vkladka + "] WHERE Название = '" + name + "' AND [Номер кабинета] = " + number;
                    OleDbCommand comand = new OleDbCommand(query, myConnection);
                    comand.ExecuteNonQuery();
                    dataGridView1.Rows.RemoveAt(index);
                }
                
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message,"Ошибка");
            }
            
        }

        private void компьютерToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            int id = Convert.ToInt32(dataGridView1[0, index].Value);
            Form3 a3 = new Form3(myConnection, id, "Добавление компьютера");
            a3.ShowDialog();
        }

        private void Form2_Activated(object sender, EventArgs e)
        {
            изменитьToolStripMenuItem.Enabled = false;
            switch (vkladka)
            {
                case "Компьютер":
                    dataGridView1.Rows.Clear();
                    comp();
                    break;
                case "Другие устройства":
                    dataGridView1.Rows.Clear();
                    other();
                    break;
                case "Монитор":
                    dataGridView1.Rows.Clear();
                    mon();
                    break;
                case "Принтеры":
                    dataGridView1.Rows.Clear();
                    prin();
                    break;
                case "Столы":
                    dataGridView1.Rows.Clear();
                    table();
                    break;
                case "Стулья":
                    dataGridView1.Rows.Clear();
                    chaire();
                    break;
            }
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (dataGridView1.RowCount == 0)
            {
                изменитьToolStripMenuItem.Enabled = false;
            }
            else
            {
                изменитьToolStripMenuItem.Enabled = true;
            }
                
            
        }

        private void изменитьToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            
            switch (vkladka)
            {
                case "Компьютер":
                    int id = Convert.ToInt32(dataGridView1[0, index].Value);
                    Form3 a3 = new Form3(myConnection, id, "Изменение записи : " + vkladka);
                    a3.ShowDialog();
                    break;
                case "Другие устройства":
                    id = Convert.ToInt32(dataGridView1[0, index].Value);
                    Form6 a6 = new Form6(myConnection, id, "Изменение записи : " + vkladka);
                    a6.ShowDialog();
                    break;
                case "Монитор":
                    id = Convert.ToInt32(dataGridView1[0, index].Value);
                    Form5 a5 = new Form5(myConnection, id, "Изменение записи : " + vkladka);
                    a5.ShowDialog();
                    break;
                case "Принтеры":
                    id = Convert.ToInt32(dataGridView1[0, index].Value);
                    Form4 a4 = new Form4(myConnection, id, "Изменение записи : " + vkladka);
                    a4.ShowDialog();
                    break;
                case "Столы":
                    string name = Convert.ToString(dataGridView1[0, index].Value);
                    int kol = Convert.ToInt32(dataGridView1[1, index].Value);
                    Form8 a8 = new Form8(myConnection, name, kol, "Изменение записи : " + vkladka);
                    a8.ShowDialog();
                    break;
                case "Стулья":
                    name = Convert.ToString(dataGridView1[0, index].Value);
                    kol = Convert.ToInt32(dataGridView1[1, index].Value);
                    Form7 a7 = new Form7(myConnection, name, kol, "Изменение записи : " + vkladka);
                    a7.ShowDialog();
                    break;
            }
            
        }

        private void мониторToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            int id = Convert.ToInt32(dataGridView1[0, index].Value);
            Form5 a5 = new Form5(myConnection, id, "Добавление мониторов");
            a5.ShowDialog();
        }

        private void принтерToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            int id = Convert.ToInt32(dataGridView1[0, index].Value);
            Form4 a4 = new Form4(myConnection, id, "Добавление принтера");
            a4.ShowDialog();
        }

        private void другоеУстройстваToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            int id = Convert.ToInt32(dataGridView1[0, index].Value);
            Form6 a6 = new Form6(myConnection, id, "Добавление других устройств");
            a6.ShowDialog();
        }

        private void стульяToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            string name = Convert.ToString(dataGridView1[0, index].Value);
            int kol = Convert.ToInt32(dataGridView1[1, index].Value);
            Form7 a7 = new Form7(myConnection,name, kol , "Добавление стульев");
            a7.ShowDialog();
        }

        private void столыToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = dataGridView1.CurrentCell.RowIndex;
            string name = Convert.ToString(dataGridView1[0, index].Value);
            int kol = Convert.ToInt32(dataGridView1[1, index].Value);
            Form8 a8 = new Form8(myConnection, name, kol, "Добавление столов");
            a8.ShowDialog();
        }
    }
}
