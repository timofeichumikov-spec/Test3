using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Net;
using System.Net.Mail;
using Microsoft.Office.Interop.Word;
using System.Diagnostics.Tracing;

namespace IDZ
{
    public partial class Form1 : Form
    {
        public SqlConnection sqlCon;
        List<ComboBox> TypesPO = new List<ComboBox>();
        List<ComboBox> TypesSer = new List<ComboBox>();
        List<TextBox> SerNumber = new List<TextBox>();
        List<ComboBox> TypesTechO = new List<ComboBox>();
        List<TextBox> TechNumO = new List<TextBox>();
        List<ComboBox> TypesTechARM = new List<ComboBox>();
        List<TextBox> TechNumARM = new List<TextBox>();
        List<ComboBox> InstallPO = new List<ComboBox>();

        public Form1()
        {
            InitializeComponent();
        }

       
        private void button1_Click_1(object sender, EventArgs e)
        {
            string ip = textBox1.Text, us = textBox2.Text, pas = textBox3.Text;
            string connString;

            if (textBox1.Text != "" && textBox2.Text == "sa" && Convert.ToString(textBox3.Text.GetHashCode()) == "sa1".GetHashCode().ToString())
            {
                connString = $"Data Source={ip}, 1433;Initial Catalog=IDZ;Persist Security Info=True;User ID={us};Password= {textBox3.Text};";
            }
            else { connString = $"Data Source= 192.168.101.213, 1433;Initial Catalog=IDZ;Persist Security Info=True;User ID=User1;Password=us1;";
                tabControl1.SelectTab(0);
                sqlCon = new SqlConnection(connString);
                sqlCon.Open();
                Rab rabstvo = new Rab();
                rabstvo.Connection = sqlCon;
                rabstvo.Show(); }
            sqlCon = new SqlConnection(connString);
            sqlCon.Open();
            if (sqlCon.State == ConnectionState.Open) { MessageBox.Show("Yes"); }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT Название_В FROM Виды_оборудования", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            ComboBox comboBox = new ComboBox();
            comboBox.Dock = DockStyle.Fill;
            TypesPO.Add(comboBox);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox.Items.Add(ds.Rows[i]["Название_В"]);
            }

            tableLayoutPanel2.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel2.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel2.Controls.Add(comboBox, 0, tableLayoutPanel2.RowCount - 1);

        }

        private void button3_Click(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT Название FROM Виды_сертификатов", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            ComboBox comboBox = new ComboBox();
            TypesSer.Add(comboBox);
            TextBox textBox = new TextBox();
            SerNumber.Add(textBox);

            for(int i = 0;i < ds.Rows.Count; i++)
            {
                comboBox.Items.Add(ds.Rows[i]["Название"]);
            }

            tableLayoutPanel4.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel4.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel4.Controls.Add(comboBox);
            tableLayoutPanel4.Controls.Add(textBox);

        }

        private void button4_Click(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT * FROM Тех_характеристики", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            ComboBox comboBox = new ComboBox();
            TypesTechO.Add(comboBox);
            TextBox textBox = new TextBox();
            TechNumO.Add(textBox);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox.Items.Add(ds.Rows[i]["Название_Х"]);
            }

            tableLayoutPanel6.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel6.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel6.Controls.Add(comboBox);
            tableLayoutPanel6.Controls.Add(textBox);
        }

        private void button5_Click(object sender, EventArgs e)
        {
            SqlDataAdapter c = new SqlDataAdapter("SELECT * FROM Оборудование", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            c.Fill(ds);

            SqlCommand command = new SqlCommand($"INSERT INTO Оборудование (ID_Оборудования, Название_О, Срок_службы, Цена, Вид_лицензии, Стоимость_лицензии) VALUES ('{ds.Rows.Count + 1}', '{textBox4.Text}', '{textBox5.Text}', '{textBox6.Text}', '{textBox7.Text}', {textBox8.Text})", sqlCon) ;
            command.ExecuteNonQuery();

            for (int i = 0; i < TypesSer.Count; i++)
            {
                if (TypesSer[i].SelectedIndex != -1 && SerNumber[i].Text != "")
                {
                    SqlCommand comm = new SqlCommand($"INSERT INTO Сертификат_оборудование (ID_видаСертификата, ID_оборудования, Номер) VALUES ('{TypesSer[i].SelectedIndex + 1}', '{ds.Rows.Count + 1}', '{SerNumber[i].Text}')", sqlCon);
                    comm.ExecuteNonQuery();
                }
            }

            for (int i = 0;i < TypesPO.Count; i++)
            {
                if (TypesPO[i].SelectedIndex != -1)
                {
                    SqlCommand comm = new SqlCommand($"INSERT INTO Оборудование_вид (ID_оборудования, ID_вида) VALUES ('{ds.Rows.Count + 1}', '{TypesPO[i].SelectedIndex + 1}')", sqlCon);
                    comm.ExecuteNonQuery();
                }
            }

            for (int i = 0; i < TypesTechO.Count; i++)
            {
                if (TypesTechO[i].SelectedIndex != -1 && TechNumO[i].Text != "")
                {
                    SqlCommand comm = new SqlCommand($"INSERT INTO Оборудование_характеристики (ID_оборудования, ID_характеристики, Численный_показатель) VALUES ('{ds.Rows.Count + 1}', '{TypesTechO[i].SelectedIndex + 1}', '{TechNumO[i].Text}')", sqlCon);
                    comm.ExecuteNonQuery();
                }
            }

            MessageBox.Show("готово");
        }

        private void tabPage3_Click(object sender, EventArgs e)
        {

        }

        private void button6_Click(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT * FROM Тех_характеристики", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            ComboBox comboBox = new ComboBox();
            TypesTechARM.Add(comboBox);
            TextBox textBox = new TextBox();
            TechNumARM.Add(textBox);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox.Items.Add(ds.Rows[i]["Название_Х"]);
            }

            tableLayoutPanel8.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel8.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel8.Controls.Add(comboBox);
            tableLayoutPanel8.Controls.Add(textBox);
        }

        private void button7_Click(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT Название_О, Оборудование.ID_Оборудования FROM Перечень_оборудования join Оборудование on Перечень_оборудования.ID_оборудования = Оборудование.ID_Оборудования", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            ComboBox combobox = new ComboBox();
            combobox.Dock = DockStyle.Fill;
            InstallPO.Add(combobox);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                combobox.Items.Add(ds.Rows[i]["Название_О"].ToString() + $" номер {ds.Rows[i]["ID_Оборудования"]}");
            }

            tableLayoutPanel10.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel10.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel10.Controls.Add(combobox, 0, tableLayoutPanel2.RowCount - 1);
        }

        private void comboBox1_DropDown(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT * from Сотрудники", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox1.Items.Add(ds.Rows[i]["фио"].ToString() + $" отдел номер {ds.Rows[i]["ID_отдела"]}") ;
            }
        }

        private void button8_Click(object sender, EventArgs e)
        {
            SqlDataAdapter c = new SqlDataAdapter("SELECT * FROM АРМ", sqlCon);
            System.Data.DataTable ds = new System.Data.DataTable();
            c.Fill(ds);

            SqlDataAdapter com = new SqlDataAdapter("SELECT * FROM Перечень_ПО", sqlCon);
            System.Data.DataTable ds1 = new System.Data.DataTable();
            com.Fill(ds1);

            SqlCommand command = new SqlCommand($"INSERT INTO АРМ (ID_АРМ, Название, ID_перчняПО, ID_сотрудника) VALUES ('{ds.Rows.Count + 1}', '{textBox9.Text}', '{ds1.Rows.Count + 1}', {comboBox1.SelectedIndex + 1})", sqlCon);
            command.ExecuteNonQuery();

            for (int i = 0; i < InstallPO.Count; i++)
            {
                if (InstallPO[i].SelectedIndex != -1)
                {
                    SqlCommand comm = new SqlCommand($"INSERT INTO Перечень_ПО (ID_оборудования, ID_арм) VALUES ('{InstallPO[i].SelectedItem.ToString().Last()}', '{ds.Rows.Count + 1}')", sqlCon);
                    comm.ExecuteNonQuery();
                }
            }

            for (int i = 0; i < TypesTechARM.Count; i++)
            {
                if (TypesTechARM[i].SelectedIndex != -1 && TechNumARM[i].Text != "")
                {
                    SqlCommand comm = new SqlCommand($"INSERT INTO АРМ_характеристики (ID_характеристики, ID_арм, Численные_характеристика) VALUES ('{TypesTechARM[i].SelectedIndex}', '{ds.Rows.Count + 1}', '{TechNumARM[i].Text}')", sqlCon);
                    comm.ExecuteNonQuery();
                }
            }

            MessageBox.Show("готово");
        }

     
        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if(checkBox1.Checked == true) { textBox3.UseSystemPasswordChar = false; }
            else { textBox3.UseSystemPasswordChar = true; }
        }

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if (!Char.IsDigit(e.KeyChar) && e.KeyChar != 8)
                    e.Handled = true;
            
        }

        private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!Char.IsDigit(e.KeyChar) && e.KeyChar != 8)
                e.Handled = true;
        }

        private void textBox8_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!Char.IsDigit(e.KeyChar) && e.KeyChar != 8)
                e.Handled = true;
        }
    }
}
