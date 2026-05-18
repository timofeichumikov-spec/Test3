using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace IDZ
{
    public partial class Rab : Form
    {
        public SqlConnection Connection;
        List<ComboBox> PO = new List<ComboBox>();
        List<TextBox> CountPO = new List<TextBox>();
        List<ComboBox> Licens = new List<ComboBox>();
        List<ComboBox> Vibor = new List<ComboBox>();
        List<TextBox> Spisanie = new List<TextBox>();
        public Rab()
        {
            InitializeComponent();
        }

        private void Rab_Load(object sender, EventArgs e) // Заполнение tableLayoutPanel1 комбобоксами с оборудование под списание/продление
        {
            SqlDataAdapter command = new SqlDataAdapter("Select Заявка.ID_Заявки, Заявка.Дата_заявки, Оборудование.Срок_службы, Оборудование.Название_О, Оборудование.ID_Оборудования, Перечень_оборудования.ID_Перечня\r\nfrom Перечень_оборудования join Заявка on Перечень_оборудования.ID_заявки = Заявка.ID_Заявки,\r\nПеречень_оборудования as ПО join Оборудование on ПО.ID_оборудования = Оборудование.ID_Оборудования\r\nwhere ПО.ID_Перечня =  Перечень_оборудования.ID_Перечня and Оборудование.Вид_лицензии = 'лицензия'", Connection);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);
            
            tableLayoutPanel1.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                ComboBox comboBox = new ComboBox();
                ComboBox comboBox2 = new ComboBox();
                Licens.Add(comboBox);
                Vibor.Add(comboBox2);

                DateTime zac = DateTime.Parse(ds.Rows[i]["Дата_заявки"].ToString().Replace(',', '.'));
                DateTime sroc = DateTime.Parse(ds.Rows[i]["Дата_заявки"].ToString().Replace(',', '.')).AddMonths(Convert.ToInt32(ds.Rows[i]["Срок_службы"].ToString()));
                if(DateTime.Now.AddMonths(4) > sroc)
                {
                    comboBox.Items.Add(ds.Rows[i]["Название_О"].ToString() + $" номер ↔{ds.Rows[i]["ID_Заявки"]}↔{ds.Rows[i]["ID_Оборудования"]}↔{ds.Rows[i]["ID_Перечня"]}"); ;
                    comboBox2.Items.Add("Продлить");
                    comboBox2.Items.Add("Списать");

                    
                    tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
                    tableLayoutPanel1.Controls.Add(comboBox);
                    tableLayoutPanel1.Controls.Add(comboBox2);
                }
            }

        }

        private void comboBox1_DropDown(object sender, EventArgs e) // заполнение отделов
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT Название FROM Отделы", Connection);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox1.Items.Add(ds.Rows[i]["Название"]);
            }

        }
        private void button1_Click(object sender, EventArgs e) // создание заявок
        {
            SqlDataAdapter com = new SqlDataAdapter("SELECT ID_Заявки FROM Заявки", Connection);
            System.Data.DataTable ds = new System.Data.DataTable();
            com.Fill(ds);

            int id = 5;
            if(comboBox1.SelectedIndex != -1) id = comboBox1.SelectedIndex;

            SqlCommand command = new SqlCommand($"INSERT INTO Заявка (ID_Заявки, Дата_заявки, ID_отдела) VALUES ('{ds.Rows.Count + 1}', '{DateTime.Now.ToShortDateString()}', '{id}')", Connection);
            command.ExecuteNonQuery();

            for (int i = 0; i < PO.Count; i++)
            {
                if (PO[i].SelectedIndex != -1 && CountPO[i].Text != "")
                {
                    SqlDataAdapter c = new SqlDataAdapter("SELECT ID_Перечня FROM Перечень_оборудования", Connection);
                    System.Data.DataTable ds1 = new System.Data.DataTable();
                    c.Fill(ds1);


                    SqlCommand comm = new SqlCommand($"INSERT INTO Перечень_оборудования (ID_Перечня, ID_оборудования, Количество, ID_заявки) VALUES ('{ds1.Rows.Count + 1}', '{PO[i].SelectedIndex}', '{CountPO[i].Text}', '{ds.Rows.Count + 1}')", Connection);
                    comm.ExecuteNonQuery();
                }
            }
        }
        private void button3_Click(object sender, EventArgs e) // добавление новых комбобоксов на tableLayoutPanel4
        {
            SqlDataAdapter command = new SqlDataAdapter("SELECT Название_О FROM Оборудование", Connection);
            System.Data.DataTable ds = new System.Data.DataTable();
            command.Fill(ds);
            ComboBox comboBox = new ComboBox();
            TextBox textBox = new TextBox();

            textBox.KeyPress += (object senderr, KeyPressEventArgs ee) => {
                if (!Char.IsDigit(ee.KeyChar) && ee.KeyChar != 8)
                    ee.Handled = true;
            };

            PO.Add(comboBox);
            CountPO.Add(textBox);

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                comboBox.Items.Add(ds.Rows[i]["Название_О"]);
            }

            tableLayoutPanel4.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);
            tableLayoutPanel4.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            tableLayoutPanel4.Controls.Add(comboBox);
            tableLayoutPanel4.Controls.Add(textBox);
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e) // Списание/продление оборудования
        {
            for (int i = 0;i < Vibor.Count;i++) 
            {
                if (Vibor[i].SelectedIndex != -1)
                {
                    string[] st = Licens[i].SelectedItem.ToString().Split('↔');
                    if (Vibor[i].SelectedIndex == 0)
                    {
                        SqlCommand cmd = new SqlCommand($"UPDATE Заявка SET Дата_заявки = '{DateTime.Now.ToShortDateString()}' where ID_Заявки = {st[1]}", Connection);
                        cmd.ExecuteNonQuery();
                    }
                    if (Vibor[i].SelectedIndex == 1)
                    {
                        SqlCommand cmd = new SqlCommand($"DELETE FROM Перечень_оборудования where ID_Перечня = {st[3]}", Connection);
                        cmd.ExecuteNonQuery();
                        SqlCommand cmd1 = new SqlCommand($"insert into Списаное (ID_оборудования, дата) values('{st[2]}','{DateTime.Now.ToShortDateString()}')", Connection);
                        cmd1.ExecuteNonQuery();
                    }
                }
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(tabControl1.SelectedIndex == 1)
            {
                SqlDataAdapter command = new SqlDataAdapter("Select distinct Оборудование.Название_О, Оборудование.ID_Оборудования\r\nFrom (Перечень_оборудования join Оборудование on Перечень_оборудования.ID_оборудования = Оборудование.ID_Оборудования) join Сертификат_оборудование ON Оборудование.ID_Оборудования = Сертификат_оборудование.ID_оборудования\r\nWHERE Дата__истечения <  Dateadd(MONTH, 4, GETDATE())", Connection);
                System.Data.DataTable ds = new System.Data.DataTable();
                command.Fill(ds);
                tableLayoutPanel2.RowStyles[0] = new RowStyle(SizeType.Absolute, 30);

                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    TextBox comboBox = new TextBox();
                    comboBox.ReadOnly = true;
                    comboBox.Dock = DockStyle.Fill;
                    Spisanie.Add(comboBox);

                    comboBox.Text = (ds.Rows[i]["Название_О"].ToString() + $" номер {ds.Rows[i]["ID_Оборудования"]}");
                    
                    tableLayoutPanel2.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
                    tableLayoutPanel2.Controls.Add(comboBox);
                }
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            for (int i = 0; i < Spisanie.Count; i++)
            {
                SqlCommand cmd = new SqlCommand($"DELETE FROM Перечень_оборудования where ID_оборудования = {Spisanie[i].Text.Last()}", Connection);
                cmd.ExecuteNonQuery();
            }
        }

       
        private void button5_Click_1(object sender, EventArgs e)
        {
            SqlDataAdapter command = new SqlDataAdapter("select SUM(Оборудование.Цена * Перечень_оборудования.Количество) as val, Sum(Перечень_оборудования.Количество * Оборудование.Стоимость_лицензии) as summ,Заявка.Дата_заявки\r\nfrom Перечень_оборудования join Оборудование on Перечень_оборудования.ID_оборудования = Оборудование.ID_Оборудования,\r\nПеречень_оборудования as po join Заявка on po.ID_заявки = Заявка.ID_Заявки\r\nwhere po.ID_Перечня = Перечень_оборудования.ID_Перечня\r\nGroup by Заявка.Дата_заявки\r\n", Connection);
            System.Data.DataTable ds = new System.Data.DataTable();
            
            command.Fill(ds);
            double summ = 0;
            

            for (int i = 0; i < ds.Rows.Count; i++)
            {
                chart1.Series[0].Points.Add(Convert.ToDouble(ds.Rows[i]["val"].ToString()));
                chart1.Series[0].Points[i].LegendText = ds.Rows[i]["Дата_заявки"].ToString().Split()[0].Split('.')[2];
                chart1.Series[0].Points[i].AxisLabel = ds.Rows[i]["val"].ToString();


                summ += Convert.ToDouble(ds.Rows[i]["summ"].ToString());
                chart2.Series[0].Points.Add(summ);
                chart2.Series[0].Points[i].AxisLabel = ds.Rows[i]["Дата_заявки"].ToString().Split()[0].Split('.')[2];
            }
            
        }
    }
}
