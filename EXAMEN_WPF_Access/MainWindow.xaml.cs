using System;
using System.Data;
using System.Data.OleDb;
using System.Windows;

namespace EXAMEN_WPF_Access
{
    public partial class MainWindow : Window
    {
        string conexion = @"Provider=Microsoft.ACE.OLEDB.12.0;
        Data Source=|DataDirectory|\ExamenParcial.accdb;";

        OleDbConnection con;

        public MainWindow()
        {
            InitializeComponent();
            con = new OleDbConnection(conexion);
        }

        // MOSTRAR
        private void MostrarDatos()
        {
            try
            {
                con.Open();
                OleDbDataAdapter da = new OleDbDataAdapter("SELECT * FROM Proveedores", con);
                DataTable dt = new DataTable();
                da.Fill(dt);
                dataGrid.ItemsSource = dt.DefaultView;
                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void btnMostrar_Click(object sender, RoutedEventArgs e)
        {
            MostrarDatos();
        }

        // INSERTAR
        private void btnInsertar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                con.Open();
                string query = "INSERT INTO Proveedores (Nombre, CPost, Produc, Ubica) VALUES (?, ?, ?, ?)";
                OleDbCommand cmd = new OleDbCommand(query, con);

                cmd.Parameters.AddWithValue("@Nombre", txtNombre.Text);
                cmd.Parameters.AddWithValue("@CPost", txtCPost.Text);
                cmd.Parameters.AddWithValue("@Produc", txtProduc.Text);
                cmd.Parameters.AddWithValue("@Ubica", txtUbica.Text);

                cmd.ExecuteNonQuery();
                con.Close();

                MessageBox.Show("Insertado");
                MostrarDatos();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        // ELIMINAR
        private void btnEliminar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                con.Open();
                string query = "DELETE FROM Proveedores WHERE Nombre=?";
                OleDbCommand cmd = new OleDbCommand(query, con);

                cmd.Parameters.AddWithValue("@Nombre", txtNombre.Text);
                cmd.ExecuteNonQuery();

                con.Close();
                MessageBox.Show("Eliminado");
                MostrarDatos();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        // ACTUALIZAR
        private void btnActualizar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                con.Open();
                string query = "UPDATE Proveedores SET CPost=?, Produc=?, Ubica=? WHERE Nombre=?";
                OleDbCommand cmd = new OleDbCommand(query, con);

                cmd.Parameters.AddWithValue("@CPost", txtCPost.Text);
                cmd.Parameters.AddWithValue("@Produc", txtProduc.Text);
                cmd.Parameters.AddWithValue("@Ubica", txtUbica.Text);
                cmd.Parameters.AddWithValue("@Nombre", txtNombre.Text);

                cmd.ExecuteNonQuery();
                con.Close();

                MessageBox.Show("Actualizado");
                MostrarDatos();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        // SALIR
        private void btnSalir_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}