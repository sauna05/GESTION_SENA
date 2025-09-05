Imports System
Imports System.Data
Imports System.Data.SqlClient

Module conexion
    Public cnn As SqlConnection
    Public sql As String
    Public nombre As String
    Public cmd As SqlCommand
    Public reader As SqlDataReader
    Public da As SqlClient.SqlDataAdapter
    Public cb As SqlClient.SqlCommandBuilder
    Public ds As DataSet
    Public Sub conectado()

        Try


            cnn = New SqlConnection
            'cnn.ConnectionString = ("data source= 127.0.0.1; initial catalog=Academic2015; integrated security=true")
            'cnn.ConnectionString = ("data source= LAPTOP-AN4HNJ4L; initial catalog=Academicsoft2019; user id = katherine; password = 123456789")
            'cnn.ConnectionString = ("data source= FONDFPCAA7F007; initial catalog=Academicsoft2019; user id = Administrador; password = 123456789")
            'cnn.ConnectionString = ("data source= 10.100.179.142; initial catalog=Academicsoft2015; user id = javier_carrillo; password = 17959076")
            cnn.ConnectionString = ("data source= 10.4.50.100; initial catalog=acceso; user id =jaider; password = 17959076")

            cnn.Open()

        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try




    End Sub

    Public Sub cerrar_conexion()
        cnn.Close()
        ' Form1.Timer1.Enabled = True
    End Sub

    Public Sub LlenarDataGrids(DataGridView As DataGridView)

        conectado()
        Try
            da = New SqlClient.SqlDataAdapter(sql, cnn)
            cb = New SqlClient.SqlCommandBuilder(da)
            ds = New DataSet
            da.Fill(ds, "tabla")
            DataGridView.DataSource = ds
            DataGridView.DataMember = "tabla"
        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try

        cerrar_conexion()
    End Sub
    Public Sub llenarcombos(combo As ComboBox, display As String, value As String)


        conectado()
        Try

            da = New SqlDataAdapter(sql, cnn)
            cb = New SqlClient.SqlCommandBuilder(da)
            ds = New DataSet
            da.Fill(ds, "tabla")
            combo.DataSource = ds.Tables("tabla")
            combo.DisplayMember = display
            combo.ValueMember = value
        Catch ex As Exception
            MsgBox(ex.ToString)
        End Try
        cerrar_conexion()
    End Sub
End Module
