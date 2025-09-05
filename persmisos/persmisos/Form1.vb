
Imports System
Imports System.Data
Imports System.Data.SqlClient
Imports System.Data.OleDb
Public Class Form1

    

    Dim cedula As String
    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs)

    End Sub
    Private Sub Label1_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub txt_buscarinstructor_TextChanged(sender As Object, e As EventArgs) Handles txt_buscarinstructor.TextChanged
        If RadioButton8.Checked Then
            sql = "Select * from  usuarios where nombre LIKE '%" + txt_buscarinstructor.Text + "%'"
            conectado()
            LlenarDataGrids(Dtusuarios)
        End If
    End Sub

    Private Sub btn_buscar_instructor_Click(sender As Object, e As EventArgs) Handles btn_buscar_instructor.Click
        If RadioButton7.Checked Then
            sql = "Select * from  usuarios where identificacion = '" + txt_buscarinstructor.Text + "'"
            cedula = txt_buscarinstructor.Text
            conectado()
            LlenarDataGrids(Dtusuarios)
        End If
    End Sub




    Private Sub Button20_Click(sender As Object, e As EventArgs) Handles Button20.Click
        sql = "select * from usuarios where identificacion='" & txtcedula.Text & "'"
        conectado()
        cmd = New SqlCommand(sql, cnn)
        reader = cmd.ExecuteReader
        If txtcedula.Text = "" Or txtnombrefuncionario.Text = "" Or Cmbroles.Text = "" Then
            MessageBox.Show("Hay informacion obligatoria incompleta", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            reader.Close()
            GoTo salir
        End If

        If reader.Read Then
            MessageBox.Show("Ya existe un Instructor usuario con este documento", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            reader.Close()
            GoTo salir
        Else
            reader.Close()
            sql = "insert into  usuarios (identificacion, Nombre, telefono, rol, fecha_inicio,	Fecha_fin,	lunes,	martes,	miercoles,	jueves,	viernes,	sabado,	domingo) values ('" & txtcedula.Text & "', '" & txtnombrefuncionario.Text & "', '" & txttelefono.Text & "', '" & Cmbroles.Text & "', '" & Dtinicio.Value.Date & "', 	'" & Dtfin.Value.Date & "', '" & Chlunes.Checked & "',	'" & ChMartes.Checked & "',	'" & ChMiercoles.Checked & "',	'" & ChJueves.Checked & "',	'" & ChViernes.Checked & "',	'" & ChSabado.Checked & "',	'" & ChDomingo.Checked & "')"
            conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
            'MsgBox(sql)
            cmd = New SqlCommand(sql, cnn)
            cmd.ExecuteNonQuery()
            cerrar_conexion()
            MsgBox(" usuario Agregado con exito ")
            sql = "Select * from  usuarios"
            LlenarDataGrids(Dtusuarios)

        End If

salir:
    End Sub

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        sql = "Select * from  roles"
        llenarcombos(Cmbroles, "Rol", "id")
        sql = "Select * from  usuarios"
        LlenarDataGrids(Dtusuarios)
        LlenarDataGrids(dtpermisos)
        Dim dtCol = New DataGridViewCheckBoxColumn()
        dtCol.Name = "Seleccionar"
        dtpermisos.Columns.Insert(0, dtCol)
        Dim dtCol1 = New DataGridViewCheckBoxColumn()
        dtCol1.Name = "Seleccionar"
        Dtusuarios.Columns.Insert(0, dtCol1)
        sql = "select usuario, nombre, CONVERT(VARCHAR, MIN(hora), 108)  as 'Hora_menor',  CONVERT(VARCHAR, MAX(hora), 108) 'Hora_Mayor', CONVERT(VARCHAR, MAX(hora) - MIN(hora) , 108)as Permanencia    from registro join usuarios on usuario=identificacion where fecha = '" & dtfecha_filtro.Value & "' group by usuario, nombre"
        LlenarDataGrids(dtregistro)
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim mail, mail_copia As String
        If chnotificaciones.Checked Then
            If txtemail.Text = "" Then
                MsgBox("Si no tiene correo desactive el check de email")
                Exit Sub
            Else
                mail = txtemail.Text
            End If
        Else
            mail = "NULL"
        End If

        If txt_email_copia.Text = "" Then
            mail_copia = "NULL"
        Else
            mail_copia = txt_email_copia.Text
        End If


        sql = "select * from usuarios where identificacion='" & cedula & "'"
        conectado()
        cmd = New SqlCommand(sql, cnn)
        reader = cmd.ExecuteReader
        If txtcedula.Text = "" Or txtnombrefuncionario.Text = "" Or Cmbroles.Text = "" Then
            MessageBox.Show("Hay informacion obligatoria incompleta", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            reader.Close()
            GoTo salir
        End If


        If reader.Read Then
            sql = "update  usuarios set identificacion= '" & txtcedula.Text & "', Nombre= '" & txtnombrefuncionario.Text & "', telefono =  '" & txttelefono.Text & "', rol= '" & Cmbroles.Text & "', fecha_inicio=  '" & Dtinicio.Value & "',	Fecha_fin= '" & Dtfin.Value & "',	lunes= '" & Chlunes.Checked & "',	martes='" & ChMartes.Checked & "',	miercoles='" & ChMiercoles.Checked & "',	jueves='" & ChJueves.Checked & "',	viernes='" & ChViernes.Checked & "',	sabado='" & ChSabado.Checked & "',	domingo='" & ChDomingo.Checked & "', notificaciones= '" & chnotificaciones.Checked & "', email= '" & mail & "', mail_copia= '" & mail_copia & "' where identificacion='" & cedula & "'"

            conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
            cmd = New SqlCommand(sql, cnn)
            cmd.ExecuteNonQuery()
            cerrar_conexion()
            MsgBox(" ACTUALIZACION EXITOSA ")
            sql = "Select * from  usuarios"
            LlenarDataGrids(Dtusuarios)
        Else
            MessageBox.Show("No existe un usuario con este documento", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            reader.Close()
            GoTo salir
        End If

salir:
    End Sub

    Private Sub Dtusuarios_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles Dtusuarios.CellClick

        Dim FILA As Integer = Dtusuarios.CurrentRow.Index.ToString
        txtcedula.Text = Dtusuarios.Rows(FILA).Cells("IDENTIFICACION").Value.ToString()
        txtnombrefuncionario.Text = Dtusuarios.Rows(FILA).Cells("nombre").Value.ToString()
        txttelefono.Text = Dtusuarios.Rows(FILA).Cells("telefono").Value.ToString()
        Cmbroles.Text = Dtusuarios.Rows(FILA).Cells("rol").Value.ToString()
        Dtinicio.Value = Dtusuarios.Rows(FILA).Cells("fecha_inicio").Value.ToString()
        Dtfin.Value = Dtusuarios.Rows(FILA).Cells("fecha_fin").Value.ToString()
        Chlunes.Checked = Dtusuarios.Rows(FILA).Cells("lunes").Value.ToString()
        ChMartes.Checked = Dtusuarios.Rows(FILA).Cells("martes").Value.ToString()
        ChMiercoles.Checked = Dtusuarios.Rows(FILA).Cells("miercoles").Value.ToString()
        ChJueves.Checked = Dtusuarios.Rows(FILA).Cells("jueves").Value.ToString()
        ChViernes.Checked = Dtusuarios.Rows(FILA).Cells("viernes").Value.ToString()
        ChSabado.Checked = Dtusuarios.Rows(FILA).Cells("sabado").Value.ToString()
        ChDomingo.Checked = Dtusuarios.Rows(FILA).Cells("domingo").Value.ToString()
        cedula = Dtusuarios.Rows(FILA).Cells("IDENTIFICACION").Value.ToString()
        If IsDBNull(Dtusuarios.Rows(FILA).Cells("notificaciones").Value.ToString()) Then
            chnotificaciones.Checked = 0
        ElseIf Dtusuarios.Rows(FILA).Cells("notificaciones").Value.ToString() = "" Then
            chnotificaciones.Checked = 0
        Else
            chnotificaciones.Checked = Dtusuarios.Rows(FILA).Cells("notificaciones").Value.ToString()
        End If


        txt_email_copia.Text = Dtusuarios.Rows(FILA).Cells("mail_copia").Value.ToString()
        txtemail.Text = Dtusuarios.Rows(FILA).Cells("email").Value.ToString()
    End Sub



    Private Sub Dtusuarios_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles Dtusuarios.CellContentClick

    End Sub

    Private Sub Form1_SizeChanged(sender As Object, e As EventArgs) Handles Me.SizeChanged
        TabControl1.Width = Me.Width - 150
        TabControl1.Height = Me.Height - 150

        Dtusuarios.Width = Me.Width - 200
        Dtusuarios.Height = Me.Height - 300
        dtregistro.Width = Me.Width - Me.Width / 3
        dtregistro.Height = Me.Height - 700
        'dtregistro.Columns("nombre").Width = 500



    End Sub

    Private Sub dtregistro_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dtregistro.CellClick
        Dim FILA As Integer = dtregistro.CurrentRow.Index.ToString
        sql = "select usuario, nombre, fecha, CONVERT(VARCHAR, hora, 108) as hora, accion   from registro join usuarios on usuario=identificacion where fecha = '" & dtfecha_filtro.Value & "' and usuario= '" & dtregistro.Rows(FILA).Cells("usuario").Value.ToString() & "' order by hora asc"
        LlenarDataGrids(dtdetalle)
    End Sub

    Private Sub dtregistro_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles dtregistro.CellContentClick

    End Sub

    Private Sub TextBox1_TextChanged_1(sender As Object, e As EventArgs) Handles txtbuscarregistro.TextChanged
        If RadioButton2.Checked Then
            sql = "select usuario, nombre, CONVERT(VARCHAR, MIN(hora), 108)  as 'Hora_menor',  CONVERT(VARCHAR, MAX(hora), 108) 'Hora_Mayor', CONVERT(VARCHAR, MAX(hora) - MIN(hora) , 108)as Permanencia    from registro join usuarios on usuario=identificacion where fecha = '" & dtfecha_filtro.Value & "' and nombre  LIKE '%" + txtbuscarregistro.Text + "%' group by usuario, nombre"
            LlenarDataGrids(dtregistro)
            conectado()
            LlenarDataGrids(dtregistro)
        End If
    End Sub

    Private Sub dtfecha_filtro_ValueChanged(sender As Object, e As EventArgs) Handles dtfecha_filtro.ValueChanged
        Dim FILA As Integer = dtregistro.CurrentRow.Index.ToString
        sql = "select usuario, nombre, fecha, CONVERT(VARCHAR, hora, 108)  from registro join usuarios on usuario=identificacion where fecha = '" & dtfecha_filtro.Value & "' and usuario= '" & dtregistro.Rows(FILA).Cells("usuario").Value.ToString() & "'"
        LlenarDataGrids(dtdetalle)
        If RadioButton2.Checked Then
            sql = "select usuario, nombre, CONVERT(VARCHAR, MIN(hora), 108)  as 'Hora_menor',  CONVERT(VARCHAR, MAX(hora), 108) 'Hora_Mayor', CONVERT(VARCHAR, MAX(hora) - MIN(hora) , 108)as Permanencia    from registro join usuarios on usuario=identificacion where fecha = '" & dtfecha_filtro.Value & "' and nombre  LIKE '%" + txtbuscarregistro.Text + "%' group by usuario, nombre"
            LlenarDataGrids(dtregistro)
            conectado()
            LlenarDataGrids(dtregistro)
        End If
    End Sub


    Private Sub CheckBox1_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox1.CheckedChanged
        If CheckBox1.Checked Then
        Else
            Dim i As Integer

            For i = 0 To Dtusuarios.RowCount - 2
                cerrar_conexion()
                sql = "Select * from  registro where usuario= '" & Dtusuarios.Rows(i).Cells("identificacion").Value & "'  and fecha= '" & Now.Date.Date & "'"
                conectado()
                cmd = New SqlCommand(sql, cnn)
                reader = cmd.ExecuteReader
                If reader.Read Then
                    Dtusuarios.Rows(i).DefaultCellStyle.BackColor = Color.White
                Else
                    Dtusuarios.Rows(i).DefaultCellStyle.BackColor = Color.Red
                End If
            Next
        End If
    End Sub

    Private Sub RadioButton3_CheckedChanged(sender As Object, e As EventArgs)

    End Sub

    Private Sub chnotificaciones_CheckedChanged(sender As Object, e As EventArgs) Handles chnotificaciones.CheckedChanged

    End Sub

    Private Sub chnotificaciones_Click(sender As Object, e As EventArgs) Handles chnotificaciones.Click
        If chnotificaciones.Checked Then
            If txtemail.Text = "" Then
                MsgBox("Si no tiene correo desactive el check de email")
                Exit Sub
            End If
        End If
        sql = "update  usuarios set 	notificaciones= '" & chnotificaciones.Checked & "' where identificacion='" & txtcedula.Text & "'"
        conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
        cmd = New SqlCommand(sql, cnn)
        cmd.ExecuteNonQuery()
        cerrar_conexion()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        If RadioButton7.Checked Then
            sql = "Select * from  usuarios where identificacion = '" + TextBox1.Text + "'"
            conectado()
            LlenarDataGrids(dtpermisos)

        End If
    End Sub

    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        Dim FILA, agregados, borrados As Integer
        agregados = 0
        borrados = 0
        For FILA = 0 To dtpermisos.RowCount - 1
            ' MsgBox(dtpermisos.Rows(FILA).Cells("Seleccionar").Value.ToString)
            If dtpermisos.Rows(FILA).Cells("Seleccionar").Value Then
                Dim ced_permiso As String = dtpermisos.Rows(FILA).Cells("identificacion").Value.ToString
                sql = "insert into  permiso_dias values ('" & ced_permiso & "', '" & dtppermiso.Value & "')"
                conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
                ' MsgBox(sql)
                cmd = New SqlCommand(sql, cnn)
                cmd.ExecuteNonQuery()
                cerrar_conexion()
                ' MsgBox(" permiso Agregado con exito ")
                agregados += 1
            Else
                Dim ced_permiso As String = dtpermisos.Rows(FILA).Cells("identificacion").Value.ToString
                sql = "delete from  permiso_dias where usuario = '" & ced_permiso & "' and fecha= '" & dtppermiso.Value & "'"
                conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
                ' MsgBox(sql)
                cmd = New SqlCommand(sql, cnn)
                cmd.ExecuteNonQuery()
                cerrar_conexion()
                ' MsgBox(" permiso Agregado con exito ")
                borrados += 1
            End If

        Next
        MsgBox(" proceso finalizado con exito, agregados= " & agregados & ", Borrados= " & borrados)
    End Sub

    Private Sub TextBox1_TextChanged_2(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        If RadioButton8.Checked Then
            sql = "Select * from  usuarios where nombre LIKE '%" + TextBox1.Text + "%'"
            conectado()
            LlenarDataGrids(dtpermisos)
        End If
    End Sub

    Private Sub TabPage2_Click(sender As Object, e As EventArgs) Handles TabPage2.Click

    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        Dim FILA, agregados, borrados As Integer
        agregados = 0
        borrados = 0
        For FILA = 0 To Dtusuarios.RowCount - 1
            If dtpermisos.Rows(FILA).Cells("Seleccionar").Value Then
                Dim cedula_dird As String = Dtusuarios.Rows(FILA).Cells("IDENTIFICACION").Value.ToString()

                sql = "select * from usuarios where identificacion='" & cedula_dird & "'"
                conectado()
                cmd = New SqlCommand(sql, cnn)
                reader = cmd.ExecuteReader
                If reader.Read Then
                    sql = "update  usuarios set  fecha_inicio=  '" & Dtinicio.Value & "',	Fecha_fin= '" & Dtfin.Value & "',	lunes= '" & Chlunes.Checked & "',	martes='" & ChMartes.Checked & "',	miercoles='" & ChMiercoles.Checked & "',	jueves='" & ChJueves.Checked & "',	viernes='" & ChViernes.Checked & "',	sabado='" & ChSabado.Checked & "',	domingo='" & ChDomingo.Checked & "' where identificacion='" & cedula_dird & "'"
                    conectado() '***********************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************************
                    cmd = New SqlCommand(sql, cnn)
                    cmd.ExecuteNonQuery()
                    cerrar_conexion()
                    sql = "Select * from  usuarios"
                    LlenarDataGrids(Dtusuarios)
                    agregados += 1
                Else
                    MessageBox.Show("No existe un usuario con este documento", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    reader.Close()
                    GoTo salir
                End If
            End If



salir:
        Next
        MsgBox(" ACTUALIZACION EXITOSA modificados: " & agregados)

    End Sub

    'REGISTRAR POR EXCEL

    Private Sub btnExcel_Click(sender As Object, e As EventArgs) Handles btnExcel.Click
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Filter = "Archivos de Excel (*.xlsx)|*.xlsx|Todos los archivos (*.*)|*.*"

        If openFileDialog.ShowDialog() = DialogResult.OK Then
            Dim rutaArchivo As String = openFileDialog.FileName
            ImportarExcelABaseDeDatos(rutaArchivo)
        End If
    End Sub

    Private Sub ImportarExcelABaseDeDatos(rutaArchivo As String)
        Dim conexionExcel As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & rutaArchivo & ";Extended Properties='Excel 12.0 Xml;HDR=YES;'"
        Dim consulta As String = "SELECT * FROM [Hoja1$]"

        Try
            Using connExcel As New OleDbConnection(conexionExcel)
                connExcel.Open()
                Dim cmdExcel As New OleDbCommand(consulta, connExcel)
                Dim adaptador As New OleDbDataAdapter(cmdExcel)
                Dim dt As New DataTable()
                adaptador.Fill(dt)

                ' Mostrar los nombres de columnas para verificar
                For Each col As DataColumn In dt.Columns
                    Debug.WriteLine(col.ColumnName)
                Next

                Dim connSQL As New SqlConnection("Server=10.4.50.100;Database=acceso;User ID=jaider;Password=17959076;")
                connSQL.Open()

                For Each fila As DataRow In dt.Rows
                    Dim identificacion As String = fila("identificacion").ToString().Trim()

                    ' Verificar si la persona ya existe
                    Dim consultaExistencia As String = "SELECT COUNT(*) FROM usuarios WHERE identificacion = @identificacion"
                    Using cmdVerificar As New SqlCommand(consultaExistencia, connSQL)
                        cmdVerificar.Parameters.AddWithValue("@identificacion", identificacion)
                        Dim existe As Integer = Convert.ToInt32(cmdVerificar.ExecuteScalar())
                        If existe > 0 Then Continue For ' Si ya existe, omitir la inserción
                    End Using

                    ' Insertar nueva persona
                    Dim consultaInsert As String = "INSERT INTO usuarios (identificacion, Nombre, telefono, Rol, Ficha, Estado, fecha_inicio, fecha_fin, lunes, martes, miercoles, jueves, viernes, sabado, domingo, email, notificaciones, CC, mail_copia) VALUES (@identificacion, @Nombre, @telefono, @Rol, @Ficha, @Estado, @fecha_inicio, @fecha_fin, @lunes, @martes, @miercoles, @jueves, @viernes, @sabado, @domingo, @email, @notificaciones, @CC, @mail_copia)"

                    Using cmdInsert As New SqlCommand(consultaInsert, connSQL)
                        ' Verificar cada campo y asignar NULL si está vacío
                        cmdInsert.Parameters.AddWithValue("@identificacion", identificacion)
                        cmdInsert.Parameters.AddWithValue("@Nombre", If(IsDBNull(fila("Nombre")) OrElse String.IsNullOrWhiteSpace(fila("Nombre").ToString()), DBNull.Value, fila("Nombre").ToString()))
                        cmdInsert.Parameters.AddWithValue("@telefono", If(IsDBNull(fila("telefono")) OrElse String.IsNullOrWhiteSpace(fila("telefono").ToString()), DBNull.Value, fila("telefono").ToString()))
                        cmdInsert.Parameters.AddWithValue("@Rol", If(IsDBNull(fila("Rol")) OrElse String.IsNullOrWhiteSpace(fila("Rol").ToString()), DBNull.Value, fila("Rol").ToString()))
                        cmdInsert.Parameters.AddWithValue("@Ficha", If(IsDBNull(fila("Ficha")) OrElse String.IsNullOrWhiteSpace(fila("Ficha").ToString()), DBNull.Value, fila("Ficha").ToString()))
                        cmdInsert.Parameters.AddWithValue("@Estado", If(IsDBNull(fila("Estado")) OrElse String.IsNullOrWhiteSpace(fila("Estado").ToString()), DBNull.Value, fila("Estado").ToString()))
                        cmdInsert.Parameters.AddWithValue("@fecha_inicio", If(IsDBNull(fila("fecha_inicio")) OrElse String.IsNullOrWhiteSpace(fila("fecha_inicio").ToString()), DBNull.Value, fila("fecha_inicio").ToString()))
                        cmdInsert.Parameters.AddWithValue("@fecha_fin", If(IsDBNull(fila("fecha_fin")) OrElse String.IsNullOrWhiteSpace(fila("fecha_fin").ToString()), DBNull.Value, fila("fecha_fin").ToString()))
                        cmdInsert.Parameters.AddWithValue("@lunes", If(IsDBNull(fila("lunes")) OrElse String.IsNullOrWhiteSpace(fila("lunes").ToString()), DBNull.Value, Convert.ToInt32(fila("lunes"))))
                        cmdInsert.Parameters.AddWithValue("@martes", If(IsDBNull(fila("martes")) OrElse String.IsNullOrWhiteSpace(fila("martes").ToString()), DBNull.Value, Convert.ToInt32(fila("martes"))))
                        cmdInsert.Parameters.AddWithValue("@miercoles", If(IsDBNull(fila("miercoles")) OrElse String.IsNullOrWhiteSpace(fila("miercoles").ToString()), DBNull.Value, Convert.ToInt32(fila("miercoles"))))
                        cmdInsert.Parameters.AddWithValue("@jueves", If(IsDBNull(fila("jueves")) OrElse String.IsNullOrWhiteSpace(fila("jueves").ToString()), DBNull.Value, Convert.ToInt32(fila("jueves"))))
                        cmdInsert.Parameters.AddWithValue("@viernes", If(IsDBNull(fila("viernes")) OrElse String.IsNullOrWhiteSpace(fila("viernes").ToString()), DBNull.Value, Convert.ToInt32(fila("viernes"))))
                        cmdInsert.Parameters.AddWithValue("@sabado", If(IsDBNull(fila("sabado")) OrElse String.IsNullOrWhiteSpace(fila("sabado").ToString()), DBNull.Value, Convert.ToInt32(fila("sabado"))))
                        cmdInsert.Parameters.AddWithValue("@domingo", If(IsDBNull(fila("domingo")) OrElse String.IsNullOrWhiteSpace(fila("domingo").ToString()), DBNull.Value, Convert.ToInt32(fila("domingo"))))
                        cmdInsert.Parameters.AddWithValue("@email", If(IsDBNull(fila("email")) OrElse String.IsNullOrWhiteSpace(fila("email").ToString()), DBNull.Value, fila("email").ToString()))
                        cmdInsert.Parameters.AddWithValue("@notificaciones", If(IsDBNull(fila("notificaciones")) OrElse String.IsNullOrWhiteSpace(fila("notificaciones").ToString()), DBNull.Value, Convert.ToInt32(fila("notificaciones"))))
                        cmdInsert.Parameters.AddWithValue("@CC", If(IsDBNull(fila("CC")) OrElse String.IsNullOrWhiteSpace(fila("CC").ToString()), DBNull.Value, fila("CC").ToString()))
                        cmdInsert.Parameters.AddWithValue("@mail_copia", If(IsDBNull(fila("mail_copia")) OrElse String.IsNullOrWhiteSpace(fila("mail_copia").ToString()), DBNull.Value, fila("mail_copia").ToString()))

                        cmdInsert.ExecuteNonQuery()
                    End Using
                Next
            End Using

            MessageBox.Show("Importación completada correctamente. Se ignoraron registros duplicados.")

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub



End Class
