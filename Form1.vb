Imports MySql.Data.MySqlClient

Public Class Form1
    Dim connection As New MySqlConnection("Server=10.47.131.250;Database=db_milkteashop;Uid=root;Pwd=;")

    Private Sub ButtonLogIn_Click(sender As Object, e As EventArgs) Handles ButtonLogin.Click
        If TextBoxUserName.Text = "" Or TextBoxPassword.Text = "" Then
            MessageBox.Show("Enter your username and password.")
            Return
        End If

        Try
            connection.Open()

            Dim cmd As New MySqlCommand("SELECT * FROM tbl_users WHERE UserName = @user AND Password = @pass", connection)
            cmd.Parameters.AddWithValue("@user", TextBoxUserName.Text)
            cmd.Parameters.AddWithValue("@pass", TextBoxPassword.Text)

            Dim reader As MySqlDataReader = cmd.ExecuteReader

            If reader.Read Then
                Dim main As New Form2
                main.Show()
                Me.Hide()
            Else
                MessageBox.Show("Incorrect username or password.")
                TextBoxPassword.Clear()
            End If

            reader.Close()
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub
End Class
