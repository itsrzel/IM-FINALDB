Imports MySql.Data.MySqlClient

Public Class Form2
    Dim connection As New MySqlConnection("Server=10.47.131.250;Database=db_milkteashop;Uid=root;Pwd=;")
    Dim cart As New DataTable

    Private Function P(name As String, value As Object) As MySqlParameter
        Return New MySqlParameter(name, value)
    End Function

    Private Function GetTable(query As String, ParamArray values() As MySqlParameter) As DataTable
        Dim table As New DataTable
        Try
            Dim adapter As New MySqlDataAdapter(query, connection)
            adapter.SelectCommand.Parameters.AddRange(values)
            adapter.Fill(table)
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
        Return table
    End Function

    Private Function RunQuery(query As String, ParamArray values() As MySqlParameter) As Boolean
        Try
            connection.Open()
            Dim cmd As New MySqlCommand(query, connection)
            cmd.Parameters.AddRange(values)
            cmd.ExecuteNonQuery()
            Return True
        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
            Return False
        Finally
            connection.Close()
        End Try
    End Function

    Private Sub SetupGrid(grid As DataGridView)
        grid.ReadOnly = True
        grid.AllowUserToAddRows = False
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        grid.RowHeadersVisible = False
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
    End Sub

    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        cart.Columns.Add("FlavorID", GetType(Integer))
        cart.Columns.Add("Flavor", GetType(String))
        cart.Columns.Add("Size", GetType(String))
        cart.Columns.Add("Quantity", GetType(Integer))
        cart.Columns.Add("Price", GetType(Decimal))
        cart.Columns.Add("Subtotal", GetType(Decimal))

        DataGridViewOrders.DataSource = cart
        SetupGrid(DataGridViewOrders)
        If DataGridViewOrders.Columns.Count > 0 Then DataGridViewOrders.Columns(0).Visible = False

        ComboBoxSize.Items.Clear()
        ComboBoxSize.Items.AddRange(New String() {"Small", "Medium", "Large"})
        ComboBoxSize.DropDownStyle = ComboBoxStyle.DropDownList
        ComboBoxSize.SelectedIndex = 0

        LoadFlavors()
        LoadProducts()
        LoadInventory()

        DateTimePickerFrom.Value = New Date(Date.Today.Year, Date.Today.Month, 1)
        DateTimePickerTo.Value = Date.Today
        LoadSales()
    End Sub

    Private Sub LoadFlavors()
        ComboBoxFlavor.DisplayMember = "Flavor"
        ComboBoxFlavor.ValueMember = "FlavorID"
        ComboBoxFlavor.DataSource = GetTable("SELECT FlavorID, Flavor FROM tbl_products WHERE Availability = 'Available' ORDER BY Flavor")
        ComboBoxFlavor.DropDownStyle = ComboBoxStyle.DropDownList
    End Sub

    Private Sub Add_to_Cart_Click(sender As Object, e As EventArgs) Handles Add_to_Cart.Click
        If ComboBoxFlavor.SelectedValue Is Nothing Or NumericQty.Value < 1 Then
            MessageBox.Show("Choose a flavor and enter the quantity.")
            Return
        End If

        Dim size As String = ComboBoxSize.Text
        Dim table = GetTable("SELECT Price" & size & " FROM tbl_products WHERE FlavorID = @id", P("@id", ComboBoxFlavor.SelectedValue))
        If table.Rows.Count = 0 OrElse IsDBNull(table.Rows(0)(0)) Then
            MessageBox.Show("Price not found.")
            Return
        End If

        Dim price As Decimal = CDec(table.Rows(0)(0))
        Dim qty As Integer = CInt(NumericQty.Value)
        cart.Rows.Add(ComboBoxFlavor.SelectedValue, ComboBoxFlavor.Text, size, qty, price, price * qty)
        NumericQty.Value = 0
        ComputeTotal()
    End Sub

    Private Function CartTotal() As Decimal
        Dim sum As Decimal = 0
        For Each r As DataRow In cart.Rows
            sum += CDec(r("Subtotal"))
        Next
        Return sum
    End Function

    Private Sub ComputeTotal()
        Total.Text = CartTotal().ToString("N2")
        Change.Text = Math.Max(0D, CDec(Val(TextBoxPayment.Text)) - CartTotal()).ToString("N2")
    End Sub

    Private Sub TextBoxPayment_TextChanged(sender As Object, e As EventArgs) Handles TextBoxPayment.TextChanged
        ComputeTotal()
    End Sub

    Private Sub ResetOrder()
        cart.Rows.Clear()
        TextBoxPayment.Clear()
        NumericQty.Value = 0
        ComputeTotal()
    End Sub

    Private Sub Clear_Cart_Click(sender As Object, e As EventArgs) Handles Clear_Cart.Click
        ResetOrder()
    End Sub

    Private Sub Remove_from_Cart_Click(sender As Object, e As EventArgs) Handles Remove_from_Cart.Click
        If DataGridViewOrders.CurrentRow Is Nothing Then
            MessageBox.Show("Select an item in the cart first.")
            Return
        End If
        DataGridViewOrders.Rows.Remove(DataGridViewOrders.CurrentRow)
        ComputeTotal()
    End Sub


    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim totalAmt As Decimal = CartTotal()
        Dim payment As Decimal = CDec(Val(TextBoxPayment.Text))

        If cart.Rows.Count = 0 Then
            MessageBox.Show("The cart is empty.")
            Return
        End If
        If payment < totalAmt Then
            MessageBox.Show("Payment is not enough.")
            Return
        End If

        Dim tran As MySqlTransaction = Nothing
        Try
            connection.Open()
            tran = connection.BeginTransaction()

            Dim cmd As New MySqlCommand("INSERT INTO tbl_orders (TotalAmount, Payment, ChangeAmount) VALUES (@total, @pay, @change)", connection, tran)
            cmd.Parameters.AddWithValue("@total", totalAmt)
            cmd.Parameters.AddWithValue("@pay", payment)
            cmd.Parameters.AddWithValue("@change", payment - totalAmt)
            cmd.ExecuteNonQuery()
            Dim orderId As Long = cmd.LastInsertedId

            For Each r As DataRow In cart.Rows
                Dim detail As New MySqlCommand("INSERT INTO tbl_orderdetails (OrderID, FlavorID, Size, Quantity, UnitPrice, Subtotal) VALUES (@oid, @fid, @size, @qty, @price, @sub)", connection, tran)
                detail.Parameters.AddWithValue("@oid", orderId)
                detail.Parameters.AddWithValue("@fid", r("FlavorID"))
                detail.Parameters.AddWithValue("@size", r("Size"))
                detail.Parameters.AddWithValue("@qty", r("Quantity"))
                detail.Parameters.AddWithValue("@price", r("Price"))
                detail.Parameters.AddWithValue("@sub", r("Subtotal"))
                detail.ExecuteNonQuery()

                Dim sale As New MySqlCommand("INSERT INTO tbl_sales (SaleDate, FlavorID, Size, Quantity, TotalPrice) VALUES (CURDATE(), @fid, @size, @qty, @sub)", connection, tran)
                sale.Parameters.AddWithValue("@fid", r("FlavorID"))
                sale.Parameters.AddWithValue("@size", r("Size"))
                sale.Parameters.AddWithValue("@qty", r("Quantity"))
                sale.Parameters.AddWithValue("@sub", r("Subtotal"))
                sale.ExecuteNonQuery()

            Next


            Dim queries() As String = {"INSERT IGNORE INTO tbl_date SELECT DATE_FORMAT(OrderDate, '%Y%m%d'), DATE(OrderDate), DAY(OrderDate), MONTH(OrderDate), MONTHNAME(OrderDate), QUARTER(OrderDate), YEAR(OrderDate) FROM tbl_orders WHERE OrderID = @oid", "INSERT IGNORE INTO tbl_flavor (FlavorID, Flavor) SELECT FlavorID, Flavor FROM tbl_products", "INSERT IGNORE INTO tbl_size (SizeName) VALUES ('Small'), ('Medium'), ('Large')", "INSERT INTO tbl_salesreport (OrderDetailID, OrderID, DateKey, FlavorKey, SizeKey, Quantity, UnitPrice, SalesAmount) SELECT d.OrderDetailID, o.OrderID, DATE_FORMAT(o.OrderDate, '%Y%m%d'), f.FlavorKey, s.SizeKey, d.Quantity, d.UnitPrice, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID JOIN tbl_flavor f ON f.FlavorID = d.FlavorID JOIN tbl_size s ON s.SizeName = d.Size WHERE o.OrderID = @oid"
            }
            For Each q As String In queries
                Dim report As New MySqlCommand(q, connection, tran)
                report.Parameters.AddWithValue("@oid", orderId)
                report.ExecuteNonQuery()
            Next

            tran.Commit()
            MessageBox.Show("Order #" & orderId & " saved. Change: " & (payment - totalAmt).ToString("N2"))
        Catch ex As Exception
            If tran IsNot Nothing Then tran.Rollback()
            MessageBox.Show("Error saving order: " & ex.Message)
            Return
        Finally
            connection.Close()
        End Try

        ResetOrder()
        LoadSales()
    End Sub

    Private Sub LoadProducts()
        Dim table = GetTable("SELECT * FROM tbl_products ORDER BY FlavorID")
        DataGridViewProducts.DataSource = table
        SetupGrid(DataGridViewProducts)

        FlavorID.Items.Clear()
        For Each r As DataRow In table.Rows
            FlavorID.Items.Add(r("FlavorID").ToString())
        Next
    End Sub

    Private Sub ClearProduct()
        FlavorID.SelectedIndex = -1
        FlavorID.Text = ""
        Flavor.Clear()
        Small.Clear()
        Medium.Clear()
        Large.Clear()
        Availability.Clear()
        Flavor.Focus()
    End Sub

    Private Sub RefreshProducts()
        ClearProduct()
        LoadProducts()
        LoadFlavors()
    End Sub

    Private Sub ShowProduct(r As DataRow)
        FlavorID.Text = r("FlavorID").ToString()
        Flavor.Text = r("Flavor").ToString()
        Small.Text = r("PriceSmall").ToString()
        Medium.Text = r("PriceMedium").ToString()
        Large.Text = r("PriceLarge").ToString()
        Availability.Text = r("Availability").ToString()
    End Sub

    Private Sub DataGridViewProducts_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewProducts.CellClick
        If e.RowIndex < 0 Then Return
        ShowProduct(DirectCast(DataGridViewProducts.Rows(e.RowIndex).DataBoundItem, DataRowView).Row)
    End Sub

    Private Sub ButtonNew_Click(sender As Object, e As EventArgs) Handles ButtonNew.Click
        FlavorID.Text = ""
        Flavor.Text = ""
        Small.Text = ""
        Medium.Text = ""
        Large.Text = ""
        Availability.Text = "Available"
        Flavor.Focus()
    End Sub

    Private Sub ButtonClear_Click(sender As Object, e As EventArgs) Handles ButtonClear.Click
        FlavorID.Text = ""
        Flavor.Clear()
        Small.Clear()
        Medium.Clear()
        Large.Clear()
        Availability.Clear()
        Flavor.Focus()
    End Sub

    Private Sub ButtonSearch_Click(sender As Object, e As EventArgs) Handles ButtonSearch.Click
        If FlavorID.Text = "" And Flavor.Text = "" Then
            MessageBox.Show("Type a Flavor ID or flavor to search.")
            Return
        End If

        Dim table = GetTable("SELECT * FROM tbl_products WHERE (@id = '' OR FlavorID = @id) AND Flavor LIKE @flavor",
                             P("@id", FlavorID.Text), P("@flavor", "%" & Flavor.Text & "%"))
        DataGridViewProducts.DataSource = table
        If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")
        If table.Rows.Count = 1 Then ShowProduct(table.Rows(0))
    End Sub

    Private Sub ButtonSave_Click(sender As Object, e As EventArgs) Handles ButtonSave.Click
        Try
            If connection.State = ConnectionState.Open Then connection.Close()
            connection.Open()

            Dim com As New MySqlCommand("UPDATE tbl_products SET Flavor = @flavor, PriceSmall = @small, PriceMedium = @medium, PriceLarge = @large, Availability = @avail WHERE FlavorID = @id", connection)
            com.Parameters.AddWithValue("@flavor", Flavor.Text)
            com.Parameters.AddWithValue("@small", Small.Text)
            com.Parameters.AddWithValue("@medium", Medium.Text)
            com.Parameters.AddWithValue("@large", Large.Text)
            com.Parameters.AddWithValue("@avail", Availability.Text)
            com.Parameters.AddWithValue("@id", FlavorID.Text)

            If com.ExecuteNonQuery() > 0 Then
                MessageBox.Show("Successfully Updated!")
            Else
                com.CommandText = "INSERT INTO tbl_products (Flavor, PriceSmall, PriceMedium, PriceLarge, Availability) VALUES (@flavor, @small, @medium, @large, @avail)"
                com.ExecuteNonQuery()
                MessageBox.Show("Successfully Added!")
            End If

            connection.Close()
            LoadProducts()
            LoadFlavors()

        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            If connection.State = ConnectionState.Open Then connection.Close()
        End Try
    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If
        If RunQuery("UPDATE tbl_products SET Availability = IF(Availability = 'Available', 'Not Available', 'Available') WHERE FlavorID = @id", P("@id", FlavorID.Text)) Then
            RefreshProducts()
        End If
    End Sub

    Private Sub ButtonDelete_Click(sender As Object, e As EventArgs) Handles ButtonDelete.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If
        If MessageBox.Show("Delete this flavor?", "Confirm", MessageBoxButtons.YesNo) = DialogResult.No Then Return
        If RunQuery("DELETE FROM tbl_products WHERE FlavorID = @id", P("@id", FlavorID.Text)) Then
            RefreshProducts()
        End If
    End Sub

    Private Sub LoadSales()
        If DateTimePickerFrom.Value.Date > DateTimePickerTo.Value.Date Then
            MessageBox.Show("The From date cannot be later than the To date.")
            Return
        End If

        Dim allSales As String = "tbl_sales s LEFT JOIN tbl_products p ON p.FlavorID = s.FlavorID WHERE s.SaleDate BETWEEN @from AND @to "

        Dim fromDate = DateTimePickerFrom.Value.Date
        Dim toDate = DateTimePickerTo.Value.Date

        DataGridViewSales.DataSource = GetTable("SELECT s.SaleDate AS 'Date', p.Flavor, s.Size, s.Quantity, s.TotalPrice AS 'Total' FROM " & allSales & "ORDER BY s.SaleDate DESC", P("@from", fromDate), P("@to", toDate))
        SetupGrid(DataGridViewSales)

        DataGridViewBestSellers.DataSource = GetTable("SELECT p.Flavor, SUM(s.Quantity) AS 'Cups Sold', SUM(s.TotalPrice) AS 'Total Sales' FROM " & allSales & "GROUP BY s.FlavorID, p.Flavor ORDER BY SUM(s.Quantity) DESC", P("@from", fromDate), P("@to", toDate))
        SetupGrid(DataGridViewBestSellers)
    End Sub

    Private Sub Search_Click(sender As Object, e As EventArgs) Handles Search.Click
        LoadSales()
    End Sub

    Private Sub LoadInventory()
        RunQuery("UPDATE tbl_inventory SET Status = CASE WHEN Stock <= 0 THEN 'Out of Stock' WHEN Stock <= ReorderLevel THEN 'Low Stock' ELSE 'Available' END")

        Dim table = GetTable("SELECT * FROM tbl_inventory ORDER BY ItemID")
        DataGridViewInventory.DataSource = table
        SetupGrid(DataGridViewInventory)

        ItemID.Items.Clear()
        For Each r As DataRow In table.Rows
            ItemID.Items.Add(r("ItemID").ToString())
        Next
    End Sub

    Private Sub ClearInventory()
        ItemID.SelectedIndex = -1
        ItemID.Text = ""
        TextBoxCategory.Clear()
        TextBoxItem.Clear()
        TextBoxStock.Clear()
        TextBoxUnit.Clear()
        TextBoxStatus.Clear()
        TextBoxCategory.Focus()
    End Sub

    Private Sub RefreshInventory()
        ClearInventory()
        LoadInventory()
    End Sub

    Private Sub ShowItem(r As DataRow)
        ItemID.Text = r("ItemID").ToString()
        TextBoxCategory.Text = r("Category").ToString()
        TextBoxItem.Text = r("Item").ToString()
        TextBoxStock.Text = r("Stock").ToString()
        TextBoxUnit.Text = r("Unit").ToString()
        TextBoxStatus.Text = r("Status").ToString()
    End Sub

    Private Sub DataGridViewInventory_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewInventory.CellClick
        If e.RowIndex < 0 Then Return
        ShowItem(DirectCast(DataGridViewInventory.Rows(e.RowIndex).DataBoundItem, DataRowView).Row)
    End Sub

    Private Sub NewButton_Click(sender As Object, e As EventArgs) Handles NewButton.Click
        ClearInventory()
        RunQuery("INSERT INTO tbl_inventory (Category, Item, Stock, Unit, ReorderLevel, Status) VALUES (@category, @item, @stock, @unit, 1, 'Available')", P("@category", TextBoxCategory.Text), P("@item", TextBoxItem.Text), P("@stock", Val(TextBoxStock.Text)), P("@unit", TextBoxUnit.Text))
        TextBoxStatus.Text = "Available"
    End Sub

    Private Sub ClearButton_Click(sender As Object, e As EventArgs) Handles ClearButton.Click
        RefreshInventory()
    End Sub

    Private Sub Button7_Click(sender As Object, e As EventArgs) Handles Button7.Click
        If ItemID.Text = "" And TextBoxItem.Text = "" Then
            MessageBox.Show("Type an Item ID or item to search.")
            Return
        End If

        Dim table = GetTable("SELECT * FROM tbl_inventory WHERE (@id = '' OR ItemID = @id) AND Item LIKE @item",
                             P("@id", ItemID.Text), P("@item", "%" & TextBoxItem.Text & "%"))
        DataGridViewInventory.DataSource = table
        If table.Rows.Count = 0 Then MessageBox.Show("No Match Found")
        If table.Rows.Count = 1 Then ShowItem(table.Rows(0))
    End Sub

    Private Sub SaveButton_Click(sender As Object, e As EventArgs) Handles SaveButton.Click
        If TextBoxItem.Text = "" Or Not IsNumeric(TextBoxStock.Text) Then
            MessageBox.Show("Enter the item and a valid stock.")
            Return
        End If
        If TextBoxStatus.Text = "" Then TextBoxStatus.Text = "Available"

        Dim query As String
        If ItemID.Text = "" Then
            query = "INSERT INTO tbl_inventory (Category, Item, Stock, Unit, ReorderLevel, Status) VALUES (@category, @item, @stock, @unit, 1, @status)"
        Else
            query = "UPDATE tbl_inventory SET Category = @category, Item = @item, Stock = @stock, Unit = @unit, Status = @status WHERE ItemID = @id"
        End If

        If RunQuery(query, P("@category", TextBoxCategory.Text), P("@item", TextBoxItem.Text), P("@stock", CDec(TextBoxStock.Text)),
                    P("@unit", TextBoxUnit.Text), P("@status", TextBoxStatus.Text), P("@id", ItemID.Text)) Then
            MessageBox.Show("Successfully Saved!")
            RefreshInventory()
        End If
    End Sub

    Private Sub AvailableButton_Click(sender As Object, e As EventArgs) Handles AvailableButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If
        If RunQuery("UPDATE tbl_inventory SET Status = IF(Status = 'Available', 'Not Available', 'Available') WHERE ItemID = @id", P("@id", ItemID.Text)) Then
            RefreshInventory()
        End If
    End Sub

    Private Sub DeleteButton_Click(sender As Object, e As EventArgs) Handles DeleteButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If
        If MessageBox.Show("Delete this item?", "Confirm", MessageBoxButtons.YesNo) = DialogResult.No Then Return
        If RunQuery("DELETE FROM tbl_inventory WHERE ItemID = @id", P("@id", ItemID.Text)) Then
            RefreshInventory()
        End If
    End Sub


    Private Sub ButtonLogout_Click(sender As Object, e As EventArgs) Handles LogOut.Click
        Form1.TextBoxUserName.Clear()
        Form1.TextBoxPassword.Clear()
        Form1.Show()
        Me.Close()
    End Sub

    Private Sub Form2_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        If Not Form1.Visible Then Application.Exit()
    End Sub

    Private Sub DataGridViewOrders_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewOrders.CellContentClick

    End Sub

End Class
