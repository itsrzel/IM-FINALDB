Imports MySql.Data.MySqlClient

Public Class Form2
    Dim connection As New MySqlConnection("Server=localhost;Database=db_milkteashop;Uid=root;Pwd=;")
    Dim cart As New DataTable

    ' ===== FORM LOAD =====
    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        cart.Columns.Add("FlavorID", GetType(Integer))
        cart.Columns.Add("Flavor", GetType(String))
        cart.Columns.Add("Size", GetType(String))
        cart.Columns.Add("Quantity", GetType(Integer))
        cart.Columns.Add("Price", GetType(Decimal))
        cart.Columns.Add("Subtotal", GetType(Decimal))
        DataGridViewOrders.DataSource = cart
        DataGridViewOrders.Columns(0).Visible = False

        DateTimePickerFrom.Value = New Date(Date.Today.Year, Date.Today.Month, 1)
        DateTimePickerTo.Value = Date.Today

        LoadFlavors()
        LoadSizes()
        LoadProducts()
        LoadInventory()
        LoadSales()
    End Sub

    ' ===== LOAD DATA =====
    Private Sub LoadFlavors()
        Try
            Dim adapter As New MySqlDataAdapter("SELECT FlavorID, Flavor FROM tbl_products WHERE Availability = 'Available'", connection)
            Dim table As New DataTable
            adapter.Fill(table)
            ComboBoxFlavor.DataSource = table
            ComboBoxFlavor.DisplayMember = "Flavor"
            ComboBoxFlavor.ValueMember = "FlavorID"
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        End Try
    End Sub

    Private Sub LoadSizes()
        Try
            Dim query As String = "SELECT SizeName FROM tbl_size ORDER BY SizeKey"
            Dim table As New DataTable
            Dim adapter As New MySqlDataAdapter(query, connection)

            adapter.Fill(table)

            ComboBoxSize.DataSource = table
            ComboBoxSize.DisplayMember = "SizeName"
            ComboBoxSize.ValueMember = "SizeName"

            If ComboBoxSize.Items.Count > 0 Then
                ComboBoxSize.SelectedIndex = 0
            End If

        Catch ex As Exception
            MessageBox.Show("Failed to load size: " & ex.Message)
        End Try
    End Sub
    Private Sub LoadProducts()
        Try
            Dim adapter As New MySqlDataAdapter("SELECT * FROM tbl_products ORDER BY FlavorID", connection)
            Dim table As New DataTable
            adapter.Fill(table)
            DataGridViewProducts.DataSource = table

            FlavorID.Items.Clear()
            For Each row As DataRow In table.Rows
                FlavorID.Items.Add(row("FlavorID").ToString())
            Next
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        End Try
    End Sub

    Private Sub LoadInventory()
        Dim didOpen As Boolean = False

        Try
            If connection.State = ConnectionState.Closed Then
                connection.Open()
                didOpen = True
            End If

            Dim adapter As New MySqlDataAdapter("SELECT * FROM tbl_inventory ORDER BY ItemID", connection)
            Dim table As New DataTable
            adapter.Fill(table)
            DataGridViewInventory.DataSource = table

            ItemID.Items.Clear()
            For Each row As DataRow In table.Rows
                ItemID.Items.Add(row("ItemID").ToString())
            Next
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            If didOpen AndAlso connection.State = ConnectionState.Open Then
                connection.Close()
            End If
        End Try
    End Sub

    Private Sub LoadSales()
        If DateTimePickerFrom.Value.Date > DateTimePickerTo.Value.Date Then
            MessageBox.Show("The From date cannot be later than the To date.")
            Return
        End If

        Try
            Dim cmd As New MySqlCommand("SELECT s.SaleDate AS 'Date', p.Flavor, s.Size, s.Quantity, s.TotalPrice AS 'Total' FROM tbl_sales s LEFT JOIN tbl_products p ON p.FlavorID = s.FlavorID WHERE s.SaleDate BETWEEN @from AND @to ORDER BY s.SaleDate DESC", connection)
            cmd.Parameters.AddWithValue("@from", DateTimePickerFrom.Value.Date)
            cmd.Parameters.AddWithValue("@to", DateTimePickerTo.Value.Date)
            Dim adapter As New MySqlDataAdapter(cmd)
            Dim table As New DataTable
            adapter.Fill(table)
            DataGridViewSales.DataSource = table

            Dim bestSellerCmd As New MySqlCommand("SELECT p.Flavor, SUM(s.Quantity) AS 'Cups Sold', SUM(s.TotalPrice) AS 'Total Sales' FROM tbl_sales s LEFT JOIN tbl_products p ON p.FlavorID = s.FlavorID WHERE s.SaleDate BETWEEN @from AND @to GROUP BY s.FlavorID, p.Flavor ORDER BY SUM(s.Quantity) DESC", connection)
            bestSellerCmd.Parameters.AddWithValue("@from", DateTimePickerFrom.Value.Date)
            bestSellerCmd.Parameters.AddWithValue("@to", DateTimePickerTo.Value.Date)

            Dim bestSellerAdapter As New MySqlDataAdapter(bestSellerCmd)
            Dim bestSellerTable As New DataTable
            bestSellerAdapter.Fill(bestSellerTable)
            DataGridViewBestSellers.DataSource = bestSellerTable
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        End Try
    End Sub

    ' ===== ORDER =====
    Private Sub ComputeTotal()
        Dim totalAmount As Decimal = 0
        For Each row As DataRow In cart.Rows
            totalAmount = totalAmount + row("Subtotal")
        Next
        Total.Text = totalAmount.ToString("0.00")

        Dim payment As Decimal = Val(TextBoxPayment.Text)
        If payment > totalAmount Then
            Change.Text = (payment - totalAmount).ToString("0.00")
        Else
            Change.Text = "0.00"
        End If
    End Sub

    Private Sub Add_to_Cart_Click(sender As Object, e As EventArgs) Handles Add_to_Cart.Click
        If ComboBoxFlavor.SelectedValue Is Nothing Or NumericQty.Value < 1 Then
            MessageBox.Show("Choose a flavor and enter the quantity.")
            Return
        End If

        Dim price As Decimal = 0
        Try
            connection.Open()

            Dim cmd As New MySqlCommand("SELECT Price" & ComboBoxSize.Text & " FROM tbl_products WHERE FlavorID = @id", connection)
            cmd.Parameters.AddWithValue("@id", ComboBoxFlavor.SelectedValue)

            Dim reader As MySqlDataReader = cmd.ExecuteReader
            If reader.Read Then
                price = CDec(reader(0))
            End If
            reader.Close()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
            Return
        Finally
            connection.Close()
        End Try

        Dim qty As Integer = NumericQty.Value
        cart.Rows.Add(ComboBoxFlavor.SelectedValue, ComboBoxFlavor.Text, ComboBoxSize.Text, qty, price, price * qty)
        NumericQty.Value = 0
        ComputeTotal()
    End Sub

    Private Sub TextBoxPayment_TextChanged(sender As Object, e As EventArgs) Handles TextBoxPayment.TextChanged
        ComputeTotal()
    End Sub

    Private Sub Remove_from_Cart_Click(sender As Object, e As EventArgs) Handles Remove_from_Cart.Click
        If DataGridViewOrders.CurrentRow Is Nothing Then
            MessageBox.Show("Select an item in the cart first.")
            Return
        End If
        DataGridViewOrders.Rows.Remove(DataGridViewOrders.CurrentRow)
        ComputeTotal()
    End Sub

    Private Sub Clear_Cart_Click(sender As Object, e As EventArgs) Handles Clear_Cart.Click
        cart.Rows.Clear()
        TextBoxPayment.Clear()
        NumericQty.Value = 0
        ComputeTotal()
    End Sub

    Private Sub PlaceOrder_Click(sender As Object, e As EventArgs) Handles PlaceOrder.Click
        If cart.Rows.Count = 0 Then
            MessageBox.Show("The cart is empty.")
            Return
        End If

        Dim totalAmount As Decimal = Val(Total.Text)
        Dim payment As Decimal = Val(TextBoxPayment.Text)
        If payment < totalAmount Then
            MessageBox.Show("Payment is not enough.")
            Return
        End If

        Dim trans As MySqlTransaction = Nothing

        Try
            connection.Open()
            trans = connection.BeginTransaction()

            Dim cmd As New MySqlCommand("INSERT INTO tbl_orders (TotalAmount, Payment, ChangeAmount) VALUES (@total, @pay, @change)", connection)
            cmd.Transaction = trans
            cmd.Parameters.AddWithValue("@total", totalAmount)
            cmd.Parameters.AddWithValue("@pay", payment)
            cmd.Parameters.AddWithValue("@change", payment - totalAmount)
            cmd.ExecuteNonQuery()
            Dim orderId As Long = cmd.LastInsertedId

            For Each row As DataRow In cart.Rows

                Dim Table As New DataTable

                Dim Query As String = "SELECT r.ItemID, r.QuantityUsed " &
                                            "FROM tbl_recipe r " &
                                            "INNER JOIN tbl_flavor f ON r.FlavorKey = f.FlavorKey " &
                                            "WHERE f.FlavorID = @fid AND TRIM(r.Size) = TRIM(@size)"

                Dim cmmd As New MySqlCommand(Query, connection)
                cmmd.Transaction = trans
                cmmd.Parameters.AddWithValue("@fid", row("FlavorID"))
                cmmd.Parameters.AddWithValue("@size", row("Size"))

                Dim Adapter As New MySqlDataAdapter(cmmd)
                Adapter.Fill(Table)

                If Table.Rows.Count = 0 Then
                    Throw New Exception("Recipe not found. FlavorID: " & row("FlavorID").ToString() & ", Size: " & row("Size").ToString() & ". Check tbl_recipe.FlavorKey and tbl_flavor.FlavorKey.")
                End If

                For Each recipe As DataRow In Table.Rows

                    Dim needed As Decimal = CDec(recipe("QuantityUsed")) * CDec(row("Quantity"))

                    cmd.Parameters.Clear()
                    cmd.CommandText = "UPDATE tbl_inventory SET Stock = Stock - @qty WHERE ItemID = @id AND Stock >= @qty"
                    cmd.Parameters.AddWithValue("@qty", needed)
                    cmd.Parameters.AddWithValue("@id", recipe("ItemID"))

                    If cmd.ExecuteNonQuery() = 0 Then
                        Throw New Exception("Not enough stock for Item ID: " & recipe("ItemID").ToString())
                    End If

                    cmd.Parameters.Clear()
                    cmd.CommandText = "UPDATE tbl_inventory SET Status = CASE WHEN Status = 'Not Available' THEN 'Not Available' WHEN Stock <= 0 THEN 'Out of Stock' WHEN Stock <= 10 THEN 'Low Stock' ELSE 'In Stock' END WHERE ItemID = @id"
                    cmd.Parameters.AddWithValue("@id", recipe("ItemID"))
                    cmd.ExecuteNonQuery()

                Next

                cmd.Parameters.Clear()
                cmd.CommandText = "INSERT INTO tbl_orderdetails (OrderID, FlavorID, Size, Quantity, UnitPrice, Subtotal) VALUES (@oid, @fid, @size, @qty, @price, @sub)"
                cmd.Parameters.AddWithValue("@oid", orderId)
                cmd.Parameters.AddWithValue("@fid", row("FlavorID"))
                cmd.Parameters.AddWithValue("@size", row("Size"))
                cmd.Parameters.AddWithValue("@qty", row("Quantity"))
                cmd.Parameters.AddWithValue("@price", row("Price"))
                cmd.Parameters.AddWithValue("@sub", row("Subtotal"))
                cmd.ExecuteNonQuery()

                cmd.Parameters.Clear()
                cmd.CommandText = "INSERT INTO tbl_sales (SaleDate, FlavorID, Size, Quantity, TotalPrice) VALUES (CURDATE(), @fid, @size, @qty, @sub)"
                cmd.Parameters.AddWithValue("@fid", row("FlavorID"))
                cmd.Parameters.AddWithValue("@size", row("Size"))
                cmd.Parameters.AddWithValue("@qty", row("Quantity"))
                cmd.Parameters.AddWithValue("@sub", row("Subtotal"))
                cmd.ExecuteNonQuery()
            Next

            cmd.Parameters.Clear()
            cmd.Parameters.AddWithValue("@oid", orderId)

            cmd.CommandText = "INSERT IGNORE INTO tbl_date SELECT DATE_FORMAT(OrderDate, '%Y%m%d'), DATE(OrderDate), DAY(OrderDate), MONTH(OrderDate), MONTHNAME(OrderDate), QUARTER(OrderDate), YEAR(OrderDate) FROM tbl_orders WHERE OrderID = @oid"
            cmd.ExecuteNonQuery()

            cmd.CommandText = "INSERT IGNORE INTO tbl_flavor (FlavorID, Flavor) SELECT FlavorID, Flavor FROM tbl_products"
            cmd.ExecuteNonQuery()

            cmd.CommandText = "INSERT INTO tbl_salesreport (OrderDetailID, OrderID, DateKey, FlavorKey, SizeKey, Quantity, UnitPrice, SalesAmount) SELECT d.OrderDetailID, o.OrderID, DATE_FORMAT(o.OrderDate, '%Y%m%d'), f.FlavorKey, s.SizeKey, d.Quantity, d.UnitPrice, d.Subtotal FROM tbl_orderdetails d JOIN tbl_orders o ON o.OrderID = d.OrderID JOIN tbl_flavor f ON f.FlavorID = d.FlavorID JOIN tbl_size s ON s.SizeName = d.Size WHERE o.OrderID = @oid"
            cmd.ExecuteNonQuery()

            trans.Commit()

            MessageBox.Show("Order #" & orderId & " saved. Change: " & (payment - totalAmount).ToString("0.00"))
        Catch ex As Exception
            If trans IsNot Nothing Then trans.Rollback()
            MessageBox.Show("Failed: " & ex.Message)
            Return
        Finally
            connection.Close()
        End Try

        cart.Rows.Clear()
        TextBoxPayment.Clear()
        ComputeTotal()
        LoadInventory()
        LoadSales()
    End Sub

    ' ===== PRODUCTS =====
    Private Sub DataGridViewProducts_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewProducts.CellClick
        If e.RowIndex < 0 Then Return

        Dim row As DataGridViewRow = DataGridViewProducts.Rows(e.RowIndex)
        FlavorID.Text = row.Cells("FlavorID").Value.ToString()
        Flavor.Text = row.Cells("Flavor").Value.ToString()
        Small.Text = row.Cells("PriceSmall").Value.ToString()
        Medium.Text = row.Cells("PriceMedium").Value.ToString()
        Large.Text = row.Cells("PriceLarge").Value.ToString()
        Availability.Text = row.Cells("Availability").Value.ToString()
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
        LoadProducts()
    End Sub

    Private Sub ButtonSearch_Click(sender As Object, e As EventArgs) Handles ButtonSearch.Click
        If FlavorID.Text = "" And Flavor.Text = "" Then
            MessageBox.Show("Type a Flavor ID or flavor to search.")
            Return
        End If

        Try
            Dim cmd As New MySqlCommand("SELECT * FROM tbl_products WHERE (@id = '' OR FlavorID = @id) AND Flavor LIKE @flavor", connection)
            cmd.Parameters.AddWithValue("@id", FlavorID.Text)
            cmd.Parameters.AddWithValue("@flavor", "%" & Flavor.Text & "%")

            Dim adapter As New MySqlDataAdapter(cmd)
            Dim table As New DataTable
            adapter.Fill(table)
            DataGridViewProducts.DataSource = table

            If table.Rows.Count = 0 Then
                MessageBox.Show("No Match Found")
            End If
            If table.Rows.Count = 1 Then
                FlavorID.Text = table.Rows(0)("FlavorID").ToString()
                Flavor.Text = table.Rows(0)("Flavor").ToString()
                Small.Text = table.Rows(0)("PriceSmall").ToString()
                Medium.Text = table.Rows(0)("PriceMedium").ToString()
                Large.Text = table.Rows(0)("PriceLarge").ToString()
                Availability.Text = table.Rows(0)("Availability").ToString()
            End If
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        End Try
    End Sub

    Private Sub ButtonSave_Click(sender As Object, e As EventArgs) Handles ButtonSave.Click
        Try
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

            LoadProducts()
            LoadFlavors()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub

    Private Sub ButtonAvail_Click(sender As Object, e As EventArgs) Handles ButtonAvail.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If

        Try
            connection.Open()

            Dim cmd As New MySqlCommand("UPDATE tbl_products SET Availability = IF(Availability = 'Available', 'Not Available', 'Available') WHERE FlavorID = @id", connection)
            cmd.Parameters.AddWithValue("@id", FlavorID.Text)
            cmd.ExecuteNonQuery()

            LoadProducts()
            LoadFlavors()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub

    Private Sub ButtonDelete_Click(sender As Object, e As EventArgs) Handles ButtonDelete.Click
        If FlavorID.Text = "" Then
            MessageBox.Show("Select a flavor first.")
            Return
        End If
        If MessageBox.Show("Delete this flavor?", "Confirm", MessageBoxButtons.YesNo) = DialogResult.No Then
            Return
        End If

        Try
            connection.Open()

            Dim cmd As New MySqlCommand("DELETE FROM tbl_products WHERE FlavorID = @id", connection)
            cmd.Parameters.AddWithValue("@id", FlavorID.Text)
            cmd.ExecuteNonQuery()

            FlavorID.Text = ""
            Flavor.Clear()
            Small.Clear()
            Medium.Clear()
            Large.Clear()
            Availability.Clear()

            LoadProducts()
            LoadFlavors()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub

    ' ===== SALES =====
    Private Sub Search_Click(sender As Object, e As EventArgs) Handles Search.Click
        LoadSales()
    End Sub

    ' ===== INVENTORY =====
    Private Sub DataGridViewInventory_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridViewInventory.CellClick
        If e.RowIndex < 0 Then Return

        Dim row As DataGridViewRow = DataGridViewInventory.Rows(e.RowIndex)
        ItemID.Text = row.Cells("ItemID").Value.ToString()
        TextBoxCategory.Text = row.Cells("Category").Value.ToString()
        TextBoxItem.Text = row.Cells("Item").Value.ToString()
        TextBoxStock.Text = row.Cells("Stock").Value.ToString()
        TextBoxUnit.Text = row.Cells("Unit").Value.ToString()
        TextBoxStatus.Text = row.Cells("Status").Value.ToString()
    End Sub

    Private Sub NewButton_Click(sender As Object, e As EventArgs) Handles NewButton.Click
        ItemID.Text = ""
        TextBoxCategory.Text = ""
        TextBoxItem.Text = ""
        TextBoxStock.Text = ""
        TextBoxUnit.Text = ""
        TextBoxStatus.Text = "In Stock"
        TextBoxCategory.Focus()
    End Sub

    Private Sub ClearButton_Click(sender As Object, e As EventArgs) Handles ClearButton.Click
        ItemID.Text = ""
        TextBoxCategory.Clear()
        TextBoxItem.Clear()
        TextBoxStock.Clear()
        TextBoxUnit.Clear()
        TextBoxStatus.Clear()
        TextBoxCategory.Focus()
        LoadInventory()
    End Sub

    Private Sub SearchButton_Click(sender As Object, e As EventArgs) Handles SearchButton.Click
        If ItemID.Text = "" And TextBoxItem.Text = "" Then
            MessageBox.Show("Type an Item ID or item to search.")
            Return
        End If

        Try
            Dim cmd As New MySqlCommand("SELECT * FROM tbl_inventory WHERE (@id = '' OR ItemID = @id) AND Item LIKE @item", connection)
            cmd.Parameters.AddWithValue("@id", ItemID.Text)
            cmd.Parameters.AddWithValue("@item", "%" & TextBoxItem.Text & "%")

            Dim adapter As New MySqlDataAdapter(cmd)
            Dim table As New DataTable
            adapter.Fill(table)
            DataGridViewInventory.DataSource = table

            If table.Rows.Count = 0 Then
                MessageBox.Show("No Match Found")
            End If
            If table.Rows.Count = 1 Then
                ItemID.Text = table.Rows(0)("ItemID").ToString()
                TextBoxCategory.Text = table.Rows(0)("Category").ToString()
                TextBoxItem.Text = table.Rows(0)("Item").ToString()
                TextBoxStock.Text = table.Rows(0)("Stock").ToString()
                TextBoxUnit.Text = table.Rows(0)("Unit").ToString()
                TextBoxStatus.Text = table.Rows(0)("Status").ToString()
            End If
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        End Try
    End Sub

    Private Sub SaveButton_Click(sender As Object, e As EventArgs) Handles SaveButton.Click

        If TextBoxCategory.Text = "" Or TextBoxItem.Text = "" Or
           TextBoxStock.Text = "" Or TextBoxUnit.Text = "" Then

            MessageBox.Show("Please complete all fields.")
            Exit Sub
        End If

        Dim stockValue As Decimal

        If Not Decimal.TryParse(TextBoxStock.Text, stockValue) Then
            MessageBox.Show("Please enter a valid stock number.")
            Exit Sub
        End If

        If stockValue < 0 Then
            MessageBox.Show("Stock number cannot be negative.")
            Exit Sub
        End If

        Dim itemStatus As String

        If stockValue <= 0 Then
            itemStatus = "Out of Stock"
        ElseIf TextBoxStatus.Text = "Not Available" Then
            itemStatus = "Not Available"
        ElseIf stockValue <= 10 Then
            itemStatus = "Low Stock"
        Else
            itemStatus = "In Stock"
        End If

        Try
            connection.Open()

            Dim query As String

            If ItemID.Text = "" Then
                query = "INSERT INTO tbl_inventory (Category, Item, Stock, Unit, Status) " &
                        "VALUES (@category, @item, @stock, @unit, @status)"
            Else
                query = "UPDATE tbl_inventory SET Category=@category, Item=@item, " &
                        "Stock=@stock, Unit=@unit, Status=@status " &
                        "WHERE ItemID=@id"
            End If

            Using cmd As New MySqlCommand(query, connection)

                cmd.Parameters.AddWithValue("@category", TextBoxCategory.Text)
                cmd.Parameters.AddWithValue("@item", TextBoxItem.Text)
                cmd.Parameters.AddWithValue("@stock", stockValue)
                cmd.Parameters.AddWithValue("@unit", TextBoxUnit.Text)
                cmd.Parameters.AddWithValue("@status", itemStatus)

                If ItemID.Text <> "" Then
                    cmd.Parameters.AddWithValue("@id", ItemID.Text)
                End If

                cmd.ExecuteNonQuery()

            End Using

            MessageBox.Show("Inventory saved successfully!")

            LoadInventory()

            ItemID.Text = ""
            TextBoxCategory.Clear()
            TextBoxItem.Clear()
            TextBoxStock.Clear()
            TextBoxUnit.Clear()
            TextBoxStatus.Clear()

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)

        Finally
            If connection.State = ConnectionState.Open Then
                connection.Close()
            End If
        End Try

    End Sub

    Private Sub AvailableButton_Click(sender As Object, e As EventArgs) Handles AvailableButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If

        Try
            connection.Open()

            Dim cmd As New MySqlCommand("SELECT Stock, Status FROM tbl_inventory WHERE ItemID = @id", connection)
            cmd.Parameters.AddWithValue("@id", ItemID.Text)

            Dim reader As MySqlDataReader = cmd.ExecuteReader()

            If reader.Read() Then
                Dim stockValue As Decimal = CDec(reader("Stock"))
                Dim currentStatus As String = reader("Status").ToString()
                Dim newStatus As String = ""

                reader.Close()

                If currentStatus = "Not Available" Then
                    If stockValue <= 0 Then
                        newStatus = "Out of Stock"
                    ElseIf stockValue <= 10 Then
                        newStatus = "Low Stock"
                    Else
                        newStatus = "In Stock" '
                    End If
                Else
                    newStatus = "Not Available"
                End If

                Dim updateCmd As New MySqlCommand("UPDATE tbl_inventory SET Status = @status WHERE ItemID = @id", connection)
                updateCmd.Parameters.AddWithValue("@status", newStatus)
                updateCmd.Parameters.AddWithValue("@id", ItemID.Text)
                updateCmd.ExecuteNonQuery()

                TextBoxStatus.Text = newStatus
            Else
                reader.Close()
                MessageBox.Show("Inventory item not found.")
            End If

            LoadInventory()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            If connection.State = ConnectionState.Open Then
                connection.Close()
            End If
        End Try
    End Sub

    Private Sub DeleteButton_Click(sender As Object, e As EventArgs) Handles DeleteButton.Click
        If ItemID.Text = "" Then
            MessageBox.Show("Select an item first.")
            Return
        End If
        If MessageBox.Show("Delete this item?", "Confirm", MessageBoxButtons.YesNo) = DialogResult.No Then
            Return
        End If

        Try
            connection.Open()

            Dim cmd As New MySqlCommand("DELETE FROM tbl_inventory WHERE ItemID = @id", connection)
            cmd.Parameters.AddWithValue("@id", ItemID.Text)
            cmd.ExecuteNonQuery()

            ItemID.Text = ""
            TextBoxCategory.Clear()
            TextBoxItem.Clear()
            TextBoxStock.Clear()
            TextBoxUnit.Clear()
            TextBoxStatus.Clear()

            LoadInventory()
        Catch ex As Exception
            MessageBox.Show("Failed: " & ex.Message)
        Finally
            connection.Close()
        End Try
    End Sub

    ' ===== LOGOUT =====
    Private Sub ButtonLogout_Click(sender As Object, e As EventArgs) Handles LogOut.Click
        Form1.TextBoxUserName.Clear()
        Form1.TextBoxPassword.Clear()
        Form1.Show()
        Me.Close()
    End Sub

    Private Sub Form2_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        If Not Form1.Visible Then
            Application.Exit()
        End If
    End Sub

End Class
