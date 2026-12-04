Imports System.Data
Imports System.Data.SqlClient

Partial Class Setting
    Inherits Page

    Dim settingClass As New SettingClass
    Dim myConn As String = ConfigurationManager.ConnectionStrings("DefaultConnection").ConnectionString

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If String.IsNullOrEmpty(Request.QueryString("action")) Then
            Exit Sub
        End If

        Dim thisAction As String = Request.QueryString("action").ToString()
        If thisAction = "createsales" Then
            CreateSales()
        End If
        If thisAction = "refreshsales" Then
            RefreshSales()
        End If
        If thisAction = "downloadboe" Then
            UpdateDownloadBOE()
        End If
        If thisAction = "deleteorderactioncontext" Then
            DeleteOrderActionContext()
        End If
        If thisAction = "deletenullsession" Then
            DeleteNullSession()
        End If
        If thisAction = "resetproformaorder" Then
            ResetProformaOrder()
        End If
        If thisAction = "journalclosed" Then
            JournalClosed()
        End If
        If thisAction = "journalsummary" Then
            JournalSummary()
        End If
        If thisAction = "journalreport" Then
            JournalReport()
        End If
        If thisAction = "fabricstock" Then
            If String.IsNullOrEmpty(Request.QueryString("invid")) Then
                Exit Sub
            End If
            Dim invId As String = Request.QueryString("invid").ToString()

            FabricStock(invId)
        End If
        If thisAction = "shipment" Then
            If String.IsNullOrEmpty(Request.QueryString("OrdID")) Then
                Exit Sub
            End If
            If String.IsNullOrEmpty(Request.QueryString("status")) Then
                Exit Sub
            End If
            Dim id As String = Request.QueryString("OrdID").ToString()
            Dim status As String = Request.QueryString("Status").ToString()
            Dim shipmentNumber As String = Request.QueryString("ShipmentNo").ToString()
            Dim containerNumber As String = Request.QueryString("ContainerNo").ToString()
            Dim courier As String = Request.QueryString("Courier").ToString()
            Dim invoiceNumber As String = Request.QueryString("InvoiceNo").ToString()

            Dim shipDateStr As String = Request.QueryString("ShipDate")
            Dim shipDate As DateTime

            If String.IsNullOrEmpty(shipDateStr) OrElse Not DateTime.TryParse(shipDateStr, shipDate) Then
                Exit Sub
            End If

            UpdateShipment(id, status, shipmentNumber, shipDate, containerNumber, courier, invoiceNumber)
        End If
        If thisAction = "bookingdelete" Then
            DeleteBooking()
        End If
        If thisAction = "reminderticket" Then
            ReminderTicket()
        End If
    End Sub

    Protected Sub CreateSales()
        Try
            Dim companyData As DataTable = settingClass.GetDataTable("SELECT Id FROM Companys WHERE Status='Active' ORDER BY Id ASC")
            If companyData.Rows.Count > 0 Then
                For i As Integer = 0 To companyData.Rows.Count - 1
                    Dim companyId As String = companyData.Rows(i)("Id").ToString()

                    Dim salesData As Integer = settingClass.GetItemData_Integer("SELECT COUNT(*) FROM Sales WHERE SummaryDate=GETDATE() AND CompanyId='" & companyId & "'")
                    If salesData = 0 Then
                        Dim thisId As String = settingClass.CreateId("SELECT TOP 1 Id FROM Sales ORDER BY Id DESC")

                        Using thisConn As New SqlConnection(myConn)
                            Using thisCmd As SqlCommand = New SqlCommand("INSERT INTO Sales(Id, CompanyId, SummaryDate, TotalCostPrice, TotalSellingPrice, TotalPaidAmount) VALUES(@Id, @CompanyId, GETDATE(), 0, 0, 0)", thisConn)
                                thisCmd.Parameters.AddWithValue("@Id", thisId)
                                thisCmd.Parameters.AddWithValue("@CompanyId", companyId)
                                thisConn.Open()
                                thisCmd.ExecuteNonQuery()
                            End Using
                        End Using
                    End If
                Next
            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub RefreshSales()
        Try
            Dim dataCompany As DataTable = settingClass.GetDataTable("SELECT Id FROM Companys WHERE Status='Active' OR Status='Inactive'")
            If dataCompany.Rows.Count > 0 Then
                For i As Integer = 0 To dataCompany.Rows.Count - 1
                    Dim companyId As String = dataCompany.Rows(i)("Id").ToString()
                    settingClass.RefreshSalesData(companyId)
                Next
            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub UpdateFactory()
        Try
            Dim orderData As DataTable = settingClass.GetDataTable("SELECT Id FROM OrderHeaders WHERE Active=1 ORDER BY Id ASC")
            If orderData.Rows.Count > 0 Then
                For i As Integer = 0 To orderData.Rows.Count - 1
                    Dim headerId As String = orderData.Rows(i)("Id").ToString()
                    settingClass.UpdateOrderFactory(headerId)
                Next
            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub UpdateDownloadBOE()
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand("sp_OrderHeaders_Update_BOE", thisConn)
                    thisCmd.CommandType = CommandType.StoredProcedure
                    thisConn.Open()
                    thisCmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub DeleteOrderActionContext()
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As SqlCommand = New SqlCommand("DELETE FROM OrderActionContext", thisConn)
                    thisConn.Open()
                    thisCmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub DeleteNullSession()
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As SqlCommand = New SqlCommand("DELETE FROM Sessions WHERE LoginId IS NULL", thisConn)
                    thisConn.Open()
                    thisCmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub ResetProformaOrder()
        Try
            Dim thisData As DataTable = settingClass.GetDataTable("SELECT Id FROM OrderHeaders WHERE Status='Proforma Sent' AND DueDate=CAST(GETDATE() AS DATE)")
            If thisData.Rows.Count > 0 Then
                Dim mailingClass As New MailingClass

                For i As Integer = 0 To thisData.Rows.Count - 1
                    Dim thisId As String = thisData.Rows(i)("Id").ToString()

                    Using thisConn As New SqlConnection(myConn)
                        Using thisCmd As SqlCommand = New SqlCommand("UPDATE OrderHeaders SET Status='Pending Payment' WHERE Id=@Id", thisConn)
                            thisCmd.Parameters.AddWithValue("@Id", thisId)
                            thisConn.Open()
                            thisCmd.ExecuteNonQuery()
                        End Using
                    End Using

                    Dim dataLog As Object() = {"OrderHeaders", thisId, 2, "Pending Payment Order"}
                    settingClass.Logs(dataLog)

                    mailingClass.ResetProformaOrder(thisId)
                Next
            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub UpdateShipment(id As String, status As String, shipNumber As String, shipDate As Date, conNumber As String, courier As String, invNumber As String)
        Try
            'Using thisConn As New SqlConnection(myConn)
            '    Using thisCmd As SqlCommand = New SqlCommand("UPDATE OrderHeaders SET Status=@Status, ShipmentNumber=@ShipmentNumber, ShipmentDate=@ShipmentDate, ContainerNumber=@ContainerNumber, Courier=@Courier, InvoiceNumber=@InvoiceNumber WHERE Id=@Id", thisConn)
            '        thisCmd.Parameters.AddWithValue("@Id", id)
            '        thisCmd.Parameters.AddWithValue("@ShipmentNumber", shipNumber)
            '        thisCmd.Parameters.AddWithValue("@ShipmentDate", shipDate)
            '        thisCmd.Parameters.AddWithValue("@ContainerNumber", conNumber)
            '        thisCmd.Parameters.AddWithValue("@Courier", courier)
            '        thisCmd.Parameters.AddWithValue("@Status", status)
            '        thisCmd.Parameters.AddWithValue("@InvoiceNumber", invNumber)
            '        thisConn.Open()
            '        thisCmd.ExecuteNonQuery()
            '    End Using
            'End Using

            'Using thisConn As New SqlConnection(myConn)
            '    Using thisCmd As SqlCommand = New SqlCommand("UPDATE OrderHeaders SET Status=@Status, ShipmentNumber=@ShipmentNumber, ShipmentDate=@ShipmentDate, ContainerNumber=@ContainerNumber, Courier=@Courier WHERE Id=@Id", thisConn)
            '        thisCmd.Parameters.AddWithValue("@Id", id)
            '        thisCmd.Parameters.AddWithValue("@ShipmentNumber", shipNumber)
            '        thisCmd.Parameters.AddWithValue("@ShipmentDate", shipDate)
            '        thisCmd.Parameters.AddWithValue("@ContainerNumber", conNumber)
            '        thisCmd.Parameters.AddWithValue("@Courier", courier)
            '        thisCmd.Parameters.AddWithValue("@Status", status)
            '        thisConn.Open()
            '        thisCmd.ExecuteNonQuery()
            '    End Using
            'End Using

            Dim thisData As DataRow = settingClass.GetDataRow("SELECT SUM(SellPrice) AS SellPrice, SUM(BuyPrice) AS BuyPrice, SUM(FactoryPrice) AS FactoryPrice FROM OrderCostings WHERE HeaderId='" & id & "' AND Type='Final'")
            Dim priceSell As Decimal = If(IsDBNull(thisData("SellPrice")), 0D, CDec(thisData("SellPrice")))
            Dim priceBuy As Decimal = If(IsDBNull(thisData("BuyPrice")), 0D, CDec(thisData("BuyPrice")))
            Dim priceFactory As Decimal = If(IsDBNull(thisData("FactoryPrice")), 0D, CDec(thisData("FactoryPrice")))

            Dim thisCompanyId As String = settingClass.GetItemData("SELECT Customers.CompanyId FROM OrderHeaders LEFT JOIN Customers ON OrderHeaders.CustomerId=Customers.Id WHERE OrderHeaders.Id='" & id & "'")

            Dim finalSell As Decimal = priceSell + (priceSell * 10 / 100)
            Dim finalBuy As Decimal = priceBuy + (priceBuy * 10 / 100)
            Dim finalFactory As Decimal = priceFactory + (priceFactory * 10 / 100)
            If thisCompanyId = "3" Then
                finalSell = priceSell + (priceSell * 11 / 100)
                finalBuy = priceBuy + (priceBuy * 11 / 100)
                finalFactory = priceFactory + (priceFactory * 11 / 100)
            End If

            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()

                Using thisCmd As SqlCommand = New SqlCommand("UPDATE OrderHeaders SET Status='Shipped Out', ShipmentNumber=@ShipmentNumber, ShipmentDate=@ShipmentDate, ContainerNumber=@ContainerNumber, Courier=@Courier WHERE Id=@Id", thisConn)
                    thisCmd.Parameters.AddWithValue("@Id", id)
                    thisCmd.Parameters.AddWithValue("@ShipmentNumber", shipNumber)
                    thisCmd.Parameters.AddWithValue("@ShipmentDate", If(String.IsNullOrEmpty(shipDate), CType(DBNull.Value, Object), shipDate))
                    thisCmd.Parameters.AddWithValue("@ContainerNumber", conNumber)
                    thisCmd.Parameters.AddWithValue("@Courier", courier)
                    thisCmd.ExecuteNonQuery()
                End Using

                Using thisCmd As SqlCommand = New SqlCommand("DELETE FROM OrderSales WHERE Id=@Id; INSERT INTO OrderSales VALUES (@Id, @SellPrice, @BuyPrice, @FactoryPrice, @SellPaid, @BuyPaid, @FactoryPaid, NULL, NULL, NULL)", thisConn)
                    thisCmd.Parameters.AddWithValue("@Id", id)
                    thisCmd.Parameters.AddWithValue("@SellPrice", finalSell)
                    thisCmd.Parameters.AddWithValue("@BuyPrice", finalBuy)
                    thisCmd.Parameters.AddWithValue("@FactoryPrice", finalFactory)
                    thisCmd.Parameters.AddWithValue("@SellPaid", 0)
                    thisCmd.Parameters.AddWithValue("@BuyPaid", 0)
                    thisCmd.Parameters.AddWithValue("@FactoryPaid", 0)
                    thisCmd.ExecuteNonQuery()
                End Using

                thisConn.Close()
            End Using

            Dim dataLog As Object() = {"OrderHeaders", id, "2", "Order Shipment"}
            settingClass.Logs(dataLog)
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub JournalClosed()
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand("UPDATE Journals SET Status = 'Closed' WHERE CreatedDate >= DATEADD(DAY, -(DATEDIFF(DAY, '19000101', GETDATE()) % 7) - 7, CAST(GETDATE() AS DATE)) AND CreatedDate < DATEADD(DAY, -(DATEDIFF(DAY, '19000101', GETDATE()) % 7), CAST(GETDATE() AS DATE)) AND Status = 'Open';", thisConn)
                    thisConn.Open()
                    thisCmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub JournalSummary()
        Try
            Dim salesData As DataTable = settingClass.GetDataTable("SELECT Id FROM Logins WHERE RoleId=4 AND LevelId=2")
            For i As Integer = 0 To salesData.Rows.Count - 1
                Dim mailingClass As New MailingClass

                Dim loginId As String = salesData.Rows(i)("Id").ToString()
                mailingClass.JournalSummary(loginId)
            Next
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub DeleteBooking()
        Try
            Dim bookingData As DataTable = settingClass.GetDataTable("SELECT Id FROM Bookings WHERE CAST(DATEADD(DAY, 7, CreatedDate) AS DATE) = CAST(GETDATE() AS DATE) ORDER BY Id ASC")
            For i As Integer = 0 To bookingData.Rows.Count - 1
                Dim mailingClass As New MailingClass

                Dim bookingId As String = bookingData.Rows(i)("Id").ToString()
                mailingClass.DeleteBooking(bookingId)

                Using thisConn As New SqlConnection(myConn)
                    Using thisCmd As New SqlCommand("UPDATE Bookings SET Status='Deleted' WHERE Id=@Id;", thisConn)
                        thisCmd.Parameters.AddWithValue("@Id", bookingId)
                        thisConn.Open()
                        thisCmd.ExecuteNonQuery()
                    End Using
                End Using

                Dim dataLog As Object() = {"Bookings", bookingId, Session("LoginId").ToString(), "Booking Deleted"}
                settingClass.Logs(dataLog)
            Next
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub JournalReport()
        Try
            Dim mailingClass As New MailingClass
            mailingClass.JournalReport()
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub FabricStock(inventoryId As String)
        Try
            If String.IsNullOrEmpty(inventoryId) Then

            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub ReminderTicket()
        Try
            Dim ticketData As DataTable = settingClass.GetDataTable("SELECT Tickets.Id AS TicketId FROM Tickets WHERE Tickets.Status='Open' AND EXISTS (SELECT 1 FROM TicketMessages WHERE TicketMessages.TicketId=Tickets.Id AND TicketMessages.SenderType='Internal' AND TicketMessages.CreatedDate<=DATEADD(HOUR, -1, GETDATE()) AND (TicketMessages.ReadBy IS NULL OR LTRIM(RTRIM(TicketMessages.ReadBy))='')) ORDER BY Tickets.CreatedDate DESC;")
            For i As Integer = 0 To ticketData.Rows.Count - 1
                Dim mailingClass As New MailingClass

                Dim ticketId As String = ticketData.Rows(i)("TicketId").ToString()
                mailingClass.TicketReminder(ticketId)
            Next
        Catch ex As Exception
        End Try
    End Sub
End Class
