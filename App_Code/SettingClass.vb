Imports System.Data
Imports System.Data.SqlClient
Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports iTextSharp.text
Imports iTextSharp.text.pdf

Public Class SettingClass
    Dim myConn As String = ConfigurationManager.ConnectionStrings("DefaultConnection").ConnectionString

    Public Function GetDataRow(thisString As String) As DataRow
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using thisAdapter As New SqlDataAdapter(thisCmd)
                        Dim thisTable As New DataTable()
                        thisAdapter.Fill(thisTable)
                        If thisTable.Rows.Count > 0 Then
                            Return thisTable.Rows(0)
                        Else
                            Return Nothing
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

    Public Function GetDataRowSP(spName As String, params As List(Of SqlParameter)) As DataRow
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand(spName, thisConn)
                    thisCmd.CommandType = CommandType.StoredProcedure
                    thisCmd.Parameters.AddRange(params.ToArray())
                    Using thisAdapter As New SqlDataAdapter(thisCmd)
                        Dim thisTable As New DataTable()
                        thisAdapter.Fill(thisTable)
                        If thisTable.Rows.Count > 0 Then
                            Return thisTable.Rows(0)
                        End If
                    End Using
                End Using
            End Using
        Catch ex As Exception
        End Try
        Return Nothing
    End Function

    Public Function GetDataTable(thisString As String) As DataTable
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using thisAdapter As New SqlDataAdapter(thisCmd)
                        Dim thisTable As New DataTable()
                        thisAdapter.Fill(thisTable)
                        Return thisTable
                    End Using
                End Using
            End Using
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

    Public Function GetDataTableSP(spName As String, params As List(Of SqlParameter)) As DataTable
        Dim thisTable As New DataTable()
        Try
            Using thisConn As New SqlConnection(myConn)
                Using thisCmd As New SqlCommand(spName, thisConn)
                    thisCmd.CommandType = CommandType.StoredProcedure
                    If params IsNot Nothing Then
                        If params.Count > 0 Then
                            thisCmd.Parameters.AddRange(params.ToArray())
                        End If
                    End If
                    Using thisAdapter As New SqlDataAdapter(thisCmd)
                        thisAdapter.Fill(thisTable)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            thisTable = New DataTable()
        End Try
        Return thisTable
    End Function

    Public Function GetItemData(thisString As String) As String
        Dim result As String = String.Empty
        Try
            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using rdResult = thisCmd.ExecuteReader
                        While rdResult.Read
                            result = rdResult.Item(0).ToString()
                        End While
                    End Using
                End Using
                thisConn.Close()
            End Using
        Catch ex As Exception
            result = String.Empty
        End Try
        Return result
    End Function

    Public Function GetItemData_Integer(thisString As String) As Integer
        Dim result As Integer = 0
        Try
            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using rdResult = thisCmd.ExecuteReader
                        While rdResult.Read
                            result = rdResult.Item(0)
                        End While
                    End Using
                End Using
                thisConn.Close()
            End Using
        Catch ex As Exception
            result = 0
        End Try
        Return result
    End Function

    Public Function GetItemData_Decimal(thisString As String) As Decimal
        Dim result As Double = 0D
        Try
            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using rdResult = thisCmd.ExecuteReader
                        While rdResult.Read
                            result = rdResult.Item(0)
                        End While
                    End Using
                End Using
                thisConn.Close()
            End Using
        Catch ex As Exception
            result = 0D
        End Try
        Return result
    End Function

    Public Function GetItemData_Boolean(thisString As String) As Boolean
        Dim result As Boolean = False
        Try
            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using rdResult = thisCmd.ExecuteReader
                        While rdResult.Read
                            result = rdResult.Item(0)
                        End While
                    End Using
                End Using
                thisConn.Close()
            End Using
        Catch ex As Exception
            result = False
        End Try
        Return result
    End Function

    Public Function CreateId(thisString As String) As String
        Dim result As String = String.Empty
        Try
            Dim id As Integer = 0
            Using thisConn As New SqlConnection(myConn)
                thisConn.Open()
                Using thisCmd As New SqlCommand(thisString, thisConn)
                    Using rdResult As SqlDataReader = thisCmd.ExecuteReader()
                        If rdResult.Read() Then
                            Integer.TryParse(rdResult(0).ToString(), id)
                        End If
                    End Using
                End Using
            End Using
            result = (id + 1).ToString()
        Catch ex As Exception
            result = String.Empty
        End Try
        Return result
    End Function

    Public Sub Logs(data As Object())
        Try
            If data.Length = 4 Then
                Dim type As String = Convert.ToString(data(0))
                Dim dataId As String = Convert.ToString(data(1))
                Dim loginId As String = Convert.ToString(data(2))
                Dim description As String = Convert.ToString(data(3))

                Using thisConn As SqlConnection = New SqlConnection(myConn)
                    Using thisCmd As SqlCommand = New SqlCommand("INSERT INTO Logs VALUES (NEWID(), @Type, @DataId, @ActionBy, GETDATE(), @Description)", thisConn)
                        thisCmd.Parameters.AddWithValue("@Type", type)
                        thisCmd.Parameters.AddWithValue("@DataId", If(String.IsNullOrEmpty(dataId), CType(DBNull.Value, Object), dataId))
                        thisCmd.Parameters.AddWithValue("@ActionBy", loginId)
                        thisCmd.Parameters.AddWithValue("@Description", description)
                        thisConn.Open()
                        thisCmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        Catch ex As Exception
        End Try
    End Sub

    Public Sub RefreshSalesData(companyId As String)
        Try
            If Not String.IsNullOrEmpty(companyId) Then
                Using thisConn As New SqlConnection(myConn)
                    Using thisCmd As New SqlCommand("sp_Sales_Refresh", thisConn)
                        thisCmd.CommandType = CommandType.StoredProcedure
                        thisCmd.Parameters.AddWithValue("@CompanyId", companyId)
                        thisConn.Open()
                        thisCmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        Catch ex As Exception
        End Try
    End Sub

    Public Sub UpdateOrderFactory(headerId As String)
        Try
            Try
                Dim factoryList As New List(Of String)

                Dim detailData As DataTable = GetDataTable("SELECT OrderDetails.*, Products.Name AS ProductName, Designs.Name AS DesignName, Blinds.Name AS BlindName FROM OrderDetails LEFT JOIN Products ON OrderDetails.ProductId=Products.Id LEFT JOIN Designs ON Products.DesignId=Designs.Id LEFT JOIN Blinds ON Products.DesignId=Blinds.Id WHERE OrderDetails.HeaderId='" & headerId & "' AND OrderDetails.Active=1")
                For iDetail As Integer = 0 To detailData.Rows.Count - 1
                    Dim designName As String = detailData.Rows(iDetail)("DesignName").ToString()
                    Dim blindName As String = detailData.Rows(iDetail)("BlindName").ToString()

                    Dim isBig As Boolean = False
                    Dim isAustralia As Boolean = False
                    Dim isTaiwan As Boolean = False
                    Dim isChina As Boolean = False

                    If designName = "Aluminium Blind" OrElse designName = "Design Shades" OrElse designName = "Linea Valance" OrElse designName = "Panel Glide" OrElse designName = "Pelmet" OrElse designName = "Roman Blind" OrElse designName = "Soft Roman" OrElse designName = "Privacy Venetian" OrElse designName = "Venetian Blind" OrElse designName = "Vertical" OrElse designName = "Roller Blind" OrElse designName = "Sample" OrElse designName = "Skyline Shutter Express" OrElse designName = "Outdoor" OrElse designName = "Saphora Drape" OrElse designName = "Roller Horizon" OrElse designName = "Venetian Part" Then
                        isBig = True
                    End If

                    If designName = "Cellular Shades" Then
                        Dim fabricColourId As String = detailData.Rows(iDetail)("FabricColourId").ToString()
                        Dim fabricFactory As String = GetItemData("SELECT Factory FROM FabricColours WHERE Id='" & fabricColourId & "'")

                        If fabricFactory = "Express" Then isBig = True
                        If fabricFactory = "Regular" Then isTaiwan = True
                    End If

                    If designName = "Curtain" Then
                        Dim fabricColourId As String = detailData.Rows(iDetail)("FabricColourId").ToString()
                        Dim fabricColourIdB As String = detailData.Rows(iDetail)("FabricColourIdB").ToString()

                        Dim trackType As String = detailData.Rows(iDetail)("TrackType").ToString()
                        Dim trackTypeB As String = detailData.Rows(iDetail)("TrackTypeB").ToString()

                        Dim fabricFactory As String = String.Empty
                        Dim fabricFactoryB As String = String.Empty

                        If fabricColourId <> "" Then
                            fabricFactory = GetItemData("SELECT Factory FROM FabricColours WHERE Id='" & fabricColourId & "'")
                        End If

                        If fabricColourIdB <> "" Then
                            fabricFactoryB = GetItemData("SELECT Factory FROM FabricColours WHERE Id='" & fabricColourIdB & "'")
                        End If

                        If fabricFactory = "Express" Then
                            isBig = True
                        ElseIf fabricFactory = "Regular" Then
                            isAustralia = True
                        End If

                        If fabricFactoryB = "Express" Then
                            isBig = True
                        ElseIf fabricFactoryB = "Regular" Then
                            isAustralia = True
                        End If

                        If trackType = "Standard Track" Then
                            isAustralia = True
                        ElseIf trackType = "Motorised Track" Then
                            isBig = True
                        End If

                        If trackTypeB = "Standard Track" Then
                            isAustralia = True
                        ElseIf trackTypeB = "Motorised Track" Then
                            isBig = True
                        End If
                    End If

                    If designName = "Skyline Shutter Ocean" OrElse designName = "Evolve Shutter Ocean" Then
                        isChina = True
                    End If

                    If designName = "Door" OrElse designName = "Window" Then
                        Dim frameColour As String = detailData.Rows(iDetail)("FrameColour").ToString()

                        If frameColour.Contains("Regular") Then isAustralia = True
                        If frameColour.Contains("Express") Then isBig = True
                    End If

                    If isBig AndAlso Not factoryList.Contains("BIG") Then
                        factoryList.Add("BIG")
                    End If

                    If isTaiwan AndAlso Not factoryList.Contains("TAIWAN") Then
                        factoryList.Add("TAIWAN")
                    End If

                    If isAustralia AndAlso Not factoryList.Contains("AUS") Then
                        factoryList.Add("AUS")
                    End If

                    If isChina AndAlso Not factoryList.Contains("CHINA") Then
                        factoryList.Add("CHINA")
                    End If
                Next

                Dim factory As String = String.Join(", ", factoryList)

                Using thisConn As SqlConnection = New SqlConnection(myConn)
                    Using thisCmd As SqlCommand = New SqlCommand("UPDATE OrderHeaders SET OrderFactory=@OrderFactory WHERE Id=@Id", thisConn)
                        thisCmd.Parameters.AddWithValue("@Id", headerId)
                        thisCmd.Parameters.AddWithValue("@OrderFactory", factory)
                        thisConn.Open()
                        thisCmd.ExecuteNonQuery()
                    End Using
                End Using
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
    End Sub

    Public Function JournalSummary_PDF(salesId As String, startDate As Date, endDate As Date) As Byte()
        Try
            Using ms As New MemoryStream()
                Dim salesName As String = "ALL SALES"

                If Not String.IsNullOrWhiteSpace(salesId) Then
                    salesName = GetItemData("SELECT FullName FROM Logins WHERE Id='" & salesId.Replace("'", "''") & "'")
                    If String.IsNullOrWhiteSpace(salesName) Then salesName = "ALL SALES"
                End If

                Dim pageTitle As String = "JOURNAL SUMMARY"
                Dim doc As New Document(PageSize.A4.Rotate(), 25, 25, 125, 55)
                Dim writer As PdfWriter = PdfWriter.GetInstance(doc, ms)

                Dim pageEvent As New JournalEvents() With {
                    .PageTitle = pageTitle,
                    .PageSales = salesName,
                    .PageStartDate = startDate,
                    .PageEndDate = endDate
                }

                writer.PageEvent = pageEvent
                doc.Open()

                Dim table As New PdfPTable(4)
                table.WidthPercentage = 100
                table.SetWidths(New Single() {0.14F, 0.15F, 0.33F, 0.38F})
                table.HeaderRows = 1
                table.SplitLate = False
                table.KeepTogether = False
                table.SpacingBefore = 5
                table.SpacingAfter = 5

                Dim headerFont As New Font(Font.FontFamily.HELVETICA, 8, Font.BOLD, BaseColor.WHITE)
                Dim bodyFont As New Font(Font.FontFamily.HELVETICA, 8, Font.NORMAL, New BaseColor(51, 65, 85))
                Dim emptyFont As New Font(Font.FontFamily.HELVETICA, 9, Font.ITALIC, New BaseColor(107, 114, 128))
                Dim headerBackground As New BaseColor(36, 52, 71)
                Dim alternateBackground As New BaseColor(248, 250, 252)
                Dim borderColor As New BaseColor(226, 232, 240)

                Dim headers As String() = {"JOURNAL DATE", "ACTIVITY", "CUSTOMER NAME", "DESCRIPTION"}

                For Each header As String In headers
                    Dim cell As New PdfPCell(New Phrase(header, headerFont))
                    cell.BackgroundColor = headerBackground
                    cell.HorizontalAlignment = Element.ALIGN_CENTER
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE
                    cell.PaddingTop = 9
                    cell.PaddingBottom = 9
                    cell.PaddingLeft = 5
                    cell.PaddingRight = 5
                    cell.BorderColor = borderColor
                    cell.BorderWidth = 0.5F
                    cell.Border = Rectangle.BOX
                    table.AddCell(cell)
                Next

                Dim params As New List(Of SqlParameter) From {
                    New SqlParameter("@LoginId", If(String.IsNullOrWhiteSpace(salesId), CType(DBNull.Value, Object), salesId))
                }
                Dim thisData As DataTable = GetDataTableSP("sp_Journals_Summary", params)

                If thisData.Rows.Count > 0 Then
                    For i As Integer = 0 To thisData.Rows.Count - 1
                        Dim row As DataRow = thisData.Rows(i)

                        Dim createdDate As String = Convert.ToDateTime(row("CreatedDate")).ToString("dd MMM yyyy")
                        Dim activity As String = If(IsDBNull(row("Activity")), "", row("Activity").ToString())
                        Dim customerName As String = If(IsDBNull(row("CustomerName")), "", row("CustomerName").ToString())
                        Dim description As String = If(IsDBNull(row("Description")), "", row("Description").ToString())

                        Dim rowBackground As BaseColor = If(i Mod 2 = 0, BaseColor.WHITE, alternateBackground)
                        Dim values As String() = {createdDate, activity, customerName, description}

                        For col As Integer = 0 To values.Length - 1
                            Dim cell As New PdfPCell(New Phrase(If(String.IsNullOrWhiteSpace(values(col)), "-", values(col)), bodyFont))
                            cell.BackgroundColor = rowBackground
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE
                            cell.PaddingTop = 7
                            cell.PaddingBottom = 7
                            cell.PaddingLeft = 6
                            cell.PaddingRight = 6
                            cell.BorderColor = borderColor
                            cell.BorderWidth = 0.5F
                            cell.Border = Rectangle.BOX
                            If col = 0 OrElse col = 1 Then
                                cell.HorizontalAlignment = Element.ALIGN_CENTER
                            Else
                                cell.HorizontalAlignment = Element.ALIGN_LEFT
                            End If

                            table.AddCell(cell)
                        Next
                    Next
                Else
                    Dim emptyCell As New PdfPCell(New Phrase("No journal records found for the selected period.", emptyFont))
                    emptyCell.Colspan = 5
                    emptyCell.HorizontalAlignment = Element.ALIGN_CENTER
                    emptyCell.VerticalAlignment = Element.ALIGN_MIDDLE
                    emptyCell.PaddingTop = 18
                    emptyCell.PaddingBottom = 18
                    emptyCell.BackgroundColor = alternateBackground
                    emptyCell.BorderColor = borderColor
                    emptyCell.BorderWidth = 0.5F
                    table.AddCell(emptyCell)
                End If

                doc.Add(table)
                doc.Close()

                Return ms.ToArray()
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("JournalSummary_PDF Error: " & ex.ToString())
        Return New Byte() {}
        End Try
    End Function

    Public Function JournalReport_PDF(startDate As Date, endDate As Date) As Byte()
        Try
            Using ms As New MemoryStream()
                Dim salesName As String = "ALL SALES"
                Dim pageTitle As String = "JOURNAL REPORT"

                Dim doc As New Document(PageSize.A4.Rotate(), 25, 25, 125, 55)
                Dim writer As PdfWriter = PdfWriter.GetInstance(doc, ms)

                Dim pageEvent As New JournalEvents() With {
                    .PageTitle = pageTitle,
                    .PageSales = salesName,
                    .PageStartDate = startDate,
                    .PageEndDate = endDate
                }

                writer.PageEvent = pageEvent
                doc.Open()

                Dim headerFont As New Font(Font.FontFamily.HELVETICA, 8, Font.BOLD, BaseColor.WHITE)
                Dim bodyFont As New Font(Font.FontFamily.HELVETICA, 8, Font.NORMAL, New BaseColor(51, 65, 85))
                Dim emptyFont As New Font(Font.FontFamily.HELVETICA, 9, Font.ITALIC, New BaseColor(107, 114, 128))
                Dim salesFont As New Font(Font.FontFamily.HELVETICA, 10, Font.BOLD, New BaseColor(23, 74, 117))

                Dim headerBackground As New BaseColor(36, 52, 71)
                Dim alternateBackground As New BaseColor(248, 250, 252)
                Dim borderColor As New BaseColor(226, 232, 240)
                Dim salesBackground As New BaseColor(232, 241, 250)
                Dim salesBorder As New BaseColor(0, 112, 192)

                Dim headers As String() = {"SALES NAME", "JOURNAL DATE", "ACTIVITY", "CUSTOMER NAME", "DESCRIPTION"}

                Dim thisData As DataTable = GetDataTableSP("sp_Journals_Report", Nothing)

                If thisData.Rows.Count > 0 Then
                    ' GET DISTINCT SALES
                    Dim salesData As DataTable = thisData.DefaultView.ToTable(True, "CreatedBy", "CreatedByFull")

                    For Each salesRow As DataRow In salesData.Rows

                        Dim salesId As Integer = Convert.ToInt32(salesRow("CreatedBy"))
                        Dim currentSalesName As String = salesRow("CreatedByFull").ToString()

                        Dim salesRows() As DataRow = thisData.Select("CreatedBy = " & salesId)

                        ' SALES TABLE
                        Dim table As New PdfPTable(5)
                        table.WidthPercentage = 100
                        table.SetWidths(New Single() {0.2F, 0.14F, 0.15F, 0.23F, 0.28F})
                        table.HeaderRows = 2
                        table.SplitLate = False
                        table.KeepTogether = False
                        table.SpacingBefore = 10
                        table.SpacingAfter = 10

                        ' SALES TITLE
                        Dim salesCell As New PdfPCell(New Phrase("SALES: " & currentSalesName.ToUpper(), salesFont))
                        salesCell.Colspan = 5
                        salesCell.BackgroundColor = salesBackground
                        salesCell.BorderColor = salesBorder
                        salesCell.BorderWidth = 0.8F
                        salesCell.BorderWidthLeft = 3.0F
                        salesCell.HorizontalAlignment = Element.ALIGN_LEFT
                        salesCell.VerticalAlignment = Element.ALIGN_MIDDLE
                        salesCell.PaddingTop = 8
                        salesCell.PaddingBottom = 8
                        salesCell.PaddingLeft = 10
                        salesCell.PaddingRight = 6
                        table.AddCell(salesCell)

                        ' TABLE HEADER
                        For Each header As String In headers

                            Dim cell As New PdfPCell(New Phrase(header, headerFont))
                            cell.BackgroundColor = headerBackground
                            cell.HorizontalAlignment = Element.ALIGN_CENTER
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE
                            cell.PaddingTop = 9
                            cell.PaddingBottom = 9
                            cell.PaddingLeft = 5
                            cell.PaddingRight = 5
                            cell.BorderColor = borderColor
                            cell.BorderWidth = 0.5F
                            cell.Border = Rectangle.BOX

                            table.AddCell(cell)
                        Next

                        ' TABLE BODY
                        Dim rowIndex As Integer = 0

                        For Each row As DataRow In salesRows
                            Dim createdBy As String = If(IsDBNull(row("CreatedByFull")), "", row("CreatedByFull").ToString())
                            Dim createdDate As String = Convert.ToDateTime(row("CreatedDate")).ToString("dd MMM yyyy")
                            Dim activity As String = If(IsDBNull(row("Activity")), "", row("Activity").ToString())
                            Dim customerName As String = If(IsDBNull(row("CustomerName")), "", row("CustomerName").ToString())
                            Dim description As String = If(IsDBNull(row("Description")), "", row("Description").ToString())

                            Dim rowBackground As BaseColor = If(rowIndex Mod 2 = 0, BaseColor.WHITE, alternateBackground)

                            Dim values As String() = {
                                createdBy,
                                createdDate,
                                activity,
                                customerName,
                                description
                            }

                            For col As Integer = 0 To values.Length - 1
                                Dim cell As New PdfPCell(New Phrase(If(String.IsNullOrWhiteSpace(values(col)), "-", values(col)), bodyFont))

                                cell.BackgroundColor = rowBackground
                                cell.VerticalAlignment = Element.ALIGN_MIDDLE
                                cell.PaddingTop = 7
                                cell.PaddingBottom = 7
                                cell.PaddingLeft = 6
                                cell.PaddingRight = 6
                                cell.BorderColor = borderColor
                                cell.BorderWidth = 0.5F
                                cell.Border = Rectangle.BOX

                                If col = 0 OrElse col = 1 OrElse col = 2 Then
                                    cell.HorizontalAlignment = Element.ALIGN_CENTER
                                Else
                                    cell.HorizontalAlignment = Element.ALIGN_LEFT
                                End If

                                table.AddCell(cell)
                            Next

                            rowIndex += 1
                        Next
                        doc.Add(table)
                    Next
                Else
                    Dim emptyTable As New PdfPTable(1)
                    emptyTable.WidthPercentage = 100

                    Dim emptyCell As New PdfPCell(New Phrase("No journal records found for the selected period.", emptyFont))
                    emptyCell.HorizontalAlignment = Element.ALIGN_CENTER
                    emptyCell.VerticalAlignment = Element.ALIGN_MIDDLE
                    emptyCell.PaddingTop = 18
                    emptyCell.PaddingBottom = 18
                    emptyCell.BackgroundColor = alternateBackground
                    emptyCell.BorderColor = borderColor
                    emptyCell.BorderWidth = 0.5F

                    emptyTable.AddCell(emptyCell)
                    doc.Add(emptyTable)
                End If
                doc.Close()

                Return ms.ToArray()
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("JournalReport_PDF Error: " & ex.ToString())
            Return New Byte() {}
        End Try
    End Function


    ' MAILING
    Public Sub JournalSummary(salesId As String)
        Try
            If String.IsNullOrEmpty(salesId) Then Exit Sub

            Dim loginData As DataRow = GetDataRow("SELECT * FROM Logins WHERE Id='" & salesId & "'")
            If loginData Is Nothing Then Exit Sub

            Dim mailData As DataRow = GetDataRow("SELECT * FROM Mailings WHERE CompanyId='2' AND Name='Journal Summary' AND Status='Active'")
            If mailData Is Nothing Then Exit Sub

            Dim mailServer As String = mailData("Server").ToString()
            Dim mailHost As String = mailData("Host").ToString()
            Dim mailPort As Integer = mailData("Port")

            Dim mailAccount As String = mailData("Account").ToString()
            Dim mailPassword As String = mailData("Password").ToString()
            Dim mailAlias As String = mailData("Alias").ToString()
            Dim mailSubject As String = mailData("Subject").ToString()

            Dim mailTo As String = mailData("To").ToString()
            Dim mailCc As String = mailData("Cc").ToString()
            Dim mailBcc As String = mailData("Bcc").ToString()

            Dim mailNetworkCredentials As Boolean = mailData("NetworkCredentials")
            Dim mailDefaultCredentials As Boolean = mailData("DefaultCredentials")
            Dim mailEnableSSL As Boolean = mailData("EnableSSL")

            Dim params As New List(Of SqlParameter) From {
                New SqlParameter("@LoginId", salesId)
            }
            Dim journalData As DataTable = GetDataTableSP("sp_Journals_Summary_Group", params)
            If journalData.Rows.Count = 0 Then Exit Sub

            Dim salesName As String = GetItemData("SELECT FullName FROM Logins WHERE Id='" & salesId & "'")
            Dim salesMail As String = GetItemData("SELECT Email FROM Logins WHERE Id='" & salesId & "'")
            If String.IsNullOrEmpty(salesMail) Then Exit Sub

            Dim mailBody As String = String.Empty

            Dim today As Date = Date.Today
            Dim startDate As Date = today.AddDays(1 - CInt(today.DayOfWeek) - 7)
            Dim endDate As Date = startDate.AddDays(6)

            Dim period As String = startDate.ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture) & " - " & endDate.ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture)

            mailBody &= "<div style='font-family:Cambria; font-size:16px;'>"
            mailBody &= "<p>Hi <b>" & salesName & "</b>,</p>"
            mailBody &= "<p>Please find below a summary of the journals recorded this week for the period <b>" & period & "</b>.</p>"
            mailBody &= "</div>"
            mailBody &= "<br />"

            mailBody &= "<table style='border-collapse:collapse; width:100%; font-family:Cambria; font-size:16px;'>"
            mailBody &= "<tr style='background-color:#00B0F0; color:black; font-weight:bold; text-align:center;'>"
            mailBody &= "<th style='border:1px solid #000; padding:6px;'>No</th>"
            mailBody &= "<th style='border:1px solid #000; padding:6px;'>Journal Date</th>"
            mailBody &= "<th style='border:1px solid #000; padding:6px;'>Activity</th>"
            mailBody &= "<th style='border:1px solid #000; padding:6px;'>Customer</th>"
            mailBody &= "<th style='border:1px solid #000; padding:6px;'>Total Customer</th>"
            mailBody &= "</tr>"

            Dim no As Integer = 1
            For i As Integer = 0 To journalData.Rows.Count - 1
                mailBody &= "<tr>"
                mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & no & "</td>"
                mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & Convert.ToDateTime(journalData.Rows(i)("JournalDate")).ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture) & "</td>"
                mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & journalData.Rows(i)("Activity").ToString() & "</td>"
                mailBody &= "<td style='border:1px solid #000; padding:6px;'>" & journalData.Rows(i)("CustomerName").ToString() & "</td>"
                mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & journalData.Rows(i)("Total").ToString() & "</td>"
                mailBody &= "</tr>"
                no += 1
            Next
            mailBody &= "</table>"

            mailBody &= "<br /><br /><br />"

            mailBody &= "<span style='font-family: Cambria; font-size:16px;'>Kind Regards,</span>"
            mailBody &= "<br /><br /><br />"
            mailBody &= "<span style='font-family: Cambria; font-size:16px; font-weight: bold;'>Reza Andika Pratama</span>"

            Dim myMail As New MailMessage()
            myMail.Subject = String.Format("JOURNAL SUMMARY")
            myMail.From = New MailAddress(mailServer, mailAlias)

            myMail.To.Add(salesMail)

            If Not String.IsNullOrEmpty(mailCc) Then
                For Each thisMail In mailCc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.CC.Add(thisMail.Trim())
                Next
            End If

            If Not String.IsNullOrEmpty(mailBcc) Then
                For Each thisMail In mailBcc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.Bcc.Add(thisMail.Trim())
                Next
            End If

            myMail.IsBodyHtml = True
            myMail.Body = mailBody

            Dim pdfBytes As Byte() = JournalSummary_PDF(salesId, startDate, endDate)

            Dim ms As New MemoryStream(pdfBytes)
            Dim attach As New Attachment(ms, "JOURNAL SUMMARY - " & salesName.ToUpper() & ".pdf", "application/pdf")
            myMail.Attachments.Add(attach)

            Dim smtpClient As New SmtpClient()
            smtpClient.Host = mailHost
            smtpClient.Port = mailPort
            smtpClient.EnableSsl = mailEnableSSL
            smtpClient.DeliveryMethod = SmtpDeliveryMethod.Network
            smtpClient.Timeout = 120000

            If mailNetworkCredentials Then
                smtpClient.UseDefaultCredentials = False
                smtpClient.Credentials = New NetworkCredential(mailAccount, mailPassword)
            Else
                smtpClient.UseDefaultCredentials = mailDefaultCredentials
            End If

            smtpClient.Send(myMail)
        Catch ex As Exception
        End Try
    End Sub

    Public Sub JournalReport()
        Try
            Dim mailData As DataRow = GetDataRow("SELECT * FROM Mailings WHERE CompanyId='2' AND Name='Journal Report' AND Status='Active'")
            If mailData Is Nothing Then Exit Sub

            Dim mailServer As String = mailData("Server").ToString()
            Dim mailHost As String = mailData("Host").ToString()
            Dim mailPort As Integer = mailData("Port")

            Dim mailAccount As String = mailData("Account").ToString()
            Dim mailPassword As String = mailData("Password").ToString()
            Dim mailAlias As String = mailData("Alias").ToString()
            Dim mailSubject As String = mailData("Subject").ToString()

            Dim mailTo As String = mailData("To").ToString()
            Dim mailCc As String = mailData("Cc").ToString()
            Dim mailBcc As String = mailData("Bcc").ToString()

            Dim mailNetworkCredentials As Boolean = mailData("NetworkCredentials")
            Dim mailDefaultCredentials As Boolean = mailData("DefaultCredentials")
            Dim mailEnableSSL As Boolean = mailData("EnableSSL")

            Dim journalData As DataTable = GetDataTableSP("sp_Journals_Report_Group", Nothing)
            If journalData.Rows.Count = 0 Then Exit Sub

            Dim mailBody As String = String.Empty

            Dim today As Date = Date.Today
            Dim startDate As Date = today.AddDays(1 - CInt(today.DayOfWeek) - 7)
            Dim endDate As Date = startDate.AddDays(6)

            Dim period As String = startDate.ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture) & " - " & endDate.ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture)

            mailBody &= "<div style='font-family:Cambria; font-size:16px;'>"
            mailBody &= "<p>Hi <b>Matt McCamey</b>,</p>"
            mailBody &= "<p>Please find below a summary of the journals recorded this week for the period <b>" & period & "</b>.</p>"
            mailBody &= "</div>"
            mailBody &= "<br />"

            ' GROUP BY SALES
            Dim salesData As DataTable = journalData.DefaultView.ToTable(True, "CreatedBy", "FullName")

            For Each salesRow As DataRow In salesData.Rows

                Dim salesId As Integer = Convert.ToInt32(salesRow("CreatedBy"))
                Dim salesRows() As DataRow = journalData.Select("CreatedBy = " & salesId)

                mailBody &= "<table cellpadding='0' cellspacing='0' style='border-collapse:collapse; width:100%; margin:15px 0 8px 0;'>"
                mailBody &= "<tr>"
                mailBody &= "<td style='background-color:#E8F1FA; border-left:5px solid #0070C0; padding:8px 12px; font-family:Cambria; font-size:16px; font-weight:bold; color:#174A75;'>"
                mailBody &= "SALES: " & System.Web.HttpUtility.HtmlEncode(salesRow("FullName").ToString()).ToUpper()
                mailBody &= "</td>"
                mailBody &= "</tr>"
                mailBody &= "</table>"

                ' TABLE
                mailBody &= "<table style='border-collapse:collapse; width:100%; font-family:Cambria; font-size:16px;'>"

                ' HEADER
                mailBody &= "<tr style='background-color:#00B0F0; color:black; font-weight:bold; text-align:center;'>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>No</th>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>Journal Date</th>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>Sales Name</th>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>Activity</th>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>Customer</th>"
                mailBody &= "<th style='border:1px solid #000; padding:6px;'>Total Customer</th>"
                mailBody &= "</tr>"

                Dim no As Integer = 1

                For Each row As DataRow In salesRows
                    mailBody &= "<tr>"

                    mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & no & "</td>"
                    mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & Convert.ToDateTime(row("JournalDate")).ToString("dd MMM yyyy", System.Globalization.CultureInfo.InvariantCulture) & "</td>"
                    mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & System.Web.HttpUtility.HtmlEncode(row("FullName").ToString()) & "</td>"
                    mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & System.Web.HttpUtility.HtmlEncode(row("Activity").ToString()) & "</td>"
                    mailBody &= "<td style='border:1px solid #000; padding:6px;'>" & System.Web.HttpUtility.HtmlEncode(row("CustomerName").ToString()) & "</td>"
                    mailBody &= "<td style='border:1px solid #000; padding:6px; text-align:center;'>" & row("Total").ToString() & "</td>"
                    mailBody &= "</tr>"

                    no += 1
                Next

                mailBody &= "</table>"
                mailBody &= "<br /><br />"
            Next

            ' SIGNATURE
            mailBody &= "<br /><br />"
            mailBody &= "<span style='font-family:Cambria; font-size:16px;'>Kind Regards,</span>"
            mailBody &= "<br /><br /><br />"
            mailBody &= "<span style='font-family:Cambria; font-size:16px; font-weight:bold;'>Reza Andika Pratama</span>"

            Dim myMail As New MailMessage()
            myMail.Subject = String.Format("JOURNAL REPORT")
            myMail.From = New MailAddress(mailServer, mailAlias)

            myMail.To.Add(mailTo)

            If Not String.IsNullOrEmpty(mailCc) Then
                For Each thisMail In mailCc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.CC.Add(thisMail.Trim())
                Next
            End If

            If Not String.IsNullOrEmpty(mailBcc) Then
                For Each thisMail In mailBcc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.Bcc.Add(thisMail.Trim())
                Next
            End If

            myMail.IsBodyHtml = True
            myMail.Body = mailBody

            Dim pdfBytes As Byte() = JournalReport_PDF(startDate, endDate)

            Dim ms As New MemoryStream(pdfBytes)
            Dim attach As New Attachment(ms, "JOURNAL REPORT.pdf", "application/pdf")
            myMail.Attachments.Add(attach)

            Dim smtpClient As New SmtpClient()
            smtpClient.Host = mailHost
            smtpClient.Port = mailPort
            smtpClient.EnableSsl = mailEnableSSL
            smtpClient.DeliveryMethod = SmtpDeliveryMethod.Network
            smtpClient.Timeout = 120000

            If mailNetworkCredentials Then
                smtpClient.UseDefaultCredentials = False
                smtpClient.Credentials = New NetworkCredential(mailAccount, mailPassword)
            Else
                smtpClient.UseDefaultCredentials = mailDefaultCredentials
            End If

            smtpClient.Send(myMail)
        Catch ex As Exception
        End Try
    End Sub

    Public Sub DeleteBooking(bookingId As String)
        ' GANTI JUGA DI BOE BOOS
        Try
            If String.IsNullOrEmpty(bookingId) Then Exit Sub

            Dim bookingData As DataRow = GetDataRow("SELECT Bookings.*, FabricColours.Name AS FabricColourNames, Logins.FullName AS CreatedName, Customers.Name AS CustomerName, Customers.CompanyId AS CompanyId, Companys.Name AS CompanyName FROM Bookings LEFT JOIN Logins ON Bookings.CreatedBy=Logins.Id LEFT JOIN Customers ON Bookings.CustomerId=Customers.Id LEFT JOIN Companys ON Customers.CompanyId=Companys.Id LEFT JOIN FabricColours ON Bookings.Type = 'FabricColours' AND FabricColours.Id = TRY_CONVERT(INT, Bookings.DataId) WHERE Bookings.Id='" & bookingId & "'")
            If bookingData Is Nothing Then Exit Sub

            Dim customerId As String = bookingData("CustomerId").ToString()
            Dim customerName As String = bookingData("CustomerName").ToString()
            Dim createdName As String = bookingData("CreatedName").ToString()
            Dim companyId As String = bookingData("CompanyId").ToString()
            Dim companyName As String = bookingData("CompanyName").ToString()
            Dim dataName As String = bookingData("FabricColourNames").ToString()
            Dim bookingRoll As String = bookingData("Roll").ToString()
            Dim bookingDesc As String = bookingData("Description").ToString()

            Dim mailData As DataRow = GetDataRow("SELECT * FROM Mailings WHERE CompanyId='" & companyId & "' AND Name='Delete Booking' AND Status='Active'")
            If mailData Is Nothing Then Exit Sub

            Dim mailServer As String = mailData("Server").ToString()
            Dim mailHost As String = mailData("Host").ToString()
            Dim mailPort As Integer = mailData("Port")
            Dim mailAccount As String = mailData("Account").ToString()
            Dim mailPassword As String = mailData("Password").ToString()
            Dim mailAlias As String = mailData("Alias").ToString()
            Dim mailSubject As String = mailData("Subject").ToString()
            Dim mailTo As String = mailData("To").ToString()
            Dim mailCc As String = mailData("Cc").ToString()
            Dim mailBcc As String = mailData("Bcc").ToString()
            Dim mailNetworkCredentials As Boolean = mailData("NetworkCredentials")
            Dim mailDefaultCredentials As Boolean = mailData("DefaultCredentials")
            Dim mailEnableSSL As Boolean = mailData("EnableSSL")

            Dim mailBody As String = String.Empty

            mailBody &= "<html>"
            mailBody &= "<body style='margin:0; padding:0; background-color:#f5f6f8; font-family:Arial,Helvetica,sans-serif;'>"

            mailBody &= "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='background-color:#f5f6f8; padding:35px 15px;'>"
            mailBody &= "<tr><td align='center'>"

            mailBody &= "<table width='800' cellpadding='0' cellspacing='0' border='0' style='max-width:800px; width:100%; background-color:#ffffff;'>"

            ' Header
            mailBody &= "<tr>"
            mailBody &= "<td style='padding:35px 40px 28px; border-bottom:3px solid #263746;'>"
            mailBody &= "<div style='font-size:11px; letter-spacing:2px; color:#89939e; text-transform:uppercase;'>BOOKING NOTIFICATION</div>"
            mailBody &= "<div style='font-size:25px; line-height:1.4; font-weight:bold; color:#263746; margin-top:12px;'>Booking Successfully Deleted</div>"
            mailBody &= "<div style='font-size:13px; color:#7b8490; margin-top:8px;'>This booking has been successfully removed from our system.</div>"
            mailBody &= "</td>"
            mailBody &= "</tr>"

            ' Main Content
            mailBody &= "<tr>"
            mailBody &= "<td style='padding:35px 40px 20px;'>"

            mailBody &= "<div style='font-size:15px; color:#263746; line-height:1.6;'>Dear <b>" & customerName & "</b>,</div>"

            mailBody &= "<div style='font-size:14px; line-height:1.9; color:#626d79; margin-top:15px;'>"
            mailBody &= "We would like to inform you that your booking has been successfully deleted from our system."
            mailBody &= "<br /><br />"
            mailBody &= "Please refer to the booking details below for your records."
            mailBody &= "<br /><br />"
            mailBody &= "If you have any questions or require further assistance, please do not hesitate to contact our team."
            mailBody &= "</div>"

            ' Booking Information
            mailBody &= "<div style='font-size:12px; font-weight:bold; letter-spacing:1.2px; color:#263746; text-transform:uppercase; margin-top:30px; margin-bottom:15px;'>Booking Summary</div>"

            mailBody &= "<table width='100%' cellpadding='0' cellspacing='0' border='0' style='font-size:13px;'>"

            mailBody &= "<tr>"
            mailBody &= "<td width='38%' style='padding:12px 15px; background-color:#f7f8fa; color:#7b8490;'>Customer Name</td>"
            mailBody &= "<td style='padding:12px 15px; background-color:#f7f8fa; color:#263746; font-weight:bold;'>" & customerName & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#7b8490;'>Created By</td>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#263746; font-weight:bold;'>" & createdName & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#7b8490;'>Created Date</td>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#263746; font-weight:bold;'>" & Convert.ToDateTime(bookingData("CreatedDate")).ToString("dd MMM yyyy") & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#7b8490;'>Booking Data</td>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#263746; font-weight:bold;'>" & dataName & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#7b8490;'>Roll</td>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#263746; font-weight:bold;'>" & bookingRoll & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#7b8490;'>Description</td>"
            mailBody &= "<td style='padding:12px 15px; border-bottom:1px solid #edf0f2; color:#263746; font-weight:bold;'>" & bookingDesc & "</td>"
            mailBody &= "</tr>"

            mailBody &= "</table>"

            mailBody &= "</td>"
            mailBody &= "</tr>"

            ' Internal Team
            mailBody &= "<tr>"
            mailBody &= "<td style='padding:15px 40px 35px;'>"

            mailBody &= "<div style='padding-top:22px; border-top:1px solid #e9ecef;'>"

            mailBody &= "<div style='font-size:13px; font-weight:bold; color:#263746;'>Internal Team – Follow-up Required</div>"

            mailBody &= "<div style='font-size:13px; line-height:1.9; color:#626d79; margin-top:12px;'>"
            mailBody &= "Hi Team,"
            mailBody &= "<br /><br />"
            mailBody &= "The above booking has been deleted. Please take note of this change and ensure any related records, arrangements or pending actions are updated accordingly."
            mailBody &= "<br /><br />"
            mailBody &= "Thank you for your attention and cooperation."
            mailBody &= "</div>"

            mailBody &= "</div>"

            mailBody &= "</td>"
            mailBody &= "</tr>"

            ' Signature
            mailBody &= "<tr>"
            mailBody &= "<td style='padding:0 40px 35px;'>"

            mailBody &= "<div style='font-size:13px; color:#626d79; line-height:1.8;'>"
            mailBody &= "Kind Regards,"
            mailBody &= "<br /><br /><br />"
            mailBody &= "<span style='font-size:15px; font-weight:bold; color:#263746;'>Reza Andika Pratama</span>"
            mailBody &= "</div>"

            mailBody &= "</td>"
            mailBody &= "</tr>"

            ' Footer
            mailBody &= "<tr>"
            mailBody &= "<td style='padding:20px 40px; background-color:#f7f8fa; border-top:1px solid #edf0f2; text-align:center;'>"
            mailBody &= "<div style='font-size:11px; line-height:1.7; color:#9aa2ac;'>"
            mailBody &= "This is an automatically generated notification.<br />"
            mailBody &= "Please do not reply directly to this email."
            mailBody &= "</div>"
            mailBody &= "</td>"
            mailBody &= "</tr>"

            mailBody &= "</table>"

            mailBody &= "</td></tr>"
            mailBody &= "</table>"

            mailBody &= "</body>"
            mailBody &= "</html>"

            Dim myMail As New MailMessage()
            myMail.Subject = String.Format("Booking Cancellation – {0}", customerName)
            myMail.From = New MailAddress(mailServer, mailAlias)

            Dim customerMail As String = GetItemData("SELECT Email FROM CustomerContacts WHERE CustomerId='" & customerId & "' AND [Primary]=1")
            If String.IsNullOrEmpty(customerMail) Then Exit Sub
            If Not String.IsNullOrEmpty(customerMail) Then
                myMail.To.Add(customerMail)
            End If

            If Not String.IsNullOrEmpty(mailCc) Then
                For Each thisMail In mailCc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.CC.Add(thisMail.Trim())
                Next
            End If

            If Not String.IsNullOrEmpty(mailBcc) Then
                For Each thisMail In mailBcc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.Bcc.Add(thisMail.Trim())
                Next
            End If

            myMail.Body = mailBody
            myMail.IsBodyHtml = True
            Dim smtpClient As New SmtpClient()
            smtpClient.Host = mailHost
            smtpClient.Port = mailPort
            smtpClient.EnableSsl = mailEnableSSL
            smtpClient.DeliveryMethod = SmtpDeliveryMethod.Network
            smtpClient.Timeout = 120000

            If mailNetworkCredentials Then
                smtpClient.UseDefaultCredentials = False
                smtpClient.Credentials = New NetworkCredential(mailAccount, mailPassword)
            Else
                smtpClient.UseDefaultCredentials = mailDefaultCredentials
            End If

            smtpClient.Send(myMail)
        Catch ex As Exception
        End Try
    End Sub
End Class

Public Class JournalEvents
    Inherits PdfPageEventHelper

    Public PageTitle As String
    Public PageSales As String
    Public PageStartDate As Date?
    Public PageEndDate As Date?

    Public Overrides Sub OnEndPage(writer As PdfWriter, document As Document)
        Dim cb As PdfContentByte = writer.DirectContent

        Dim titleFont As New Font(Font.FontFamily.HELVETICA, 16, Font.BOLD, New BaseColor(36, 52, 71))
        Dim labelFont As New Font(Font.FontFamily.HELVETICA, 8, Font.BOLD, New BaseColor(107, 114, 128))
        Dim valueFont As New Font(Font.FontFamily.HELVETICA, 9, Font.BOLD, New BaseColor(31, 41, 55))
        Dim smallFont As New Font(Font.FontFamily.HELVETICA, 8, Font.NORMAL, New BaseColor(107, 114, 128))
        Dim footerFont As New Font(Font.FontFamily.HELVETICA, 8, Font.NORMAL, New BaseColor(107, 114, 128))

        Dim leftMargin As Single = document.LeftMargin
        Dim rightMargin As Single = document.PageSize.Width - document.RightMargin
        Dim contentWidth As Single = rightMargin - leftMargin

        ' HEADER TITLE
        Dim titleTable As New PdfPTable(2)
        titleTable.TotalWidth = contentWidth
        titleTable.LockedWidth = True
        titleTable.SetWidths(New Single() {0.68F, 0.32F})

        Dim titleCell As New PdfPCell(New Phrase(If(String.IsNullOrWhiteSpace(PageTitle), "REPORT", PageTitle), titleFont))
        titleCell.Border = Rectangle.NO_BORDER
        titleCell.HorizontalAlignment = Element.ALIGN_LEFT
        titleCell.VerticalAlignment = Element.ALIGN_MIDDLE
        titleCell.PaddingBottom = 5
        titleTable.AddCell(titleCell)

        Dim generatedCell As New PdfPCell(New Phrase("GENERATED ON" & vbLf & DateTime.Now.ToString("dd MMM yyyy HH:mm"), smallFont))
        generatedCell.Border = Rectangle.NO_BORDER
        generatedCell.HorizontalAlignment = Element.ALIGN_RIGHT
        generatedCell.VerticalAlignment = Element.ALIGN_MIDDLE
        generatedCell.PaddingBottom = 5
        titleTable.AddCell(generatedCell)

        titleTable.WriteSelectedRows(0, -1, leftMargin, document.PageSize.Height - 22, cb)

        ' HEADER DIVIDER
        Dim lineY As Single = document.PageSize.Height - 57

        cb.SaveState()
        cb.SetColorStroke(New BaseColor(37, 99, 235))
        cb.SetLineWidth(2.0F)
        cb.MoveTo(leftMargin, lineY)
        cb.LineTo(rightMargin, lineY)
        cb.Stroke()
        cb.RestoreState()

        ' COMPANY AND REPORT PERIOD
        Dim infoTable As New PdfPTable(2)
        infoTable.TotalWidth = contentWidth
        infoTable.LockedWidth = True
        infoTable.SetWidths(New Single() {0.5F, 0.5F})

        Dim companyCell As New PdfPCell()
        companyCell.Border = Rectangle.NO_BORDER
        companyCell.HorizontalAlignment = Element.ALIGN_LEFT
        companyCell.VerticalAlignment = Element.ALIGN_TOP
        companyCell.PaddingTop = 9
        companyCell.PaddingBottom = 5
        companyCell.PaddingLeft = 0
        companyCell.PaddingRight = 10
        companyCell.AddElement(New Paragraph("SALES NAME", labelFont))
        companyCell.AddElement(New Paragraph(If(String.IsNullOrWhiteSpace(PageSales), "ALL COMPANIES", PageSales), valueFont))
        infoTable.AddCell(companyCell)

        Dim periodText As String = "All Dates"

        If PageStartDate.HasValue AndAlso PageEndDate.HasValue Then
            periodText = PageStartDate.Value.ToString("dd MMM yyyy") & " - " & PageEndDate.Value.ToString("dd MMM yyyy")
        ElseIf PageStartDate.HasValue Then
            periodText = "From " & PageStartDate.Value.ToString("dd MMM yyyy")
        ElseIf PageEndDate.HasValue Then
            periodText = "Until " & PageEndDate.Value.ToString("dd MMM yyyy")
        End If

        Dim periodCell As New PdfPCell()
        periodCell.Border = Rectangle.NO_BORDER
        periodCell.HorizontalAlignment = Element.ALIGN_LEFT
        periodCell.VerticalAlignment = Element.ALIGN_TOP
        periodCell.PaddingTop = 9
        periodCell.PaddingBottom = 5
        periodCell.PaddingLeft = 0
        periodCell.PaddingRight = 10
        periodCell.AddElement(New Paragraph("JOURNAL PERIOD", labelFont))
        periodCell.AddElement(New Paragraph(periodText, valueFont))
        infoTable.AddCell(periodCell)

        infoTable.WriteSelectedRows(0, -1, leftMargin, lineY - 3, cb)

        ' FOOTER DIVIDER
        Dim footerY As Single = document.BottomMargin - 5

        cb.SaveState()
        cb.SetColorStroke(New BaseColor(226, 232, 240))
        cb.SetLineWidth(0.7F)
        cb.MoveTo(leftMargin, footerY + 15)
        cb.LineTo(rightMargin, footerY + 15)
        cb.Stroke()
        cb.RestoreState()

        ' FOOTER
        Dim footerTable As New PdfPTable(2)
        footerTable.TotalWidth = contentWidth
        footerTable.LockedWidth = True
        footerTable.SetWidths(New Single() {0.75F, 0.25F})

        Dim leftFooterCell As New PdfPCell(New Phrase("CONFIDENTIAL  |  All information within this report is private and confidential.", footerFont))
        leftFooterCell.Border = Rectangle.NO_BORDER
        leftFooterCell.HorizontalAlignment = Element.ALIGN_LEFT
        leftFooterCell.VerticalAlignment = Element.ALIGN_MIDDLE
        leftFooterCell.PaddingTop = 5
        footerTable.AddCell(leftFooterCell)

        Dim rightFooterCell As New PdfPCell(New Phrase("Page " & writer.PageNumber, New Font(Font.FontFamily.HELVETICA, 8, Font.BOLD, New BaseColor(36, 52, 71))))
        rightFooterCell.Border = Rectangle.NO_BORDER
        rightFooterCell.HorizontalAlignment = Element.ALIGN_RIGHT
        rightFooterCell.VerticalAlignment = Element.ALIGN_MIDDLE
        rightFooterCell.PaddingTop = 5
        footerTable.AddCell(rightFooterCell)

        footerTable.WriteSelectedRows(0, -1, leftMargin, footerY + 10, cb)
    End Sub
End Class