Imports System.Data
Imports System.Data.SqlClient
Imports System.IO
Imports System.Net
Imports System.Net.Mail

Public Class MailingClass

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

    Public Sub TicketReminder(ticketId As String)
        Try
            If String.IsNullOrEmpty(ticketId) Then Exit Sub

            Dim ticketData As DataRow = GetDataRow("SELECT Tickets.TicketNo, Tickets.Type AS TicketType, Tickets.Subject AS TicketSubject, Logins.FullName AS CreatedFullName, Logins.CustomerId AS CustomerId, Logins.Email AS CreatedEmail, Customers.CompanyId AS CompanyId, Companys.Name AS CompanyName FROM Tickets LEFT JOIN Logins ON Tickets.LoginId=Logins.Id LEFT JOIN Customers ON Logins.CustomerId=Customers.Id LEFT JOIN Companys ON Customers.CompanyId=Companys.Id WHERE Tickets.Id='" & ticketId & "'")
            If ticketData Is Nothing Then Exit Sub

            Dim ticketNo As String = ticketData("TicketNo").ToString()
            Dim ticketType As String = ticketData("TicketType").ToString()
            Dim ticketSubject As String = ticketData("TicketSubject").ToString()
            Dim ticketCreatedBy As String = ticketData("CreatedFullName").ToString()
            Dim ticketCreatedEmail As String = ticketData("CreatedEmail").ToString()
            Dim customerId As String = ticketData("CustomerId").ToString()
            Dim companyId As String = ticketData("CompanyId").ToString()
            Dim companyName As String = ticketData("CompanyName").ToString()

            Dim mailData As DataRow = GetDataRow("SELECT * FROM Mailings WHERE CompanyId='" & companyId & "' AND Name='Ticket Reminder' AND Status='Active'")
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

            mailBody &= "<div style='font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#374151;line-height:1.8;max-width:650px;'>"

            ' Greeting
            mailBody &= "<p style='margin:0 0 20px 0;'>Dear <b>" & ticketCreatedBy & "</b>,</p>"

            ' Introduction
            mailBody &= "<p style='margin:0 0 16px 0;'>"
            mailBody &= "This is a friendly reminder that there is a support ticket requiring your attention. "
            mailBody &= "Our records indicate that the ticket has not yet been read or responded to."
            mailBody &= "</p>"

            mailBody &= "<p style='margin:0 0 22px 0;'>"
            mailBody &= "Please review the ticket details below and provide your response at your earliest convenience."
            mailBody &= "</p>"

            ' Ticket Information
            mailBody &= "<table cellpadding='0' cellspacing='0' width='100%' style='border-collapse:collapse;border:1px solid #e5e7eb;background-color:#fafbfc;'>"

            mailBody &= "<tr>"
            mailBody &= "<td colspan='3' style='padding:13px 16px;background-color:#f3f5f8;border-bottom:1px solid #e5e7eb;font-size:12px;font-weight:bold;letter-spacing:1px;color:#475569;'>"
            mailBody &= "TICKET INFORMATION"
            mailBody &= "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td width='120' style='padding:11px 16px;color:#64748b;'>Ticket No</td>"
            mailBody &= "<td width='15' style='padding:11px 0;color:#94a3b8;'>:</td>"
            mailBody &= "<td style='padding:11px 16px;font-weight:bold;color:#2563eb;'>" & ticketNo & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:11px 16px;color:#64748b;'>Type</td>"
            mailBody &= "<td style='padding:11px 0;color:#94a3b8;'>:</td>"
            mailBody &= "<td style='padding:11px 16px;color:#374151;'>" & ticketType & "</td>"
            mailBody &= "</tr>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:11px 16px;color:#64748b;'>Subject</td>"
            mailBody &= "<td style='padding:11px 0;color:#94a3b8;'>:</td>"
            mailBody &= "<td style='padding:11px 16px;font-weight:bold;color:#374151;'>" & ticketSubject & "</td>"
            mailBody &= "</tr>"

            mailBody &= "</table>"

            mailBody &= "<br />"

            ' Action Required
            mailBody &= "<table cellpadding='0' cellspacing='0' width='100%' style='border-collapse:collapse;background-color:#fff9ed;border-left:4px solid #d6a344;'>"

            mailBody &= "<tr>"
            mailBody &= "<td style='padding:15px 18px;color:#795b25;font-size:13px;line-height:1.8;'>"
            mailBody &= "<b style='font-size:14px;'>Action Required</b><br />"
            mailBody &= "Please log in to the online ordering portal, open the ticket, and review the latest message. "
            mailBody &= "Your response is important to ensure that the matter can be followed up and resolved without unnecessary delays."
            mailBody &= "</td>"
            mailBody &= "</tr>"

            mailBody &= "</table>"

            mailBody &= "<br />"

            ' Closing
            mailBody &= "<p style='margin:0 0 25px 0;'>"
            mailBody &= "Thank you for your attention and cooperation."
            mailBody &= "</p>"

            ' Signature
            mailBody &= "<div style='border-top:1px solid #e5e7eb;padding-top:18px;'>"

            mailBody &= "<div style='font-size:14px;color:#64748b;margin-bottom:8px;'>"
            mailBody &= "Kind Regards,"
            mailBody &= "</div>"

            mailBody &= "<div style='font-family:Arial,Helvetica,sans-serif;font-size:16px;font-weight:bold;color:#263445;letter-spacing:0.3px;'>"
            mailBody &= companyName
            mailBody &= "</div>"

            mailBody &= "</div>"

            mailBody &= "</div>"

            Dim subject As String = String.Format("Action Required: Unread Support Ticket #{0}", ticketNo)

            Dim myMail As New MailMessage
            myMail.Subject = subject
            myMail.From = New MailAddress(mailServer, mailAlias)

            If Not String.IsNullOrEmpty(ticketCreatedEmail) Then
                myMail.To.Add(ticketCreatedEmail)
            End If
            If String.IsNullOrEmpty(ticketCreatedEmail) Then
                Dim customerMail As String = GetItemData("SELECT Email FROM CustomerContacts WHERE CustomerId='" & customerId & "' AND [Primary]=1")
                If String.IsNullOrEmpty(customerMail) Then Exit Sub
                If Not String.IsNullOrEmpty(customerMail) Then
                    myMail.To.Add(customerMail)
                End If
            End If

            If Not mailBcc = "" Then
                Dim thisArray() As String = mailBcc.Split(";")
                Dim thisMail As String = String.Empty
                For Each thisMail In thisArray
                    myMail.Bcc.Add(thisMail)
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

            Dim settingClass As New SettingClass
            Dim pdfBytes As Byte() = settingClass.JournalSummary_PDF(salesId, startDate, endDate)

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

            Dim settingClass As New SettingClass
            Dim pdfBytes As Byte() = settingClass.JournalReport_PDF(startDate, endDate)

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

    Public Sub ResetProformaOrder(headerId As String)
        Try
            If String.IsNullOrEmpty(headerId) Then Exit Sub

            Dim orderData As DataRow = GetDataRow("SELECT OrderHeaders.*, Customers.Name AS CustomerName, Customers.CompanyId AS CompanyId, Customers.Operator AS Operator, OrderHeaders.InvoiceNumber AS InvoiceNumber FROM OrderHeaders LEFT JOIN Customers ON OrderHeaders.CustomerId=Customers.Id WHERE OrderHeaders.Id='" & headerId & "'")
            If orderData Is Nothing Then Exit Sub

            Dim customerId As String = orderData("CustomerId").ToString()
            Dim orderId As String = orderData("OrderId").ToString()
            Dim orderNumber As String = orderData("OrderNumber").ToString()
            Dim orderName As String = orderData("OrderName").ToString()
            Dim invoiceNumber As String = orderData("InvoiceNumber").ToString()

            Dim customerName As String = orderData("CustomerName").ToString()

            Dim companyId As String = orderData("CompanyId").ToString()
            Dim companyName As String = GetItemData("SELECT Name FROM Companys WHERE Id='" & companyId & "'")
            If companyId = "3" Then companyName = "PT Bumi Indah Global"

            Dim mailData As DataRow = GetDataRow("SELECT * FROM Mailings WHERE CompanyId='" & companyId & "' AND Name='Reset Proforma Order' AND Status='Active'")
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

            Dim customerMail As DataTable = GetDataTable("SELECT Email FROM CustomerContacts CROSS APPLY STRING_SPLIT(Tags, ',') AS thisArray WHERE CustomerId='" & customerId & "' AND thisArray.VALUE='Confirming'")
            If customerMail.Rows.Count = 0 Then Exit Sub

            Dim mailBody As String = String.Empty

            mailBody = "<span style='font-family: Cambria; font-size: 16px;'>"
            mailBody &= "<i>- THIS IS AN AUTOMATED EMAIL. KINDLY DO NOT REPLY WITHOUT COPYING OUR TEAM. -</i>"
            mailBody &= "<br /><br /><br />"
            mailBody &= "Dear Valued Customer,"
            mailBody &= "<br /><br />"
            mailBody &= "This order has been moved to <u><b>Pending Payment</b></u>."
            mailBody &= "<br /><br />"
            mailBody &= "Please note that if payment is received after a price change has taken effect, the order will be processed using our <b>latest pricing</b>."
            mailBody &= "<br /><br />"
            mailBody &= "If our pricing changes before your payment is received, the order status will be <b>automatically updated to Unsubmitted</b>."
            mailBody &= "<br />"
            mailBody &= "The order will be repriced according to our <b>current price list</b>, and you will be <b>required to review and resubmit the order</b> before processing can continue."
            mailBody &= "<br /><br />"
            mailBody &= "Thank you for your understanding."
            mailBody &= "</span>"

            mailBody &= "<br /><br /><br />"

            mailBody &= "<span style='font-family: Cambria; font-size:16px;'>Kind Regards,</span>"
            mailBody &= "<br /><br /><br />"
            mailBody &= "<span style='font-family: Cambria; font-size:16px; font-weight: bold;'>" & companyName.ToUpper() & "</span>"

            Dim myMail As New MailMessage()

            Dim subject As String = String.Format("{0} - {1} - {2} - Due Date Order # {3}", customerName, orderNumber, orderName, orderId)

            myMail.Subject = subject
            myMail.From = New MailAddress(mailServer, mailAlias)

            If customerMail.Rows.Count > 0 Then
                For i As Integer = 0 To customerMail.Rows.Count - 1
                    Dim thisEmail As String = customerMail.Rows(i)("Email").ToString()
                    myMail.To.Add(thisEmail)
                Next
            End If

            If Not String.IsNullOrEmpty(mailCc) Then
                For Each thisMail In mailCc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.CC.Add(thisMail.Trim())
                Next
            End If

            If companyId = "2" Then
                Dim operatorEmail As String = GetItemData("SELECT ISNULL(STRING_AGG(Logins.Email, ';'), '') FROM Customers OUTER APPLY STRING_SPLIT(Customers.Operator, ',') operatorArray LEFT JOIN Logins ON Logins.Id = TRY_CAST(operatorArray.value AS INT) WHERE Customers.Id='" & customerId & "';")

                If Not String.IsNullOrEmpty(operatorEmail) Then
                    Dim emailList() As String = operatorEmail.Split(";"c)

                    For Each email As String In emailList
                        If Not String.IsNullOrWhiteSpace(email) Then
                            myMail.CC.Add(email.Trim())
                        End If
                    Next
                End If
            End If

            If Not String.IsNullOrEmpty(mailBcc) Then
                For Each thisMail In mailBcc.Split(";"c)
                    If Not String.IsNullOrEmpty(thisMail.Trim()) Then myMail.Bcc.Add(thisMail.Trim())
                Next
            End If

            myMail.IsBodyHtml = True
            myMail.Body = mailBody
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
