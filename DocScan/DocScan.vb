Imports System.Configuration
Imports System.Drawing.Drawing2D
Imports System.IO
Imports System.Net.Mail
Imports DevExpress.Pdf
Imports Google.Cloud.Vision.V1

Public Class DocScan
    Dim ConnStr As String = ConfigurationManager.AppSettings.Get("ConnStr")
    Const imgDir As String = "DocImages"
    Dim DocStatus As New List(Of String)
    Dim client As New ImageAnnotatorClientBuilder With {.CredentialsPath = ConfigurationManager.AppSettings.Get("GoogleCredentialPath")} 'Google credential. Generate json file from Google Cloud Console

    Private Sub DocScan_Load(sender As Object, e As EventArgs) Handles Me.Load
        Me.Visible = False

        'ScanDocument("PERODUAVDO")
        'Me.Close()
        'Exit Sub

        'SamplePdftoImage config set to true will only do pdf convert to jpeg.
        'The purpose of this is get sample jpeg and open with Microsoft Paint to get area(width,height) and location(x,y)
        If Not Directory.Exists("Sample") Then
            Directory.CreateDirectory("Sample")
        End If

        If ConfigurationManager.AppSettings.Get("SamplePdftoImage") = "true" Then
            For Each pdfFile In IO.Directory.EnumerateFiles("Sample", "*.pdf")
                'Convert pdf to image
                If File.Exists(pdfFile.Replace(".pdf", ".jpeg")) Then
                    Continue For
                End If
                pdfToImage(pdfFile, pdfFile.Replace(".pdf", ".jpeg"))
            Next
            Me.Close()
            Exit Sub
        End If

        'Check folder for image processing
        If Not Directory.Exists(imgDir) Then
            Directory.CreateDirectory(imgDir)
        End If

        'For Each setting In ConfigurationManager.AppSettings.AllKeys
        '    If setting.Contains("_DirPath") Then
        '        ScanDocument(setting.Replace("_DirPath", ""))
        '    End If
        'Next
        ScanDocument("RC")

        'Send email if fail exist
        If DocStatus.Count > 0 Then
            Dim tableContent As String = "<table>"
            tableContent &= "<tr><th style=""width:150px"">Folder Name</th><th style=""width:100px"">Scanned</th><th style=""width:100px"">Success</th><th style=""width:100px"">Failed</th><th style=""width:100px"">Exist</th></tr>"
            For Each setting In ConfigurationManager.AppSettings.AllKeys
                If setting.Contains("_DirPath") Then
                    Dim successCount As Integer = 0, failedCount As Integer = 0, existCount As Integer = 0
                    For Each value In DocStatus
                        If value = setting.Replace("_DirPath", "_Success") Then
                            successCount += 1
                        End If
                        If value = setting.Replace("_DirPath", "_Failed") Then
                            failedCount += 1
                        End If
                        If value = setting.Replace("_DirPath", "_Exist") Then
                            existCount += 1
                        End If
                    Next
                    tableContent &= String.Format("<tr><td>{0}</td><td style=""text-align:center;"">{1}</td><td style=""text-align:center;"">{2}</td><td style=""text-align:center;"">{3}</td><td style=""text-align:center;"">{4}</td></tr>", Path.GetFileName(Path.GetDirectoryName(ConfigurationManager.AppSettings.Get(setting))), successCount + failedCount + existCount, successCount, failedCount, existCount)
                End If
            Next
            tableContent &= "</table>"
            'SendEmail(tableContent)
        End If

        Me.Close()
    End Sub
    Private Sub ScanDocument(docType As String)
        Try
            'Check configuration settings
            Dim ValidConfig As Boolean = ConfigurationManager.AppSettings.Get(docType & "_DirPath") IsNot Nothing And ConfigurationManager.AppSettings.Get(docType & "_DirPath") <> ""
            ValidConfig = ValidConfig And ConfigurationManager.AppSettings.Get(docType & "_Area") IsNot Nothing And ConfigurationManager.AppSettings.Get(docType & "_Area") <> ""
            ValidConfig = ValidConfig And ConfigurationManager.AppSettings.Get(docType & "_Location") IsNot Nothing And ConfigurationManager.AppSettings.Get(docType & "_Location") <> ""

            If ValidConfig Then
                'Add \ if doesnt have \ at end of the value
                If ConfigurationManager.AppSettings.Get(docType & "_DirPath").Substring(ConfigurationManager.AppSettings.Get(docType & "_DirPath").Length - 1, 1) <> "\" Then
                    ConfigurationManager.AppSettings.Set(docType & "_DirPath", ConfigurationManager.AppSettings.Get(docType & "_DirPath") & "\")
                End If

                If Not Directory.Exists(ConfigurationManager.AppSettings.Get(docType & "_DirPath")) Then
                    Directory.CreateDirectory(ConfigurationManager.AppSettings.Get(docType & "_DirPath"))
                End If


                Dim refNo As String = "", voNo As String = "", name As String = "", destFilePath As String = "", destFilename As String = ""

                Select Case docType
                    Case "POInv", "HondaInv", "ToyotaInv", "PeroduaInv"
                        name = "PO Invoice"
                    Case "HNDPeninsular", "HNDSabah", "HNDSarawak"
                        name = "H&D License"
                    Case "HNDPeninsularBatal"
                        name = "H&D License Batal"
                    Case "VO"
                        name = "Vehicle Order"
                    Case "PESBVDO", "HONDAVDO", "TOYOTAVDO", "PERODUAVDO"
                        name = "Delivery Order"
                    Case Else
                        name = docType
                End Select

                'Get all pdf in the folder
                For Each pdfFile In IO.Directory.EnumerateFiles(ConfigurationManager.AppSettings.Get(docType & "_DirPath"), "*.pdf")
                    'Exclude failed document
                    If Path.GetFileName(pdfFile).Contains("ScanFailed_") OrElse Path.GetFileName(pdfFile).Contains("ScanExisted_") Then
                        Continue For
                    End If

                    pdfToImage(docType, pdfFile, imgDir)

                    Dim imgCropped As String = String.Format("{0}\{1}_cropped.jpeg", imgDir, Path.GetFileNameWithoutExtension(pdfFile))
                    If Not File.Exists(imgCropped) Then
                        Continue For
                    End If

                    'Dim a = client.Build().DetectText(Image.FromFile(imgCropped))(0).Description
                    'For Each b In a.Split(" ")
                    '    Dim c As String = b
                    'Next

                    Dim textAnnotations As IList(Of EntityAnnotation) = client.Build().DetectText(Image.FromFile(imgCropped))
                    If textAnnotations.Count = 0 Then
                        textAnnotations.Add(New EntityAnnotation With {.Description = "NO_TEXT"})
                    Else
                        'Special process as No Pesanan Kenderaan contain "/" and Google Vision return "/" as a word. e.g KRJ/123/234 = "KRJ", "/", "123", "/", "234
                        If docType = "VO" Then
                            Dim TempTextAnnotations As New List(Of EntityAnnotation)
                            For Each txt In textAnnotations.First().Description.Replace(vbLf, " ").Split(" ")
                                TempTextAnnotations.Add(New EntityAnnotation With {.Description = txt})
                            Next
                            textAnnotations.Clear()
                            textAnnotations = TempTextAnnotations
                        End If
                    End If

                    For Each txt In textAnnotations
                        refNo = txt.Description.Replace(" ", "")
                        If refNo.Length < 5 OrElse refNo.Length > 30 Then 'Only selected length. To reduce text looping if image ocr return a lot of texts.
                            Continue For
                        End If

                        Using conn As New SqlClient.SqlConnection(ConnStr)
                            conn.Open()
                            Using sqlCmd As New SqlClient.SqlCommand With {.Connection = conn}
                                With sqlCmd
                                    .CommandText = "SELECT vo.[Fleet Number], vo.[Vehicle Order Number], ISNULL(voa.[Exist],'')[Exist] 
FROM [Vehicle Order] vo 
OUTER APPLY (
    SELECT TOP 1 [Vehicle Order Number][Exist] FROM [Vehicle Order Attachment] WHERE [Vehicle Order Number] = vo.[Vehicle Order Number] 
    AND [Name] = @Name
) voa 
WHERE vo.[Customer Order Number] = @RefNo 
OR vo.[Chassis Number] = @RefNo 
OR vo.[Engine Number] = @RefNo 
OR vo.[Registration Number] = @RefNo 
OR vo.[Fleet Number] IN (@RefNo,@FleetNo) "
                                    .Parameters.Clear()
                                    .Parameters.AddWithValue("@Name", name)
                                    .Parameters.AddWithValue("@RefNo", refNo)
                                    .Parameters.AddWithValue("@FleetNo", Path.GetFileNameWithoutExtension(pdfFile))
                                    Using rs = .ExecuteReader
                                        If rs.Read Then
                                            'If attachment type already exist then skip
                                            If rs("Exist") <> "" Then
                                                Select Case name
                                                    Case "RC", "PO Invoice", "Vehicle Order", "AP", "PESBVDO", "HONDAVDO", "TOYOTAVDO", "PERODUAVDO"
                                                        File.Move(pdfFile, pdfFile.Replace(Path.GetFileName(pdfFile), "ScanExisted_" & Path.GetFileName(pdfFile)))
                                                        DocStatus.Add(String.Format("{0}_Exist", docType))
                                                        Exit For
                                                End Select
                                            End If

                                            'Filename same with fleet number is a solution when ocr failed to extract text from image or extracted text cant match any record at DB.
                                            'Each time filename = fleet number then add random 3 digit to cater if more than 1 files with filename = fleet number for the same record matched at DB.
                                            If Path.GetFileNameWithoutExtension(pdfFile) = rs("Fleet Number") Then
                                                destFilename = String.Format("{0}_{1}", New Random().Next(100, 999), Path.GetFileName(pdfFile))
                                            Else
                                                destFilename = Path.GetFileName(pdfFile)
                                            End If

                                            destFilePath = String.Format("{0}{1}\{2}", ConfigurationManager.AppSettings.Get("VehicleOrderAttachmentPath"), rs("Vehicle Order Number"), destFilename)

                                            Directory.CreateDirectory(destFilePath.Replace(Path.GetFileName(destFilePath), ""))

                                            File.Move(pdfFile, destFilePath, True)

                                            voNo = rs("Vehicle Order Number")
                                        End If
                                    End Using

                                    If Not File.Exists(pdfFile) And File.Exists(destFilePath) Then
                                        .CommandText = "INSERT INTO [Vehicle Order Attachment]([Vehicle Order Number],[Name],[Notes],[File Name],[URL],[Uploaded By],[Uploaded Date/Time],[Last Updated By],[Last Updated Date/Time]) 
VALUES(@VONumber,@Name,@Notes,@FileName,'',@UploadedBy,GETDATE(),'','')"
                                        .Parameters.Clear()
                                        .Parameters.AddWithValue("@VONumber", voNo)
                                        .Parameters.AddWithValue("@Name", name)
                                        .Parameters.AddWithValue("@Notes", String.Format("{0} (Auto Attach)", name))
                                        .Parameters.AddWithValue("@FileName", Path.GetFileName(destFilePath))
                                        .Parameters.AddWithValue("@UploadedBy", "Administrator")
                                        .ExecuteNonQuery()

                                        DocStatus.Add(String.Format("{0}_Success", docType))

                                        Exit For 'Once matched record then ignore the rest of text
                                    End If
                                End With
                            End Using
                        End Using
                    Next
                    If File.Exists(pdfFile) And Not File.Exists(destFilePath) Then 'If failed to find record then rename 
                        File.Move(pdfFile, pdfFile.Replace(Path.GetFileName(pdfFile), "ScanFailed_" & Path.GetFileName(pdfFile)))
                        DocStatus.Add(String.Format("{0}_Failed", docType))
                    End If

                    destFilePath = ""

                    'Clear processing image
                    File.Delete(imgCropped.Replace("_cropped.jpeg", ".jpeg"))
                    File.Delete(imgCropped)
                Next
            End If
        Catch ex As Exception
            File.AppendAllText("Error.log", String.Format("{0} - {1} - {2}{3}", Now.ToString("dd/MM/yyyy HH:mm:ss"), docType, ex.Message, vbCr))
        End Try
    End Sub
    Private Sub pdfToImage(docType As String, pdfPath As String, imgDir As String)
        Dim height As Integer = 0, width As Integer = 0, x As Integer = 0, y As Integer = 0
        Dim imgPath As String = String.Format("{0}\{1}.jpeg", imgDir, Path.GetFileNameWithoutExtension(pdfPath))

        For Each value In ConfigurationManager.AppSettings.Get(docType & "_Area").ToString.Split(",")
            If value.Split("=")(0) = "width" Then
                width = value.Split("=")(1)
            End If
            If value.Split("=")(0) = "height" Then
                height = value.Split("=")(1)
            End If
        Next
        For Each value In ConfigurationManager.AppSettings.Get(docType & "_Location").ToString.Split(",")
            If value.Split("=")(0) = "x" Then
                x = value.Split("=")(1)
            End If
            If value.Split("=")(0) = "y" Then
                y = value.Split("=")(1)
            End If
        Next

        'Convert pdf to image
        pdfToImage(pdfPath, imgPath)

        'Crop converted image on selected area
        Using img = System.Drawing.Image.FromFile(imgPath)
            Using bitmap = New Bitmap(width, height)
                Using graphics = System.Drawing.Graphics.FromImage(bitmap)
                    graphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                    graphics.InterpolationMode = InterpolationMode.HighQualityBicubic
                    graphics.PixelOffsetMode = PixelOffsetMode.HighQuality
                    graphics.DrawImage(img, 0, 0, New Rectangle(x, y, bitmap.Width, bitmap.Height), GraphicsUnit.Pixel)
                    bitmap.Save(imgPath.Replace(".jpeg", "_cropped.jpeg"))
                End Using
            End Using
        End Using
    End Sub
    Private Sub pdfToImage(pdfPath As String, imgPath As String)
        Using documentProcessor As New PdfDocumentProcessor()
            documentProcessor.LoadDocument(pdfPath)
            'Page 1. 300dpi
            documentProcessor.CreateBitmap(1, PdfPageRenderingParameters.CreateWithResolution(300)).Save(imgPath, Imaging.ImageFormat.Jpeg)
        End Using
    End Sub

    Private Sub SendEmail(tableContent As String)
        Try
            Dim SMTPHost As String = "smtp.office365.com"
            Dim SMTPPort As Integer = 587 'port 25 blocked by TM cops 09/03/2021
            Dim emailRegex As New System.Text.RegularExpressions.Regex("^([\w-\.]+)@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([\w-]+\.)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$")
            Using conn As New SqlClient.SqlConnection(ConnStr)
                Using cmd As New SqlClient.SqlCommand() With {.Connection = conn}
                    conn.Open()

                    Dim authorizeEmail As String = String.Empty, authorizeEmailPass As String = String.Empty
                    cmd.CommandText = "SELECT ITEM_TEXT,ITEM_TEXT2 FROM [Config] WHERE [ITEM_NAME] = 'FMSEmailAddressPassword'"
                    Using rs = cmd.ExecuteReader
                        While rs.Read
                            authorizeEmail = rs("ITEM_TEXT")
                            authorizeEmailPass = rs("ITEM_TEXT2")
                        End While
                    End Using

                    Using mail As New MailMessage With {.From = New MailAddress(authorizeEmail, "FMIS Notification"), .IsBodyHtml = True}
                        'To
                        For Each email In File.ReadAllText("Email\emailto.txt").Split(";")
                            email = email.Trim.Replace(" ", "")
                            If email <> String.Empty AndAlso emailRegex.IsMatch(email) Then
                                mail.To.Add(email)
                            End If
                        Next

                        'CC
                        For Each email In File.ReadAllText("Email\emailcc.txt").Split(";")
                            email = email.Trim.Replace(" ", "")
                            If email <> String.Empty AndAlso emailRegex.IsMatch(email) Then
                                mail.CC.Add(email)
                            End If
                        Next

                        'Bcc
                        For Each email In File.ReadAllText("Email\emailbcc.txt").Split(";")
                            email = email.Trim.Replace(" ", "")
                            If email <> String.Empty AndAlso emailRegex.IsMatch(email) Then
                                mail.Bcc.Add(email)
                            End If
                        Next

                        mail.Subject = "Document Scan Status"

                        mail.Body = "<br><br><div>Below is the status of document been scanned by folder name.</div><br><br>"
                        mail.Body &= tableContent
                        mail.Body &= "<br><br><div>This is a computer-generated email. Please do not reply to this email address.</div><br>"

                        mail.Body = String.Format("{0}{1}", getTableStyle, mail.Body)

                        'mail.To.Clear()
                        'mail.CC.Clear()
                        'mail.Bcc.Clear()
                        'mail.To.Add("azmin@spanco.com.my")

                        'send the message(host, outgoing port)
                        Using smtp As New SmtpClient(SMTPHost, SMTPPort) With {.EnableSsl = True, .UseDefaultCredentials = False, .Credentials = New System.Net.NetworkCredential(authorizeEmail, authorizeEmailPass)}
                            smtp.Send(mail)
                        End Using
                    End Using
                End Using
            End Using
        Catch ex As Exception
            File.AppendAllText("Error.log", String.Format("{0} - {1} - {2}{3}", Now.ToString("dd/MM/yyyy HH:mm:ss"), "SendEmail", ex.Message, vbCr))
        End Try
    End Sub
    Function getTableStyle() As String
        Return "<style type=""text/css"">
div,
span {
    font-family: 'Helvetica Neue', Helvetica, Arial;
    font-size: 9pt
}

table,
tr,
td,
th {
    font-family: 'Helvetica Neue', Helvetica, Arial;
    font-size: 9pt;
    border: 1px solid gainsboro;
    white-space: nowrap;
    border-collapse: collapse
}

th {
    font-weight: 700;
    background: #2980b9;
    color: white;
    padding: 10px 10px
}

td {
    font-weight: 300;
    padding: 5px 10px
}
</style>"
    End Function
End Class
