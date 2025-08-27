Attribute VB_Name = "Module3"
Sub ExportEmailAndAttachmentStats()
    Dim OutlookApp As Outlook.Application
    Dim Namespace As Outlook.Namespace
    Dim ExcelApp As Object
    Dim Workbook As Object
    Dim EmailSheet As Object
    Dim AttachSheet As Object
    Dim RowEmail As Long, RowAttach As Long
    Dim Mailbox As Outlook.MAPIFolder

    Set OutlookApp = New Outlook.Application
    Set Namespace = OutlookApp.GetNamespace("MAPI")

    Set ExcelApp = CreateObject("Excel.Application")
    ExcelApp.Visible = True
    Set Workbook = ExcelApp.Workbooks.Add
    Set EmailSheet = Workbook.Sheets(1)
    EmailSheet.Name = "Email Stats"
    Set AttachSheet = Workbook.Sheets.Add(After:=Workbook.Sheets(Workbook.Sheets.Count))
    AttachSheet.Name = "Attachment Stats"

    EmailSheet.Cells(1, 1).Value = "Mailbox"
    EmailSheet.Cells(1, 2).Value = "Folder Path"
    EmailSheet.Cells(1, 3).Value = "Email Count"
    EmailSheet.Cells(1, 4).Value = "Oldest Email Date"
    EmailSheet.Cells(1, 5).Value = "Days in Range"
    EmailSheet.Cells(1, 6).Value = "Avg Emails/Day"
    EmailSheet.Cells(1, 7).Value = "Avg Emails/Week"
    EmailSheet.Cells(1, 8).Value = "Avg Emails/Month"

    AttachSheet.Cells(1, 1).Value = "Mailbox"
    AttachSheet.Cells(1, 2).Value = "Folder Path"
    AttachSheet.Cells(1, 3).Value = "Attachment Count"
    AttachSheet.Cells(1, 4).Value = "Avg Attachment Size (KB)"
    AttachSheet.Cells(1, 5).Value = "Attachment Types"

    RowEmail = 2
    RowAttach = 2

    Set Mailbox = Namespace.GetDefaultFolder(olFolderInbox).Parent
    Call ProcessFolderStats(Mailbox, EmailSheet, AttachSheet, RowEmail, RowAttach, "Default")

    On Error Resume Next
    Set Mailbox = Namespace.Folders("Data Manager")
    On Error GoTo 0
    If Not Mailbox Is Nothing Then
        Call ProcessFolderStats(Mailbox, EmailSheet, AttachSheet, RowEmail, RowAttach, "Data Manager")
    Else
        MsgBox "Shared mailbox 'Data Manager' not found.", vbExclamation
    End If
End Sub

Sub ProcessFolderStats(ByVal Folder As Outlook.MAPIFolder, ByRef EmailSheet As Object, ByRef AttachSheet As Object, ByRef RowEmail As Long, ByRef RowAttach As Long, ByVal MailboxName As String)
    Dim SubFolder As Outlook.MAPIFolder
    Dim Item As Object
    Dim MailItemCount As Long
    Dim OldestDate As Date
    Dim DaysInRange As Long
    Dim AvgPerDay As Double, AvgPerWeek As Double, AvgPerMonth As Double

    Dim AttachmentCount As Long
    Dim TotalAttachmentSize As Double
    Dim AttachmentTypes As Object
    Set AttachmentTypes = CreateObject("Scripting.Dictionary")

    MailItemCount = 0
    OldestDate = Date
    AttachmentCount = 0
    TotalAttachmentSize = 0#

    For Each Item In Folder.Items
        If Item.Class = olMail Then
            MailItemCount = MailItemCount + 1
            If Item.ReceivedTime < OldestDate Then
                OldestDate = Item.ReceivedTime
            End If

            If Item.Attachments.Count > 0 Then
                Dim Att As Attachment
                For Each Att In Item.Attachments
                    Dim sizeKB As Double
                    sizeKB = CDbl(Att.Size) / 1024
                    AttachmentCount = AttachmentCount + 1
                    TotalAttachmentSize = TotalAttachmentSize + sizeKB

                    Dim ext As String
                    If InStrRev(Att.FileName, ".") > 0 Then
                        ext = LCase(Mid(Att.FileName, InStrRev(Att.FileName, ".") + 1))
                    Else
                        ext = "no_ext"
                    End If

                    Dim tempArr As Variant
                    If Not AttachmentTypes.exists(ext) Then
                        AttachmentTypes.Add ext, Array(0, 0#)
                    End If
                    tempArr = AttachmentTypes(ext)
                    tempArr(0) = tempArr(0) + 1
                    tempArr(1) = tempArr(1) + sizeKB
                    AttachmentTypes(ext) = tempArr
                Next Att
            End If
        End If
    Next Item

    If MailItemCount > 0 Then
        DaysInRange = Date - OldestDate
        If DaysInRange = 0 Then DaysInRange = 1
        AvgPerDay = MailItemCount / DaysInRange
        AvgPerWeek = MailItemCount / (DaysInRange / 7)
        AvgPerMonth = MailItemCount / (DaysInRange / 30)
        EmailSheet.Cells(RowEmail, 4).Value = OldestDate
    Else
        DaysInRange = 0
        AvgPerDay = 0
        AvgPerWeek = 0
        AvgPerMonth = 0
        EmailSheet.Cells(RowEmail, 4).Value = "N/A"
    End If

    EmailSheet.Cells(RowEmail, 1).Value = MailboxName
    EmailSheet.Cells(RowEmail, 2).Value = Folder.FolderPath
    EmailSheet.Cells(RowEmail, 3).Value = MailItemCount
    EmailSheet.Cells(RowEmail, 5).Value = DaysInRange
    EmailSheet.Cells(RowEmail, 6).Value = Round(AvgPerDay, 2)
    EmailSheet.Cells(RowEmail, 7).Value = Round(AvgPerWeek, 2)
    EmailSheet.Cells(RowEmail, 8).Value = Round(AvgPerMonth, 2)
    RowEmail = RowEmail + 1

    Dim TypeSummary As String
    TypeSummary = ""
    Dim key As Variant
    For Each key In AttachmentTypes.Keys
        TypeSummary = TypeSummary & key & ": " & AttachmentTypes(key)(0) & "; "
    Next key

    AttachSheet.Cells(RowAttach, 1).Value = MailboxName
    AttachSheet.Cells(RowAttach, 2).Value = Folder.FolderPath
    AttachSheet.Cells(RowAttach, 3).Value = AttachmentCount
    If AttachmentCount > 0 Then
        AttachSheet.Cells(RowAttach, 4).Value = Round(TotalAttachmentSize / AttachmentCount, 2)
    Else
        AttachSheet.Cells(RowAttach, 4).Value = 0
    End If
    AttachSheet.Cells(RowAttach, 5).Value = TypeSummary
    RowAttach = RowAttach + 1

    For Each key In AttachmentTypes.Keys
        AttachSheet.Cells(RowAttach, 2).Value = "  - " & key
        AttachSheet.Cells(RowAttach, 3).Value = AttachmentTypes(key)(0)
        If AttachmentTypes(key)(0) > 0 Then
            AttachSheet.Cells(RowAttach, 4).Value = Round(AttachmentTypes(key)(1) / AttachmentTypes(key)(0), 2)
        Else
            AttachSheet.Cells(RowAttach, 4).Value = 0
        End If
        RowAttach = RowAttach + 1
    Next key

    For Each SubFolder In Folder.Folders
        ProcessFolderStats SubFolder, EmailSheet, AttachSheet, RowEmail, RowAttach, MailboxName
    Next SubFolder
End Sub

