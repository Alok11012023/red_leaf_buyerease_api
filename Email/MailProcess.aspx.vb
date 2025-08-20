Namespace BuyerEaseBH

    Partial Class MailProcess
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public RePFxn As ReportFxn

        Public DS As New DataSet()
        Public dtReport As DataTable

        'Public MailObj As New SendingMails
        Public strParamInfo As String, strSelectionCriteria, arrdate(), arrdate1(), strNewdate, strNewdate1 As String
        Public intReportId, intCloseStatus As Integer, intDtFormat As Int16, strReportName As String
        Public arrparaminfo(), arr(), arrPara(), strRepParamInfo, strReportOption, strReportMoreOption, strReportID, strSetText, strReportString, strpRowID As String
        Public dtNewdate, dtFrom, dtTo As DateTime
        Dim mcol As New Collection
        Public fw As System.IO.StreamWriter
        Public strBody As String, strAttachmentName As String, intSrNo, intDays, i As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intDtFormat = IIf(Session("DateFormat") = 2, 2, 1)
            strParamInfo = Request("paraminfo")
            strReportName = Request("ReportName")
            strSelectionCriteria = Request("SelectionCriteria")
            GenerateMail()
            Me.Title = "SendMail"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Public Sub GenerateMail()
            Dim strQry, arrCriteria(), strAttachments As String
            Dim intL, intLoop As Integer

            strQry = "Select ISNULL(UR.pRowID,'') as pRowID, ISNULL(UR.RepName,'') as Subject, " & _
                     " '' as Body, '' as Attachment, ISNULL(um.Email,'') as SenderID, ISNULL(UM.UserName,'') as SenderName, " & _
                     " ISNULL(el.USerEmail,'') as EmailAddress,  " & _
                     " UR.RepName, UR.RepID, UR.ReportText, UR.MoreCriteria,UR.ReportString, UR.recDT, UR.UserDtFormat, " & _
                     " ScheduleType, Schedule, NextDue " & _
                     " From UserReportOnEmail el  " & _
                     " Left join userreports UR on uR.pRowID = el.URepID  " & _
                     " Left join UserMaster UM on um.pUserID = el.recUser " & _
                     " Where UR.NextDue < getdate() and UR.pRowID in(Select URePID From UserReportOnEmail)"
            DS = CommonFxn.GetData(strQry)


            If DS.Tables(0).Rows.Count > 0 Then
                For intL = 0 To DS.Tables(0).Rows.Count - 1
                    strReportString = ""
                    ' Generate Email
                    strpRowID = DS.Tables(0).Rows(intL).Item("pRowID")
                    strParamInfo = DS.Tables(0).Rows(intL).Item("ReportString")
                    strReportOption = DS.Tables(0).Rows(intL).Item("MoreCriteria")
                    strSetText = DS.Tables(0).Rows(intL).Item("ReportText")
                    strReportID = DS.Tables(0).Rows(intL).Item("RepID")
                    strReportName = DS.Tables(0).Rows(intL).Item("RepName")



                    ' -- Build Param Info for Dates -----------------------------------------------
                    arrCriteria = strParamInfo.Split("|")
                    If arrCriteria.Length < 120 Then ReDim Preserve arrCriteria(119)

                    strParamInfo = ""
                    intDays = DateDiff(DateInterval.Day, DS.Tables(0).Rows(0).Item("recDT"), Now)
                    For intLoop = 0 To arrCriteria.Length - 1
                        strParamInfo &= IIf(Trim(strParamInfo) <> "", "|", "")
                        If intLoop > 0 And intLoop < 4 Then
                            strParamInfo &= ConvertDateFormat(arrCriteria(intLoop), DS.Tables(0).Rows(0).Item("UserDtFormat"), intDtFormat, intDays)
                        Else
                            strParamInfo &= arrCriteria(intLoop)
                        End If
                    Next

                    'RePFxn = New ReportFxn(CommonFxn, strSelectionCriteria)

                    'strAttachmentName = MakeFile()
                    ' -----------------------------------------------------------------------------

                    strReportString = "ReportID=" & strReportID & "&ReportName=" & strReportName & "&paraminfo=" & strParamInfo & "&SelectionCriteria=" & strReportOption

                    'Dim MailObject As New SendingMails(CommonFxn)
                    'Dim blnMailSent As Boolean
                    'Generate mail Body 
                    'blnMailSent = MailObject.SendMail(Trim(DS.Tables(0).Rows(0).Item("SenderID")), Trim(DS.Tables(0).Rows(1).Item("SenderName")), Trim(DS.Tables(0).Rows(i).Item("EmailAddress")), Trim(DS.Tables(0).Rows(0).Item("Subject")), Trim(DS.Tables(0).Rows(0).Item("Body")), strAttachmentName, False)

                    arrparaminfo = strParamInfo.Split("|")


                    'Get New Date
                    dtNewdate = GetNextDue(DS.Tables(0).Rows(intL).Item("ScheduleType"), DS.Tables(0).Rows(intL).Item("Schedule"))
                    Dim datecheck As Date
                    'Setting New date in DataBase'''''''''''''
                    intDays = DateDiff(DateInterval.Day, DS.Tables(0).Rows(intL).Item("NextDue"), dtNewdate)

                    If Trim(arrparaminfo(2)) <> "" Then
                        datecheck = arrparaminfo(2)
                        If Not IsDBNull(datecheck) Then datecheck = DateAdd(DateInterval.Day, intDays, datecheck)
                        If Not IsDBNull(datecheck) Then
                            arrparaminfo(2) = datecheck
                        Else
                            arrparaminfo(2) = ""
                        End If
                    End If

                    If Trim(arrparaminfo(2)) <> "" Then
                        datecheck = arrparaminfo(3)
                        If Not IsDBNull(datecheck) Then datecheck = DateAdd(DateInterval.Day, intDays, datecheck)
                        If Not IsDBNull(datecheck) Then
                            arrparaminfo(3) = datecheck
                        Else
                            arrparaminfo(3) = ""
                        End If
                    End If

                    strParamInfo = ""
                    For i = 0 To arrparaminfo.Length - 1
                        strParamInfo = strParamInfo & IIf(strParamInfo = "", "", "|") & arrparaminfo(i)
                    Next

                    ''''''''''''''''''
                    'Update DataBase
                    strQry = " Update userReports " & _
                        " Set NextDue = '" & Format(dtNewdate, "dd-MMM-yyyy hh:mm:ss tt") & "', " & _
                        " ReportString = '" & strParamInfo & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "User Reports", "User Reports") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        Exit Sub
                    End If
                Next
                intCloseStatus = 1
            End If
            intCloseStatus = 2
        End Sub
        Public Function ConvertDateFormat(ByVal strDate As String, ByVal intDtFormat1 As Integer, ByVal intDtFormat2 As Integer, Optional ByVal int0Days2 As Integer = 0) As String
            Dim dtDate As Date
            If Trim(strDate) = "" Then Return ""
            dtDate = CommonFxn.DateCheck.GetStringToDate(strDate, intDtFormat1)
            If int0Days2 <> 0 Then dtDate = DateAdd(DateInterval.Day, int0Days2, dtDate)
            ConvertDateFormat = dtDate
        End Function

        Private Function GetNextDue(ByVal lnGndSchPrd As Long, ByVal lcGndSchHr As String) As DateTime
            Dim lnStrPos As Long
            Dim lnWeekDay As Double
            'Dim lcGndSchHr As String
            Dim lnToday, lnMthDay, lnTotMth, lnLastDay, lnHrNow, lnDayHr As Integer
            Dim NextTime As Date = Now
            Dim lnDtNow As Date
            Dim arr() As String
            lcGndSchHr = "0~" & lcGndSchHr
            arr = lcGndSchHr.Split("~")
            If lnGndSchPrd = 3 Then         'Week
                lnToday = Now.DayOfWeek()
                For lnWeekDay = 1 To arr.Length
                    lnStrPos = lnToday + lnWeekDay - IIf(lnToday + lnWeekDay > 7, 7, 0)
                    If Val(arr(lnStrPos)) > 0 Then
                        GetNextDue = Now.AddDays(lnWeekDay)
                        Exit Function
                    End If
                Next
                GetNextDue = Now.AddDays(7)
                Exit Function
            End If

            lnTotMth = Now.DaysInMonth(Year(Now), Month(Now))
            If lnGndSchPrd = 2 Then ' Monthly
                lnToday = Day(Now())
                For lnMthDay = 1 To lnTotMth
                    lnStrPos = lnToday + lnMthDay - IIf(lnToday + lnMthDay > lnTotMth, lnTotMth, 0)
                    If Val(arr(lnStrPos)) > 0 Then
                        GetNextDue = Now.AddDays(lnMthDay)
                        Exit Function
                    End If
                    If lnStrPos = lnTotMth Then ' Take care for the schedule of 31, in case of Feb, April, June...
                        For lnLastDay = lnStrPos + 1 To 31
                            If Val(Mid(lcGndSchHr, lnLastDay, 1)) > 0 Then
                                GetNextDue = Now.AddDays(lnMthDay)
                                Exit Function
                            End If
                        Next
                    End If
                Next
                GetNextDue = Now.AddDays(lnTotMth)
                Exit Function
            End If

            '&& Daily
            If lnGndSchPrd = 1 Then ' Daily
                lnDtNow = Now()
                lnHrNow = Now.Hour
                For lnDayHr = 1 To arr.Length
                    lnStrPos = lnHrNow + lnDayHr - IIf(lnHrNow + lnDayHr > 24, 24, 0)
                    If Val(arr(lnStrPos)) > 0 Then
                        lnDtNow = DateAdd(DateInterval.Day, IIf(lnHrNow + lnDayHr < 24, 0, 1), lnDtNow)
                        lnHrNow = (lnHrNow + lnDayHr) Mod 24
                        GetNextDue = CDate(Year(lnDtNow) & "/" & Month(lnDtNow) & "/" & Day(lnDtNow) & " " & lnHrNow & ":00")
                        Exit Function
                    End If
                Next
            End If
            GetNextDue = DateAdd(DateInterval.Day, 1, Now())
            Exit Function
        End Function
#Region " Make File "
        Private Function MakeFile() As String
            Dim strPath, strFile As String
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"

            strFile = strReportName & "_" & Format(Now, "yyyyMMddhhmmss") & ".html"

            '  Open a File Stream
            fw = System.IO.File.CreateText(strPath & strFile)

            PutValue("<html><title>" & strReportName & "</title><HEAD>")
            WriteStyles()
            PutValue("</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")


            FormatReport()

            PutValue("</body></html>")

            fw.Close()
            Return strFile
        End Function
        Public Sub FormatReport()
            Dim strSelValue As String

            strSelValue = ""
            If Trim(Replace(strSetText, "|", "")) <> "" Then
                strSelValue &= "Selection Criteria: " & Replace(Replace(Replace(Replace(Trim(strSetText), "|", ","), ",,", ","), ",,", ","), ",,", ",")
            End If
            strSelValue &= " As on " & Format(Now, "MMM/dd/yyyy hh:mm tt") & " "

            PutValue("<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>")
            PutValue("<TR bgColor='#466542' height='22'>")
            PutValue("<TD valign='bottom' align='left' nowrap style='FONT-WEIGHT: Bold; FONT-SIZE: x-small; Color: White; FONT-FAMILY: Verdana, Arial'>&nbsp;" & strReportName & "&nbsp;</TD>")
            PutValue("<td align=right nowrap>&nbsp;")
            'If blnFilterApplicable Then
            'Response.Write("<input id='btnFilter' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none' type='button' value='Filter' name='btnFilter' onclick='Criteria()' />")
            'End If
            'If blnFieldPickerApplicable Then
            'Response.Write("<input id='btnFieldPicker' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none; margin-left:1px' type='button' value='Columns' name='btnFieldPicker' onclick='FieldPicker()' />")
            'End If

            Response.Write("<input id='btnPrint' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none; margin-left:4px' type='button' value='Print' name='btnPrint' onclick='PrintMe()' />")
            Response.Write("<input id='btnDownLoad' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none; margin-left:1px' type='button' value='Excel' name='btnDownLoad' onclick='DownloadEmailMe(6)' />")
            Response.Write("<input id='btnDownLoadDoc' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none; margin-left:1px' type='button' value='Word' name='btnDownLoadDoc' onclick='DownloadEmailMe(7)' />")
            'Response.Write("<input id='btnEmail' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:1px' type='button' value='Email' name='btnEmail' onclick='DownloadEmailMe(8)' />")

            Response.Write("<input id='btnClose' style='BORDER-RIGHT: blue 1px; BORDER-TOP: blue 1px; BORDER-LEFT: blue 1px; WIDTH: 60px; CURSOR: pointer; COLOR: white; BORDER-BOTTOM: blue 1px; HEIGHT: 20px; BACKGROUND-COLOR: transparent; TEXT-DECORATION: none; margin-left:4px' type='button' value='Exit' name='btnClose' onclick='CloseMe()' />")
            PutValue("</td>")
            PutValue("</TR>")

            PutValue("<TR>")
            PutValue("<TD valign='bottom' align='Left'>")
            PutValue("<span style='FONT-SIZE: x-small; COLOR: #466452; FONT-FAMILY: Verdana,Arial; TEXT-DECORATION: none'>" & strSelValue & "&nbsp;</span></TD>")


            PutValue("</TR>")
            PutValue("</TABLE>")

            ''If intReportMode <> 8 Then
            'If blnFieldPickerApplicable Then
            '    FormatReportWithFieldPicker(intReportMode)
            'Else
            '    FormatReportNoFieldPicker(intReportMode)
            'End If
            'End If
        End Sub
        Private Sub PutValue(ByVal strString As String)
            fw.WriteLine(strString)
        End Sub
        Private Sub WriteStyles()

            fw.WriteLine("<style>")

            fw.WriteLine("BODY {")
            fw.WriteLine("BACKGROUND-COLOR: white;")
            fw.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
            fw.WriteLine("FONT-SIZE: 11px;")
            fw.WriteLine("FONT-WEIGHT: normal;")
            fw.WriteLine("LETTER-SPACING: normal;")
            fw.WriteLine("TEXT-TRANSFORM: none;")
            fw.WriteLine("WORD-SPACING) : normal;")
            fw.WriteLine("}")

            fw.WriteLine("TD {")
            fw.WriteLine("font-size: x-small; ")
            fw.WriteLine("font-family: Verdana, Arial; ")
            fw.WriteLine("text-decoration: none; ")
            fw.WriteLine("}")

            fw.WriteLine(" .GroupHead {")
            fw.WriteLine("background-color:#26966c;")
            fw.WriteLine("color:white;")
            fw.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
            fw.WriteLine("font-size: 11px;")
            fw.WriteLine("font-weight: bold;")
            fw.WriteLine("}")

            fw.WriteLine(".questions {")
            fw.WriteLine("color:#333333;")
            fw.WriteLine("text-decoration:none;")
            fw.WriteLine("font-size:11px;")
            fw.WriteLine("}")

            fw.WriteLine(" .silver {")
            fw.WriteLine("background-color:#e2e2e2;")
            fw.WriteLine("}")

            fw.WriteLine(" .Bold {")
            fw.WriteLine("font-weight:bold;")
            fw.WriteLine("}")
            '    XXSmall
            fw.WriteLine(".XXSmall {")
            fw.WriteLine("font-size:xx-small;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeftWhite {")
            fw.WriteLine("border-left: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeft {")
            fw.WriteLine("border-left: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRightWhite {")
            fw.WriteLine("border-right: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRight {")
            fw.WriteLine("border-right: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderTop {")
            fw.WriteLine("border-Top: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderBottom {")
            fw.WriteLine("border-Bottom: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine("</style>")

        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MAILPROCESS', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
