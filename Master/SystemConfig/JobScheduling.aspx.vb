Namespace BuyerEaseBH

    Partial Class JobScheduling
        
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public dtTable As DataTable

        Public strOptionID, strJobID, strConfigID, strConfigSubID, strConfigDescr As String
        Public intDtFormat, intOpenMode As Integer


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

#Region " Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load


            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(JobScheduling))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strConfigID = Trim(Request("ConfigID"))
            strConfigSubID = Trim(Request("ConfigSubID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            ' --- Load Form Contents ----------------------------------------------------
            If Not LoadTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '----------------------------------------------------------------------------
            Me.Title = "List of Holiday(s)"
        End Sub
        Private Function LoadTables() As Boolean
            Dim strQry As String

            ' -- Validate user access rights ------------------------------------------------------
            strQry = " Select sys.MainDescr From SysData22 sys " & _
                " Inner join UserRight us on us.optionID='" & strOptionID & "' " & _
                "       And Us.UserID='" & CommonFxn.User.ID & "' and us.Extraparam=sys.MainID " & _
                " Where sys.GenID = '07' And sys.MainID = '" & strConfigID & "' "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            strConfigDescr = Dataset.Tables(0).Rows(0).Item("MainDescr")

            '------------Load Jobs---------------------------------
            If Trim(strConfigSubID) = "" Then strConfigSubID = "92"
            strQry = " Select sys.GenID, sys.MasterName, sys.MainID as JobID, sys.MainDescr As JobName, " & _
                " sys.SubID,ISNULL(ur.numVal2,sys.numVal2) As Hours, " & _
                " sys.numVal1 as Active, sys.numVal2, sys.Form, sys.AddOnInfo ," & _
                " convert(integer,left(sys.Addoninfo,1)) as intRunNow ," & _
                " convert(integer,right(sys.Addoninfo,1)) as intSchedule " & _
                " From sysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                " Where sys.GenID = '" & Val(strConfigSubID) & "' And sys.numVal1 = 1 " & _
                " Order by  sys.AddOnInfo desc, sys.SubID  "
            Dataset = CommonFxn.GetData(strQry)
            dtTable = Dataset.Tables(0)
            Return dtTable.Rows.Count > 0
        End Function
#End Region

#Region " Display "
        Public Sub DisplayContents()
            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='100%'>")

            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class='silver Bold' style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;" & strConfigDescr & "&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Message --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td id='tdErrMsg' colspan='3' align='Left' class='ErrorMessage Bold' style='display:none'> &nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- List of Jobs ---------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='3' align='left' valign='top' class='questext2'>")
            DisplayJobList()
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Save Option ----------------------------------------
            'Put code for Saving the Schedule Once Dmo work is done
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Sub DisplayJobList()
            Dim intLoop As Integer

            Response.Write("<table cellpadding='2' cellspacing='0' border='0' width='1%' align='Left'>")

            ' --- List of Jobs ---------------------------------------
            For intLoop = 0 To dtTable.Rows.Count - 1
                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='AncHomePage BorderBottom'>&nbsp;»&nbsp;</td>")

                ' Job Description 
                Response.Write("<td nowrap width='4%' align='Left' valign='middle' class='AncHomePage BorderBottom'>")
                Response.Write("" & Replace(Trim(dtTable.Rows(intLoop).Item("JobName")), "'", "&#39;") & "")
                Response.Write("<input type='hidden' name='hdJobID' id='hdJobID' value='" & Trim(dtTable.Rows(intLoop).Item("JobID")) & "' />")
                Response.Write("<input type='hidden' name='hdintSchedule' id='hdintSchedule' value='" & Format(dtTable.Rows(intLoop).Item("intSchedule"), "0") & "' />")
                Response.Write("<input type='hidden' name='hdintRunNow' id='hdintRunNow' value='" & Format(dtTable.Rows(intLoop).Item("intRunNow"), "0") & "' />")
                Response.Write("</td>")

                ' Schedule
                Response.Write("<td nowrap width='2%' align='Left' valign='middle' class='questext2 " & IIf(dtTable.Rows(intLoop).Item("intSchedule") > 0, "BorderLeft ", "") & " BorderBottom'>")
                If dtTable.Rows(intLoop).Item("intSchedule") = 0 Then Response.Write("<span style='visibility:hidden'>")
                Response.Write("<input type='text' name='txtHours' id='txtHours' maxlength='2' onblur='checkHour(this,0)' " _
                    & " value='" & Format(dtTable.Rows(intLoop).Item("Hours"), "0") & "' " _
                    & " class='InputBorder XXSmall' style='width:30px;Text-Align:Right' />&nbsp;hours")
                Response.Write("&nbsp;<input type='button' name='btnSchedule' id='btnSchedule' value='Schedule' " _
                    & " class='InputButtonBorder XXSmall' style='cursor:pointer; width:60px; margin: 2 2 2 2' " _
                    & " onclick='DoTheJOB(this, " & intLoop & ", " & Chr(34) & dtTable.Rows(intLoop).Item("JobID") & Chr(34) & ", 1)' />")
                If dtTable.Rows(intLoop).Item("intSchedule") = 0 Then Response.Write("</span>")
                Response.Write("</td>")

                ' Run Now
                Response.Write("<td nowrap width='2%' align='Left' valign='middle' class='questext2 BorderBottom BorderLeft BorderRight'>")
                If dtTable.Rows(intLoop).Item("intRunNow") = 0 Then Response.Write("<span style='visibility:hidden'>")
                Response.Write("<input type='button' name='btnRunNow' id='btnRunNow' value='Run Now' " _
                    & " class='InputButtonBorder XXSmall' style='cursor:pointer; width:60px; margin: 2 2 2 2' " _
                    & " onclick='DoTheJOB(this, " & intLoop & ", " & Chr(34) & dtTable.Rows(intLoop).Item("JobID") & Chr(34) & ", 0)' />")
                If dtTable.Rows(intLoop).Item("intRunNow") = 0 Then Response.Write("</span>")
                Response.Write("</td>")


                Response.Write("</tr>")
            Next
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub

#End Region

#Region " Save Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetJobStatus(ByVal strJobID As String, ByVal IsScheduled As Int16) As String
            Dim strValue As String
            ' --- Initialize Class Variables -----------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' ------------------------------------------------------------
            strValue = ""
            GetJobStatus = CommonFxn.GetJobStatus(strJobID, IsScheduled > 0, strValue)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function DoAJob(ByVal strGenID As String, ByVal strJobID As String, ByVal IsScheduled As Int16, ByVal intHours As Integer) As String
            ' --- Initialize Class Variables -----------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' ------------------------------------------------------------

            ' --- Create a Job -------------------------------------------
            If IsScheduled > 0 Then
                DoAJob = CommonFxn.ScheduleAProcess(strJobID, intHours)
            Else
                DoAJob = CommonFxn.RunAProcess(strJobID)
            End If
            If DoAJob < 0 Or IsScheduled < 1 Then Return DoAJob
            ' ------------------------------------------------------------

            ' --- Save Schedule ------------------------------------------
            If Not SaveSchedule(strGenID, strJobID, intHours) Then
                DoAJob = -10
            End If
            ' ------------------------------------------------------------
        End Function
        Private Function SaveSchedule(ByVal strGenID As String, ByVal strJobID As String, ByVal intHours As Integer) As Boolean
            Dim strQry As String
            Dim ds00 As DataSet

            ' --- Get Existing Configuration -----------------------------
            strQry = " Select sys.GenID, sys.MasterName, sys.MainDescr, sys.SubID, sys.SubDescr, " & _
               " sys.numVal1, sys.numVal2, sys.Form, sys.AddOnInfo, sys.Priviledge, " & _
               " IsSaved = (Case When ur.numVal2 is null Then 0 Else 1 End) " & _
               " From sysData22 sys " & _
               " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID " & _
               " Where sys.GenID = '" & Trim(strGenID) & "' And sys.MainID ='" & Trim(strJobID) & "' "
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return False
            ' ------------------------------------------------------------

            ' --- Save Schedule ------------------------------------------
            If ds00.Tables(0).Rows(0).Item("IsSaved") < 1 Then
                strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                    " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                    " Values('" & Trim(strGenID) & "', " & _
                    " '" & Replace(Trim(ds00.Tables(0).Rows(0).Item("MasterName")), "'", "''") & "', " & _
                    " '" & Trim(strJobID) & "', " & _
                    " '" & Replace(Trim(ds00.Tables(0).Rows(0).Item("MainDescr")), "'", "''") & "', " & _
                    " '" & Trim(ds00.Tables(0).Rows(0).Item("SubID")) & "', " & _
                    " '" & Replace(Trim(ds00.Tables(0).Rows(0).Item("SubDescr")), "'", "''") & "', " & _
                    " " & Val(ds00.Tables(0).Rows(0).Item("numVal1")) & ", " & _
                    " " & Val(intHours) & ", " & _
                    " '" & Replace(Trim(ds00.Tables(0).Rows(0).Item("Form")), "'", "''") & "', " & _
                    " '" & Replace(Trim(ds00.Tables(0).Rows(0).Item("AddOnInfo")), "'", "''") & "', " & _
                    " " & Val(ds00.Tables(0).Rows(0).Item("Priviledge")) & ") "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Else                ' Update
                strQry = " Update userData22 set numVal2 = " & Val(intHours) & " " & _
                    " Where GenID = '" & Trim(strGenID) & "' And MainID = '" & Trim(strJobID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            ' ------------------------------------------------------------

            Return True
        End Function

#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.FormConfigShuffle,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('JOBSCHEDULING', JOBSCHEDULING, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
