Namespace BuyerEaseBH

    Partial Class CompanyInfo
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public dtHdr, dtDtl As DataTable
        Public strCompanyID As String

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Company Information"

            strCompanyID = Trim(Request("CompanyID"))

            If Trim(strCompanyID) = "" Then strCompanyID = FrontObject.RetrieveInfo("CompanyMaster", "1=1", "ISNULL(MIN(pRowID),'')")

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "About " & Trim(dtHdr.Rows(0).Item("Name")) & "..."
        End Sub
        Private Sub Page_PreRender(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim dsAssoInfo As DataSet

            ' -- Load Company Header  -----------------
            strQry = "Select Top 1 co.pRowID As pRowID, " & _
                " ISNULL(co.Name,'') As Name, ISNULL(co.DisplayName,'') As DisplayName, ISNULL(co.Abbrv,'') As Abbrv, " & _
                " ISNULL(co.Address,'') As Address, ISNULL(co.City,'') As City, ISNULL(co.Zip,'') As Zip, " & _
                " ISNULL(co.State,'') As State, ISNULL(co.CountryID,'') As CountryID, ISNULL(gdCountry.MainDescr,'') as CountryName, " & _
                " ISNULL(co.PhoneNo1,'') As PhoneNo1, ISNULL(co.PhoneNo2,'') As PhoneNo2, " & _
                " ISNULL(co.PhoneNo3,'') As PhoneNo3, ISNULL(co.Fax,'') As Fax, " & _
                " ISNULL(co.Email,'') As Email, ISNULL(co.WebURL,'') As WebURL, " & _
                " ISNULL(co.LogoImage,'') As LogoImage, co.WeeklyOff, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",co.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",co.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName " & _
                " From CompanyMaster co " & _
                " Left outer join gdCountry gdCountry on co.CountryID = gdCountry.pGenRowID " & _
                " Left outer join UserMaster um On um.pUserID = co.recUser " & _
                " Where pRowID = '" & Trim(strCompanyID) & "' Order by co.pRowID "
            strQry &= "             " & Chr(253) & "            " & _
                " Select ch.pRowID, ch.HolidayDt, ch.HolidayDescr " & _
                " From CompanyHoliday ch " & _
                " Where ch.HolidayDt >= getdate() and ch.HolidayDt <= dateadd(month,6,getdate()) " & _
                "   And CompanyID='" & Trim(strCompanyID) & "' "
            ' -----------------------------------------
            dsAssoInfo = CommonFxn.GetData(strQry)
            dtHdr = dsAssoInfo.Tables(0)
            dtDtl = dsAssoInfo.Tables(1)
            If dtHdr.Rows.Count < 1 Then Return False

            Return True
        End Function
        Public Sub DisplayHolidays()
            Dim intLoop As Integer
            Dim dtDate As Date
            Dim strValue As String

            strValue = "" : dtDate = Now.AddDays(0 - Now.DayOfWeek)
            For intLoop = 1 To 7
                If Val(Mid(dtHdr.Rows(0).Item("WeeklyOff"), intLoop, 1)) = 1 Then strValue &= IIf(Trim(strValue) = "", "", "; ") & Format(dtDate, "dddd")
                dtDate = dtDate.AddDays(1)
            Next

            If Trim(strValue) = "" And dtDtl.Rows.Count < 1 Then Exit Sub

            ''-------------Heading -------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='50%' align='center' border='0'>")
            Response.Write("<tr height='22'>")
            Response.Write("<td colspan='3' align='center' class='silver SmallCaps Bold'>List of Holidays</td>")
            Response.Write("</tr>")
            ''-------------End Heading ---------------------------------

            ''------------ Weekly-Off ------------------------------
            Response.Write("<tr height='20px'>")
            Response.Write("<TD align='left' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;Weekly-Off&nbsp;</td>")

            ' Day
            Response.Write("<TD colspan='2' align='left' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;" & strValue & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ''------------ End Weekly-Off -----------------------

            ''-------------Details ---------------------------------
            For intLoop = 0 To dtDtl.Rows.Count - 1

                Response.Write("<tr height='20px'>")

                ' Holiday Descr
                Response.Write("<TD align='left' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;" & dtDtl.Rows(intLoop).Item("HolidayDescr") & " ")
                Response.Write("&nbsp;</td>")

                ' Date
                Response.Write("<TD nowrap align='left' valign='top' class='BorderBottom questions'>")
                Response.Write("&nbsp;" & Format(dtDtl.Rows(intLoop).Item("HolidayDt"), "MMM dd yyyy") & "")
                Response.Write("&nbsp;</td>")

                ' Day
                Response.Write("<TD nowrap align='left' valign='top' class='BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;&nbsp;" & Format(dtDtl.Rows(intLoop).Item("HolidayDt"), "dddd") & "")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            Next
            Response.Write("</table>")

        End Sub
#End Region

#Region "Client Side Code"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ----- Page Load ------------------------------------------
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append(" jsSetWindowPosition(800, 480, true);" & vbNewLine)
            End If
            ' ----------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region

        End Class

End Namespace
