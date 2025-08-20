Namespace BuyerEaseBH

    Partial Class ColorHistory
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As New DataSet
        Dim dsTemp As New DataSet
        Public dtDtl As New DataTable

        Public strOptionID, strAssoId, strAssoType, strAssoName, strFormType As String
        Public intDtFormat, intPageSize, intParentID, intMode As Integer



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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strAssoId = Trim(Request("AssoID"))
            strAssoType = Request("AssoType")
            strFormType = Request("Type")
            intMode = Request("Mode")


            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            
            'If Not Page.IsPostBack Then txtSearch.Value = Trim(arrParam(1))
            FillData()
            Me.Title = " Color History " & IIf(strAssoName <> "", strAssoName, "")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillData()
            Dim strSql As String

            'Comments
            'Type=CH(ColorHistory)
            '       Used in (POentry,ItemEntry,AssoEntry)    
            'Type=ST(Status Change)
            '       Used in (Inspection Entry)

            Select Case Trim(strFormType)
                Case "CH"
                    strSql = "Select AC.NewColorID, AC.OldColorID, AC.RecAddDt,AC.Remarks, "
                    If strAssoType = "01" Or strAssoType = "02" Then
                        strSql &= "AH.DisPLayName As Name, "
                    ElseIf strAssoType = "11" Then
                        strSql &= "IM.ItemDescr  As Name,"
                    ElseIf strAssoType = "21" Then
                        strSql &= "PM.pRowID  As Name,"
                    Else : strSql &= "'' As Name,"
                    End If

                    strSql &= "Case NewColorID when 0 then 'RED' when 1 then 'YELLOW' " & _
                             " else 'GREEN' end  as colordiscriptionNew, " & _
                             "Case OldColorID when 0 then 'RED' when 1 then 'YELLOW' " & _
                             "when 2 then 'GREEN' else '' End  as colordiscriptionOld " & _
                             "From AssoColor AC "
                    If strAssoType = "01" Or strAssoType = "02" Then
                        strSql &= "Left Join AssoHeader AH on Ah.pRowID=AC.AssoID "
                    ElseIf strAssoType = "11" Then
                        strSql &= "Left Join ItemMst IM on IM.pRowID=AC.AssoID "
                    ElseIf strAssoType = "21" Then
                        strSql &= "Left Join POHdr PM on PM.pRowID=AC.AssoID "
                    End If
                    strSql &= "Where assoid='" & strAssoId & "' and AC.AssoType='" & strAssoType & "' " & _
                             "order by AC.recdt desc "

                    Dataset = CommonFxn.GetData(strSql)
                    dtDtl = Dataset.Tables(0)
                    If dtDtl.Rows.Count = 0 Then
                        strAssoName = " "
                    Else : strAssoName = "For " & IIf(strAssoType = "21", FrontObject.removeZeros(Trim(dtDtl.Rows(0).Item("Name")), 3), dtDtl.Rows(0).Item("Name"))
                    End If
                Case "ST"
                    strSql = "select PQH.recdt as ChangeOn,ISNULL(UM.UserName,'') As ChangedBy, " & _
                        " StatusDs as ChangedFrom, PQH.ReasonDs as Reason " & _
                        " From POQAStatusHistory PQH " & _
                        " Inner join UserMaster UM on UM.pUserID=PQH.RecUser " & _
                        " Left join QRFeedBackHdr QR on QR.pRowiD=PQH.InspectionID " & _
                        " Where PQH.InspectionID='" & strAssoId & "' and Type='" & Trim(strAssoType) & "' "
                    Dataset = CommonFxn.GetData(strSql)
                    dtDtl = Dataset.Tables(0)
            End Select
        End Sub
#End Region
#Region "Dispaly Data"
        Public Sub ShowColorHistory()
            Dim i As Integer

            Response.Write("<tr>")
            Response.Write("<td  colspan='2' class='silver BorderRightWhite Bold XXSmall' align='center' valign='middle'>New Color</td>")
            Response.Write("<td  colspan='2' class='silver BorderRightWhite Bold XXSmall' align='center' valign='middle'>Old Color</td>")
            Response.Write("<td   class='silver BorderRightWhite Bold XXSmall BorderTopWhite' align='center' valign='middle'>Date of Color Change</td>")
            Response.Write("<td   class='silver BorderRight Bold XXSmall BorderTopWhite' align='center' valign='middle'>Remarks</td>")
            Response.Write("</tr>")
            For i = 0 To dtDtl.Rows.Count - 1
                Response.Write("<tr>")
                Response.Write("<td style='font-size:xx-small' colspan='2' align=left valign=top class='BorderLeft BorderRight BorderBottom'>")
                Response.Write("&nbsp;" & dtDtl.Rows(i).Item("colordiscriptionNew") & "&nbsp;</td>")
                Response.Write("<td style='font-size:xx-small' colspan='2' align=left valign=top class='BorderLeft BorderRight BorderBottom'>")
                Response.Write("&nbsp;" & dtDtl.Rows(i).Item("colordiscriptionOld") & "&nbsp;</td>")
                Response.Write("<td  align=left valign=top class='BorderLeft  BorderBottom'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("RecAddDt"), intDtFormat) & "&nbsp;</td>")
                Response.Write("<td  align=left valign=top class='BorderLeft BorderRight BorderBottom'>")
                Response.Write("&nbsp;" & Trim(dtDtl.Rows(i).Item("Remarks")) & "&nbsp;</td>")
                Response.Write("</tr>")
            Next
        End Sub
        Public Sub ShowStatusChange()
            Dim i As Integer

            Response.Write("<tr>")
            Response.Write("<td colspan='2' class='silver BorderRightWhite Bold XXSmall' align='center' valign='middle'>Status</td>")
            Response.Write("<td colspan='2' class='silver BorderRightWhite Bold XXSmall' align='center' valign='middle'>Reason</td>")
            Response.Write("<td class='silver BorderRightWhite Bold XXSmall BorderTopWhite' align='center' valign='middle'>Date</td>")
            Response.Write("<td class='silver BorderRight Bold XXSmall BorderTopWhite' align='center' valign='middle'>By</td>")
            Response.Write("</tr>")
            For i = 0 To dtDtl.Rows.Count - 1
                Response.Write("<tr>")
                Response.Write("<td colspan='2' align=left valign=top class='BorderLeft BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;" & dtDtl.Rows(i).Item("ChangedFrom") & "&nbsp;</td>")
                Response.Write("<td colspan='2' align=left valign=top class='BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;" & Replace(dtDtl.Rows(i).Item("Reason"), "'", "&#39;") & "&nbsp;</td>")
                Response.Write("<td  align=left valign=top class='BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("ChangeOn"), intDtFormat, True, True) & "&nbsp;</td>")
                Response.Write("<td  align=left valign=top class='BorderRight BorderBottom questions'>")
                Response.Write("&nbsp;" & Trim(dtDtl.Rows(i).Item("ChangedBy")) & "&nbsp;</td>")
                Response.Write("</tr>")
            Next
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ColorHistory', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class

End Namespace
