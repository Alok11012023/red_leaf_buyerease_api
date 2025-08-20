Namespace BuyerEaseBH

    Partial Class SetRightsOption
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public ds As DataSet
        Public dtProgOptions, dtMultiplyWith As DataTable

        Public strUserID, strOptionID, strFeatureID, strContactTypeName, strContactName, strUserName, strOptionName As String
        Public intAction, intUserType As Integer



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
            strUserID = Trim(Request("Uid"))
            strOptionID = Trim(Request("OptionID"))
            strFeatureID = Trim(Request("FeatureID"))

            CommonFxn = Session("CommonFxn")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "User Profile" & " " & "for" & strOptionName

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strQry, strMultiplyWith, strPOType As String

            If strUserID = "" Or strFeatureID = "" Or Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011") Then Return False

            ' == Load User Header =========================================================
            strQry = "Select um.UserName, ISNULL(um.fCommunityID,'') As CommunityID, ISNULL(um.fContactID,'') As ContactID, IsAdmin, " & _
                " '' As CommunityName, '' As POType, ISNULL(ah.AssociateTypeID,0) As ContactType, " & _
                " ISNULL(ah.DisplayName,'') As ContactName, ISNULL(sys.SubDescr,'') as ContactTypeName " & _
                " From UserMaster um " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Left Join sysdata22 sys on sys.GenID='31' And sys.MainID = '10' And sys.SubID = ah.AssociateTypeID " & _
                " Where um.pUserID= '" & strUserID & "' " & _
                "                     " & Chr(253) & "                  " & _
                " Select OptionName, MultiplyWith From OptionTable " & _
                " Where OptionID = '" & strFeatureID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Or ds.Tables(1).Rows.Count < 1 Then Response.Redirect(CommonFxn.GErrorPage)

            If Trim(CommonFxn.User.ContactID) <> "" Then
                If Trim(ds.Tables(0).Rows(0).Item("ContactID")) <> Trim(CommonFxn.User.ContactID) Then Return False
            End If

            btnSave.Visible = ds.Tables(0).Rows(0).Item("IsAdmin") <> 1
            intUserType = ds.Tables(0).Rows(0).Item("ContactType")
            strContactName = ds.Tables(0).Rows(0).Item("ContactName")
            strContactTypeName = ds.Tables(0).Rows(0).Item("ContactTypeName")
            strUserName = ds.Tables(0).Rows(0).Item("UserName")
            strOptionName = ds.Tables(1).Rows(0).Item("OptionName")
            strMultiplyWith = Trim(ds.Tables(1).Rows(0).Item("MultiplyWith"))
            ' =============================================================================

            ' == Load Option Matrix =======================================================
            ' -- Load Multiply With -----------------------------------
            If Trim(strMultiplyWith) = "" Then
                strQry = " Select '' As MainID, '' As MainDescr Where 1=2 "
            Else
                If intUserType = 0 Then
                    strPOType = "1=1"
                Else
                    If Trim(ds.Tables(0).Rows(0).Item("POType")) = "" Then
                        strPOType = "1=2"
                    Else
                        strPOType = "MainID in ( " & Trim(ds.Tables(0).Rows(0).Item("POType")) & ")"
                    End If
                End If
                strMultiplyWith = Replace(Trim(strMultiplyWith), "##COMMUNITY_MODULE_ACCESS##", CommonFxn.SystemValues.Item("ModuleList"))
                strMultiplyWith = Replace(Trim(strMultiplyWith), "##POTYPE##", strPOType)

                strQry = " Select MainID, MainDescr " & _
                    " From (" & Trim(strMultiplyWith) & ") tbl " & _
                    " Where " & IIf(intUserType = 2, "Priviledge in (2,3)", IIf(intUserType = 1, "Priviledge in (1,3)", "1=1")) & " " & _
                    " Order by MainID "
            End If
            ds = CommonFxn.GetData(strQry)
            dtMultiplyWith = ds.Tables(0)
            ' ---------------------------------------------------------
            ' -- Load Form Option List --------------------------------
            dtProgOptions = CommonFxn.User.LoadFeatureListV1(intUserType, strFeatureID)
            ' =============================================================================
            Return True
        End Function
#End Region

#Region " Format Data "
        Structure cellProp
            Dim cellClr As String
            Dim cellChk As String
            Dim cellEnable As String
        End Structure
        Public Sub DisplayOptionMatrix()
            Dim intLoop, intLoop1 As Integer
            Dim cellvariables As cellProp

            Response.Write("<table width=100% border=0 cellspacing=0 cellpadding=2>")
            Response.Write("<tr><td class='silver' align='center' valign='middle' rowspan=" & IIf(dtProgOptions.Rows.Count > 1, 2, 1) & ">")
            Response.Write(IIf(dtProgOptions.Rows.Count > 1, "<br>", "") & "<input type=checkbox id=chkAll name=chkAll value='00000000' onclick='javascript:checkall()'></td>")
            If dtMultiplyWith.Rows.Count > 0 Then
                For intLoop = 0 To dtMultiplyWith.Rows.Count - 1
                    Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite AncHomePage XXSmall'>" & dtMultiplyWith.Rows(intLoop).Item("MainDescr") & "</td>")
                Next
            Else
                Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite AncHomePage XXSmall'>Options</td>")
            End If
            Response.Write("</tr>")

            If dtProgOptions.Rows.Count > 1 Then
                Response.Write("<tr>")
                If dtMultiplyWith.Rows.Count > 0 Then
                    For intLoop = 0 To dtMultiplyWith.Rows.Count - 1
                        Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite'><input type='checkbox' id='chkhdr' name='chkhdr' value='" & dtMultiplyWith.Rows(intLoop).Item("MainId") & "' onclick='javascript:checkallM(this)'> </td>")
                    Next
                Else
                    Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite'><input type='checkbox' id='chkhdr' name='chkhdr' value='00000000' onclick='javascript:checkallM(this)'></td>")
                End If
                Response.Write("</tr>")
            End If

            For intLoop = 0 To dtProgOptions.Rows.Count - 1
                Response.Write("<tr><td nowrap class='BorderLeft BorderRight BorderBottom'>" & IIf(Right(dtProgOptions.Rows(intLoop).Item("OptionID"), 2) = "00", "", Replace(Space(10), " ", "&nbsp;")))
                If dtMultiplyWith.Rows.Count > 0 Then
                    Response.Write("<input type='checkbox' id='chkRhdr' name='chkRhdr' value='" & dtProgOptions.Rows(intLoop).Item("OptionID") & "' onclick='javascript:checkallR(this)'>&nbsp;")
                End If
                Response.Write(dtProgOptions.Rows(intLoop).Item("OptionName") & "</td>")

                If dtMultiplyWith.Rows.Count > 0 Then
                    For intLoop1 = 0 To dtMultiplyWith.Rows.Count - 1
                        cellvariables = GiveStatus(dtMultiplyWith.Rows(intLoop1).Item("MainID"), dtProgOptions.Rows(intLoop))
                        Response.Write("<td align=center nowrap class='" & IIf(Trim(cellvariables.cellClr) = "", "BorderRight BorderBottom", "BorderRightWhite BorderBottomWhite " & cellvariables.cellClr) & "'>")
                        Response.Write("<input type=checkbox id=chkright name=chkright " & cellvariables.cellChk & cellvariables.cellEnable & " onclick='javascript:updateval(this)'>")
                        Response.Write("<input type=hidden id=hdMulti name=hdMulti value='" & dtMultiplyWith.Rows(intLoop1).Item("MainID") & "'>")
                        Response.Write("<input type=hidden id=hdProg name=hdProg value='" & dtProgOptions.Rows(intLoop).Item("Optionid") & "'>")
                        Response.Write("<input type=hidden id=hdToSave name=hdToSave value='" & IIf(Trim(cellvariables.cellChk) <> "", 1, 0) & "'>")
                        Response.Write("</td>")
                    Next
                Else
                    cellvariables = GiveStatus("00000000", dtProgOptions.Rows(intLoop))
                    Response.Write("<td align=center nowrap class='" & IIf(Trim(cellvariables.cellClr) = "", "BorderRight BorderBottom", "BorderRightWhite BorderBottomWhite " & cellvariables.cellClr) & "'>")
                    Response.Write("<input type=checkbox id=chkright name=chkright " & cellvariables.cellChk & cellvariables.cellEnable & " onclick='javascript:updateval(this)'>")
                    Response.Write("<input type=hidden id=hdMulti name=hdMulti value='00000000'>")
                    Response.Write("<input type=hidden id=hdProg name=hdProg value='" & dtProgOptions.Rows(intLoop).Item("Optionid") & "'>")
                    Response.Write("<input type=hidden id=hdToSave name=hdToSave value='" & IIf(Trim(cellvariables.cellChk) <> "", 1, 0) & "'>")
                    Response.Write("</td>")
                End If
            Next
            Response.Write("</Table></TD></TR>")
        End Sub
        Private Function GiveStatus(ByVal Multi As String, ByVal dtProg As DataRow) As cellProp
            Dim strQry As String
            Dim dr As DataRow()

            GiveStatus.cellChk = ""
            GiveStatus.cellClr = ""
            GiveStatus.cellEnable = ""

            If (intUserType = 1 And InStr("__1__3", dtProg.Item("Priviledge")) < 1) _
                    Or (intUserType = 2 And InStr("__2__3", dtProg.Item("Priviledge")) < 1) Then
                GiveStatus.cellChk = ""
                GiveStatus.cellClr = "silver"
                GiveStatus.cellEnable = " disabled "
                Exit Function
            End If

            strQry = " Select * From UserRight " & _
                " Where OptionID = '" & dtProg.Item("OptionID") & "' " & _
                "   And ExtraParam='" & IIf(Multi = "00000000", "", Multi) & "' " & _
                "   And UserID in ('" & CommonFxn.User.ID & "', '" & strUserID & "') "
            ds = CommonFxn.GetData(strQry)


            dr = ds.Tables(0).Select("UserID='" & strUserID & "'")
            If dr.Length > 0 Then GiveStatus.cellChk = " checked "

            dr = ds.Tables(0).Select("UserID='" & CommonFxn.User.ID & "'")
            If dr.Length < 1 Or Not btnSave.Visible Then
                GiveStatus.cellClr = "silver"
                GiveStatus.cellEnable = " disabled "
            End If

        End Function
#End Region

#Region " Save Data "
        Private Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            CommonFxn.ExecuteQuery("Delete from userright where userid='" & strUserID & "' and optionid like '" & Left(strFeatureID, 6) & "%'", strUserID, "Changing Rights ", "User Rights")
            Dim ArrOptionids(), ArrMulti(), ArrToSave() As String
            Dim i As Integer
            Dim saveoption, xMulti As String
            ArrOptionids = Request.Form.GetValues("hdprog")
            ArrMulti = Request.Form.GetValues("hdmulti")
            ArrToSave = Request.Form.GetValues("hdToSave")
            saveoption = ""
            For i = 0 To ArrToSave.Length - 1
                If ArrToSave(i) = "1" Then
                    xMulti = IIf(ArrMulti(i) = "00000000", "", ArrMulti(i))
                    CommonFxn.ExecuteQuery("insert into UserRight(UserId,OptionID,Extraparam,RecUser) values('" & strUserID & "','" & ArrOptionids(i) & "','" & IIf(ArrMulti(i) = "00000000", "", ArrMulti(i)) & "','" & CommonFxn.User.ID & "')", strUserID, "Giving Rights to User", "UserRights")
                    If InStr(saveoption, "~" & xMulti & "~") = 0 Then
                        saveoption = saveoption & "~" & xMulti & "~"
                        CommonFxn.ExecuteQuery("insert into UserRight(UserId,OptionID,Extraparam,RecUser) values('" & strUserID & "','" & strFeatureID & "','" & xMulti & "','" & CommonFxn.User.ID & "')", strUserID, "Giving Rights to User", "UserRights")
                    End If
                End If
            Next
            intAction = 1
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
            sbScript.Append(" InitJS('SetRightsOption', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
