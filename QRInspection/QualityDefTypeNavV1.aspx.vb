Namespace BuyerEaseBH

    Partial Class QualityDefTypeNavV1
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public Dataset As New DataSet
        Public DtQuality As DataTable
        Public FrontObject As FrontCommon

        Public strOptionID, strQDRowID, strRemoveStatus As String
        Public intDtFormat, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer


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
            strOptionID = Request("OptionID")
            intOpenMode = Request("OpenMode")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            strQDRowID = Trim(Request("hdQDRowID"))

            'Ashish [4-Jan-2007] To request the value of selected page
            intSelectedPage = Val(Request("hdSelectedPage"))
            '--------------------------
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            'Ashish [4-Jan-2007] to Call thge main Query For First time
            DtQuality = FillDetail()
            'If Trim(strItemID) <> "" And dtDtl.Rows.Count < 1 Then
            '    Response.Redirect("SmplAddEntry.aspx?OptionID=" & strOptionID & "&Mode=1&pRowID=&ItemID=" & strItemID & "")
            'End If

            ButtDisable.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to DISABLE the selected Quality Defects(s)?')")
            ButtEnable.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to ENABLE the selected Quality Defects(s)?')")
            ButtRemove.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to DELETE the selected Quality Defects(s)?')")
            Me.Title = "Quality Defects"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            If intTotalPages > 0 Then
                PageNo.Text = (intSelectedPage + 1) & " Of " & intTotalPages
            Else
                PageNo.Text = ""
            End If
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#Region " Fill Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch As String

            strSearch = Trim(txtSearch.Value)

            strQry = "Select QD.pRowID, IsNull(GenMSt.MainDescr,'') As ProdDescr, " & _
                 " IsNull(Asso.DisplayName,'[Any Customer]') As DisplayName, " & _
                 " QD.recDirty, QD.recEnable " & _
                 " From QualityDefectHdr QD " & _
                 " Left outer join GenMst GenMst On GenMst.pGenRowID= QD.ProdID " & _
                 " Left outer join AssoHeader Asso On Asso.pRowID= QD.CustID And Asso.AssociateTypeID = '01' " & _
                 " Where 1 = 1 "
            If strProcRange <> "" Then strQry &= " And " & strProcRange

            If CommonFxn.User.ContactType = 1 Then
                strQry &= " And (QD.CustID is null or ISNULL(QD.CustID,'') = '" & CommonFxn.User.ContactID & "') "
            ElseIf CommonFxn.User.ContactType = 2 Then
                strQry &= " And (QD.CustID is null) "
            End If

            If strSearch <> "" Then
                strQry &= " And (GenMSt.MainDescr like '%" & Replace(strSearch, "'", "''") & "%' " & _
                          " or Asso.DisplayName like '%" & Replace(strSearch, "'", "''") & "%') "
            End If
            strQry = strQry & " Order by ProdDescr, DisplayName "

            Dataset = CommonFxn.GetData(strQry)
            FillDetail = Dataset.Tables(0)
            ' ---Ashish [4-Jan=2007] To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

        End Function
#End Region

#Region " Page Combo "

        Private Sub btnPageNext_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub
        Private Sub btnPageBack_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
            DelEnableDisable(0)
            DtQuality = FillDetail()

        End Sub
        Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
            DelEnableDisable(1)
            DtQuality = FillDetail()
        End Sub
        Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
            Dim StrQry, arrCheck(), arrChk() As String
            Dim intLoop, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkRemAdd")
            If IsNothing(arrCheck) Then Exit Sub
            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                If intCanDelete >= 0 Then
                    StrQry = "Update QualityDefectHdr set recEnable = " & intRecEnable & " " & _
                            " where pRowID = '" & arrChk(0) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, IIf(intRecEnable = 0, "Disabled", "Enabled"), "TnAMasterRoute")
                End If

                If intCanDelete >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
        End Sub
        Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
            Dim StrQry, arrCheck(), arrChk() As String
            Dim intLoop As Int16, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkRemAdd")
            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = IIf(CommonFxn.CheckForeignKey("QUALITYDEFECTHDR", strQDRowID, arrChk(0)), -1, 0)

                If intCanDelete < 0 Then
                    SetRemoveStatus(0, arrChk(1))
                Else
                    intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                    If intCanDelete >= 0 Then
                        StrQry = "Delete From QualityDefectDtl Where QDHdrID = '" & Trim(arrChk(0)) & "'"
                        intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "QualityDefectDtl")
                        StrQry = "Delete From QualityDefectHdr where pRowID = '" & arrChk(0) & "'"
                        intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "QualityDefectHdr")
                    End If
                    If intCanDelete >= 0 Then
                        SetRemoveStatus(1, arrChk(1))
                        CommonFxn.ExecuteQuery("Commit Tran")
                    Else
                        SetRemoveStatus(0, arrChk(1))
                        CommonFxn.ExecuteQuery("Rollback Tran")
                    End If
                End If
            Next
            DtQuality = FillDetail()
        End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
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
            sbScript.Append(" InitJS('QUALITYDEFTYPENAVV1', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
