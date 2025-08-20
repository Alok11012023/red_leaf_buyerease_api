Namespace BuyerEaseBH

    Partial Class MandatoryEnclNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon


        Protected WithEvents btnRemove As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnEnable As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnDisable As System.Web.UI.HtmlControls.HtmlInputButton

        Public Dataset As New DataSet
        Dim dsTemp As New DataSet
        Public dtEnclosure As New DataTable

        Public strOptionID, strContextID, strContextString, strContextType, _
        strRemoveStatus, strUserName, strUserID As String
        Public intDtFormat, intPageSize, intParentID, intMode, intIsMandatory As Integer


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
            Dim strParam, arrParam() As String
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strContextID = Trim(Request("ContextID"))
            strContextType = Request("ContextType")
            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))
            intParentID = Val(Request("ParentID"))
            strParam = Trim(Request("Param"))
            intMode = Request("Mode")
            intIsMandatory = Val(Request("IsMandatory"))
            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(2)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            strUserName = CommonFxn.User.Name
            strUserID = CommonFxn.User.ID

            btnUpdate.Attributes.Add("onclick", "return onSubmit()")

            If strContextID = "" Then Response.Redirect(CommonFxn.GErrorPage)
            FillData()

            Me.Title = "Mandatory Enclosure(s) " & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))
        End Sub
        Private Sub FillData()
            Dim strSql As String
            strSql = " Select ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, " & _
                " ISNULL(sys.SubDescr,'') as EnclFileType, ISNULL(E.ImageName,'') As ImageName, " & _
                " ISNULL(E.ImageExtn,'') As ImageExtn, ISNULL(E.Title,'') As Title, " & _
                " E.recAddDt as UploadDt, FileDate, ISNULL(E.Approve,0) as Approve, ApproveDate, " & _
                " ISNULL(UM.UserName,'') as ApprovedBy, 0 as RemoveFlag, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon, " & _
                " ISNULL(E.ImagePathID,'') As ImagePathID " & _
                " from Enclosures E " & _
                " Left Join sysData22 sys on sys.GenID ='11' and sys.MainID = E.ContextType " & _
                "       And sys.SubID = E.EnclType " & _
                " Left Join UserMaster UM on UM.pUserID = E.ApprovedBy " & _
                " Where E.ContextID = '" & strContextID & "' and E.ContextType='" & strContextType & "' " & _
                " And IsMandatory = 1"

            Dataset = CommonFxn.GetData(strSql)
            dtEnclosure = Dataset.Tables(0)
            btnUpdate.Visible = dtEnclosure.Rows.Count > 0
        End Sub
#End Region

        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim drEncl() As DataRow
            Dim arrRow(), arrEncl(), strObjVal, Qry, strFilePath As String
            Dim i, intCount, intDeleteEncl As Integer

            '---Save Mandatory Enclousers-----------------------------------------------------
            If Request("hdEnclValues") = "" Then Exit Sub
            arrRow = Split(Request("hdEnclValues"), "~")

            If Not IsNothing(arrRow) Then
                For intCount = 0 To arrRow.Length - 1
                    arrEncl = Split(arrRow(intCount), "|")
                    If arrEncl.Length < 5 Then ReDim Preserve arrRow(6)
                    'If Trim(arrEncl(0)) <> "" Then
                    drEncl = dtEnclosure.Select("pRowID='" & Trim(arrEncl(0)) & "'")
                    'End If
                    If drEncl.Length > 0 Then
                        drEncl(0).Item("Approve") = Val(arrEncl(4))

                        strObjVal = CommonFxn.DateCheck.GetNearestDate(arrEncl(1), intDtFormat)
                        If Not IsDBNull(drEncl(0).Item("ApproveDate")) And strObjVal = "Null" Then
                            drEncl(0).Item("ApproveDate") = DBNull.Value
                        ElseIf IsDBNull(drEncl(0).Item("ApproveDate")) And strObjVal <> "Null" Then
                            drEncl(0).Item("ApproveDate") = strObjVal
                        ElseIf Not IsDBNull(drEncl(0).Item("ApproveDate")) And strObjVal <> "Null" Then
                            If drEncl(0).Item("ApproveDate") <> strObjVal Then
                                drEncl(0).Item("ApproveDate") = strObjVal
                            End If
                        End If
                        'drEncl(0).Item("ApproveDate") = CommonFxn.DateCheck.GetNearestDate(arrEncl(1), intDtFormat)
                        drEncl(0).Item("ApprovedBy") = arrEncl(3)
                        drEncl(0).Item("RemoveFlag") = Val(arrEncl(5))
                    End If
                Next

            End If


            ' === Save Mandatory Enclosuers ========================================================================
            For i = 0 To dtEnclosure.Rows.Count - 1
                intDeleteEncl = CommonFxn.ExecuteQuery("Begin Tran")
                If intDeleteEncl < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                End If

                If intDeleteEncl >= 0 And dtEnclosure.Rows(i).Item("RemoveFlag") = 0 Then
                    Qry = "Update Enclosures Set Approve = " & Val(dtEnclosure.Rows(i).Item("Approve")) & ", " & _
                          " ApproveDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEnclosure.Rows(i).Item("ApproveDate"), intDtFormat), intDtFormat) & ", " & _
                          " ApprovedBy = '" & dtEnclosure.Rows(i).Item("ApprovedBy") & "' " & _
                          " Where pRowID = '" & dtEnclosure.Rows(i).Item("pRowID") & "'"
                    intDeleteEncl = CommonFxn.ExecuteQuery(Qry, dtEnclosure.Rows(i).Item("pRowID"), "Updation of Mandaroty Enclosures Information")
                    If intDeleteEncl < 0 Then
                        strRemoveStatus &= "0`Not Approved - " & dtEnclosure.Rows(i).Item("Title") & "|"
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    Else
                        CommonFxn.ExecuteQuery("Commit Tran")
                    End If

                ElseIf intDeleteEncl >= 0 And dtEnclosure.Rows(i).Item("RemoveFlag") = 1 Then

                    intDeleteEncl = IIf(CommonFxn.CheckForeignKey("Enclosures", strContextID, dtEnclosure.Rows(i).Item("pRowID")), -1, 0)

                    ' Remove Enclosuers
                    If intDeleteEncl >= 0 Then
                        Qry = " Delete from Enclosures where pRowID = '" & dtEnclosure.Rows(i).Item("pRowID") & "' and ContextType='" & strContextType & "' And IsMandatory = 1"
                        intDeleteEncl = CommonFxn.ExecuteQuery(Qry, dtEnclosure.Rows(i).Item("pRowID"), "Deletion", "Enclosures")
                    End If

                    If intDeleteEncl < 0 Then
                        strRemoveStatus &= "0`" & dtEnclosure.Rows(i).Item("Title") & "|"
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    Else
                        CommonFxn.ExecuteQuery("Commit Tran")
                        strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\" & Trim(dtEnclosure.Rows(i).Item("ImageName"))
                        IO.File.Delete(strFilePath)
                    End If
                End If
            Next
            ' ===========================================================================================================
            FillData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")


            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MANDATORYENCLNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace
