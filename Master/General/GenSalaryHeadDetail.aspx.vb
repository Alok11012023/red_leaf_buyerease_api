Namespace BuyerEaseBH

    Partial Class GenSalaryHeadDetail
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsAssoInfo As DataSet
        Public dtHdr, dtActivity, dtFillCbo As DataTable
        Public strProdID, strpRowID, strOptionID, strImageFileName As String
        Public intDtFormat, intMode, intSaveSuccess, isSet As Integer
        Public arr(), strTeamCombo, strAuditLog As String
        Dim blnMatrixDirty, blnItemDirty As Boolean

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not Page.IsPostBack Then
                'LoadCombo()
            End If

            'LoadData()
            btnUpdate.Attributes.Add("onclick", "return ValidateTnA()")
            '  btnCopy.Attributes.Add("onclick", "return ValidateTnA()")
            Me.Title = "Salary Head Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

        '#Region " Load Data "
        '        Private Sub LoadCombo()
        '            Dim intLoop As Integer
        '            Dim strQry, strRounding As String
        '            Dim DataSet As DataSet

        '            strQry = " Select MainID, MainDescr From SysData24 Where GenID = '99' " & _
        '                "             UNION           " & _
        '                " Select '' As MainID, '[None]' As MainDescr  Order By MainID "

        '            DataSet = CommonFxn.GetData(strQry)
        '            dtFillCbo = DataSet.Tables(0)

        '            strRounding = "" : cboSlab.Items.Clear()
        '            For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
        '                FrontObject.Add2DropDown(cboSlab, DataSet.Tables(0).Rows(intLoop).Item(1), DataSet.Tables(0).Rows(intLoop).Item(0))
        '                'strRounding &= Format(DataSet.Tables(0).Rows(intLoop).Item(2), "0") & "|"
        '            Next
        '        End Sub
        '        Public Sub JSComboArray(ByVal dtCbo As DataTable, ByVal strName As String)
        '            Dim iCboLoop As Integer

        '            Response.Write("function " & strName & "Record(id, ds)" & vbNewLine)
        '            Response.Write("{" & vbNewLine)
        '            Response.Write("this.id = id;" & vbNewLine)
        '            Response.Write("this.ds = ds;" & vbNewLine)
        '            Response.Write("}" & vbNewLine)

        '            Response.Write("" & strName & "Array = new Array(")
        '            If Not IsNothing(dtCbo) Then
        '                For iCboLoop = 0 To dtCbo.Rows.Count - 1
        '                    Response.Write("new " & strName & "Record(" & Chr(34) & dtCbo.Rows(iCboLoop).Item(0) & Chr(34) & "," _
        '                        & Chr(34) & Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "&#39;") & Chr(34) & ")" _
        '                        & IIf(iCboLoop <> dtCbo.Rows.Count - 1, ", ", ""))
        '                Next
        '            End If
        '            Response.Write(");" & vbNewLine)
        '        End Sub
        '        Private Function LoadData() As Boolean
        '            Dim intLoop As Int16
        '            Dim strQry As String
        '            Dim drStyle As DataRow

        '            'If Trim(strProdID) = "" Then Return False

        '            ' -- Load Style Header ------------------------------------------- 
        '            strQry = "Select Sh.pRowID, " & _
        '                    " IsNull(Sh.CategoryName, '') As CategoryName, " & _
        '                    " ISNull(sh.RoundingOffID, '') As RoundingOffID, IsNulL(Sys.MainDescr, '') As RoundingDescr, " & _
        '                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recDt) recDt, " & _
        '                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recAddDt) recAddDt, " & _
        '                    " ISNULL(um.UserName,'') As recUserName, Sh.recDirty, Sh.recEnable " & _
        '                    " From SalaryHeadHdr Sh " & _
        '                    " Left outer join SysData24 Sys On Sys.MainID = Sh.RoundingOffID And Sys.GenID = '99'" & _
        '                    " Left outer join UserMaster um On um.pUserID = Sh.recUser " & _
        '                    " Where Sh.pRowID = '" & strpRowID & "'"
        '            ' ----------------------------------------------------------------
        '            ds = CommonFxn.GetData(strQry)
        '            dtHdr = ds.Tables(0)

        '            If dtHdr.Rows.Count < 1 Then
        '                intMode = 1
        '                strpRowID = ""
        '                drStyle = dtHdr.NewRow()
        '                drStyle("pRowID") = ""
        '                drStyle("CategoryName") = ""
        '                drStyle("RoundingOffID") = ""
        '                drStyle("RoundingDescr") = ""
        '                drStyle("recDt") = Now.Date
        '                drStyle("recAddDt") = Now.Date
        '                drStyle("recUserName") = CommonFxn.User.Name
        '                dtHdr.Rows.Add(drStyle)
        '            Else
        '                'intMode = 0
        '                ' Audit Trail
        '                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
        '                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
        '                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
        '                End If
        '                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
        '            End If
        '            ' ===========================================================================================================
        '            If Not Page.IsPostBack Then
        '                FrontObject.FindDropDown(cboSlab, Trim(dtHdr.Rows(0).Item("RoundingOffID")))
        '                cboSlab.Enabled = intMode > 0 And cboSlab.Items.Count > 1
        '            End If

        '            ' ===========================================================================================================

        '            ' == Check User Rights ======================================================================================
        '            Dim blnCanApprove As Boolean
        '            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")  '  Approve

        '            If intMode = 1 Then
        '                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
        '                'ElseIf dtHdr.Rows(0).Item("Status") = 3 Then
        '                '   intMode = 0
        '            Else
        '                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
        '            End If
        '            btnUpdate.Visible = intMode <> 0
        '            ' btnCopy.Visible = intMode <> 0 And Trim(strpRowID) <> ""
        '            'btnApprove.Visible = dtHdr.Rows(0).Item("Status") <> 3 And blnCanApprove
        '            'btnRework.Visible = dtHdr.Rows(0).Item("Status") = 3 And blnCanApprove
        '            ' ===========================================================================================================

        '            Return True
        '        End Function
        '#End Region

        '#Region " Save Data "
        '        'Private Sub BtnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
        '        '    'Dim strQry As String

        '        '    '' ---------------- Update Approve Status Requisition ---------------------------------
        '        '    'If btnApprove.Visible = True Then
        '        '    '    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
        '        '    '        ErrorCode2Msg("DB connectivity failed!")
        '        '    '        Exit Sub
        '        '    '    End If
        '        '    '    strQry = "UPDate TnAMasterRoute " & _
        '        '    '            " Set Status = 3 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
        '        '    '    If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "TnAMasterRoute Status Updation", "Requisition Header") < 0 Then
        '        '    '        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
        '        '    '        ErrorCode2Msg("Could not update Item Master Status!")
        '        '    '        Exit Sub
        '        '    '    End If
        '        '    'End If
        '        '    'CommonFxn.ExecuteQuery("COMMIT TRAN")
        '        '    'intSaveSuccess = 1
        '        '    'LoadData()
        '        '    'CommonFxn.getDatatoConsolidate("IN", strpRowID)
        '        'End Sub
        '        'Private Sub BtnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
        '        '    'Dim strQry As String

        '        '    'If btnRework.Visible = True Then
        '        '    '    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
        '        '    '        ErrorCode2Msg("DB connectivity failed!")
        '        '    '        Exit Sub
        '        '    '    End If
        '        '    '    strQry = "UPDate TnAMasterRoute " & _
        '        '    '        " Set Status = 2 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
        '        '    '    If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "TnAMasterRoute Status Updation", "Requisition Header") < 0 Then
        '        '    '        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
        '        '    '        ErrorCode2Msg("Could not update Item Master Status!")
        '        '    '        Exit Sub
        '        '    '    End If
        '        '    'End If
        '        '    'CommonFxn.ExecuteQuery("COMMIT TRAN")
        '        '    'intSaveSuccess = 1
        '        '    'LoadData()
        '        'End Sub
        '        'TnAInspecRoute
        '        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
        '            Dim strQry, strNewRowID As String
        '            Dim blnHdrDirty, blnDtlDirty As Boolean
        '            Dim i As Integer

        '            ' -- Get Form Values to Datatables --------------------------
        '            blnHdrDirty = GetSalaryHeader()
        '            ' ------------------------------------------------------------

        '            ' -- Server side validations --------------------------------
        '            strQry = " Select pRowID From SalaryHeadHdr " & _
        '                     " Where pRowID <> '" & strpRowID & "' " & _
        '                     "      And CategoryName = '" & Replace(dtHdr.Rows(0).Item("CategoryName"), "'", "''") & "' " & _
        '                     "      And RoundingOffID = '" & cboSlab.SelectedItem.Value & "' "
        '            ds = CommonFxn.GetData(strQry)

        '            If ds.Tables(0).Rows.Count > 0 Then
        '                ErrorCode2Msg("Duplicate Category Description!")
        '                Exit Sub
        '            End If
        '            ' ------------------------------------------------------------

        '            ' == Save DataTable to Database ===========================================================================
        '            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
        '                ErrorCode2Msg("DB connectivity failed!")
        '                Exit Sub
        '            End If

        '            If blnHdrDirty Then         ' Save Header Information
        '                If strpRowID = "" Then
        '                    strpRowID = CommonFxn.GenerateNewID("SalaryHeadHdr")
        '                    'Inserting the Data
        '                    strQry = "Insert into SalaryHeadHdr(pRowID, LocID, CategoryName, RoundingOffID, " & _
        '                        " recDirty, recEnable, recUser) " & _
        '                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
        '                        " '" & Replace(Trim(dtHdr.Rows(0).Item("CategoryName")), "'", "''") & "', " & _
        '                        " '" & cboSlab.SelectedItem.Value & "', " & _
        '                        " 1,1, '" & CommonFxn.User.ID & "')"
        '                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of SalaryHead", "SalaryHeadHdr") < 0 Then
        '                        strpRowID = ""
        '                        CommonFxn.ExecuteQuery("RollBack Tran")
        '                        ErrorCode2Msg("Could not insert SalaryHead record!")
        '                        Exit Sub
        '                    End If
        '                Else
        '                    strQry = "Update SalaryHeadHdr Set CategoryName = '" & Replace(Trim(dtHdr.Rows(0).Item("CategoryName")), "'", "''") & "', " & _
        '                        " RoundingOffID = '" & cboSlab.SelectedItem.Value & "', " & _
        '                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
        '                        " Where pRowID = '" & strpRowID & "'"
        '                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of SalaryHead", "SalaryHeadHdr ") < 0 Then
        '                        CommonFxn.ExecuteQuery("RollBack Tran")
        '                        ErrorCode2Msg("Could not update SalaryHead record!")
        '                        Exit Sub
        '                    End If
        '                End If
        '            End If
        '            ' ------------------------------------------------------------
        '            CommonFxn.ExecuteQuery("COMMIT TRAN")

        '            If Not LoadData() Then
        '                intSaveSuccess = 7
        '            Else
        '                intSaveSuccess = 1
        '            End If
        '        End Sub
        '        'Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
        '        '    '    Dim strSrcRowID As String, strOrginalMode As Int16
        '        '    '   strSrcRowID = strpRowID : strOrginalMode = intMode
        '        '    '  strpRowID = "" : intMode = 1
        '        '    ' btnUpdate_ServerClick(sender, e)
        '        '    'If lblErrorMsg.Visible Then strpRowID = strSrcRowID : intMode = strOrginalMode
        '        'End Sub
        '        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
        '            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
        '            lblErrorMsg.Text = Trim(str0ErrCode)
        '        End Sub
        '#End Region

        '#Region " Get Data "
        '        Private Function GetSalaryHeader() As Boolean
        '            Dim blnDirty As Boolean
        '            ' -- Get Header Information ----------------------------------
        '            blnDirty = GetOneValuesToOneField("CategoryName", Trim(Request("txtCategory")), blnDirty)
        '            blnDirty = GetOneValuesToOneField("RoundingOffID", cboSlab.SelectedItem.Value, blnDirty)
        '            Return blnDirty
        '            ' --------------------------------------------------------------------
        '        End Function
        '        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
        '            If strDataType = "D" Then
        '                Dim strObjVal As String
        '                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
        '                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
        '                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
        '                    Return True
        '                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '                    Return True
        '                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
        '                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '                        Return True
        '                    End If
        '                End If
        '            Else
        '                If Trim(dtHdr.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
        '                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
        '                    Return True
        '                End If
        '            End If
        '            Return blnDirty
        '        End Function
        '#End Region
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
            sbScript.Append(" InitJS('GENSALARYHEADDETAIL', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
