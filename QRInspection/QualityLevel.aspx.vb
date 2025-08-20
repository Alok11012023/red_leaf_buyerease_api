Namespace BuyerEaseBH

    Partial Class QualityLevel
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtDtl As DataTable

        Public strpRowID, strOptionID, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess As Integer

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

            If Trim(Request("hdQLRowID")) <> "" Then strpRowID = Trim(Request("hdQLRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return ValidateQualityLevel()")
            Me.Title = "Quality Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim drStyle As DataRow

            ' -- Load Quality Level Header ---------------------------------- 
            strQry = "Select QL.pRowID, QL.QualityLevel As QualityLevel, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QL.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QL.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, QL.recDirty, QL.recEnable " & _
                " From QualityLevel QL " & _
                " Left outer join UserMaster um On um.pUserID = QL.recUser " & _
                " Where QL.pRowID = '" & strpRowID & "' "
            ' ---------------------------------------------------------------
            ' -- Load Allowed Defects ---------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select GenMst.MainDescr, GenMst.pGenRowID As SampleCode, ISNULL(GenMst.NumVal1,0) As SampleSize, " & _
                " ISNULL(QLD.Accepted,0) As Accepted, ISNULL(QLD.pRowID,'') As pRowID, QLD.recDirty " & _
                " From GenMst  " & _
                " Left Join QualityLevelDtl QLD on QLD.SampleCode = GenMSt.pgenRowID And QLD.QlHdrID = '" & strpRowID & "' " & _
                " Where GenMst.GenID ='320' and GenMst.recEnable = 1 " & _
                " Order by GenMst.MainDescr "
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDtl = ds.Tables(1)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("QualityLevel") = ""
                drStyle("recDt") = Now.Date
                drStyle("recAddDt") = Now.Date
                drStyle("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drStyle)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            btnUpdate.Visible = intMode <> 0
            ' ===========================================================================================================

            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strNewRowID, strOldRowID As String
            Dim blnHdrDirty, blnDtlDirty As Boolean
            Dim i As Integer

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetQLHeader()
            blnDtlDirty = GetQualityDetails()
            ' ------------------------------------------------------------

            ' -- Server Side Validations --------------------------------
            strQry = " Select pRowID From QualityLevel " & _
                     " Where pRowID <> '" & strpRowID & "' " & _
                         "And QualityLevel = '" & Replace(dtHdr.Rows(0).Item("QualityLevel"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate QualityLevel Description!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If blnHdrDirty Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("QualityLevel")
                    'Inserting the Data
                    strQry = "Insert into QualityLevel (pRowID, LocID, QualityLevel, " & _
                        " recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("QualityLevel")), "'", "''") & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of Quality Level", "QualityLevel") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Quality Level rHeader ecord!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update QualityLevel " & _
                        " Set QualityLevel = '" & Replace(Trim(dtHdr.Rows(0).Item("QualityLevel")), "'", "''") & "', " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Quality Level", "QualityLevel") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Quality Level Header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------

            If blnDtlDirty Then
                For i = 0 To dtDtl.Rows.Count - 1
                    strQry = "Select pRowID From QualityLevelDtl " & _
                        " Where QlHdrID = '" & strpRowID & "' " & _
                        " And SampleCode = '" & dtDtl.Rows(i).Item("SampleCode") & "' "
                    ds = CommonFxn.GetData(strQry)

                    If ds.Tables(0).Rows.Count < 1 Then
                        If dtDtl.Rows(i).Item("Accepted") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("QualityLevelDtl")
                            strQry = "Insert into QualityLevelDtl (pRowID, LocID, QlHdrID, SampleCode, Accepted, " & _
                                " recEnable, recDirty, recUser ) " & _
                                " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "',  " & _
                                " '" & dtDtl.Rows(i).Item("SampleCode") & "', " & _
                                " " & dtDtl.Rows(i).Item("Accepted") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "') "
                            If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "QualityLevelDtl") < 0 Then
                                ErrorCode2Msg("Could not insert the Quality Level Dtl")
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                Exit Sub
                            End If
                        End If
                    Else
                        strOldRowID = ds.Tables(0).Rows(0).Item("pRowID")
                        If dtDtl.Rows(i).Item("Accepted") > 0 Then
                            strQry = " Update QualityLevelDtl Set" & _
                                " SampleCode = '" & dtDtl.Rows(i).Item("SampleCode") & "', " & _
                                " Accepted = " & dtDtl.Rows(i).Item("Accepted") & ", " & _
                                " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                                " recDt = getDate() " & _
                                " Where pRowID = '" & strOldRowID & "' "
                            If CommonFxn.ExecuteQuery(strQry, strOldRowID, "Updation", "QualityLevelDtl") < 0 Then
                                ErrorCode2Msg("Could not update the QualityLevelDtl")
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                Exit Sub
                            End If
                        Else
                            strQry = " Delete QualityLevelDtl Where pRowID = '" & strOldRowID & "' "
                            If CommonFxn.ExecuteQuery(strQry, strOldRowID, "Updation", "QualityLevelDtl") < 0 Then
                                ErrorCode2Msg("Could not update the QualityLevelDtl")
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg()
            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Data "
        Private Function GetQLHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("QualityLevel", Trim(Request("txtQLevel")), blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetQualityDetails() As Boolean
            Dim intLoop As Integer
            Dim arrSampleCode(), arrAcceptedDefects() As String
            Dim dr(), Ndr As DataRow
            Dim blnDtlDirty As Boolean

            arrSampleCode = Request.Form.GetValues("hdSampleCode")
            arrAcceptedDefects = Request.Form.GetValues("txtAccepted")
            If IsNothing(arrSampleCode) Then Exit Function
            If arrAcceptedDefects.Length < arrSampleCode.Length Then ReDim Preserve arrAcceptedDefects(arrSampleCode.Length - 1)

            For intLoop = 0 To arrSampleCode.Length - 1
                dr = dtDtl.Select("SampleCode = '" & Trim(arrSampleCode(intLoop)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtDtl.NewRow()
                    Ndr("pRowID") = ""
                    Ndr("SampleCode") = Trim(arrSampleCode(intLoop))
                    Ndr("Accepted") = Val(arrAcceptedDefects(intLoop))
                    Ndr("recDirty") = 1
                    dtDtl.Rows.Add(Ndr)
                    blnDtlDirty = True
                Else
                    dr(0).Item("SampleCode") = Trim(arrSampleCode(intLoop))
                    dr(0).Item("Accepted") = Val(arrAcceptedDefects(intLoop))
                    dr(0).Item("recDirty") = 1
                    blnDtlDirty = True
                End If
            Next
            Return blnDtlDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(dtHdr.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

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
            sbScript.Append(" InitJS('QUALITYLEVEL', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
