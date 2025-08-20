Namespace BuyerEaseBH

    Partial Class InspectionLevel
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtDtl As DataTable

        Public strOptionID, strpRowID, strAuditLog, strSampleCombo As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionLevel))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            If Trim(Request("hdILRowID")) <> "" Then strpRowID = Trim(Request("hdILRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")

            Me.Title = "Inspection Level"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim intLoop As Integer
            Dim strQry As String
            Dim drStyle As DataRow

            ' -- Load Inspection Level Header ------------------------------- 
            strQry = "Select IH.pRowID, IH.InspDescr As InspDescr, IH.InspAbbrv, IH.IsDefault, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",IH.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",IH.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, IH.recDirty, IH.recEnable " & _
                " From InsplvlHdr IH" & _
                " Left outer join UserMaster um On um.pUserID = IH.recUser " & _
                " Where IH.pRowID = '" & strpRowID & "'"
            ' ---------------------------------------------------------------
            ' -- Load Batch Size Sample Size Code ---------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select ID.pRowID, ID.SignDescr, ID.BatchSize, ID.SampleCode, " & _
                " ID.recDirty, ID.recEnable, 0 As RemoveFlag " & _
                " From InsplvlDtl ID " & _
                " Where ID.InspHdrID = '" & strpRowID & "' " & _
                " Order By ID.SignDescr, ID.BatchSize "
            ' ---------------------------------------------------------------
            ' -- Sample Size List -------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select pGenRowID As SampleSizeID, " & _
                " SampleSizeDescr = MainDescr + Case When NumVal1 > 0 Then ' (' + LTRIM(RTRIM(Str(NumVal1))) +')' Else '' End " & _
                " From GenMst " & _
                " Where GenID = '320' " & _
                " Order by MainDescr "
            ' ---------------------------------------------------------------
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDtl = ds.Tables(1)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("InspDescr") = ""
                drStyle("InspAbbrv") = ""
                drStyle("IsDefault") = 0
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

            ' --- Make Sample Size Combo String ----------------------------
            strSampleCombo = ""
            For intLoop = 0 To ds.Tables(2).Rows.Count - 1
                strSampleCombo &= IIf(Trim(strSampleCombo) = "", "", "|") _
                    & Trim(ds.Tables(2).Rows(intLoop).Item("SampleSizeDescr")) & "~" _
                    & Trim(ds.Tables(2).Rows(intLoop).Item("SampleSizeID"))
            Next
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
            Dim i As Integer
            Dim strQry, strNewRowID As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetInspectionHdr()
            blnDtlDirty = GetInspectionDtl()
            ' ------------------------------------------------------------

            '' -- Server side validations --------------------------------
            strQry = " Select pRowID From InsplvlHdr " & _
                     " Where pRowID <> '" & strpRowID & "' " & _
                     "      And InspDescr = '" & Replace(dtHdr.Rows(0).Item("InspDescr"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate Inspection Description!")
                Exit Sub
            End If
            '' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If blnHdrDirty Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("InsplvlHdr")
                    'Inserting the Data
                    strQry = "INSERT INTO InsplvlHdr (pRowID, LocID, InspDescr, InspAbbrv, " & _
                        " IsDefault, recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("InspDescr")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("InspAbbrv")), "'", "''") & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("IsDefault")) & ", " & _
                        " 1,1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of InsplvlHdr", "InsplvlHdr") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert InsplvlHdr record!")
                        Exit Sub
                    End If
                Else
                    strQry = "UPDATE InsplvlHdr SET " & _
                        " InspDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("InspDescr")), "'", "''") & "', " & _
                        " InspAbbrv = '" & Replace(Trim(dtHdr.Rows(0).Item("InspAbbrv")), "'", "''") & "', " & _
                        " IsDefault = " & Val(dtHdr.Rows(0).Item("IsDefault")) & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of InsplvlHdr", "InsplvlHdr") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Inspection Level Header record!")
                        Exit Sub
                    End If
                End If

                If Trim(strpRowID) <> "" AndAlso Val(dtHdr.Rows(0).Item("IsDefault")) > 0 Then
                    strQry = "UPDATE InsplvlHdr SET IsDefault = (CASE WHEN pRowID = '" & Trim(strpRowID) & "' THEN 1 ELSE 0 END) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not set Default Inspection Level Header record.")
                        Exit Sub
                    End If
                End If
            End If

            If blnDtlDirty Then
                For i = 0 To dtDtl.Rows.Count - 1
                    If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                        If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("InspLvlDtl")
                            strQry = "Insert into InspLvlDtl " & _
                                " (pRowID, LocID, InspHdrID, SignDescr, BatchSize, SampleCode, " & _
                                " recEnable, recDirty, recAddUser, recUser) " & _
                                " Values ('" & Trim(strNewRowID) & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strpRowID) & "', " & _
                                " '" & Trim(dtDtl.Rows(i).Item("SignDescr")) & "', " & _
                                " " & Val(dtDtl.Rows(i).Item("BatchSize")) & ", " & _
                                " '" & Trim(dtDtl.Rows(i).Item("SampleCode")) & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "InspLvlDtl") < 0 Then
                                strNewRowID = ""
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not insert the Inspection Level Details!")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then
                            strQry = "Update InspLvlDtl Set " & _
                                " SignDescr = '" & Trim(dtDtl.Rows(i).Item("SignDescr")) & "', " & _
                                " BatchSize = " & Val(dtDtl.Rows(i).Item("BatchSize")) & ", " & _
                                " SampleCode = '" & Trim(dtDtl.Rows(i).Item("SampleCode")) & "', " & _
                                " recDt = getdate() " & _
                                " Where pRowID='" & dtDtl.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Updation", "InspLvlDtl") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Update the Inspection Level Details!")
                                Exit Sub
                            End If
                        Else
                            strQry = "Delete InspLvlDtl " & _
                                " Where pRowID='" & dtDtl.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Deletion", "InspLvlDtl") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Remove the Inspection Level Details!")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If
            ' ------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")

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
        Private Function GetInspectionHdr() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = CommonFxn.GetOneValuesToOneField(dtHdr.Rows(0), "InspDescr", Trim(Request("txtInspLevel")), blnDirty)
            blnDirty = CommonFxn.GetOneValuesToOneField(dtHdr.Rows(0), "InspAbbrv", Trim(Request("txtinspAbbrv")), blnDirty)
            blnDirty = CommonFxn.GetOneValuesToOneField(dtHdr.Rows(0), "IsDefault", Val(Request("chkIsDefault")), blnDirty, "N")
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function

        Private Function GetInspectionDtl() As Boolean
            Dim intLoop, intBatch As Integer
            Dim strSign, arrRowVal(), arrVal() As String
            Dim drDtl(), drNewRow As DataRow

            If Trim(Request("hdCriteriaDetail")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdCriteriaDetail")), "~")
            If IsNothing(arrRowVal) Then Return False

            intBatch = 0 : strSign = "<="
            For intLoop = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intLoop), "|")
                If arrVal.Length < 5 Then ReDim Preserve arrRowVal(4)
                drDtl = dtDtl.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                strSign = IIf(intLoop < arrRowVal.Length - 1, "<=", ">")
                intBatch = IIf(intLoop < arrRowVal.Length - 1, Val(arrVal(2)), intBatch)
                If drDtl.Length < 1 Then
                    drNewRow = dtDtl.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("SignDescr") = strSign
                    drNewRow.Item("BatchSize") = intBatch
                    drNewRow.Item("SampleCode") = Trim(arrVal(3))
                    drNewRow.Item("RemoveFlag") = Val(arrVal(4))
                    dtDtl.Rows.Add(drNewRow)
                    GetInspectionDtl = True
                Else
                    drDtl(0).Item("SignDescr") = strSign
                    drDtl(0).Item("BatchSize") = intBatch
                    drDtl(0).Item("SampleCode") = Trim(arrVal(3))
                    drDtl(0).Item("RemoveFlag") = Val(arrVal(4))
                    GetInspectionDtl = True
                End If
            Next
            Return True
        End Function
   
#End Region

#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_InspectionLevel() As String
            Dim p As Integer
            Dim strSomeScript, strBatchSize, strSampleCode, strSignDescr, strPRowID As String
            Dim iRemoveFlag, intCount As Integer

            strSomeScript = "" : strBatchSize = "" : strSampleCode = "" : strSignDescr = "" : strPRowID = ""
            iRemoveFlag = 0
            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionLevelJS", "InspectionLevel.js")
            strSomeScript &= "InspectionLevel_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ",'" & Replace(strSampleCombo, "'", "&#39;") & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Populate Data --------------------------------------------------------------------
            For intCount = 0 To dtDtl.Rows.Count - 1
                strBatchSize = Format(dtDtl.Rows(intCount).Item("BatchSize"), "0")
                strSampleCode = dtDtl.Rows(intCount).Item("SampleCode")
                iRemoveFlag = Val(dtDtl.Rows(intCount).Item("RemoveFlag"))
                strSignDescr = dtDtl.Rows(intCount).Item("SignDescr")
                strPRowID = Trim(dtDtl.Rows(intCount).Item("pRowID"))
                strSomeScript &= "InspectionLevel_addItem('" & strPRowID & "','" & strBatchSize & "', '" & strSampleCode & "', '" & strSignDescr & "'," & iRemoveFlag & ");" & vbNewLine
            Next
            If intCount = 0 Then strSomeScript &= "InspectionLevel_addItem('','', '', '', 0);" & vbNewLine
            strSomeScript &= "InspectionLevel_CheckCriteria();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionLevel_SetIndex(InspectionLevel_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionLevel,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('INSPECTIONLEVEL', InspectionLevel, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(BuildClientSideScript_InspectionLevel())
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oTxt;" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtInspLevel');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Inspection Level.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   if (!InspectionLevel_Save()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   SetParentValueByID('hdILRowID', '', '" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If

            If intSaveSuccess = 7 Then sbScript.Append("   CloseME();" & vbNewLine)

            sbScript.Append("   SetAttributeByID('txtInspLevel', '', 'focus', '');" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(480, 480, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
