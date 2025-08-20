Namespace BuyerEaseBH

    Partial Class QualityDefType
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtDtl, dtFormConfig As DataTable
        Public drDefect() As DataRow

        Public strpRowID, strOptionID, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess, intQualityDefectCount As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(QualityDefType))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            intQualityDefectCount = 4
            If Trim(Request("hdQDRowID")) <> "" Then strpRowID = Trim(Request("hdQDRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return Save()")
            btnCopy.Attributes.Add("onclick", "return Save()")
            Me.Title = "Quality Defect"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("QUALITYDEFECT")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim drStyle As DataRow

            ' -- Load Quality Defects Header -------------------------------- 
            strQry = "Select QD.pRowID, QD.ProdID, ISNull(QD.CustID,'') As CustID, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QD.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QD.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, QD.recDirty, QD.recEnable " & _
                " From QualityDefectHdr QD " & _
                " Left outer join UserMaster um On um.pUserID = QD.recUser " & _
                " Where QD.pRowID = '" & strpRowID & "'"
            ' -- Load Quality Defects Details ------------------------------- 
            strQry &= "         " & Chr(253) & "            " & _
                " Select QDD.pRowID, IsNulL(QDD.DefectType,'') As DefectType, " & _
                " ISNull(QDD.DefectDescr,'') As DefectDescr, 0 As RemoveFlag, 0 As DirtyFlag " & _
                " From QualityDefectDtl QDD " & _
                " Where QDD.QDHdrID = '" & strpRowID & "' " & _
                " Order by DefectType, pRowID "
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDtl = ds.Tables(1)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("ProdID") = ""
                drStyle("CustID") = ""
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

            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboProduct, "035", "", "numVal1 < 1")
                FrontObject.FillAssociate(cboCustomer, "01", "[Any Customer]")

                FrontObject.FindDropDown(cboProduct, dtHdr.Rows(0).Item("ProdID"))
                FrontObject.FindDropDown(cboCustomer, dtHdr.Rows(0).Item("CustID"))
            End If
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            ' ===========================================================================================================

            btnUpdate.Visible = intMode <> 0
            btnCopy.Visible = intMode > 1
            cboProduct.Enabled = intMode <> 0 And cboProduct.Items.Count > 1
            cboCustomer.Enabled = intMode <> 0 And cboCustomer.Items.Count > 1

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayDefects()
            Dim intLoop As Integer
            Dim strDefectTypeID, strDefectTypeDescr As String
            Dim intExShowNoShow As FrontCommon.FormContentShow

            For intLoop = 1 To intQualityDefectCount
                strDefectTypeID = Format(intLoop, "00")
                strDefectTypeDescr = IIf(intLoop = 1, "Critical Defect(s)", IIf(intLoop = 2, "Major Defect(s)", IIf(intLoop = 3, "Minor Defect(s)", IIf(intLoop = 4, "Measuerment", "Observation " & (intLoop - 4)))))
                drDefect = dtDtl.Select("DefectType = '" & strDefectTypeID & "'")


                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Defect" & strDefectTypeID & "")

                Response.Write("<table name='exHdrDefect" & strDefectTypeID & "' id='exHdrDefect" & strDefectTypeID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                    & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr class='silver' height='24'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Defect" & strDefectTypeID & "" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgDefect" & strDefectTypeID & "' id='exImgDefect" & strDefectTypeID & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
                Response.Write("&nbsp;<a id='Defect" & strDefectTypeID & "' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Defect" & strDefectTypeID & "" & Chr(34) & ")'>")
                Response.Write("" & strDefectTypeDescr & "")
                If drDefect.Length > 0 Then Response.Write(" [" & Format(drDefect.Length, "##,##0") & "]")
                Response.Write("</a>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>&nbsp;</td>")
                Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
                Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Defect" & strDefectTypeID & "" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                    " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id='exDefect" & strDefectTypeID & "' name='exDefect" & strDefectTypeID & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
                Response.Write("<table class='MultiListDefect' id='tblDefect" & strDefectTypeID & "' name='tblDefect" & strDefectTypeID & "' onload='LoadDetails" & strDefectTypeID & "()' cellspacing='0' cellpadding='1' width='100%' border='1' borderColor='silver'>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                Response.Write("</table>")
                Response.Write("</td></tr>")
            Next
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry, strNewRowID As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetQualityDefectHeader()
            blnDtlDirty = GetQualityDefectDetails()
            ' ------------------------------------------------------------

            ' -- Server side Validations --------------------------------
            strQry = " Select pRowID From QualityDefectHdr " & _
                " Where pRowID <> '" & strpRowID & "' " & _
                " And ProdID " & IIf(Trim(dtHdr.Rows(0).Item("ProdID")) = "", " is null ", " = '" & Trim(dtHdr.Rows(0).Item("ProdID")) & "'") & " " & _
                " And CustID " & IIf(Trim(dtHdr.Rows(0).Item("CustID")) = "", " is null ", " = '" & Trim(dtHdr.Rows(0).Item("CustID")) & "'") & " "
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate - Quality Defects are already defined for the Product and Customer!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If blnHdrDirty Or intMode = 1 Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("QualityDefectHdr")
                    'Inserting the Data
                    strQry = "Insert into QualityDefectHdr (pRowID, LocID, ProdID,  CustID, " & _
                        " recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ProdID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ProdID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("CustID")) & "'") & ", " & _
                        " 1,1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of QualityDefectHdr", "QualityDefectHdr") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert QualityDefect record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update QualityDefectHdr Set " & _
                        " ProdID = " & IIf(Trim(dtHdr.Rows(0).Item("ProdID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ProdID")) & "'") & ", " & _
                        " CustID = " & IIf(Trim(dtHdr.Rows(0).Item("CustID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("CustID")) & "'") & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of QualityDefectHdr", "QualityDefectHdr") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update QualityDefect record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------

            ' ==Save QD Dtl=============================================================================================
            If blnDtlDirty Or intMode = 1 Then
                For i = 0 To dtDtl.Rows.Count - 1
                    If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                        If Trim(dtDtl.Rows(i).Item("DefectDescr")) <> "" And Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then ' Insert
                            strNewRowID = CommonFxn.GenerateNewID("QualityDefectDtl")
                            strQry = "Insert into QualityDefectDtl " & _
                                " (pRowID, LocID, QdHdrID, DefectDescr, DefectType, recDirty, recEnable, recUser) " & _
                                " Values ('" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', " & _
                                " '" & Replace(Trim(dtDtl.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                                " '" & Trim(dtDtl.Rows(i).Item("DefectType")) & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "QualityDefectDtl") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not insert the Quality Defect Details Record!")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Trim(dtDtl.Rows(i).Item("DefectDescr")) <> "" And Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then ' Update
                            strQry = "Update QualityDefectDtl Set " & _
                                " DefectDescr = '" & Replace(Trim(dtDtl.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                                " DefectType = '" & Trim(dtDtl.Rows(i).Item("DefectType")) & "' " & _
                                " Where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Updation of QualityDefectDtl", "QualityDefectDtl") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Update the Quality Defect Details record!")
                                Exit Sub
                            End If
                        Else                                                                                                ' Delete
                            strQry = " Delete from QualityDefectDtl where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Deletion", "QualityDefectDtl") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Remove the Quality Defect Details record!")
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
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim strSrcRowID As String, strOrginalMode As Int16
            strSrcRowID = strpRowID : strOrginalMode = intMode
            strpRowID = "" : intMode = 1
            btnUpdate_ServerClick(sender, e)
            If lblErrorMsg.Visible Then strpRowID = strSrcRowID : intMode = strOrginalMode
        End Sub

#Region " Get Data "
        Private Function GetQualityDefectHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("ProdID", cboProduct.SelectedItem.Value, blnDirty)
            blnDirty = GetOneValuesToOneField("CustID", cboCustomer.SelectedItem.Value, blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetQualityDefectDetails() As Boolean
            Dim intLoop As Integer
            Dim arrType(), arrRow() As String
            Dim drUserDetail(), drUserNew As DataRow

            If Trim(Request("hdSaveDetail")) = "" Then Return False

            arrType = Split(Request("hdSaveDetail"), "~")
            If IsNothing(arrType) Then Return False

            For intLoop = 0 To arrType.Length - 1
                arrRow = Split(arrType(intLoop), "|")
                If arrRow.Length < 4 Then ReDim Preserve arrRow(3)

                drUserDetail = dtDtl.Select("DefectType='" & Trim(arrRow(0)) & "' And pRowID='" & Trim(arrRow(1)) & "' ")

                If drUserDetail.Length < 1 Then
                    drUserNew = dtDtl.NewRow()
                    drUserNew.Item("pRowID") = ""
                    drUserNew.Item("DefectType") = Trim(arrRow(0))
                    drUserNew.Item("DefectDescr") = Trim(arrRow(2))
                    drUserNew.Item("RemoveFlag") = Val(arrRow(3))
                    drUserNew.Item("DirtyFlag") = 1
                    dtDtl.Rows.Add(drUserNew)
                    GetQualityDefectDetails = True
                Else
                    If drUserDetail(0).Item("DefectDescr") <> Trim(arrRow(2)) _
                            Or drUserDetail(0).Item("RemoveFlag") <> Val(arrRow(3)) Then
                        drUserDetail(0).Item("DefectDescr") = Trim(arrRow(2))
                        drUserDetail(0).Item("RemoveFlag") = Val(arrRow(3))
                        drUserDetail(0).Item("DirtyFlag") = 1
                        GetQualityDefectDetails = True
                    End If
                End If
            Next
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

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QualityDefType,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('QUALITYDEFTYPE', QualityDefType, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
