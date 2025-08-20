Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class QualityDefTypeBatchWise
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtDtl, dtFormConfig As DataTable

        Public strpRowID, strOptionID, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess As Integer
        Public Property InspectionStageCheckboxList() As String
            Get
                InspectionStageCheckboxList = Trim(ViewState("InspectionStageCheckboxList"))
            End Get
            Set(ByVal Value As String)
                ViewState("InspectionStageCheckboxList") = Value
            End Set
        End Property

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
            Ajax.Utility.RegisterTypeForAjax(GetType(QualityDefTypeBatchWise))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            If Trim(Request("hdQDRowID")) <> "" Then strpRowID = Trim(Request("hdQDRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()
            ' ----- Load Menu ----------------------------------------
            BuildMenu()
            ' ------------------------------------------------------------------
            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")

            Me.Title = "Quality Defect"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("QUALITYDEFTYPEBATCHWISE")
            BuildClientSideScript()
        End Sub
        Private Sub BuildMenu()
            mnuAdd.DisplayVisible = intMode <> 0
            If Not mnuAdd.DisplayVisible Then Exit Sub
            mnuAdd.Items.Clear()
            ' --- Build Menu ---------------------------------
            'mnuAdd.Width = 2
            Dim c1MenuItem As C1MenuItem
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Add Product", DBNull.Value.ToString)
            mnuAdd.Items.Add(c1MenuItem)
            FrontObject.CreateChildC1MenuItem(c1MenuItem, "015", "Product Category", "javascript:jsOpenHelp('948','hdQualityDefectTypeBatchWise_AddRowDs','hdQualityDefectTypeBatchWise_AddRowID','btnQualityDefectTypeBatchWise_AddRow','',-1,6)")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, "010", "Product Sub-category", "javascript:jsOpenHelp('949','hdQualityDefectTypeBatchWise_AddRowDs','hdQualityDefectTypeBatchWise_AddRowID','btnQualityDefectTypeBatchWise_AddRow','',-1,6)")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, "035", "Product ", "javascript:jsOpenHelp('950','hdQualityDefectTypeBatchWise_AddRowDs','hdQualityDefectTypeBatchWise_AddRowID','btnQualityDefectTypeBatchWise_AddRow','',-1,6)")
            mnuAdd.ClickToOpen = CBool(CommonFxn.User.ScreenType)
            ' -----------------------------------------------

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
            Dim drRow As DataRow

            ' -- Load Quality Defects Header -------------------------------- 
            strQry = "Select DM.pRowID, DM.Code, DM.DefectName, ISNULL(DM.DCLTypeID,'') As DCLTypeID, " & _
                "   DM.InspectionStage, DM.chkCritical, DM.chkMajor, DM.chkMinor, " & _
                "   DateAdd(ss," & CommonFxn.User.TimeDiff & ",DM.recDt) recDt, " & _
                "   DateAdd(ss," & CommonFxn.User.TimeDiff & ",DM.recAddDt) recAddDt, " & _
                "   ISNULL(um.UserName,'') As recUserName,DM.recEnable " & _
                " From DefectMaster DM " & _
                " Left outer join UserMaster um On um.pUserID = DM.recUser " & _
                " Where DM.pRowID = '" & Trim(strpRowID) & "'"
            ' -- Load Quality Defects Details ------------------------------- 
            strQry &= "         " & Chr(253) & "            " & _
                " Select DAM.pRowID as pRowID, DAM.DefectID, " & _
                " ISNULL(DAM.CategoryID,'') As CategoryID, ISNULL(gdCatg.Maindescr,'') as Category, " & _
                " ISNULL(DAM.SubCategoryID,'') As SubCategoryID, ISNULL(gdSubCat.Maindescr,'') as SubCategory, " & _
                " ISNULL(DAM.ProductID,'') As ProductID, ISNULL(gdProd.Maindescr,'') as Product, " & _
                " DAM.RecEnable, 0 As recDirty, 0 as RemoveFlag " & _
                " From DefectApplicableMatrix DAM " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = DAM.ProductID " & _
                " Left Join GenMst gdSubCat on gdSubCat.pGenRowID = DAM.SubCategoryID " & _
                " Left Join GenMst gdCatg on gdCatg.pGenRowID = DAM.CategoryID " & _
                " Where DAM.DefectID = '" & Trim(strpRowID) & "' " & _
                " Order by Category, SubCategory, Product "
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDtl = ds.Tables(1)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drRow = dtHdr.NewRow()
                drRow("pRowID") = ""
                drRow("DefectName") = ""
                drRow("Code") = ""
                drRow("DCLTypeID") = ""
                drRow("InspectionStage") = ""
                drRow("chkCritical") = 0
                drRow("chkMajor") = 0
                drRow("chkMinor") = 0
                drRow("recDt") = Now.Date
                drRow("recAddDt") = Now.Date
                drRow("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drRow)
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
            If Not Page.IsPostBack Then
                InspectionStageCheckboxList = FrontObject.BuildHTMLCheckboxList(FrontObject.GetGenMstDataTable("045", "", "LocID = 'SYS'", "", "pGenRowID"), "InspectionStage", "", True, True)
                FrontObject.FillGenDef(cboDCLType, "500", "", "", "[General]")
                FrontObject.FindDropDown(cboDCLType, dtHdr.Rows(0).Item("DCLTypeID"))
            End If
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                If CommonFxn.User.ContactType > 0 Then
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 3, 0))
                End If
            End If
            ' ===========================================================================================================

            cboDCLType.Visible = intMode > 0 And cboDCLType.Items.Count > 1
            btnUpdate.Visible = intMode <> 0
            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayProductList()

            Dim intExShowNoShow As FrontCommon.FormContentShow
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Applicability")
            '================= Applicability Table =======================================================
            Response.Write("<table name='exHdrApplicability' id='exHdrApplicability' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: hand' " & _
                    " onclick='ShowTree(" & Chr(34) & "Applicability" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgApplicability' id='exImgApplicability' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a id='Applicability' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Applicability" & Chr(34) & ")'>")
            Response.Write("List of Products</a>")
            'Response.Write("<input id='hdDDtl' type='text' name='hdDDtl' style='WIDTH: 0px; HEIGHT: 0px' onfocus='AddItemFromHelp()' />")
            Response.Write("<input id='hdDID' type='hidden' name='hdDID' />")
            Response.Write("</td>")
            'Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            'Response.Write("</td>")
            'Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Applicability" & Chr(34) & ")' " & _
            '    " nowrap align='center' valign='middle' style='cursor: hand' " & _
            '    " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exApplicability' name='exApplicability' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='4' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='QualityDefectTypeBatchWise_Table' name='QualityDefectTypeBatchWise_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='4' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Product Table =======================================================
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry, strNewRowID, strValue As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetQualityDefectHeader()
            blnDtlDirty = GetQualityDefectDetails()
            ' ------------------------------------------------------------

            ' -- Server side Validations --------------------------------
            strQry = " Select pRowID From DefectMaster " & _
                " Where pRowID <> '" & strpRowID & "' " & _
                " And ( DefectName='" & Trim(Replace(dtHdr.Rows(0).Item("DefectName"), "'", "''")) & "'" & _
                "       OR  Code='" & Trim(Replace(dtHdr.Rows(0).Item("Code"), "'", "''")) & "' ) "
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate - Defect Name or Code already defined!")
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
                    strpRowID = CommonFxn.GenerateNewID("DefectMaster")
                    'Inserting the Data
                    strQry = "INSERT INTO DefectMaster (pRowID, LocID, Code, DefectName, DCLTypeID, InspectionStage, " & _
                        "   chkCritical, chkMajor, chkMinor, recEnable, recAdddt, recDt, recAddUser, recUser)" & _
                        " VALUES ( '" & Trim(strpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("Code")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DefectName")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("DCLTypeID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("DCLTypeID")) & "'") & ", " & _
                        " '" & Left(Trim(dtHdr.Rows(0).Item("InspectionStage")), 1000) & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("chkCritical")) & ", " & _
                        " " & Val(dtHdr.Rows(0).Item("chkMajor")) & ", " & _
                        " " & Val(dtHdr.Rows(0).Item("chkMinor")) & ", " & _
                        " 1, getDate(), getDate(), '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of DefectMaster", "DefectMaster") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert QualityDefect record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update DefectMaster Set " & _
                        " Code = '" & Replace(Trim(dtHdr.Rows(0).Item("Code")), "'", "''") & "', " & _
                        " DefectName = '" & Replace(Trim(dtHdr.Rows(0).Item("DefectName")), "'", "''") & "', " & _
                        " DCLTypeID = " & IIf(Trim(dtHdr.Rows(0).Item("DCLTypeID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("DCLTypeID")) & "'") & ", " & _
                        " InspectionStage = '" & Left(Trim(dtHdr.Rows(0).Item("InspectionStage")), 1000) & "', " & _
                        " chkCritical = " & Val(dtHdr.Rows(0).Item("chkCritical")) & ", " & _
                        " chkMajor = " & Val(dtHdr.Rows(0).Item("chkMajor")) & ", " & _
                        " chkMinor = " & Val(dtHdr.Rows(0).Item("chkMinor")) & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(strpRowID) & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of DefectMaster", "DefectMaster") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update QualityDefect record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------

            ' ==Save DM Dtl=============================================================================================
            If blnDtlDirty Then
                For i = 0 To dtDtl.Rows.Count - 1
                    If dtDtl.Rows(i).Item("recDirty") > 0 Then
                        strValue = Trim(dtDtl.Rows(i).Item("Category"))
                        strValue &= IIf(Trim(dtDtl.Rows(i).Item("SubCategory")) <> "", " -> ", "") & Trim(dtDtl.Rows(i).Item("SubCategory"))
                        strValue &= IIf(Trim(dtDtl.Rows(i).Item("Product")) <> "", " -> ", "") & Trim(dtDtl.Rows(i).Item("Product"))

                        If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                            If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then ' Insert
                                strNewRowID = CommonFxn.GenerateNewID("DefectApplicableMatrix")
                                strQry = "Insert into DefectApplicableMatrix (pRowID, LocID, DefectID, " & _
                                    " CategoryID, SubCategoryID, ProductID, recEnable, recAddUser, recUser) " & _
                                    " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & Trim(strpRowID) & "', " & _
                                    " " & IIf(Trim(dtDtl.Rows(i).Item("CategoryID")) = "", "null", "'" & Trim(dtDtl.Rows(i).Item("CategoryID")) & "'") & ", " & _
                                    " " & IIf(Trim(dtDtl.Rows(i).Item("SubCategoryID")) = "", "null", "'" & Trim(dtDtl.Rows(i).Item("SubCategoryID")) & "'") & ", " & _
                                    " " & IIf(Trim(dtDtl.Rows(i).Item("ProductID")) = "", "null", "'" & Trim(dtDtl.Rows(i).Item("ProductID")) & "'") & ", " & _
                                    " " & Val(dtDtl.Rows(i).Item("recEnable")) & ", " & _
                                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not insert the Product " & strValue & "!")
                                    Exit Sub
                                End If
                            End If
                        Else
                            If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then ' Insert
                                strQry = "Update DefectApplicableMatrix Set " & _
                                    " recEnable = " & Val(dtDtl.Rows(i).Item("recEnable")) & ", " & _
                                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                    " Where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not update the Product " & strValue & "!")
                                    Exit Sub
                                End If
                            Else
                                strQry = " Delete from DefectApplicableMatrix where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not delete the Product " & strValue & "!")
                                    Exit Sub
                                End If
                            End If
                        End If
                    End If
                Next
            End If
            ' ------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")

            LoadData()
            intSaveSuccess = 1

        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Data "
        Private Function GetQualityDefectHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("Code", Trim(Request("txtDefectCode")), blnDirty)
            blnDirty = GetOneValuesToOneField("DefectName", Trim(Request("txtDefectName")), blnDirty)
            blnDirty = GetOneValuesToOneField("DCLTypeID", Trim(cboDCLType.SelectedValue), blnDirty)
            blnDirty = GetOneValuesToOneField("InspectionStage", Trim(Request("hdInspectionStage")), blnDirty)
            blnDirty = GetOneValuesToOneField("chkCritical", Val(Request("chkCritical")), blnDirty)
            blnDirty = GetOneValuesToOneField("chkMajor", Val(Request("chkMajor")), blnDirty)
            blnDirty = GetOneValuesToOneField("chkMinor", Val(Request("chkMinor")), blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetQualityDefectDetails() As Boolean
            Dim drDetail(), drNew As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdSaveDetail")) = "" Then Return False

            arrRow = Split(Trim(Request("hdSaveDetail")), "~")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 6 Then ReDim Preserve arrRow(5)
                drDetail = dtDtl.Select("pRowID='" & Trim(arr(0)) & "'")

                If drDetail.Length = 0 Then
                    drNew = dtDtl.NewRow()
                    drNew.Item("pRowID") = ""
                    drNew.Item("Category") = Trim(arr(1))
                    drNew.Item("SubCategory") = Trim(arr(2))
                    drNew.Item("Product") = Trim(arr(3))
                    drNew.Item("CategoryID") = Trim(arr(4))
                    drNew.Item("SubCategoryID") = Trim(arr(5))
                    drNew.Item("ProductID") = Trim(arr(6))
                    drNew.Item("RecEnable") = Val(arr(7))
                    drNew.Item("RemoveFlag") = Val(arr(8))
                    drNew.Item("recDirty") = 1
                    dtDtl.Rows.Add(drNew)
                    GetQualityDefectDetails = True
                Else
                    If drDetail(0).Item("RecEnable") <> Trim(arr(7)) _
                        Or drDetail(0).Item("RemoveFlag") <> Val(arr(8)) Then

                        drDetail(0).Item("recEnable") = Val(arr(7))
                        drDetail(0).Item("RemoveFlag") = Val(arr(8))
                        drDetail(0).Item("recDirty") = 1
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
        Protected Function BuildClientSideScript_QualityDefectTypeBatchWise() As String
            Dim strSomeScript, strPRowID, strCategory, strSubCategory, strProduct, strCategoryID, strSubCategoryID, strProductID As String
            Dim l, iRecEnable, iRemoveFlag As Integer

            strSomeScript = "" : strPRowID = "" : strCategory = "" : strSubCategory = "" : strProduct = "" : strCategoryID = "" : strSubCategoryID = "" : strProductID = ""
            iRecEnable = 0 : iRemoveFlag = 0

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QualityDefectTypeBatchWiseJS", "QualityDefectTypeBatchWise.js")
            strSomeScript &= "QualityDefectTypeBatchWise_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Populate Data --------------------------------------------------------------------
            For l = 0 To dtDtl.Rows.Count - 1
                strPRowID = Trim(dtDtl.Rows(l).Item("pRowID"))
                strCategory = Replace(Trim(dtDtl.Rows(l).Item("Category")), "'", "&#39;")
                strSubCategory = Replace(Trim(dtDtl.Rows(l).Item("SubCategory")), "'", "&#39;")
                strProduct = Replace(Trim(dtDtl.Rows(l).Item("Product")), "'", "&#39;")
                strCategoryID = Trim(dtDtl.Rows(l).Item("CategoryID"))
                strSubCategoryID = Trim(dtDtl.Rows(l).Item("SubCategoryID"))
                strProductID = Trim(dtDtl.Rows(l).Item("ProductID"))
                iRecEnable = Val(dtDtl.Rows(l).Item("recEnable"))
                iRemoveFlag = Val(dtDtl.Rows(l).Item("RemoveFlag"))
                strSomeScript &= "QualityDefectTypeBatchWise_addItem('" & strPRowID & "'," & _
                    " '" & strCategory & "'," & _
                    " '" & strSubCategory & "'," & _
                    " '" & strProduct & "'," & _
                    " '" & strCategoryID & "'," & _
                    " '" & strSubCategoryID & "'," & _
                    " '" & strProductID & "'," & _
                    "  " & iRecEnable & "," & _
                    "  " & iRemoveFlag & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "QualityDefectTypeBatchWise_SetIndex(QualityDefectTypeBatchWise_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QualityDefTypeBatchWise,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('QUALITYDEFTYPEBATCHWISE', 'QualityDefTypeBatchWise', '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(BuildClientSideScript_QualityDefectTypeBatchWise())
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Inspection Stages -----------------------------------------------
            sbScript.Append("function SaveInspectionStages() {" & vbNewLine)
            sbScript.Append("   var oChk, iLen, sVal, iPos, sInspectionStages = '" & Replace(Space(900), " ", "0") & "';" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdInspectionStageLength'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oChk = GetObjectByID('chkInspectionStage_' + i);" & vbNewLine)
            sbScript.Append("       if(oChk == null || !oChk.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       sVal = oChk.value;" & vbNewLine)
            sbScript.Append("       iPos = getInteger(sVal.substring(5,10));" & vbNewLine)
            sbScript.Append("       sInspectionStages = sInspectionStages.substring(0,iPos-1) + '1' + sInspectionStages.substring(iPos);" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   SetValueByID('hdInspectionStage', '', sInspectionStages);" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function LoadInspectionStages() {" & vbNewLine)
            sbScript.Append("   var oChk, sVal, iPos, sInspectionStages;" & vbNewLine)
            sbScript.Append("   sInspectionStages = GetValueByID('hdInspectionStage') + '" & Replace(Space(900), " ", "0") & "';" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdInspectionStageLength'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oChk = GetObjectByID('chkInspectionStage_' + i);" & vbNewLine)
            sbScript.Append("       if(oChk == null) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       sVal = oChk.value;" & vbNewLine)
            sbScript.Append("       iPos = getInteger(sVal.substring(5,10));" & vbNewLine)
            sbScript.Append("       oChk.checked = getInteger(sInspectionStages.substring(iPos-1,iPos)) > 0;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            sbScript.Append("LoadInspectionStages();" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtDefectCode')))  {" & vbNewLine)
            sbScript.Append("       alert('Defect Code cannot be blank');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtDefectCode','','focus','');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtDefectName'))) {" & vbNewLine)
            sbScript.Append("       alert('Defect Name cannot be blank');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtDefectName','','focus','');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            'sbScript.Append("   if(!GetValueByID('chkCritical','chk') && !GetValueByID('chkMajor','chk') && !GetValueByID('chkMinor','chk'))  {" & vbNewLine)
            'sbScript.Append("       alert('Defect Type is not specified.');" & vbNewLine)
            'sbScript.Append("       SetAttributeByID('chkCritical','','focus','');" & vbNewLine)
            'sbScript.Append("       return false;" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)

            sbScript.Append("if(!SaveInspectionStages()) return false;" & vbNewLine)

            sbScript.Append("if(!QualityDefectTypeBatchWise_Save()) return false;" & vbNewLine)

            sbScript.Append(" return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnSearchGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(780, 560, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
