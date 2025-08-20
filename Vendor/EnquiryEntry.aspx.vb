Imports Microsoft.VisualBasic
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.DataType
Namespace BuyerEaseBH

    Partial Class EnquiryEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet, ds As New DataSet()
        Public dtEnqHdr, dtFormConfig, dtItemList, dtRef As DataTable
        Public intMode, intAction, intDtFormat, IsColor, IsWidth, iStatus As Integer
        Public strFrmState, strpRowID, strOptionID, strCatgID, strItemType, strCallingRef, strAuditLog, strAnchorStringDtl, strReqID, strReqID1, strValue As String
        Public blnEditItem, blnSendMail As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

        Private openXMLCommon As OpenXMLCommon
        Private xlsDoc As SpreadsheetDocument
        Dim rowIndex, colIndex, styleIndex, intColCount, intDNAmtColumn, iSr As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EnquiryEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Response.Redirect(CommonFxn.GLogin)
            End If

            'CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
            '    Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")
            intMode = Val(Request("intMode"))

            strpRowID = Trim(Request("pRowID"))
            strReqID = Trim(Request("hdReqID"))
            strReqID1 = Trim(Request("hdReqID1"))

            If Not IsNothing(Request("hdpRowID")) Then strpRowID = Trim(Request("hdpRowID"))
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("dateformat") = 2, 2, 1)

            If Not FillDetail() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return callsubmit()")
            'btnCopy.Attributes.Add("onclick", "return MaterialProcess_Save()")

            Me.Title = "Enquiry Entry"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ENQUIRYENTRY")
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

#Region " Load Data "
        Private Function FillDetail() As Boolean
            Dim strQry As String
            Dim Drow As DataRow

            '---- Check User Rights ----------------------------------------
            blnEditItem = False
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strItemType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
                blnEditItem = True
            Else
                blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strItemType)
                intMode = IIf(blnEditItem, 2, 0)
            End If
            blnSendMail = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "047", strItemType)
            '---------------------------------------------------------------

            ' ======== Load Data ===================================================================
            strQry = "Select hdr.pRowID, hdr.recAddDt, Case hdr.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As StatusDescr, " & vbNewLine & _
                " hdr.EnqNo, hdr.recDt, um.UserName As recUserName, ISNULL(hdr.Remarks,'') As Remarks, hdr.Status, hdr.EnqDate, r.ReqNo " & vbNewLine & _
                " From ReqEnquiryHdr hdr " & vbNewLine & _
                " Left Join RequisitionHdr r On r.pRowID = hdr.RequisitionHdrID " & _
                " Inner Join UserMaster um On um.pUserID = hdr.recUser " & vbNewLine & _
                " Where hdr.pRowID = '" & Trim(strpRowID) & "' "
            '---------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtEnqHdr = DataSet.Tables(0)
            ' ======================================================================================

            '------- Set Datatable default values --------------------------
            If dtEnqHdr.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = dtEnqHdr.NewRow()
                Drow("EnqNo") = ""
                Drow("Remarks") = ""
                Drow("Status") = 0
                Drow("StatusDescr") = ""
                Drow("recAddDt") = DateTime.Now
                Drow("EnqDate") = DateTime.Now
                Drow("ReqNo") = Trim(Request("txtReq"))
                dtEnqHdr.Rows.Add(Drow)
            Else
                iStatus = dtEnqHdr.Rows(0)("Status")
                ' Audit Trail
                strAuditLog = "Created on " & Microsoft.VisualBasic.Format(dtEnqHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtEnqHdr.Rows(0).Item("recAddDt") < dtEnqHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Microsoft.VisualBasic.Format(dtEnqHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtEnqHdr.Rows(0).Item("recUserName"))
            End If
            '-------------------------------------------------------

            '------- Set Visibility ----------------------------------------
            btnUpdate.Visible = intMode > 0 And iStatus < 50
            btnCancel.Visible = intMode > 0 And iStatus < 50 AndAlso strpRowID <> ""
            btnPrint.Visible = intMode > 0 AndAlso strpRowID <> ""
            btnSendMail.Visible = intMode > 0 And iStatus < 50 AndAlso strpRowID <> "" AndAlso blnSendMail
            'btnCopy.Visible = (strpRowID <> "") And btnUpdate.Visible
            '---------------------------------------------------------------

            LoadItemList()
            Return True
        End Function

        Protected Sub LoadItemList()
            Dim strQry As String

            If strReqID <> "" And strpRowID = "" Then
                strQry = " Select '' As pRowID, ISNULL(itm.ItemDescr,mat.Level1) As ItemDescr, dtl.Qty, ISNULL(dtl.Material,'') As Material, dtl.Size, ISNULL(dtl.Color,'') As Color, " & vbNewLine & _
               " dtl.ItemID, 1 As IsSelected, 1 As RecDirty, dtl.Type, dtl.pRowID As RequisitionDtlID " & vbNewLine & _
               " From RequisitionDtl dtl " & vbNewLine & _
               " Left Join ItemMst itm On itm.pRowID = dtl.ItemID And dtl.Type = 'I' " & vbNewLine & _
               " Left Join MaterialMst mat On mat.pRowID = dtl.ItemID And dtl.Type = 'M' " & vbNewLine & _
               " Where dtl.RequisitionHdrID = '" & strReqID & "' "
            Else
                strQry = " Select dtl.pRowID, ISNULL(itm.ItemDescr,mat.Level1) As ItemDescr, dtl.Qty, ISNULL(dtl.Material,'') As Material, dtl.Size, ISNULL(dtl.Color,'') As Color, " & vbNewLine & _
                " dtl.ItemID, 1 As IsSelected, 1 As RecDirty, dtl.Type " & vbNewLine & _
                " From ReqEnqDtl dtl " & vbNewLine & _
                " Left Join ItemMst itm On itm.pRowID = dtl.ItemID And dtl.Type = 'I' " & vbNewLine & _
                " Left Join MaterialMst mat On mat.pRowID = dtl.ItemID And dtl.Type = 'M' " & vbNewLine & _
                " Where dtl.ReqEnqHdrID = '" & strpRowID & "' "
            End If
            '-------- Load Item List ----------------------

            strQry &= "         " & Chr(253) & "        " & _
                " Select ref.pRowID, ref.VendorID, 1 As IsSelected, ah.Name As Vendor, ref.ReqEnqDtlID, 0 As recDirty, ISNULL(addr.Email,'') As Email, " & _
                " ref.EmailSentOn " & vbNewLine & _
                " From ReqEnqVendorRef ref " & vbNewLine & _
                " Inner Join ReqEnqDtl dtl On dtl.pRowId = ref.ReqEnqDtlID " & vbNewLine & _
                " Inner Join AssoHeader ah On ah.pRowID = ref.VendorID " & vbNewLine & _
                " Left Join AssoAddress addr On addr.AssoID = ah.pRowID And addr.AddrType = '01' " & vbNewLine & _
                " Where dtl.ReqEnqHdrID = '" & strpRowID & "' "
            '------------------------------------------------------ 
            ds = CommonFxn.GetData(strQry)
            dtItemList = ds.Tables(0)
            dtRef = ds.Tables(1)

        End Sub

#End Region

#Region " Display Data "
        Public Sub DisplayItemList()
            If strpRowID = "" And strReqID = "" Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemList")
            '================= Raw Material list Table ===================================================
            Response.Write("<table name='exHdrItemList' id='exHdrItemList' " _
                            & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='1' width='90%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgItemList' id='exImgItemList' />")
            Response.Write("&nbsp;<a id='ItemList' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ",true)'>")
            Response.Write("Item Lists</a></td>")

            Response.Write("<td id='exItemListNot' name='exItemListNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver BorderRightSilver'>&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' id='exItemList' name='exItemList' align='right' valign='middle' width='1%' class='BorderTopSilver BorderRightSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If iStatus < 50 Then
                Response.Write("&nbsp;<a id='aItemList' class='InputTopButton AncHomePage' href='javascript:OpenItemHelp()'> Add Item</a>&nbsp;&nbsp;|&nbsp;")
                Response.Write("<a id='aItemList' class='InputTopButton AncHomePage' href='javascript:OpenMaterialHelp()'> Add Material</a>&nbsp;&nbsp;")
            End If
            'strAnchorStringDtl = "onclick='OpenFormParamEx(" & Chr(34) & "RequisitionEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&ItemTypeID=" & strItemType & "&CatgID=" & strCatgID & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ");'"

            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr id='exItemList' name='exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  colspan='4' width='100%' valign='top' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<table name='Enquiry_Table' id='Enquiry_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            'Response.Write("<td  colspan='3' width='1%' align='center' class='BorderTopSilver BorderRightSilver'>")
            'Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='4' class='FourPX BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' name='hdDuplicateItemList' id='hdDuplicateItemList' value='' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            '================= End - Raw Material Table =============================================
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strEnqNo As String
            Dim blnItemDirty, blnItemListDirty As Boolean

            ' -- Get The Values From Datatable -----------------------------------
            strQry = "" : blnItemDirty = Trim(strpRowID) = ""
            If blnEditItem Or Trim(strpRowID) = "" Then
                blnItemDirty = FrontObject.SetValueToDataRow(dtEnqHdr.Rows(0), "Remarks", Request("Remarks"), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtEnqHdr.Rows(0), "EnqDate", Request("txtEnqDate"), blnItemDirty, "D")
                If CommonFxn.CodeGenerationLogic.IsFeedable("95") Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtEnqHdr.Rows(0), "EnqNo", Request("EnqNo"), blnItemDirty)
                End If
            End If
            ' --------------------------------------------------------------------

            blnItemListDirty = GetItemList()

            If CommonFxn.CodeGenerationLogic.IsFeedable("95") Then
                If Trim(dtEnqHdr.Rows(0).Item("EnqNo")) = "" Then
                    ErrorCode2Msg("Enquiry No. Can Not Be Blank!")
                    Exit Sub
                End If
            End If
            If Trim(dtEnqHdr.Rows(0).Item("EnqNo")) <> "" Then
                strQry = "Select pRowID From ReqEnquiryHdr hdr " & _
                          "Where EnqNo ='" & Trim(dtEnqHdr.Rows(0).Item("EnqNo")) & "' " & _
                          "And pRowID <> '" & strpRowID & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Enquiry No. already Exists!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------------------
            ' --- Save Records ---------------------------------------------------
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

            If blnItemDirty Then
                If Trim(strpRowID) = "" Or intMode = 1 Then
                    'Generate New pRowID, ItemNo
                    strpRowID = CommonFxn.GenerateNewID("ReqEnquiryHdr") ''''Genrate pRowID
                    If CommonFxn.CodeGenerationLogic.IsFeedable("95") Then
                        strEnqNo = Trim(dtEnqHdr.Rows(0).Item("EnqNo"))
                    Else
                        strEnqNo = FrontObject.removeZeros(strpRowID, 3)
                    End If
                    strQry = " Insert into ReqEnquiryHdr (pRowID, LocID, RequisitionHdrID, EnqNo, EnqDate, Remarks, recUser, recAddUser) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strReqID1 & "', " & _
                        " '" & strEnqNo & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEnqHdr.Rows(0).Item("EnqDate"))) & "," & _
                        "'" & Replace(dtEnqHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Enquiry Header") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert header record!")
                        Exit Sub
                    End If
                    CommonFxn.CodeGenerationLogic.GenerateNumber("95", strpRowID)
                Else
                    strQry = "Update ReqEnquiryHdr Set " & _
                        " Remarks='" & Replace(dtEnqHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " EnqDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEnqHdr.Rows(0).Item("EnqDate"))) & "," & _
                        " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                        " Where pRowID='" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Enquiry Header") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not update Enquiry Header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' --------------------------------------------------------------------


            ' --- Save Item List--------------------------------------------------
            If Trim(strpRowID) <> "" And blnItemListDirty Then
                If Not SaveItemList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' ===========================================================================================================

            FillDetail()
            intAction = 1
            ErrorCode2Msg("")
        End Sub

        Private Sub btnSendMail_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSendMail.ServerClick
            Dim file, sSubject, sBody, strQry As String

            ' ----- Get Overheads -----
            strQry = " Select gdOver.pGenRowID, gdOver.MainDescr " & vbNewLine & _
                " From GenMst gdOver " & vbNewLine & _
                " Where gdOver.GenID = '596' And gdOver.recEnable = 1 "
            Dim ds = CommonFxn.GetData(strQry)
            Dim dtOverhead = ds.Tables(0)
            ' -------------------------

            ' ----- Send Mail to All Vendors -----

            Dim dtTemp = dtRef.DefaultView.ToTable(True, "VendorID", "Email")
            For i = 0 To dtTemp.Rows.Count - 1

                If dtRef.Select("VendorID = '" & dtTemp.Rows(i)("VendorID") & "' And EmailSentOn IS NULL").Length < 1 Then Continue For

                ' Generate File
                file = MakeExcelFile(dtTemp.Rows(i)("VendorID"))
                BuildExcelContent(dtTemp.Rows(i)("VendorID"), dtOverhead)
                openXMLCommon.CloseExcelFile("Sheet1")

                ' Send Mail
                sSubject = "Item Enquiry"
                sBody = "Dear Sir/Madam,<br/><br/>We require the various items as given in the quotation form. If you are interested, you are requested to please revert back" & _
                    "  <br/><br/>For any query please write back to us (deadline)"
                Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)
                If Not MailObj.SendMail("", "BuyerEase", dtTemp.Rows(i)("Email"), sSubject, sBody, file, True, False) Then
                    'FrontObject.EmailSendingLog(0, "QRINSINT", "Inspection Mail Intimation", sEmailID, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
                    ErrorCode2Msg(CommonFxn.ErrObj.ErrorMessage)
                    Exit Sub
                End If

                ' -- Update Email Sent Date --
                strQry = "Update ReqEnqVendorRef Set " & _
                       " EmailSentOn = getDate()," & _
                       " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                       " From ReqEnqVendorRef ref " & vbNewLine & _
                       " Inner Join ReqEnqDtl dtl On dtl.pRowID = ref.ReqEnqDtlID And dtl.ReqEnqHdrID = '" & strpRowID & "'" & _
                       " Where VendorID = '" & dtTemp.Rows(i)("VendorID") & "' And EmailSentOn IS NULL "
                CommonFxn.ExecuteQuery(strQry)
                ' ----------------------------
            Next
            ' ------------------------------------
            FillDetail()
        End Sub

        Private Function MakeExcelFile(ByVal VendorID As String) As String
            Dim strPath, strFile As String

            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFile = "ItemEnquiry_" & strpRowID & "_" & VendorID & "_" & Microsoft.VisualBasic.Strings.Format(Now, "yyyyMMddhhmmss") & ".xls"

            '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
            openXMLCommon = New OpenXMLCommon(CommonFxn)
            If Not openXMLCommon.CreateExcelFile(strPath & strFile) Then Return ""
            openXMLCommon.ActivateExcelFile()
            xlsDoc = openXMLCommon.SpreadSheet
            If IsNothing(xlsDoc) Then Return ""
            Return strPath & strFile
            '' --------------------------------------------------------------------------------
        End Function

        Private Sub BuildExcelContent(ByVal VendorID As String, ByVal dt As DataTable)
            rowIndex = 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)

            ' ----- Put Column Heading -----

            openXMLCommon.CreateCell("Sheet1", "EnqNo", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "VendorCode", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "ItemCode", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Sr. No.", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Item", colIndex, rowIndex, 40, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Qty", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Material", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Size", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Color", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Price", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            For i = 0 To dt.Rows.Count - 1
                openXMLCommon.CreateCell("Sheet1", dt.Rows(i)("MainDescr"), colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
            Next
            openXMLCommon.CreateCell("Sheet1", "Remark", colIndex, rowIndex, 40, , styleIndex)
            ' ------------------------------

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.GeneralTopAligned, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left)

            ' ----- Put Data ---------------
            Dim dr, drItem As DataRow()

            dr = dtRef.Select("VendorID = '" & VendorID & "' And EmailSentOn IS NULL")
            For j = 0 To dr.Length - 1
                drItem = dtItemList.Select("pRowID = '" & dr(j)("ReqEnqDtlID") & "'")
                If drItem.Length > 0 Then
                    rowIndex += 1 : colIndex = 1

                    openXMLCommon.CreateCell("Sheet1", strpRowID, colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", VendorID, colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", drItem(0)("ItemID"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", (j + 1), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", drItem(0)("ItemDescr"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", Microsoft.VisualBasic.Format(drItem(0)("Qty"), "##.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", drItem(0)("Material"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", drItem(0)("Size"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", drItem(0)("Color"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    For i = 0 To dt.Rows.Count - 1
                        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    Next
                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                End If
            Next
            ' ------------------------------
        End Sub

        Private Sub ErrorCode2Msg(ByVal int0ErrMsg As String)
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
        End Sub

        Private Function SaveItemList() As Boolean
            Dim i As Integer
            Dim strQry, sNewID As String

            For i = 0 To dtItemList.Rows.Count - 1
                If dtItemList.Rows(i).Item("recDirty") < 1 Then Continue For

                If Trim(dtItemList.Rows(i).Item("pRowID")).Substring(0, 3) = "New" Then
                    If dtItemList.Rows(i).Item("IsSelected") < 1 Then Continue For

                    sNewID = CommonFxn.GenerateNewID("ReqEnqDtl")

                    strQry = "Insert into ReqEnqDtl (pRowID, LocID, ReqEnqHdrID, ItemID, Type, " & _
                        "  Color, Size, Material, Qty, recUser, recAddUser) " & _
                        " Values( " & _
                        " '" & sNewID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowID & "'," & _
                        " '" & dtItemList.Rows(i).Item("ItemID") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Type") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Color") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Size") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Material") & "', " & _
                        " " & dtItemList.Rows(i).Item("Qty") & ", " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "' " & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Item List")
                        Return False
                    End If

                    If Not SaveReference(Trim(dtItemList.Rows(i).Item("pRowID")), sNewID) Then
                        Return False
                    End If

                Else
                    If dtItemList.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update ReqEnqDtl Set " & _
                            " Size = '" & dtItemList.Rows(i).Item("Size") & "', " & _
                            " Color = '" & dtItemList.Rows(i).Item("Color") & "', " & _
                            " Material = '" & dtItemList.Rows(i).Item("Material") & "', " & _
                            " Qty = " & dtItemList.Rows(i).Item("Qty") & ", " & _
                            " ItemID = '" & dtItemList.Rows(i).Item("ItemID") & "', " & _
                            " Type = '" & dtItemList.Rows(i).Item("Type") & "', " & _
                            " recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Item List ")
                            Return False
                        End If

                        If Not SaveReference(Trim(dtItemList.Rows(i).Item("pRowID")), Trim(dtItemList.Rows(i).Item("pRowID"))) Then
                            Return False
                        End If
                    Else
                        strQry = "Delete ReqEnqVendorRef " & vbNewLine & _
                            " Where ReqEnqDtlID =  '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' " & vbNewLine & _
                            " " & _
                            " Delete ReqEnqDtl " & vbNewLine & _
                            " Where pRowID = '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Item")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function SaveReference(ByVal jsItemID As String, ByVal dbItemID As String) As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim dr() As DataRow
            dr = dtRef.Select("ReqEnqDtlID = '" & jsItemID & "'")
            For i = 0 To dr.Length - 1
                If dr(i).Item("recDirty") < 1 Then Continue For

                If Trim(dr(i).Item("pRowID")) = "" Then
                    If dr(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into ReqEnqVendorRef (pRowID, LocID, ReqEnqDtlID, VendorID, recUser, recAddUser) " & vbNewLine & _
                        " Values( " & vbNewLine & _
                        " '" & CommonFxn.GenerateNewID("ReqEnqVendorRef") & "', " & vbNewLine & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & vbNewLine & _
                        " '" & dbItemID & "'," & vbNewLine & _
                        " '" & dr(i).Item("VendorID") & "', " & vbNewLine & _
                        " '" & CommonFxn.User.ID & "', " & vbNewLine & _
                        " '" & CommonFxn.User.ID & "' " & vbNewLine & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Reference")
                        Return False
                    End If
                Else
                    If dr(i).Item("IsSelected") <> 1 Then
                        strQry = "Delete ReqEnqVendorRef " & vbNewLine & _
                            " Where pRowID =  '" & Trim(dr(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Vendor Reference")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetItemList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdEnquiry_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                dr = dtItemList.Select("pRowID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtItemList.NewRow()
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("ItemID") = Trim(arrVal(1))
                    Ndr("Color") = Trim(arrVal(2))
                    Ndr("Material") = arrVal(3)
                    Ndr("Size") = arrVal(4)
                    Ndr("Qty") = Val(arrVal(5))
                    GetRefList(arrVal(6))
                    Ndr("IsSelected") = Val(arrVal(7))
                    Ndr("ItemDescr") = Trim(arrVal(8))
                    Ndr("Type") = Trim(arrVal(9))
                    Ndr("recDirty") = 1
                    dtItemList.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("ItemID") = Trim(arrVal(1))
                    dr(0).Item("Color") = Trim(arrVal(2))
                    dr(0).Item("Material") = arrVal(3)
                    dr(0).Item("Size") = arrVal(4)
                    dr(0).Item("Qty") = Val(arrVal(5))
                    GetRefList(arrVal(6))
                    dr(0).Item("IsSelected") = Val(arrVal(7))
                    dr(0).Item("ItemDescr") = Trim(arrVal(8))
                    dr(0).Item("Type") = Trim(arrVal(9))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function

        Private Function GetRefList(ByVal data As String) As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = data
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "^")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                dr = dtRef.Select("pRowID = '" & Trim(arrVal(0)) & "'")
                If Trim(arrVal(0)) = "" Then
                    Ndr = dtRef.NewRow()
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("VendorID") = Trim(arrVal(1))
                    Ndr("IsSelected") = Val(arrVal(2))
                    Ndr("ReqEnqDtlID") = arrVal(3)
                    Ndr("Vendor") = arrVal(4)
                    Ndr("recDirty") = 1
                    dtRef.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("pRowID") = Trim(arrVal(0))
                    dr(0).Item("VendorID") = Trim(arrVal(1))
                    dr(0).Item("IsSelected") = Val(arrVal(2))
                    dr(0).Item("ReqEnqDtlID") = arrVal(3)
                    dr(0).Item("Vendor") = arrVal(4)
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ItemList() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("EnqJS", "Scripts/Enquiry.js")
            strSomeScript &= "Enquiry_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------   
            Dim dr() As DataRow
            Dim i As Int32
            For iLoop = 0 To dtItemList.Rows.Count - 1

                strSomeScript &= "Enquiry_addItem( " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtItemList.Rows(iLoop).Item("ItemDescr")), "'", "&#39;") & "', " _
                    & " " & Val(dtItemList.Rows(iLoop).Item("Qty")) & ", " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Material")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Size")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Color")) & "', " _
                    & " 1, " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("ItemID")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Type")) & "' " _
                    & " );" & vbNewLine

                dr = dtRef.Select("ReqEnqDtlID = '" & Trim(dtItemList.Rows(iLoop).Item("pRowID")) & "'")
                For i = 0 To dr.Length - 1

                    strSomeScript &= "Reference_addItem( " _
                        & " " & iLoop + 1 & ", " _
                        & " '" & Trim(dr(i).Item("pRowID")) & "', " _
                        & " '" & Trim(dr(i).Item("ReqEnqDtlID")) & "', " _
                        & " '" & Trim(dr(i).Item("VendorID")) & "', " _
                        & " '" & Trim(dr(i).Item("Vendor")) & "', " _
                        & " '" & Converts.ToDateTime(dr(i).Item("EmailSentOn"), "dd-MMM-yyyy") & "', " _
                        & " 1 " _
                        & " );" & vbNewLine
                Next
            Next

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Enquiry_SetIndex(Enquiry_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EnquiryEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ENQUIRYENTRY', EnquiryEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False))

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------          

            '' ---- Raw Material List -------------------------------------
            sbScript.Append(BuildClientSideScript_ItemList())

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append(" function callsubmit() { " & vbNewLine)
            sbScript.Append("   if(GetObjectByID('hdpRowID') == null) return false;" & vbNewLine)
            sbScript.Append("   var str='', i; " & vbNewLine)

            If CommonFxn.CodeGenerationLogic.IsFeedable("95") AndAlso IsPostBack Then
                sbScript.Append("   if(IsBlank(GetValueByID('EnqNo'))){ " & vbNewLine)
                sbScript.Append("       alert('Please Enter Enquiry No.'); " & vbNewLine)
                sbScript.Append("       SetAttributeByID('EnqNo','','focus'); " & vbNewLine)
                sbScript.Append("       return false; " & vbNewLine)
                sbScript.Append("   } " & vbNewLine)
            End If

            sbScript.Append("   if(!ItemList_Save()) return false; " & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight-20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace