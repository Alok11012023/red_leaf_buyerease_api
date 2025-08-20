Namespace BuyerEaseBH

    Partial Class Claims_Item_QualityControl
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption
        Public ds As New DataSet
        Public dtHdr, dtDefects, dtDigitalImage, dtFormConfig As DataTable

        Public sC1Win, strOptionID, strItemID, strCSRowID, strPODtlID, strSampleHdrID, strQry, strpRowID, strPOTypeID, strCaptionConfigPrefix, _
                sDefaultImageRowID, strValue1, strDefaultPO, strDefaultPOID As String
        Public intMode, iRowIndex, intExShowNoShow, intDefectListType, intLoop As Int16
        Public blnLinkDigital, blnWorkmanship, blnShowVendor, blnCheckList, blnDigital As Boolean
        Public dblClaimAmount As Double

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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(Claims_Item_QualityControl))

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strCSRowID = Trim(Request("CSRowID"))

            intMode = Val(Request("intMode"))
            iRowIndex = Request("rowIndex")
            strPODtlID = Trim(Request("POHdrID"))
            strSampleHdrID = Trim(Request("SampleHdrID"))
            dblClaimAmount = Val(Request("ClaimAmt"))
            strDefaultPO = Trim(Request("DefaultPO"))
            strDefaultPOID = Trim(Request("DefaultPOID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDefectListType = 0
            blnCheckList = intDefectListType > 2
            blnWorkmanship = intMode > 0
            blnLinkDigital = intMode > 0
            blnDigital = intMode > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            DicCapFxn.LoadDictionaryCaption("51")

            Me.Title = "Warehouse Inspection"
            inpfileup.Visible = intMode > 0
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("CLAIMITEMDETAILS")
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
        Private Function LoadDataTables() As Boolean
            If Trim(strCSRowID) = "" Then Return False : strQry = ""

            strpRowID = FrontObject.RetrieveInfo("ClaimItemQualityDtl", "ClaimItemDtlID = '" & strCSRowID & "'", "ISNULL(pRowID, '')")
            sDefaultImageRowID = FrontObject.RetrieveInfo("ClaimItemDtl", "pRowID = '" & strCSRowID & "'", "ISNULL(DefaultImageRowID, '')")

            If strpRowID <> "" Then
                strQry = " SELECT ISNULL(Dtl.pRowID, '') As DtlID, ISNULL(Dtl.ClaimItemDtlID, '') As ClaimItemDtlID, " & _
                    " ISNULL(Dtl.PONo,'') As BuyerPONo, ISNULL(Dtl.POHdrID,'') As POHdrID, " & _
                    " CustomerItemRef = (Case When ISNULL(POItemHdr.CustomerItemRef, '') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') Else ISNULL(SmplR.CustRefNo,'') end), " & _
                    " TeamID = (Case When ISNULL(Dtl.CustRefNoSamp, '') <> '' Then ISNULL(SmplR.TeamID,'') Else ISNULL(POHdr.TeamID,'') end), " & _
                    " POType = (Case When ISNULL(Dtl.CustRefNoSamp, '') <> '' Then ISNULL(SmplR.POType,'') Else ISNULL(POHdr.POType,'') end), " & _
                    " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As ThemeDescr, ISNULL(Dtl.InspectedQty, 0) As InspectedQty, " & _
                    " ISNULL(Dtl.DefectiveQty, 0) As DefectiveQty, ISNULL(Dtl.PenaltyAmt, 0) As PenaltyAmt, ISNULL(Dtl.NegotiatedAmt, 0) As NegotiatedAmt, " & _
                    " ISNULL(Dtl.QRID, '') As QRID, ISNULL(Dtl.InspectorID, '') As InspectorID, " & _
                    " ISNULL(Dtl.Responsibility, 0) As Responsibility, ISNULL(Dtl.Remarks, '') As Remarks, " & _
                    " ISNULL(Dtl.Title, '') As Title, ISNULL(Dtl.FileName, '') As FileName, ISNULL(Dtl.VendorID,'') As VendorID, '' As ActivityID, " & _
                    " ISNULL(Ven.DisplayName, '') As Vendor, ISNULL(Itm.ProdID, '') As ProdID, " & _
                    " ISNULL(GenP.ChrVal3, '') As ProdSubCatgID, ISNULL(GenSC.ChrVal1,'') As ProdCatgID, " & _
                    " ISNULL(Dtl.DefectRemarks, '') As DefectRemarks, ISNULL(Dtl.CriticalDefectPieces, 0) As CriticalDefectPieces, " & _
                    " ISNULL(Dtl.MajorDefectPieces, 0) As MajorDefectPieces, ISNULL(Dtl.MinorDefectPieces, 0) As MinorDefectPieces, " & _
                    " ISNULL(genClr.MainDescr,'') As ColorDescrDtl " & _
                    " FROM ClaimItemQualityDtl Dtl " & _
                    " INNER JOIN ClaimItemDtl ItemDtl On ItemDtl.pRowID = Dtl.ClaimItemDtlID " & _
                    " LEFT JOIN AssoHeader Ven On Ven.pRowID = Dtl.VendorID " & _
                    " LEFT JOIN POItemHdr On POItemHdr.pRowID = Dtl.CustRefNoPO " & _
                    " " & _
                    " LEFT JOIN SampleRqstHdr SmplR On SmplR.pRowID = Dtl.CustRefNoSamp " & _
                    " LEFT JOIN POHdr On POHdr.pRowID = ISNULL(Dtl.POHdrID, POItemHdr.POID) " & _
                    " LEFT JOIN ItemMst Itm On Itm.pRowID =  (Case When ISNULL(Dtl.CustRefNoSamp, '') <> '' Then SmplR.ItemID Else POItemHdr.ItemID end) " & _
                    " LEFT JOIN GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                    " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                    " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = (Case When ISNULL(Dtl.CustRefNoSamp, '') <> '' Then SmplR.ColorID Else POItemHdr.ColorID end) And genClr.GenID = '010' " & _
                    " Where Dtl.pRowID = '" & strpRowID & "' "
            Else
                If strPODtlID <> "" OrElse strDefaultPOID <> "" Then
                    strQry = " Select POHdr.BuyerPONo As BuyerPONo, POHdr.pRowID As POHdrID, ISNULL(genTheme.MainDescr,'') As ThemeDescr, " & _
                        " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, " & _
                        " ISNULL(POHdr.TeamID, '') As TeamID, ISNULL(POHdr.VendorID , '') As VendorID, " & _
                        " ISNULL(Ven.DisplayName, '') as Vendor, ISNULL(POHdr.QRID, '') As QRID, " & _
                        " 1 As Responsibility, 0 As InspectedQty, 0 As DefectiveQty, " & dblClaimAmount & " As PenaltyAmt, 0.0 As NegotiatedAmt, " & _
                        " '' As PONo, '' As Remarks, '' As Title, '' As FileName, ISNULL(POHdr.POType, 0) As POType, " & _
                        " ISNULL(Itm.ProdID, '') As ProdID, " & _
                        " ISNULL(GenP.ChrVal3, '') As ProdSubCatgID, ISNULL(GenSC.ChrVal1,'') As ProdCatgID, " & _
                        " '' As DefectRemarks ,'' As ActivityID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                        " 0 As CriticalDefectPieces, 0 As MajorDefectPieces, 0 As MinorDefectPieces, " & _
                        " InspectorID = ISNULL((Select Top(1) ISNULL(InspectorID, '') As InspectorID From QRFeedbackhdr QRHdr " & _
                                " INNER JOIN QRPOItemdtl On QRPOItemdtl.QRHdrID = QRHdr.pRowID " & _
                                " INNER JOIN POItemDtl On QRPOItemdtl.POItemDtlRowID = POItemDtl.pRowID And POItemDtl.POItemHdrID = Hdr.pRowID " & _
                                " AND POItemDtl.ItemID = Hdr.ItemID " & _
                                " Order By QRHdr.pRowID Desc),'') " & _
                        " From POItemHdr Hdr " & _
                        " Inner Join POHdr On POHdr.pRowID = " & IIf(Trim(strDefaultPOID) <> "", "'" & strDefaultPOID & "'", " Hdr.POID ") & "" & _
                        " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                        " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                        " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                        " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                        " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                        " LEFT JOIN GenMst genClr On genClr.pGenRowID = Hdr.ColorID And genClr.GenID = '010' " & _
                        " WHERE Hdr.pRowID = " & IIf(Trim(strDefaultPOID) <> "", "'" & strDefaultPOID & "'", "'" & Trim(strPODtlID) & "'") & ""
                Else
                    strQry = "  Select '" & strDefaultPOID & "' As POHdrID, '" & strDefaultPO & "' As BuyerPONo, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                        " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(SmplR.CustRefNo,'') As CustomerItemRef, " & _
                        " ISNULL(SmplR.TeamID, '') As TeamID, ISNULL(SmplR.VendorID, '') As VendorID, " & _
                        " ISNULL(Ven.DisplayName, '') as Vendor, ISNULL(SmplR.QRID,'') as QRID, " & _
                        " 1 As Responsibility, 0 As InspectedQty, 0 As DefectiveQty, " & dblClaimAmount & " As PenaltyAmt, 0.0 As NegotiatedAmt, " & _
                        " '' As PONo, '' As Remarks, '' As Title, '' As FileName, ISNULL(SmplR.POType, 0) As POType, " & _
                        " ISNULL(Itm.ProdID, '') As ProdID, ISNULL(GenP.ChrVal3, '') As ProdSubCatgID, ISNULL(GenSC.ChrVal1,'') As ProdCatgID, " & _
                        " '' As DefectRemarks, '' As ActivityID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                        " 0 As CriticalDefectPieces, 0 As MajorDefectPieces, 0 As MinorDefectPieces, " & _
                        " InspectorID = ISNULL((Select Top(1) ISNULL(InspectorID, '') As InspectorID From QRFeedbackhdr QRHdr " & _
                                " INNER JOIN QRPOItemdtl On QRPOItemdtl.QRHdrID = QRHdr.pRowID " & _
                                " INNER JOIN POItemDtl On QRPOItemdtl.POItemDtlRowID = POItemDtl.pRowID AND POItemDtl.ItemID = SmplR.ItemID " & _
                                " Order By QRHdr.pRowID Desc),'') " & _
                        " From SampleRqstHdr SmplR " & _
                        " INNER JOIN ItemMst Itm On Itm.pRowID = SmplR.ItemID " & _
                        " LEFT OUTER JOIN GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
                        " Left Join AssoHeader Ven On Ven.pRowID = SmplR.VendorID " & _
                        " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                        " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                        " LEFT JOIN GenMst genClr On genClr.pGenRowID = SmplR.ColorID And genClr.GenID = '010' " & _
                        " WHERE SmplR.pRowID = '" & Trim(strSampleHdrID) & "'"
                End If
            End If

            ' ======= Load Record =====================================================

            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = ds.Tables(0)

            strPOTypeID = dtHdr.Rows(0).Item("POType")
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"

            LoadCliamItemDetails_DefectDetails()
            LoadQRItemDetails_DigitalImage()

            FrontObject.FillEnableSubTeamMembers(cboInspector, Trim(dtHdr.Rows(0).Item("QRID")), , , Trim(dtHdr.Rows(0).Item("InspectorID")))
            FrontObject.FindDropDown(cboInspector, dtHdr.Rows(0).Item("InspectorID"))

            cboInspector.Enabled = intMode > 0 And cboInspector.Items.Count > 1
            Return True
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDefectDirty, blnDigitalImage As Boolean
            Dim strFilePath, strFileName, strFileExtn, xtr(), sUpdate_SQL, sUpdate_Dtl_Save As String

            ' -- Get Data from Forms to DataTables -----------------------------------------
            blnHdrDirty = GetFormValuesToDataTable()
            blnDefectDirty = GetCliamItemDetails_DefectDetails()
            blnDigitalImage = GetQRItemDetails_DigitalImage()
            ' ------------------------------------------------------------------------------

            ' ---- Save Header -------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Then
                strFileName = inpfileup.PostedFile.FileName
                xtr = Split(strFileName, "\")
                strFileName = Trim(xtr(UBound(xtr)))
                If Trim(strFileName) = "" Then

                Else
                    xtr = Split(strFileName, ".")
                    strFileExtn = Trim(xtr(UBound(xtr)))
                    ' --------------------------------------------------------------------

                    ' -- Upload File to Server -------------------------------------------
                    strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Claim\"
                    strFileName = Trim(xtr(LBound(xtr))) & "_" & Format(Now, "yyyyMMddhhmmss") & "." & Trim(xtr(UBound(xtr)))
                    Try
                        inpfileup.PostedFile.SaveAs(strFilePath & Trim(strFileName))
                    Catch ex As Exception
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg(ex.Message)
                        Exit Sub
                    End Try
                End If

                If blnHdrDirty Then
                    If Trim(strpRowID) = "" Then
                        strpRowID = CommonFxn.GenerateNewID("ClaimItemQualityDtl")
                        strQry = "Insert into ClaimItemQualityDtl (pRowID, LocID,  ClaimItemDtlID, POHdrID, PONo, VendorID, " & _
                            " InspectedQty, DefectiveQty, QRID, InspectorID, Responsibility, " & _
                            " PenaltyAmt, NegotiatedAmt, Remarks, FileName, Title, " & _
                            " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt, CustRefNoPO, CustRefNoSamp, " & _
                            " CriticalDefectPieces, MajorDefectPieces, MinorDefectPieces, DefectRemarks) " & _
                            " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strCSRowID & "'," & _
                            " " & IIf(Trim(dtHdr.Rows(0).Item("POHdrID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("POHdrID")) & "'") & "," & _
                            " '" & Replace(Trim(dtHdr.Rows(0).Item("PONo")), "'", "''") & "'," & _
                            " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & "," & _
                            " " & Val(dtHdr.Rows(0).Item("InspectedQty")) & ", " & _
                            " " & Val(dtHdr.Rows(0).Item("DefectiveQty")) & ", " & _
                            " " & IIf(Trim(dtHdr.Rows(0).Item("QRID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("QRID")) & "'") & ", " & _
                            " " & IIf(Trim(dtHdr.Rows(0).Item("InspectorID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("InspectorID")) & "'") & ", " & _
                            " " & Val(dtHdr.Rows(0).Item("Responsibility")) & ", " & Val(dtHdr.Rows(0).Item("PenaltyAmt")) & ", " & _
                            " " & Val(dtHdr.Rows(0).Item("NegotiatedAmt")) & ", '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                            " '" & Replace(Trim(strFileName), "'", "''") & "', '" & Replace(Trim(dtHdr.Rows(0).Item("Title")), "'", "''") & "'," & _
                            " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate(), " & _
                            " '" & IIf(strDefaultPOID <> "", strDefaultPOID, strPODtlID) & "', '" & strSampleHdrID & "', " & _
                            " " & Val(dtHdr.Rows(0).Item("CriticalDefectPieces")) & ", " & _
                            " " & Val(dtHdr.Rows(0).Item("MajorDefectPieces")) & ", " & _
                            " " & Val(dtHdr.Rows(0).Item("MinorDefectPieces")) & ", " & _
                            " '" & Replace(Trim(dtHdr.Rows(0).Item("DefectRemarks")), "'", "''") & "') "

                        If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "ClaimItemQualityDtl") < 0 Then
                            ErrorCode2Msg("Could not Insert the Information !!")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            strpRowID = ""
                            Exit Sub
                        End If
                    Else
                        strQry = " Update ClaimItemQualityDtl set " & _
                            " POHdrID = " & IIf(Trim(dtHdr.Rows(0).Item("POHdrID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("POHdrID")) & "'") & ", " & _
                            " PONo= '" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "''") & "', " & _
                            " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & ", " & _
                            " " & _
                            " InspectedQty = " & Val(dtHdr.Rows(0).Item("InspectedQty")) & ", " & _
                            " DefectiveQty = " & Val(dtHdr.Rows(0).Item("DefectiveQty")) & ", " & _
                            " InspectorID = " & IIf(Trim(dtHdr.Rows(0).Item("InspectorID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("InspectorID")) & "'") & ", " & _
                            " Responsibility = " & Val(dtHdr.Rows(0).Item("Responsibility")) & ", " & _
                            " PenaltyAmt = " & Val(dtHdr.Rows(0).Item("PenaltyAmt")) & ", " & _
                            " NegotiatedAmt = " & Val(dtHdr.Rows(0).Item("NegotiatedAmt")) & ", " & _
                            " " & _
                            " Remarks = '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                            " " & IIf(strFileName <> "", "FileName = '" & Replace(strFileName, "'", "''") & "',", "") & _
                            " Title = '" & Replace(dtHdr.Rows(0).Item("Title"), "'", "''") & "', " & _
                            " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', recDt= getDate(), " & _
                            " CriticalDefectPieces = " & Val(dtHdr.Rows(0).Item("CriticalDefectPieces")) & ", " & _
                            " MajorDefectPieces = " & Val(dtHdr.Rows(0).Item("MajorDefectPieces")) & ", " & _
                            " MinorDefectPieces = " & Val(dtHdr.Rows(0).Item("MinorDefectPieces")) & ", " & _
                            " DefectRemarks = '" & Replace(dtHdr.Rows(0).Item("DefectRemarks"), "'", "''") & "' " & _
                            " Where pRowID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "ClaimItemQualityDtl") < 0 Then
                            ErrorCode2Msg("Could not Update Header Information !!")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Exit Sub
                        End If
                    End If
                End If
            End If
            ' ------------------------------------------------------------------------------
            sUpdate_SQL = "" : sUpdate_Dtl_Save = ""

            '' ---- Save Defect Details -----------------------------------------------------
            If blnDefectDirty Then
                If Not SaveCliamItemDetails_DefectDetails(sUpdate_SQL, sUpdate_Dtl_Save) Then
                    ErrorCode2Msg("Could not Update Item Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            '' ------------------------------------------------------------------------------

            ' ------- Save Digital Images ---------------------------------------------------
            If blnDigitalImage Then
                If Not SaveQRItemDetails_DigitalImage(sUpdate_SQL) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~292"))
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables()
            'blnRefresh = True
        End Sub
        Private Function GetFormValuesToDataTable() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POHdrID", Trim(Request("hdPOHdrId")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PONo", Trim(Request("txtPONo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectedQty", Val(Request("txtInspectedQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefectiveQty", Val(Request("txtDefectiveQty")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectorID", Trim(Request("cboInspector")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Responsibility", Trim(Request("hdResponsibility")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PenaltyAmt", Val(Request("txtPenaltyAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NegotiatedAmt", Val(Request("txtNegotiatedAmt")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemark")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FileName", Trim(Request("txtClaimNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Title", Trim(Request("txtTitle")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CriticalDefectPieces", Val(Request("txtClaimsItemDefectPoints_PieceCount0")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MajorDefectPieces", Val(Request("txtClaimsItemDefectPoints_PieceCount1")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinorDefectPieces", Val(Request("txtClaimsItemDefectPoints_PieceCount2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefectRemarks", Trim(Request("txtDefectRemarks")), blnDirty)
            Return blnDirty
        End Function

        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Workmanship - Visual Inspection - DCL - Defect Checklist "
        Private Sub LoadCliamItemDetails_DefectDetails()
            Dim iValue As Integer

            iValue = Val(FrontObject.RetrieveInfo("ClaimItemDefectList", "ClaimItemDtlID = '" & Trim(strCSRowID) & "'", "COUNT(*)"))

            ' *********************** Load All Applicable Defect Points *****************************
            '----- Saved Defect Points ----------------------------------------
            strQry = "   SELECT ISNULL(QRDtl.pRowID,'') As pRowID, " & _
                "       ISNULL(DM.pRowID,'') As DefectID, ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,ISNULL(QRDtl.DefectName,'')) As DefectName, " & _
                "       ISNULL(DM.DCLTypeID,ISNULL(QRDtl.DCLTypeID,'')) As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                "       ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, ISNULL(QRDtl.DefectComments,'') As DefectComments, " & _
                " " & _
                "       ISNULL(QRDtl.CriticalDefect,0) As CriticalDefect, ISNULL(QRDtl.MajorDefect,0) As MajorDefect, ISNULL(QRDtl.MinorDefect,0) As MinorDefect, " & _
                "       (ISNULL(QRDtl.CriticalDefect,0)+ISNULL(QRDtl.MajorDefect,0)+ISNULL(QRDtl.MinorDefect,0)) As TotalDefects, " & _
                " " & _
                "       ISNULL(QRDtl.CriticalType, DM.ChkCritical) As CriticalType, ISNULL(QRDtl.MajorType, DM.ChkMajor) As MajorType, ISNULL(QRDtl.MinorType, DM.ChkMinor) As MinorType, " & _
                "  " & _
                "      ISNULL(QRDtl.SampleRqstCriticalRowID,'') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                "       CONVERT(varchar(MAX), '') As DefectMessage, ISNULL(QRDtl.Digitals,'') As Digitals, 0 As recDirty, 0 As RemoveFlag " & _
                "   FROM ClaimItemDefectList QRDtl " & _
                "   LEFT JOIN DefectMaster DM on DM.pRowID = QRDtl.DefectID " & _
                "   LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = ISNULL(DM.DCLTypeID,QRDtl.DCLTypeID) " & _
                "   WHERE QRDtl.ClaimItemDtlID = '" & Trim(strCSRowID) & "' " & _
                "       AND QRDtl.SampleRqstCriticalRowID IS NULL AND QRDtl.POItemHdrCriticalRowID IS NULL "
            '------------------------------------------------------------------

            '----- Load From Defect Master ------------------------------------
            If intDefectListType = 2 Then
                strQry &= "                     UNION                   " & _
                   " Select  CONVERT(varchar(10),'') As pRowID, CONVERT(varchar(10),ISNULL(DM.pRowID,'')) As DefectID, " & _
                   "       ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,'') As DefectName, " & _
                   "       ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                   "       ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, '' As DefectComments, " & _
                   " " & _
                   "   0 As CriticalDefect, 0 As MajorDefect, 0 As MinorDefect, 0 As TotalDefects, " & _
                   " " & _
                   "   ISNULL(DM.ChkCritical, 0) As CriticalType, ISNULL(DM.ChkMajor, 0) As MajorType, ISNULL(DM.ChkMinor,0) As MinorType, " & _
                   "   " & _
                   "  CONVERT(varchar(10), '') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                   "  CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag " & _
                   " FROM DefectMaster DM " & _
                   " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                   " WHERE DM.recEnable = 1 "

                '' Applicable for Inspection Stage
                strQry &= " And (CONVERT(BIGINT,Substring(DM.InspectionStage,1,12)) < 1 " & _
                    " OR CONVERT(BIGINT,Substring(DM.InspectionStage," & Val(Mid(Trim(dtHdr.Rows(0).Item("ActivityID")), 5, 6)) & ",1)) > 0) "

                '' Applicable for the Product
                strQry &= " And DM.pRowID in (Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    "                               Where (DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                    "                                   And DAM.CategoryID = '" & Trim(dtHdr.Rows(0).Item("ProdCatgID")) & "'  " & _
                    "	                                And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(dtHdr.Rows(0).Item("ProdSubCatgID")) & "')  " & _
                    "	                                And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(dtHdr.Rows(0).Item("ProdID")) & "') " & _
                    "                       )  "

                '' Not Already in this Report
                strQry &= " And DM.pRowID NOT in (Select QRDtl.DefectID From ClaimItemDefectList QRDtl " & _
                    "                               WHERE QRDtl.DefectID = DM.pRowID AND ISNULL(QRDtl.DefectID,'') <> '' " & _
                    "                               AND QRDtl.ClaimItemDtlID = '" & Trim(strCSRowID) & "' " & _
                    "                       )  "
            End If
            '------------------------------------------------------------------

            '----- Load Purchase Order Inspection Instructions ----------------
            If Not Page.IsPostBack AndAlso iValue < 1 Then
                'strQry &= "                     UNION                   " & _
                '    " SELECT '' As pRowID, CONVERT(varchar(10), '') As DefectID, '" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02")), "'", "''") & "' As DefectCode, " & _
                '    "       ISNULL(QDT.DefectDescr, '') As DefectName, " & _
                '    "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")), "'", "''") & "]' As DCLTypeDs, " & _
                '    "       -2 As DCLTypeSeq, '' As DefectComments, " & _
                '    " " & _
                '    "   0 As CriticalDefect, 0 As MajorDefect, 0 As MinorDefect, 0 As TotalDefects, " & _
                '    "   " & _
                '    "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
                '    "   " & _
                '    "   CONVERT(varchar(10), '') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                '    "   CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag" & _
                '  " FROM POItemHdrCritical QDT " & _
                '  " INNER JOIN POItemDtl on POItemDtl.POItemHdrID = QDT.POItemHdrID  " & _
                '  " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                '  " WHERE QRItemDtl.ClaimItemDtlID = '" & Trim(strCSRowID) & "' "
                ''strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
                'strQry &= " GROUP BY ISNULL(QDT.DefectDescr, ''), QDT.IsCritical, QDT.IsMajor, QDT.IsMinor "
            End If
            '------------------------------------------------------------------
            strQry &= " Order by DCLTypeSeq, DCLTypeDs, DefectName, DefectCode, pRowID "
            ' ============================================================================================

            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return
            dtDefects = ds.Tables(0)
        End Sub

        Public Sub DisplayCliamItemDetails_DefectDetails()
            If IsNothing(dtDefects) Then Return
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CliamItemDetails_DefectDetails")
            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrCliamItemDetails_DefectDetails' id='exHdrCliamItemDetails_DefectDetails' " _
                 & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                 & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "CliamItemDetails_DefectDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCliamItemDetails_DefectDetails' id='exImgCliamItemDetails_DefectDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblCliamItemDetails_DefectDetails' name='anctblCliamItemDetails_DefectDetails' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "CliamItemDetails_DefectDetails" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Defect Details</a>&nbsp;")
            Response.Write("<input type='button' name='btnClaimsItemDefectPoints_AddRow' id='btnClaimsItemDefectPoints_AddRow' onclick='ClaimsItemDefectPoints_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' id='hdClaimsItemDefectPoints_AddRowID' name='hdClaimsItemDefectPoints_AddRowID' />")
            Response.Write("<input type='hidden' id='hdClaimsItemDefectPoints_AddRowDs' name='hdClaimsItemDefectPoints_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdClaimsItemDefectPoints_Save' name='hdClaimsItemDefectPoints_Save' />")
            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td  colspan='2' nowrap width='1%' id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'></a>")
            Response.Write("&nbsp;</td>")

            'Response.Write("<td width='2%' colspan='2' nowrap id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'DisplayHTMLCombo("WorkmanShip_InspectionResultID", "100px")
            'Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspection Levels ===================================================
            'Response.Write("<tr height='24'  name='exCliamItemDetails_DefectDetails' id='exCliamItemDetails_DefectDetails' " _
            '    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
            'Response.Write("<td nowrap align='left' colspan='3' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~33") & "</a>&nbsp;</td>")
            'Response.Write("<td nowrap align='left' width='2%' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;")
            ''If (intAQLFormula > 1) Then
            ''    DisplayHTMLCombo("WorkmanShip_QRInspectionLevel", "100px")
            ''Else : Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("InspectionLevelDescr")))
            ''End If
            'Response.Write("</td>")

            '' ---- Sample Size --------------------------------------------
            'Response.Write("<td nowrap width='3%' colspan='3' id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class='questions Bold'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~231") & "</a>&nbsp;</td>")

            'Response.Write("<td width='2%' colspan='2' nowrap id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;")
            ''If (intAQLFormula > 1) Then
            ''    DisplayHTMLCombo("WorkmanShip_SampleSizeID", "100px", "ClaimsItemDefectPoints_CalcPermissibleDefectPoints()")
            ''Else
            ''    Response.Write("&nbsp;:&nbsp;" & IIf(intAQLFormula < 1, Trim(dtHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr")), Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr"))))
            ''    Response.Write("<input type='hidden' id ='hdWorkmanShip_SampleSizeID' name = 'hdWorkmanShip_SampleSizeID' " & _
            ''        " value='" & IIf(intAQLFormula < 1, Trim(dtHdr.Rows(0).Item("WorkmanShip_SampleSizeID")), Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID"))) & "' ")                '  
            ''End If
            'Response.Write("</td>")
            '' -------------------------------------------------------------

            'Response.Write("</tr>")
            ' =======================================================================================

            ' ================= AQL Levels ==========================================================
            'Response.Write("<tr height='24'  name='exCliamItemDetails_DefectDetails' id='exCliamItemDetails_DefectDetails' " _
            '    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
            'Response.Write("<td nowrap align='left' colspan='3' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~242") & "&nbsp;</td>")
            'Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~133") & "&nbsp;&nbsp;&nbsp;0&nbsp;&nbsp;&nbsp;</td>")

            '' ---- QL Minor -----------------------------------------------
            'Response.Write("<td nowrap width='1%' id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~134") & "</a>&nbsp;</td>")

            'Response.Write("<td width='1%' nowrap id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='left' valign='middle' class='BorderTop BorderRight' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ''If (intAQLFormula > 1) Then
            ''    DisplayHTMLCombo("WorkmanShip_QLMajor", "100px", "ClaimsItemDefectPoints_CalcPermissibleDefectPoints()")
            ''Else
            ''    Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMajorDescr")))
            ''    Response.Write("<input type='hidden' id ='hdWorkmanShip_QLMajor' name = 'hdWorkmanShip_QLMajor' value='" & Trim(dtHdr.Rows(0).Item("QLMajorID")) & "'")
            ''End If
            'Response.Write("</td>")
            '' -------------------------------------------------------------

            '' ---- QL Minor -----------------------------------------------
            'Response.Write("<td nowrap width='1%' id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~135") & "</a>&nbsp;</td>")

            'Response.Write("<td width='2%' colspan='2' nowrap id='exCliamItemDetails_DefectDetails' name='exCliamItemDetails_DefectDetails' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ''If (intAQLFormula > 1) Then
            ''    DisplayHTMLCombo("WorkmanShip_QLMinor", "100px", "ClaimsItemDefectPoints_CalcPermissibleDefectPoints()")
            ''Else
            ''    Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMinorDescr")))
            ''    Response.Write("<input type='hidden' id ='hdWorkmanShip_QLMinor' name = 'hdWorkmanShip_QLMinor' value='" & Trim(dtHdr.Rows(0).Item("QLMinorID")) & "'")
            ''End If
            'Response.Write("</td>")
            '' -------------------------------------------------------------
            'Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Defect Checklist ====================================================
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_ClaimsItemDefectPoints_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "img_ClaimsItemDefectPoints_SelectHelpIcon" & Chr(34) & ", ##SHOW##)"

            Response.Write("<tr id = 'exCliamItemDetails_DefectDetails' name = 'exCliamItemDetails_DefectDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%' class='BorderLeftSilver BorderBottom BorderRightSilver'>")
            Response.Write("<table id='ClaimsItemDefectPoints_Table' name='ClaimsItemDefectPoints_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Defect Point Table===================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exCliamItemDetails_DefectDetails' name = 'exCliamItemDetails_DefectDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exCliamItemDetails_DefectDetails' name = 'exCliamItemDetails_DefectDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtDefectRemarks' name='txtDefectRemarks' class='InputBorder questext2' style='width:99%' rows='4' cols='150' " & IIf(intMode > 0, "", " readonly ") & ">" & Trim(dtHdr.Rows(0).Item("DefectRemarks")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Protected Function BuildClientSideScript_Claims_Item_DefectPoints() As String
            Dim iLoop As Integer
            Dim strSomeScript, sDefectCount, sIsDefect, sDigitalIDs, sDigitalDs As String

            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~275") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "00~53") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "00~01") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~276") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "00~33") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~277") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~278") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~133") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~134") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~135") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~137") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~261") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~11") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~281", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~281", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~283", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~283", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~298", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~298", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~315") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~279", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~279", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~280", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~280", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "00~19") & vbNewLine

            ' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ClaimsItemDefectPoints_setVars(" _
                & " " & intMode & ", '" & Trim(strCSRowID) & "', " & intDefectListType & ", " _
                & " " & IIf((blnCheckList OrElse intDefectListType = 2), "1", "0") & ", " & IIf(blnLinkDigital, 1, 0) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdSubCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdID")) & Chr(34) & ", " _
                & " " & Chr(34) & "" & Chr(34) & ", " _
                & " " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            If blnWorkmanship AndAlso Not IsNothing(dtDefects) Then
                strSomeScript &= " function ClaimsItemDefectPoints_Display() { " & vbNewLine
                For iLoop = 0 To dtDefects.Rows.Count - 1
                    sDefectCount = Val(dtDefects.Rows(iLoop).Item("CriticalDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorDefect"))
                    sIsDefect = Val(dtDefects.Rows(iLoop).Item("CriticalType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorType"))
                    sDigitalIDs = "" : sDigitalDs = ""
                    If blnLinkDigital Then
                        sDigitalIDs = Trim(dtDefects.Rows(iLoop).Item("Digitals"))
                        If Trim(sDigitalIDs) <> "" Then sDigitalDs = GetWorkmanShipDigitals(sDigitalIDs)
                    End If

                    strSomeScript &= "ClaimsItemDefectPoints_addItem(" _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("DefectID")) & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectCode")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectName")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectMessage")), "'", "&#39;") & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("DCLTypeID")) & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DCLTypeDs")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectComments")), "'", "&#39;") & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("SampleRqstCriticalRowID")) & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("POItemHdrCriticalRowID")) & "', " _
                        & " " & Val(dtDefects.Rows(iLoop).Item("RemoveFlag")) & ", " _
                        & " '" & sDefectCount & "', '" & sIsDefect & "', " _
                        & " '" & Val(dtDefects.Rows(iLoop).Item("TotalDefects")) & "', " _
                        & "  '" & sDigitalIDs & "', '" & Replace(sDigitalDs, "'", "&#39;") & "');" & vbNewLine
                Next
                strSomeScript &= "}" & vbNewLine
                strSomeScript &= "setTimeout('ClaimsItemDefectPoints_Display()', 100);" & vbNewLine
            End If
            ' If dtDefects.Rows.Count < 1 Then strSomeScript &= "ClaimsItemDefectPoints_AddNewRow();" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ClaimsItemDefectPoints_SetIndex(ClaimsItemDefectPoints_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Calculate Totals -----------------------------------------------------------------
            ' Total Defects found in this Item
            sDefectCount = Val(FrontObject.ComputeDataTable(dtDefects, "Sum(CriticalDefect)", " 1=1 ")) & "|" & Val(FrontObject.ComputeDataTable(dtDefects, "Sum(MajorDefect)", " 1=1 ")) & "|" & Val(FrontObject.ComputeDataTable(dtDefects, "Sum(MinorDefect)", " 1=1 "))
            iLoop = 0 'sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefect"))
            strSomeScript &= "ClaimsItemDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~647") & Chr(34) & ", " _
                & " " & Chr(34) & "ClaimsItemDefectPoints_TDefectCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine
            'strSomeScript &= "ClaimsItemDefectPoints_CalcDefectCountAll();" & vbNewLine

            ' Total Pieces Found
            iLoop += 1 : sDefectCount = Val(dtHdr.Rows(0).Item("CriticalDefectPieces")) & "|" & Val(dtHdr.Rows(0).Item("MajorDefectPieces")) & "|" & Val(dtHdr.Rows(0).Item("MinorDefectPieces"))
            strSomeScript &= "ClaimsItemDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~648") & Chr(34) & ", " _
                & " " & Chr(34) & "ClaimsItemDefectPoints_PieceCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", " & IIf(intMode > 0, 1, 0) & ");" & vbNewLine

            ' Total Defects found in OTHER Item
            'If intAQLFormula < 1 AndAlso (Val(dtHdr.Rows(0).Item("OCriticalDefect")) + Val(dtHdr.Rows(0).Item("OMajorDefect")) + Val(dtHdr.Rows(0).Item("OMinorDefect")) > 0) Then
            '    iLoop += 1 : sDefectCount = Val(dtHdr.Rows(0).Item("OCriticalDefect")) & "|" & Val(dtHdr.Rows(0).Item("OMajorDefect")) & "|" & Val(dtHdr.Rows(0).Item("OMinorDefect"))
            '    strSomeScript &= "ClaimsItemDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~649") & Chr(34) & ", " _
            '        & " " & Chr(34) & "ClaimsItemDefectPoints_OTHER_TDefectCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine
            'End If

            ' Total Defects Allowed
            iLoop += 1
            'If intAQLFormula < 1 Then
            '    sDefectCount = Val(dtHdr.Rows(0).Item("CritialDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MinorDefectsAllowed"))
            'Else
            '    sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefectsAllowed"))
            'End If
            'strSomeScript &= "ClaimsItemDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~650") & Chr(34) & ", " _
            '        & " " & Chr(34) & "ClaimsItemDefectPoints_TPermissibleDefects" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine

            'If intAQLFormula > 1 Then
            '    strSomeScript &= "setTimeout('ClaimsItemDefectPoints_CalcPermissibleDefectPoints()', " & ((intLoop + 1) * 1000) & ");" & vbNewLine
            'End If
            ' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Function BuildJScript_CliamItemDetails_DefectDetails() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------------
            'scScript.Append(" FillComboFromArray('cboWorkmanShip_InspectionResultID', InspectionResultArray, 'hdWorkmanShip_InspectionResultID'); " & vbNewLine)
            'scScript.Append(" FillComboFromArray('cboWorkmanShip_QRInspectionLevel', InspectionLevelArray, 'hdWorkmanShip_QRInspectionLevel'); " & vbNewLine)
            'scScript.Append(" FillComboFromArray('cboWorkmanShip_SampleSizeID', SampleSizeIDArray, 'hdWorkmanShip_SampleSizeID'); " & vbNewLine)
            'If intAQLFormula > 1 Then scScript.Append(" FillComboFromArray('cboWorkmanShip_QLMajor', QLHdrArray, 'hdWorkmanShip_QLMajor'); " & vbNewLine)
            'If intAQLFormula > 1 Then scScript.Append(" FillComboFromArray('cboWorkmanShip_QLMinor', QLHdrArray, 'hdWorkmanShip_QLMinor'); " & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---- On Workman Ship  -------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ClaimsItemDefectPoints_JS", "Scripts/Claims_Item_DefectPoints.js")
            scScript.Append(BuildClientSideScript_Claims_Item_DefectPoints())
            ' ----------------------------------------------------------------------
            Return scScript

        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPermissibleDefects(ByVal strSampleSizeID As String, ByVal strQLMajorID As String, ByVal strQLMinorID As String) As String
            Dim iMajor, iMinor As Integer
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))

            iMajor = 0 : iMinor = 0
            If Trim(strQLMajorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMajor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMajorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If
            If Trim(strQLMinorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMinor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMinorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If

            Return Format(iMajor, "0") & "|" & Format(iMinor, "0")
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDefectMasterDetails(ByVal strDefectCode As String, ByVal strPOItemID As String, ByVal strActivityID As String, ByVal strCatID As String, ByVal strSubCatgID As String, ByVal strProdID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strRtnVal, strQuery As String
            Dim ds As DataSet
            Dim CommonFxn As CommonLayer.Common
            Dim DicCapFxn As DictionaryCaption
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            DicCapFxn.LoadDictionaryCaption("51")

            ' ------- Set Return Value ------------------------------
            ' Defect ID, Defect Code, Defect Name, Defect Message, IsCritical, IsMajor, IsMonor
            strRtnVal = IIf(intCodeType > 0, "", strDefectCode) _
                & "|" & IIf(intCodeType > 0, strDefectCode, "") _
                & "||##ERROR##|0|0|0|||"
            ' -------------------------------------------------------

            ' ------- Check Blank Code ------------------------------
            If Trim(strDefectCode) = "" Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~306"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Initialize Variables --------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' -------------------------------------------------------

            ' ------- Load Defect Point Details ---------------------
            strQuery = " Select dm.pRowID, dm.Code, dm.DefectName, dm.InspectionStage, dm.chkCritical, dm.chkMajor, dm.chkMinor, DM.recEnable, " & _
                "     ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                " ( Select Count(*) From DefectApplicableMatrix DAM " & _
                "           Where(DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                "		And DAM.CategoryID = '" & Trim(strCatID) & "'  " & _
                "		And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(strSubCatgID) & "')  " & _
                "		And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(strProdID) & "')  " & _
                " ) As ProdCount " & _
                " From DefectMaster DM " & _
                " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQuery &= " And dm.Code = '" & Trim(strDefectCode) & "' "
            Else
                strQuery &= " And dm.pRowID = '" & Trim(strDefectCode) & "' "
            End If
            ds = CommonFxn.GetData(strQuery)
            ' -------------------------------------------------------

            ' ------- Invalid Defect Code ---------------------------
            If ds.Tables(0).Rows.Count < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~307"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Build String ----------------------------------
            strRtnVal = "" & Trim(ds.Tables(0).Rows(0).Item("pRowID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("Code"), "'", "&#39;")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DefectName"), "'", "&#39;")) _
                & "|" & "##ERROR##" _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkCritical"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMajor"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMinor"), "0") _
                & "|" & Trim(ds.Tables(0).Rows(0).Item("DCLTypeID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DCLTypeDs"), "'", "&#39;")) _
                & "|" & ""
            ' -------------------------------------------------------

            ' ------- Defect Code disabled --------------------------
            If ds.Tables(0).Rows(0).Item("recEnable") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~308"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Defect Code not Applicable --------------------
            If ds.Tables(0).Rows(0).Item("ProdCount") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~309"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Defect Code not Applicable --------------------
            'strQuery = Trim(ds.Tables(0).Rows(0).Item("InspectionStage"))
            'If Val(strQuery) > 0 Then
            '    strQuery = Mid(strQuery, Val(Mid(strActivityID, 5, 6)), 1)
            '    If Val(strQuery) < 1 Then
            '        strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~311"))
            '        Return strRtnVal
            '    End If
            'End If
            ' -------------------------------------------------------

            strRtnVal = Replace(strRtnVal, "##ERROR##", "")
            Return strRtnVal
        End Function

        Private Function GetCliamItemDetails_DefectDetails() As Boolean
            If Not blnWorkmanship OrElse IsNothing(dtDefects) Then Return False
            Dim blnDirty As Boolean
            Dim strTemp, strVal, sDefectID, sSmplRqstCriticalID, sPOItemHdrCriticalID, arrTemp(), arr() As String
            Dim i, intDefect0, intDefect1, intDefect2 As Integer
            Dim dr(), Ndr As DataRow

            strTemp = Request("hdClaimsItemDefectPoints_Save")

            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            intDefect0 = 0 : intDefect1 = 0 : intDefect2 = 0
            For i = 0 To arrTemp.Length - 1
                arr = Split(arrTemp(i), "!~|")
                If arr.Length < 17 Then ReDim Preserve arr(16)
                intDefect0 += Val(arr(8)) : intDefect1 += Val(arr(9)) : intDefect2 += Val(arr(10))

                ' -- Set DefectID & SampleRqstCriticalID & POItemHdrCriticalID ---------
                strVal = Trim(arr(0)) : sDefectID = "" : sSmplRqstCriticalID = "" : sPOItemHdrCriticalID = ""
                If strVal.StartsWith("#") Then
                    sSmplRqstCriticalID = Trim(Replace(strVal, "#", "")) : strVal = "SampleRqstCriticalRowID = '" & Trim(sSmplRqstCriticalID) & "'"
                ElseIf strVal.StartsWith("~") Then
                    sPOItemHdrCriticalID = Trim(Replace(strVal, "~", "")) : strVal = "POItemHdrCriticalRowID = '" & Trim(sPOItemHdrCriticalID) & "' "
                ElseIf LCase(strVal) = "null" Then
                    strVal = "pRowID = '" & Trim(arr(1)) & "' "
                Else : sDefectID = strVal : strVal = "DefectID = '" & Trim(sDefectID) & "' "
                End If
                dr = dtDefects.Select(strVal)
                ' ----------------------------------------------------------------------

                ' -- Set Value to Data Table--------------------------------------------
                If dr.Length < 1 Then
                    Ndr = dtDefects.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("DefectID") = Trim(sDefectID)
                    Ndr.Item("DefectCode") = Trim(arr(2))
                    Ndr.Item("DefectName") = Trim(arr(3))
                    Ndr.Item("DefectMessage") = Trim(arr(4))
                    Ndr.Item("CriticalType") = Val(arr(5))
                    Ndr.Item("MajorType") = Val(arr(6))
                    Ndr.Item("MinorType") = Val(arr(7))
                    Ndr.Item("CriticalDefect") = Val(arr(8))
                    Ndr.Item("MajorDefect") = Val(arr(9))
                    Ndr.Item("MinorDefect") = Val(arr(10))
                    Ndr.Item("TotalDefects") = Val(arr(11))
                    Ndr.Item("DCLTypeID") = Trim(arr(12))
                    Ndr.Item("DCLTypeDs") = Trim(arr(13))
                    Ndr.Item("DefectComments") = Trim(arr(14))
                    Ndr.Item("SampleRqstCriticalRowID") = Trim(sSmplRqstCriticalID)
                    Ndr.Item("POItemHdrCriticalRowID") = Trim(sPOItemHdrCriticalID)
                    Ndr.Item("Digitals") = Trim(arr(15))
                    Ndr.Item("RemoveFlag") = Val(arr(16))
                    Ndr.Item("recDirty") = 1
                    dtDefects.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    If dr(0).Item("DefectID") <> Trim(sDefectID) _
                            OrElse dr(0).Item("DefectCode") <> Trim(arr(2)) _
                            OrElse dr(0).Item("DefectName") <> Trim(arr(3)) _
                            OrElse dr(0).Item("DefectMessage") <> Trim(arr(4)) _
                            OrElse dr(0).Item("CriticalType") <> Val(arr(5)) _
                            OrElse dr(0).Item("MajorType") <> Val(arr(6)) _
                            OrElse dr(0).Item("MinorType") <> Val(arr(7)) _
                            OrElse dr(0).Item("CriticalDefect") <> Val(arr(8)) _
                            OrElse dr(0).Item("MajorDefect") <> Val(arr(9)) _
                            OrElse dr(0).Item("MinorDefect") <> Val(arr(10)) _
                            OrElse dr(0).Item("TotalDefects") <> Val(arr(11)) _
                            OrElse dr(0).Item("DCLTypeID") <> Trim(arr(12)) _
                            OrElse dr(0).Item("DCLTypeDs") <> Trim(arr(13)) _
                            OrElse dr(0).Item("DefectComments") <> Trim(arr(14)) _
                            OrElse dr(0).Item("Digitals") <> Trim(arr(15)) _
                            OrElse dr(0).Item("RemoveFlag") <> Val(arr(16)) Then

                        dr(0).Item("DefectID") = Trim(sDefectID)
                        dr(0).Item("DefectCode") = Trim(arr(2))
                        dr(0).Item("DefectName") = Trim(arr(3))
                        dr(0).Item("DefectMessage") = Trim(arr(4))
                        dr(0).Item("CriticalType") = Val(arr(5))
                        dr(0).Item("MajorType") = Val(arr(6))
                        dr(0).Item("MinorType") = Val(arr(7))
                        dr(0).Item("CriticalDefect") = Val(arr(8))
                        dr(0).Item("MajorDefect") = Val(arr(9))
                        dr(0).Item("MinorDefect") = Val(arr(10))
                        dr(0).Item("TotalDefects") = Val(arr(11))
                        dr(0).Item("DCLTypeID") = Trim(arr(12))
                        dr(0).Item("DCLTypeDs") = Trim(arr(13))
                        dr(0).Item("DefectComments") = Trim(arr(14))
                        dr(0).Item("Digitals") = Trim(arr(15))
                        dr(0).Item("RemoveFlag") = Val(arr(16))
                        dr(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
            ' -----------------------------------------------------------------
        End Function

        Private Function SaveCliamItemDetails_DefectDetails(ByRef strQryUpdate As String, ByRef strDtl_QryUpdate As String) As Boolean
            If Not blnWorkmanship OrElse IsNothing(dtDefects) Then Return True
           
            ' ------- Save Defect Points --------------------------------------
            Dim strNewID As String

            For intLoop = 0 To dtDefects.Rows.Count - 1
                strNewID = Trim(dtDefects.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then     ' Insert 
                    If Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" AndAlso dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                            AndAlso (blnCheckList OrElse Trim(dtDefects.Rows(intLoop).Item("DefectComments")) <> "" _
                                    OrElse (Val(dtDefects.Rows(intLoop).Item("CriticalDefect")) + Val(dtDefects.Rows(intLoop).Item("MajorDefect")) + Val(dtDefects.Rows(intLoop).Item("MinorDefect"))) > 0) Then
                        strNewID = CommonFxn.GenerateNewID("ClaimItemDefectList")

                        strQry = " INSERT INTO ClaimItemDefectList ( pRowID, LocID, ClaimItemDtlID, " & _
                            "   DefectID, DefectName, DCLTypeID, DefectComments, " & _
                            "   CriticalDefect, MajorDefect, MinorDefect, CriticalType, MajorType, MinorType, " & _
                            "   SampleRqstCriticalRowID, POItemHdrCriticalRowID, Digitals, recAddDt, recDt, recAddUser, recUser) " & _
                            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strCSRowID & "',  " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) & "'") & ", " & _
                            " '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("SampleRqstCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("SampleRqstCriticalRowID")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("POItemHdrCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("POItemHdrCriticalRowID")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("Digitals")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("Digitals")), "'", "''") & "'") & ", " & _
                            " getdate(), getdate(),'" & Trim(CommonFxn.User.ID) & "','" & Trim(CommonFxn.User.ID) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" AndAlso dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                            AndAlso (blnCheckList OrElse Trim(dtDefects.Rows(intLoop).Item("DefectComments")) <> "" _
                                    OrElse (Val(dtDefects.Rows(intLoop).Item("CriticalDefect")) + Val(dtDefects.Rows(intLoop).Item("MajorDefect")) + Val(dtDefects.Rows(intLoop).Item("MinorDefect"))) > 0) Then
                        strQry = " UPDATE ClaimItemDefectList SET " & _
                            " DefectID = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) & "'") & ", " & _
                            " DefectName = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " DCLTypeID = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) & "'") & ", " & _
                            " DefectComments = '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                            " CriticalDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                            " MajorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                            " MinorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                            " CriticalType = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                            " MajorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                            " MinorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                            " Digitals = " & IIf(Trim(dtDefects.Rows(intLoop).Item("Digitals")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("Digitals")), "'", "''") & "'") & "," & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " WHERE pRowID = '" & strNewID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        strQry = " Delete ClaimItemDefectList Where pRowID = '" & strNewID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function

        Private Function GetWorkmanShipDigitals(ByVal sDigitalIds As String) As String
            If Not blnLinkDigital OrElse Trim(sDigitalIds) = "" Then Return ""
            Dim sQry, sRtnVal As String
            Dim iLoop As Integer
            Dim ds As DataSet

            sQry = "SELECT pRowID, ISNULL(Title,'') As ImageTitle, ISNULL(ImageName,'') As ImageName, " & _
                " ImageSymbol = (CASE WHEN ISNULL(ImageSymbol,'') <> '' THEN ISNULL(ImageSymbol,'') ELSE '[' + dbo.GetCharSequence(ISNULL(ImageSqn,0), 0) +']' END) " & _
                " FROM ClaimItemDtl_Image " & _
                " WHERE pRowID in ('" & Replace(sDigitalIds, ",", "', '") & "') " & _
                " ORDER BY PATINDEX('%'+ pRowID + '%', '" & sDigitalIds & "') "

            ds = CommonFxn.GetData(sQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return ""

            sRtnVal = ""

            For iLoop = 0 To ds.Tables(0).Rows.Count - 1
                If Trim(ds.Tables(0).Rows(iLoop).Item("ImageSymbol")) = "" Then Continue For
                sRtnVal &= IIf(Trim(sRtnVal) <> "", ", ", "") & "<abbr onclick=javascript:jsOpenImage(" & Chr(34) & Trim(ds.Tables(0).Rows(iLoop).Item("ImageName")) & Chr(34) & ") title=" & Chr(34) & Trim(ds.Tables(0).Rows(iLoop).Item("ImageTitle")) & Chr(34) & " style=" & Chr(34) & "cursor: pointer;" & Chr(34) & " >" & Trim(ds.Tables(0).Rows(iLoop).Item("ImageSymbol")) & "</abbr>"
            Next
            Return sRtnVal
        End Function
#End Region

#Region " Digital Images "
        Private Sub LoadQRItemDetails_DigitalImage()
            If Not blnDigital Then Return

            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.Title,'') As ImgTitle, ISNULL(QRDtl.ImageSymbol,'') As ImageSymbol," & _
                "       ISNULL(QRDtl.ImageName,'') As ImgName, ISNULL(QRDtl.ImageExtn,'') As ImageExtn, " & _
                "       dbo.GetCharSequence(ISNULL(QRDtl.ImageSqn,0), 0) As ImageSqn, 1 As IsSelected, 0 As recDirty " & _
                " FROM ClaimItemDtl_Image QRDtl " & _
                " INNER JOIN ClaimItemDtl QRHdr on QRHdr.pRowID = QRDtl.ClaimItemDtlID " & _
                " WHERE QRDtl.ClaimItemDtlID = '" & Trim(strCSRowID) & "' " & _
                " ORDER BY QRDtl.pRowID "
            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtDigitalImage = ds.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_DigitalImage()
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CliamItemDetails_Digitals")
            Dim iRow, iCol, iNoOfRow, iNoOfCol As Integer
            Dim strRowID, strDefaultImageRowID As String

            ' ----- Identify Defualt Image Row ID -----------------------------
            strDefaultImageRowID = Trim(sDefaultImageRowID)
            If Trim(strDefaultImageRowID) = "" AndAlso Not IsNothing(dtDigitalImage) AndAlso dtDigitalImage.Rows.Count > 0 Then strDefaultImageRowID = Trim(dtDigitalImage.Rows(0).Item("pRowID"))
            ' -----------------------------------------------------------------
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CliamItemDetails_Digitals")
            Response.Write("<table name='exHdrCliamItemDetails_Digitals' id='exHdrCliamItemDetails_Digitals' " & _
                    " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                    " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ================= Table Caption =======================================================
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' alt='' " & _
                    " onclick='ShowTreeByID(" & Chr(34) & "CliamItemDetails_Digitals" & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                             "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCliamItemDetails_Digitals' id='exImgCliamItemDetails_Digitals' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblCliamItemDetails_Digitals' name='anctblCliamItemDetails_Digitals' " & _
                        " href='javascript:ShowTreeByID(" & Chr(34) & "CliamItemDetails_Digitals" & Chr(34) & ")' " & _
                        " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~261"))
            Response.Write("<input type='hidden' id='hdDigitalImage_Default' name='hdDigitalImage_Default' value='" & strDefaultImageRowID & "' />")
            If Not IsNothing(dtDigitalImage) Then If dtDigitalImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtDigitalImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdSaveDigitalImage' name='hdSaveDigitalImage' value = '' />")
            Response.Write("</td>")

            ' -- Add ------------------------------------------------------
            Response.Write("<td nowrap width='1%' name='exCliamItemDetails_Digitals_0' id='exCliamItemDetails_Digitals_0' " & _
                        " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                        " align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:Upload_DigitalImages()'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~01") & "</a>&nbsp;")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= List of Images ======================================================
            Response.Write("<tr name='exCliamItemDetails_Digitals_1' id='exCliamItemDetails_Digitals_1' " & _
                        " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' align='center' class='BorderLeftSilver BorderRightSilver questext2'>")

            iNoOfCol = 4 : intLoop = 0 : iNoOfRow = 0
            If Not IsNothing(dtDigitalImage) Then iNoOfRow = dtDigitalImage.Rows.Count / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtDigitalImage.Rows.Count Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr>")
                Do While iCol < iNoOfCol
                    Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver BorderTopSilver'>")
                    If Not IsNothing(dtDigitalImage) AndAlso intLoop < dtDigitalImage.Rows.Count Then
                        strRowID = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))
                        Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                        Response.Write("<tr>")

                        '-- Set Default ---------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTopSilver'>")
                        Response.Write("<Input type='radio' id='rbDigitalImage_Default_" & strRowID & "' name='rbDigitalImage_Default' value = '" & Trim(strRowID) & "' " & _
                            " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rbDigitalImage_Default" & Chr(34) & "," & Chr(34) & "hdDigitalImage_Default" & Chr(34) & "," & Chr(34) & Trim(strRowID) & Chr(34) & ")' " & _
                            " " & IIf(Trim(strRowID) = Trim(strDefaultImageRowID), " checked ", "") & "  " & _
                            " " & IIf(intMode > 0, " ", " disabled ") & " />")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Sqn -----------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<span class='questext2 Bold'>[" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImageSqn")) & "]</span>")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Symbol --------------------------------------------------
                        Response.Write("<td nowrap width='20%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<input type='text' id='txtDigitalImage_ImageSymbol_" & intLoop & "' name='txtDigitalImage_ImageSymbol_" & intLoop & "' " & _
                            " value ='" & FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol"))) & "' " & _
                            " " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder questext2 Bold' style='width:98%;text-align:center' />")
                        Response.Write("<input type='hidden' id='hdDigitalImage_RowID_" & intLoop & "' name='hdDigitalImage_RowID_" & intLoop & "' value ='" & Trim(strRowID) & "' /> ")
                        Response.Write("<input type='hidden' id='hdDigitalImage_ImgName_" & intLoop & "' name='hdDigitalImage_ImgName_" & intLoop & "' value ='" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & "' /> ")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Title Column --------------------------------------------------
                        Response.Write("<td nowrap width='77%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<input type='text' id='txtDigitalImage_ImgTitle_" & intLoop & "' name='txtDigitalImage_ImgTitle_" & intLoop & "' " & _
                            " value ='" & FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle"))) & "' " & _
                            " " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder questext2 Bold' style='width:98%;text-align:center' />")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        ' -- Include CheckBox ---------------------------------------------
                        Response.Write("<td nowrap align='left' valign='top' class='BorderTopSilver'>")
                        If intMode <> 0 Then
                            Response.Write("<input type='checkbox' id='chkDigitalImage_Include_" & intLoop & "' id='chkDigitalImage_Include_" & intLoop & "' " & _
                                " " & IIf(dtDigitalImage.Rows(intLoop).Item("IsSelected") > 0, " checked ", "") & " value='" & Trim(strRowID) & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------
                        Response.Write("</tr>")

                        '--- Show Image ---------------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td width='100%' colspan='5' align='center' valign='top' class='BorderTopSilver' width='100%'>")
                        Response.Write("<a href='javascript:jsOpenImage(" & Chr(34) & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & Chr(34) & ")' >")
                        Response.Write(" <img id='ImgDigitalImage_ImgName_" & intLoop & "' name='ImgDigitalImage_ImgName_" & intLoop & "' alt='' " & _
                                       " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/blank.gif' " & _
                                       " style='margin-top: 2px; cursor: pointer' border='0' />")
                        Response.Write("</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' -----------------------------------------------------------------

                        Response.Write("</table>")
                    Else : Response.Write("&nbsp;")
                    End If

                    Response.Write("</td>")
                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While
            Response.Write("</table>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>")
            Response.Write("<input type='hidden' id='hdImgDigitalImage_Length' name = 'hdImgDigitalImage_Length' value = '" & intLoop & "' />")
            Response.Write("<input type='hidden' id='hdCliamItemDetails_Digitals_Length' name='hdCliamItemDetails_Digitals_Length' value='2' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            ' =======================================================================================

        End Sub

        Private Function BuildJScript_QRItemDetails_DigitalImages() As System.Text.StringBuilder
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            Dim strVal1, strVal2 As String
            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\##IMGNAME##"
            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                & "?ImageName=" & Replace(strVal1, "\", "\\")
            strVal1 &= "&Width=180&Height=100"

            ' -- Image Load ----------------------------------------------------
            scScript.Append("DigitalImages_Load(0);" & vbNewLine)
            scScript.Append("function DigitalImages_Load(iRow) { " & vbNewLine)
            scScript.Append("  var sVal = '', iLength = 0;" & vbNewLine)
            scScript.Append("   iLength = getInteger(GetValueByID('hdImgDigitalImage_Length')); " & vbNewLine)
            scScript.Append("   if(iRow >= iLength)  return; " & vbNewLine)
            scScript.Append("   sVal = GetValueByID('hdDigitalImage_ImgName_' + iRow);" & vbNewLine)
            scScript.Append("   if(!IsBlank(sVal)) { " & vbNewLine)
            scScript.Append("      sVal = strTrans('" & strVal1 & "','##IMGNAME##', sVal); " & vbNewLine)
            scScript.Append("      SetAttributeByID('ImgDigitalImage_ImgName_' + iRow, '', 'src', sVal); " & vbNewLine)
            scScript.Append("      iRow++; " & vbNewLine)
            scScript.Append("      if(iRow < iLength) setTimeout( function() {DigitalImages_Load(iRow);},20); " & vbNewLine)
            scScript.Append("   } " & vbNewLine)
            scScript.Append("}  " & vbNewLine)
            ' -----------------------------------------------------------------

            ' -- Get Object Values to Save ------------------------------------
            scScript.Append("function jsOnSave_DigitalImages() { " & vbNewLine)
            scScript.Append("   var i, iLength = 0, sSaveStr='', jFldSep = '!~|';" & vbNewLine)
            scScript.Append("   iLength = getInteger(GetValueByID('hdImgDigitalImage_Length')); " & vbNewLine)

            scScript.Append("   for(i=0; i < iLength; i++) {" & vbNewLine)
            scScript.Append("       sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine)
            scScript.Append("          + GetValueByID('hdDigitalImage_RowID_' + i) " & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('txtDigitalImage_ImgTitle_' + i)" & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('txtDigitalImage_ImageSymbol_' + i)" & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('chkDigitalImage_Include_' + i , 'nchk');" & vbNewLine)
            scScript.Append("   } // for " & vbNewLine)

            scScript.Append("   SetValueByID('hdSaveDigitalImage', '', sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' -- Upload A Image -----------------------------------------------
            scScript.Append("function Upload_DigitalImages() { " & vbNewLine)
            If Not IsNothing(dtHdr) AndAlso dtHdr.Rows.Count > 0 Then
                strVal1 = "" & "|" & strCSRowID & "|" & Trim(sDefaultImageRowID)

                strVal2 = "Claim Item Detail No." & "~" & FrontObject.removeZeros(strCSRowID, 3)

                strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~39") & "~" & Trim(dtHdr.Rows(0).Item("BuyerPONo"))

                strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~51") & "~" & Trim(dtHdr.Rows(0).Item("CustomerItemRef")) 'IIf(Trim(dtHdr.Rows(0).Item("CustomerItemRef")) <> "", Trim(dtHdr.Rows(0).Item("CustomerItemRef")), FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("ItemNo")), 2))
                If Trim(dtHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~645") & "~" & Trim(dtHdr.Rows(0).Item("ColorDescrDtl"))
                scScript.Append(" jsShowUploadExpress('69', '" & Trim(strVal1) & "', '" & FrontObject.FixURL(strVal2, False) & "','" & strOptionID & "','" & btnSubmit.ClientID & "','left~bottom');" & vbNewLine)
            End If
            ' -----------------------------------------------------------------
            scScript.Append("}" & vbNewLine)
            Return scScript
        End Function

        Private Function GetQRItemDetails_DigitalImage() As Boolean
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return False
            Dim blnDirty As Boolean
            ' ------- GET Header Details --------------------------------------
            'FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefaultImageRowID", Trim(Request("hdDigitalImage_Default")), False)
            If sDefaultImageRowID <> Trim(Request("hdDigitalImage_Default")) Then sDefaultImageRowID = Trim(Request("hdDigitalImage_Default"))
            ' -----------------------------------------------------------------

            Dim drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Digital Images --------------------------------------
            arrRowDetail = Split(Request("hdSaveDigitalImage"), "|~!")
            If IsNothing(arrRowDetail) Then Return False

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 4 Then ReDim Preserve arrDetails(3)
                drDetails = dtDigitalImage.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("ImgTitle")) <> Trim(arrDetails(1)) _
                            Or Trim(drDetails(0).Item("ImageSymbol")) <> Trim(arrDetails(2)) _
                            Or Val(drDetails(0).Item("IsSelected")) <> Val(arrDetails(3)) Then
                        drDetails(0)("ImgTitle") = Trim(arrDetails(1))
                        drDetails(0)("ImageSymbol") = Trim(arrDetails(2))
                        drDetails(0)("IsSelected") = Val(arrDetails(3))
                        drDetails(0)("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
            ' -----------------------------------------------------------------
        End Function

        Private Function SaveQRItemDetails_DigitalImage(ByRef strQryUpdate As String) As Boolean
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return True

            Dim drRow As DataRow()
            ' ------- Query to Save Header Details ----------------------------
            drRow = dtDigitalImage.Select("recDirty > 0 And IsSelected < 1 And pRowID = '" & Trim(sDefaultImageRowID) & "' ")
            If drRow.Length < 1 Then
                strQryUpdate = "Update ClaimItemDtl Set DefaultImageRowID = " & IIf(Trim(sDefaultImageRowID) = "", "NULL", "'" & Trim(sDefaultImageRowID) & "'") & _
                    " WHERE pRowID = '" & Trim(strCSRowID) & "' "
                If CommonFxn.ExecuteQuery(strQryUpdate) < 0 Then Return False
            End If
            ' -----------------------------------------------------------------

            ' ------- Save On-site Test Description ---------------------------
            For intLoop = 0 To dtDigitalImage.Rows.Count - 1
                strQry = ""
                If Val(dtDigitalImage.Rows(intLoop).Item("recDirty")) > 0 And Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) <> "" Then
                    If Val(dtDigitalImage.Rows(intLoop).Item("IsSelected")) > 0 Then
                        strQry = " UPDATE ClaimItemDtl_Image SET " & _
                            "   Title = " & IIf(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")) = "", "NULL", "'" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")), "'", "''") & "'") & ",  " & _
                            "   ImageSymbol = " & IIf(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol")) = "", "NULL", "'" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol")), "'", "''") & "'") & ",  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' "
                    Else
                        If (Trim(sDefaultImageRowID) = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))) Then
                            strQry = " UPDATE ClaimItemDtl SET DefaultImageRowID = NULL WHERE pRowID = '" & Trim(strCSRowID) & "' "
                        End If
                        strQry &= " DELETE ClaimItemDtl_Image WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' "
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Common Functions"
        Private Sub DisplayHTMLCombo(ByVal sObject As String, Optional ByVal sWidth As String = "100%", Optional ByVal sOnChange As String = "", Optional ByVal strFeedObjName As String = "")
            'Dim strStyle As String
            'If Trim(sOnChange) = "" Then
            '    sOnChange = "SetComboBoxByID(" & Chr(34) & "cbo" & sObject & "" & Chr(34) & "," & Chr(34) & "hd" & sObject & "" & Chr(34) & "," & Chr(34) & Chr(34) & ")"
            'End If
            'Response.Write("<input type='hidden' name='hd" & sObject & "' id='hd" & sObject & "' value='" & Trim(dtQRItemHdr.Rows(0).Item(sObject)) & "' />")
            'Response.Write("&nbsp;<select id='cbo" & sObject & "' name='cbo" & sObject & "' " _
            '    & " " & IIf(intMode > 0, " onchange='" & sOnChange & "'  ", " disabled ") & " " _
            '    & " class='InputBorder questext2' style='width:" & sWidth & ";'></select>&nbsp;")

            'strStyle = "display:none;"
            'If blnSampleSizeCode AndAlso Trim(strFeedObjName) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item(sObject)) = "" AndAlso Val(dtQRItemHdr.Rows(0).Item(strFeedObjName)) > 0 Then strStyle = ""
            'DisplayHTMLText(strFeedObjName, 10, "40px", 0, , , strStyle)

        End Sub

        Private Sub DisplayHTMLText(ByVal sObject As String, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            Dim sValue, sBlur As String

            'If iPrecision >= 0 Then
            '    sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
            '    sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
            '    If Trim(sObject) = "" OrElse IsDBNull(dtQRItemHdr.Rows(0).Item(sObject)) Then
            '        sValue = "NA"
            '    Else : sValue = Format(Val(dtQRItemHdr.Rows(0).Item(sObject)), sValue)
            '    End If
            'Else
            '    sBlur = ""
            '    If Trim(sObject) = "" OrElse IsDBNull(dtQRItemHdr.Rows(0).Item(sObject)) Then
            '        sValue = "NA"
            '    Else : sValue = Replace(Trim(dtQRItemHdr.Rows(0).Item(sObject)), "'", "&#39;")
            '    End If
            'End If
            'If Trim(sOnChange) = "" Then sOnChange = sBlur
            'sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            'Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
            '    & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
            '    & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
            '    & " style='" & sStyle & "' />")
        End Sub

        Private Sub DisplayHTMLNumText(ByVal sObject As String, ByVal dValue As Double, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            'Dim sValue, sBlur As String
            'If Trim(sObject) = "" Then Exit Sub

            'sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
            'sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
            'sValue = Format(dValue, sValue)

            'If Trim(sOnChange) = "" Then sOnChange = sBlur

            'sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            'Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
            '    & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
            '    & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
            '    & " style='" & sStyle & "' />")
        End Sub
#End Region

#Region " Load Supplier Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function getSupplier(ByVal POHdrID As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' ======= Load Sample Request Header Record =======================================================

            strQry = " Select ISNULL(Hdr.VendorID, '') As VendorID, ISNULL(Ven.DisplayName, '') as Vendor " & _
                " From POHdr Hdr " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                " WHERE Hdr.pRowID = '" & Trim(POHdrID) & "'"
            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)

            getSupplier = ds.Tables(0).Rows(0).Item("VendorID") & "|" & ds.Tables(0).Rows(0).Item("Vendor")
        End Function

#End Region

#Region " Client Side Script "
        Private Function BuildClientSideScript_Claims_Item_QualityControl() As String

            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Initialize Grid And Put Heading --------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_Item_QualityControlJS", "Scripts/Claims_Item_QualityControl.js")
            strSomeScript &= "Claims_Item_QualityControl_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & sC1Win & "'," & _
                            "'" & strCSRowID & "'," & iRowIndex & ",'" & strPODtlID & "','" & strSampleHdrID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.Claims_Item_QualityControl,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('Claims_Item_QualityControl', Claims_Item_QualityControl, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------    

            '' ----------------------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_Item_QualityControl() & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(BuildJScript_CliamItemDetails_DefectDetails())
            '' ----------------------------------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(BuildJScript_QRItemDetails_DigitalImages())
            '' ----------------------------------------------------------------------

            sbScript.Append(" function getRoundFloat(oObj, iDecimal) {" & vbNewLine)
            sbScript.Append("       oObj.value = roundfloat(getNumeric(oObj.value), iDecimal); " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" function putfilepath() { " & vbNewLine)
            sbScript.Append("   var i, xFile, xst; " & vbNewLine)
            sbScript.Append("   if (!IsBlank(GetValueByID('inpfileup'))) { " & vbNewLine)
            sbScript.Append("        xFile = GetValueByID('inpfileup'); " & vbNewLine)
            sbScript.Append("        SetValueByID('hdFilePath', '', xFile); " & vbNewLine)
            sbScript.Append("        xst = xFile.split('\\'); " & vbNewLine)
            sbScript.Append("         xFile = xst[xst.length - 1]; " & vbNewLine)
            sbScript.Append("         xst = xFile.split('.'); " & vbNewLine)
            sbScript.Append("         for (i = 0, xFile = ''; i < xst.length - 1; i++) xFile += (IsBlank(xFile) ? '' : '.') + xst[i]; " & vbNewLine)
            sbScript.Append("         SetValueByID('txtTitle','',xFile); " & vbNewLine)
            sbScript.Append("       } " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            '' ----------------------------------------------------------------------

            '' --- Help Selected --------------------------------------------------------------------
            sbScript.Append(" function PO_HelpSelected() { " & vbNewLine)
            sbScript.Append("     var i, arr, sReturnIDs, sBuyerPONo, dPODt = ''; " & vbNewLine)
            sbScript.Append("     sBuyerPONo = GetValueByID('hdPO_AddRowDs'); " & vbNewLine)
            sbScript.Append("     sReturnIDs = GetValueByID('hdPO_AddRowID'); " & vbNewLine)
            sbScript.Append("     if (IsBlank(sReturnIDs)) return; " & vbNewLine)
            sbScript.Append("     SetValueByID('hdPO_AddRowID', '', ''); SetValueByID('hdPO_AddRowDs', '', ''); " & vbNewLine)

            'sbScript.Append("     sBuyerPONo = strTrans(strTrans(sBuyerPONo, ''', '&#39;'), '//', '/'); " & vbNewLine)
            sbScript.Append("     sReturnIDs = strTrans(sReturnIDs, '//', '/'); " & vbNewLine)
            sbScript.Append("     arr = sReturnIDs.split('|'); " & vbNewLine)
            sbScript.Append("     sPORowID = allTrim(arr[0]); " & vbNewLine)
            sbScript.Append("     if (IsBlank(sPORowID)) return; " & vbNewLine)
            sbScript.Append("     SetValueByID('txtPONo', '', sBuyerPONo); " & vbNewLine)
            sbScript.Append("     SetValueByID('hdPONo', '', sBuyerPONo); " & vbNewLine)
            sbScript.Append("     SetValueByID('hdPOHdrId', '', sPORowID); " & vbNewLine)
            sbScript.Append("     SetValueByID('hdPOHdrId2', '', sPORowID); " & vbNewLine)
            sbScript.Append("     strMsg = AjaxObj.getSupplier(sPORowID).value; " & vbNewLine)

            sbScript.Append("     if (strMsg == null || IsBlank(strMsg)) return; " & vbNewLine)
            sbScript.Append("     arr = strMsg.split('|'); " & vbNewLine)
            sbScript.Append("     SetValueByID('hdVendorID', '', allTrim(arr[0])); " & vbNewLine)
            sbScript.Append("     SetValueByID('txtSupplierName', '', allTrim(arr[1])); " & vbNewLine)
            sbScript.Append("     SetAttributeByID('imgVendorHelp', '', 'display', 'none');  " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append("function PO_ONChange() { " & vbNewLine)
            sbScript.Append("    var strMsg='', sBuyerPONo, sNewBuyerPONo; " & vbNewLine)
            sbScript.Append("    sNewBuyerPONo = GetValueByID('txtPONo'); " & vbNewLine)
            sbScript.Append("    sBuyerPONo = GetValueByID('hdPONo'); " & vbNewLine)

            sbScript.Append("    if (sNewBuyerPONo != sBuyerPONo) { " & vbNewLine)
            sbScript.Append("        SetValueByID('hdPOHdrId', '', ''); " & vbNewLine)
            sbScript.Append("        SetAttributeByID('imgVendorHelp', '', 'display', ''); " & vbNewLine)
            sbScript.Append("    } " & vbNewLine)
            sbScript.Append("    else { " & vbNewLine)
            sbScript.Append("        SetValueByID('hdPOHdrId', '', GetValueByID('hdPOHdrId2')); " & vbNewLine)
            sbScript.Append("        SetAttributeByID('imgVendorHelp', '', 'display', 'none');  " & vbNewLine)
            sbScript.Append("    } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            sbScript.Append(" function callSubmit() { " & vbNewLine)
            sbScript.Append(" // Validation " & vbNewLine)
            sbScript.Append(" if(ClaimsItemDefectPoints_Save()) " & vbNewLine)
            sbScript.Append(" if(jsOnSave_DigitalImages()) " & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnSubmit', '', 'click'); " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            'If blnWorkmanship AndAlso intAQLFormula > 1 Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable("QL"), "QLHdr"))
            If blnWorkmanship Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("500", "", "", "", ""), "ClaimsItemDefectPoints_DCLType", , "[General]"))

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '1300~850'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Me.Title) & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------      

            ' -- Open Image ---------------------------------------------------  
            sbScript.Append("function jsOpenImage(sImageName, sImageTitle, IsImage) { " & vbNewLine)
            sbScript.Append("   var iLeft, iTop, iWidth, iHeight;" & vbNewLine)
            sbScript.Append("   iWidth = screen.availWidth - 200; " & vbNewLine)
            sbScript.Append("   iHeight = screen.availHeight - 100; " & vbNewLine)
            sbScript.Append("   iLeft = (screen.availWidth - iWidth) / 2; if(iLeft < 10) iLeft = 10;" & vbNewLine)
            sbScript.Append("   iTop = (screen.availHeight - iHeight - 60) / 2; if(iTop < 10) iTop = 10;" & vbNewLine)
            sbScript.Append("   if(IsImage > 0) {" & vbNewLine)
            sbScript.Append("       OpenFormParamEx('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "Claim/' + sImageName," _
                                          & "'','','toolbar=no, status=no, scrollbars=yes, width=' + iWidth + ', height=' + iHeight + ', top=' + iTop + ', left=' + iLeft)" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else{" & vbNewLine)
            sbScript.Append("       OpenFormParamEx('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "QRImages/' + sImageName," _
                                         & "'','','toolbar=no, status=no, scrollbars=yes, width=' + iWidth + ', height=' + iHeight + ', top=' + iTop + ', left=' + iLeft)" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
