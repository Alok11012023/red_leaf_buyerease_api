
Namespace BuyerEaseBH

    Partial Class UploadMultipleFile
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DicCapFxn As DictionaryCaption

        Public dsAssoEncl, dsTemp, dsContact As DataSet
        Public dtHdr, dtEnclosure As DataTable
        Public dr() As DataRow
        Public strpRowID, strContextID, strEnclRowID, strEnclType, strShowInTran, strIsImportant As String

        Public sC1Win, strOptionID, strContextGroup, strContextType, strParamInfo, strSetText, strQry, strBtnPostBack, strPosition, arrParamString(), arrParamText(), sParam0, sScript, sTitle, strValue, strValue2 As String
        Public intMode, intIsMandatory, intSaveSuccess, intDtFormat As Integer
        Public blnViewPrivateEncl As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UploadMultipleFile))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            cssUploadify.Attributes.Add("href", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Uploadify/uploadify.css")
            cssUploadifyProgressBar.Attributes.Add("href", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Uploadify/css3-progress-bar.css")
            Session("fileIndex") = 0

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strContextGroup = Trim(Request("ContextGroup"))
            strContextType = Trim(Request("ContextType"))
            strEnclType = Trim(Request("EnclType"))
            strShowInTran = Trim(Request("ShowInTran"))
            strIsImportant = Trim(Request("IsImportant"))
            'intIsMandatory = Val(Request("IsMandatory"))
            strParamInfo = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strBtnPostBack = FrontObject.FixURL(Trim(Request("btnPostBack")))
            strPosition = FrontObject.FixURL(Trim(Request("Position")))
            sScript = ""

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            blnViewPrivateEncl = CommonFxn.GetOption("900087000")

            If CommonFxn.User.Browser <> "Safari" Then
                'inp_UploadImage.Attributes.Add("multiple", "")
            End If

            If Trim(strContextGroup) = "" And Trim(strContextType) = "74" Then DicCapFxn.LoadDictionaryCaption("51")

            ' ----- Set Caption -----------------------------------------
            Data_Load()
            ' -----------------------------------------------------------

            sTitle = IIf(strContextType = 74, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~316"), "Upload Express...")
            Me.Title = sTitle
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            trEnclosureType.Visible = Trim(strContextGroup) = "E" AndAlso cboEnclosureType.Items.Count > 0
            BuildClientSideScript()
        End Sub

#Region " Form Functionality "
        Private Sub Data_Load()
            ' -- Initialize Variables --------------------------------------------
            arrParamString = strParamInfo.Split("|")
            If arrParamString.Length < 10 Then ReDim Preserve arrParamString(9)
            arrParamText = strSetText.Split("|")
            'If arrParamText.Length < 10 Then ReDim Preserve arrParamText(9)
            ' --------------------------------------------------------------------

            ' ----- Identify Context ---------------------------------------------
            If Trim(strContextGroup) = "E" Then
                intIsMandatory = Val(arrParamString(1))
                Enclosure_Load()
            Else
                Select Case Trim(strContextType)
                    Case "74"       ' Inspection Digital Image 
                        InspectionReportDigitalImages_Load()
                    Case "64"       ' Sample Request Images
                        SampleRequestImages_Load()
                    Case "69"       ' Warehouse Images
                        WarehouseInspectionDigitalImages_Load()
                    Case "79"       ' Item Master Hologram Images
                        HologramImages_Load()
                        'Case "**"       ' Sample Request Technical Specifications
                        '    SampleRequestTechnicalSpecifications_Load()
                        'Case "**"       ' PO & PO TnA - Bulk Enclosure
                        '    PO_POTnABulkEnclosure_Load()
                        'Case "**"       ' Enclosures
                        '    Enclosures_Load()
                End Select
            End If
            ' -----------------------------------------------------------
        End Sub
        Public Sub Data_Display()
            ' ----- Identify Context ------------------------------------
            Select Case Trim(strContextType)
                Case Else
                    Data_DefaultDisplay()
            End Select
            ' -----------------------------------------------------------
        End Sub
        Private Sub Data_DefaultDisplay()
            If Trim(strSetText) = "" Then Exit Sub
            Dim iNoOfCol, intLoop, iNoOfRow, iRow, iCol As Integer
            Dim arrCol() As String
            iNoOfCol = 2 : intLoop = 0 : iNoOfRow = 0

            If arrParamText.Length > 0 Then iNoOfRow = arrParamText.Length / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < arrParamText.Length Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' border='0'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr height='22'>")
                Do While iCol < iNoOfCol
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRightSilver BorderTop'>")
                    If intLoop < arrParamText.Length Then
                        arrCol = arrParamText(intLoop).Split("~")
                        If arrCol.Length < 2 Then ReDim Preserve arrCol(1)
                        ' ----- Put Row ---------------------------------------------------
                        Response.Write("<table width='" & (100 / iNoOfCol) & "' border='0' cellpadding='2' cellspacing='0'>")
                        Response.Write("<tr>")
                        Response.Write("    <td nowrap width='1%' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(arrCol(0)) & " :&nbsp;</td>")
                        Response.Write("    <td align='left' valign='middle' class='questext2'>&nbsp;" & Trim(arrCol(1)) & "&nbsp;</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                        ' -----------------------------------------------------------------

                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While
            Response.Write("</table>")
        End Sub


#Region " Upload Single File "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveSingleFile.ServerClick
            Dim strVal, strFileName As String
            Dim intLoop As Integer
            Dim hfc As HttpFileCollection
            Dim hpf As HttpPostedFile
            hfc = Request.Files
            intLoop = 0
            strVal = "Dummy"

            Try
                For intLoop = 0 To hfc.Count - 1
                    hpf = hfc(intLoop)
                    If (hpf.ContentLength > 0 AndAlso Trim(hpf.FileName) <> "") Then
                        strFileName = System.IO.Path.GetFileName(hpf.FileName)
                        strVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Temp\" & strFileName
                        hpf.SaveAs(strVal)
                        strVal = ""
                        strVal = SaveFilesAfterUpload(strFileName, Trim(strContextType), Trim(strParamInfo), Trim(sParam0), Trim(strContextGroup), Trim(cboEnclosureType.SelectedValue))
                        If Trim(strVal) = "" Then Exit For
                    End If
                Next
            Catch ex As Exception
                strVal = ""
            End Try

            If Trim(strVal) = "" Then

                strVal = IIf(strContextType = 74, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~103"), "Error, Image Could not Save...") & vbNewLine
                sScript &= " alert('" & strVal & "');" & vbNewLine
                sScript &= " bError = true;" & vbNewLine
            Else
                sScript &= " Uploadify_onAllComplete(1);" & vbNewLine
                sScript &= " bError = false;" & vbNewLine
            End If

        End Sub
#End Region

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFilesAfterUpload(ByVal strUploadedFileName As String, ByVal strContextType As String, ByVal strParamInfo As String, ByVal strRWParam As String, ByVal strContextGroup As String, ByVal strEnclType As String, Optional ByVal IsPrivate As String = "0") As String
            Dim iLoop As Integer
            Dim strFileName, strFileExtn, arrVal(), strValue As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' -- Initialize Variables --------------------------------------------
            strParamInfo = FrontObject.FixURL(Trim(strParamInfo))
            arrParamString = strParamInfo.Split("|")
            If arrParamString.Length < 10 Then ReDim Preserve arrParamString(9)
            ' --------------------------------------------------------------------

            ' -- Get File Details ------------------------------------------------
            arrVal = Split(strUploadedFileName, ".") : strFileName = ""
            For iLoop = 0 To arrVal.Length - 2
                strFileName += IIf(Trim(strFileName) = "", "", ".") & Trim(arrVal(iLoop))
            Next
            strFileExtn = Trim(arrVal(arrVal.Length - 1))
            ' --------------------------------------------------------------------

            ' ----- Identify Context ---------------------------------------------
            strValue = ""
            If Trim(strContextGroup) = "E" Then
                strValue = Enclosure_Save(strUploadedFileName, strFileName, strFileExtn, strRWParam, strContextType, strEnclType, Val(arrParamString(1)), IsPrivate)
            Else
                Select Case Trim(strContextType)
                    Case "74"       ' Inspection Digital Image 
                        strValue = InspectionReportDigitalImages_Save(strUploadedFileName, strFileName, strFileExtn, strRWParam, arrParamString(3), arrParamString(4), arrParamString(5))
                    Case "64"       ' Sample Request Images
                        strValue = SampleRequestImage_Save(strUploadedFileName, strFileName, strFileExtn, strRWParam)
                    Case "69"       ' Warehouse Inspection Digital Image 
                        strValue = WarehouseInspectionDigitalImages_Save(strUploadedFileName, strFileName, strFileExtn, strRWParam)
                    Case "79"       ' Item Master Hologram Images
                        strValue = HologramImages_Save(strUploadedFileName, strFileName, strFileExtn, strRWParam)
                        'Case "**"       ' Sample Request Technical Specifications
                        '   strValue= SampleRequestTechnicalSpecifications_Save(strParamInfo, strUploadedFileName, strFileName, strFileExtn)
                        'Case "**"       ' PO & PO TnA - Bulk Enclosure
                        '   strValue= PO_POTnABulkEnclosure_Save(strUploadedFileName, strFileName, strFileExtn)
                        'Case "**"       ' Enclosures
                        '  strValue=  Enclosures_Save( strUploadedFileName, strFileName, strFileExtn)
                End Select
            End If
            ' --------------------------------------------------------------------

            Return strValue
        End Function
#End Region

#Region " Enclosure "
        Private Sub Enclosure_Load()
            sParam0 = Trim(arrParamString(0))
            sTitle = " Enclosures - Upload Express "
            tdTopHeader.InnerText = sTitle

            If Not Page.IsPostBack Then
                Dim capString As String = ""
                If InStr("_51_11_41_", Trim(strContextType)) > 0 Then
                    capString = "76~" & IIf(Trim(strContextType) = "11", "65", IIf(Trim(strContextType) = "51", "66", "67"))
                End If
                If strOptionID = "302015000" Then
                    FrontObject.FillSysData(cboEnclosureType, "11", Trim(strContextType), "", strOptionID, "", capString)
                    cboEnclosureType.Visible = cboEnclosureType.Items.Count > 0
                Else
                    FrontObject.FillSysData(cboEnclosureType, "11", Trim(strContextType), "", "", "", capString)
                    cboEnclosureType.Visible = cboEnclosureType.Items.Count > 0
                End If
              
                If Not String.IsNullOrEmpty(strEnclType) Then
                    FrontObject.FindDropDown(cboEnclosureType, strEnclType)
                End If
            End If
        End Sub
        Private Function Enclosure_Save(ByVal sUploadedFileName As String, ByVal sFile As String, ByVal sExtn As String, ByVal sRWParam As String, ByVal strContextType As String, ByVal sEnclType As String, ByVal intIsMandatory As Integer, ByVal IsPrivate As String) As String
            Dim sImageRowID, sValue, sImgName, sPath, sContextID() As String

            'sEnclType = "" : If cboEnclosureType.Items.Count > 0 Then sEnclType = cboEnclosureType.SelectedValue

            ' -- Move File -------------------------------------------------------
            'sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\"

            ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
            ' Added by Mohit on 24 Jun 2015 for Indian Inc
            sPath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Enclousers\"

            sContextID = Split(arrParamString(0), ",")  ' Handle multiple ContextID, - Mohit 28-Dec-2017, for Indian Inc

            For i = 0 To sContextID.Length - 1
                ' -- Insert Enclosure Detail ------------------------------
                sImageRowID = CommonFxn.GenerateNewID("Enclosures") : sImgName = Trim(sImageRowID) & "." & Trim(sExtn)
                strQry = " Insert Into Enclosures ( pRowID, LocID, ContextID, ContextType, EnclType, " & _
                    " Title, FileName, ImageName, ImageExtn, numVal1, IsMandatory, recUser, ImagePathID, IsPrivate, IsImportant) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(sContextID(i)) & "', '" & Trim(strContextType) & "', '" & Trim(sEnclType) & "', " & _
                    "       '" & Replace(Trim(sFile), "'", "''") & "', '" & Replace(Trim(sFile), "'", "''") & "', " & _
                    "       '" & Replace(Trim(sImgName), "'", "''") & "', '" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    "       " & Val(strShowInTran) & ", '" & intIsMandatory & "', '" & CommonFxn.User.ID & "'," & _
                    "       " & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & "," & _
                    "       " & Val(IsPrivate) & "," & Val(strIsImportant) & _
                    ")"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
                ' --------------------------------------------------------------------

                sValue = FrontObject.Uploadify_RenameFilesAfterUpload(sUploadedFileName, sPath, sImgName, (i + 1) = sContextID.Length)
                If Trim(sValue) = "" Then Return ""
            Next
            ' --------------------------------------------------------------------

            Return sRWParam
        End Function
#End Region

#Region " Inspection Report - Digital Images "
        Private Sub InspectionReportDigitalImages_Load()
            sParam0 = Trim(arrParamString(2))

            strValue = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~544")) & " (" & FrontObject.removeZeros(arrParamString(0), 3) & ") - " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~317"))
            strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~544")) & " (" & FrontObject.removeZeros(arrParamString(0), 3) & ") - " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~317"))
            sTitle = strValue & IIf(strValue <> strValue2, " " & strValue2, "")
            tdTopHeader.InnerText = sTitle
        End Sub

        Private Function InspectionReportDigitalImages_Save(ByVal sUploadedFileName As String, ByVal sFile As String, ByVal sExtn As String, ByVal sRWParam As String, ByVal Section As String, ByVal SectionID As String, Optional ByVal Caption As String = "") As String
            Dim sImageRowID, sValue, sPath, sImgID, arrVal() As String
            Dim iMaxImgSqn As Integer

            arrVal = Split(sRWParam, "|!~")
            sImgID = arrVal(0) : iMaxImgSqn = 0
            If arrVal.Length > 1 Then iMaxImgSqn = Val(arrVal(1))
            If iMaxImgSqn < 1 Then iMaxImgSqn = Val(FrontObject.RetrieveInfo("QRPOItemDtl_Image", "QRPOItemHdrID='" & Trim(arrParamString(1)) & "'", "ISNULL(max(ImageSqn),0)", True))
            iMaxImgSqn += 1

            ' -- Insert Digital Record -------------------------------------------
            sImageRowID = CommonFxn.GenerateNewID("QRPOItemDtl_Image") : sValue = Trim(sImageRowID) & "." & Trim(sExtn)
            strQry = "INSERT INTO QRPOItemDtl_Image (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                    "       Title, ImageName, ImageExtn, ImageSymbol, ImageSqn, recEnable, recAddDt, recDt, recUser, ImagePathID) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(arrParamString(0)) & "', '" & Trim(arrParamString(1)) & "', " & _
                    "       '" & Replace(Trim(Caption), "'", "''") & "',  '" & Replace(Trim(sValue), "'", "''") & "', '" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    "       '', " & iMaxImgSqn & ", 1, getDate(),getdate(),'" & CommonFxn.User.ID & "','" & CommonFxn.AlternateFilePathToken & "')"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            ' --------------------------------------------------------------------

            ' -- Move File -------------------------------------------------------
            'sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\"

            ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
            ' Added by Mohit on 24 Jun 2015 for Indian Inc
            sPath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, CommonFxn.AlternateFilePathToken) & "QRImages\"

            sValue = FrontObject.Uploadify_RenameFilesAfterUpload(sUploadedFileName, sPath, sValue)
            If Trim(sValue) = "" Then Return ""
            ' --------------------------------------------------------------------

            ' -- Update Default Value --------------------------------------------
            If Trim(sImgID) = "" AndAlso Trim(arrParamString(1)) <> "" Then
                strQry = " UPDATE QRPOItemHdr Set DefaultImageRowID = '" & sImageRowID & "' " & _
                  "     WHERE ISNULL(DefaultImageRowID,'') = '' " & _
                  "         And pRowID = '" & Trim(arrParamString(1)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
                sImgID = sImageRowID
            End If
            ' --------------------------------------------------------------------

            ' -- Update Section's Digitals Column --------------------------------
            strQry = "Update {0} Set Digitals = ISNULL(Digitals,'') + Case When ISNULL(Digitals,'') <> '' Then ',' Else '' End + '" & sImageRowID & "'" & _
                        " Where pRowID = '" & SectionID & "'"
            Select Case Section.ToUpper()
                Case "FITNESSCHECK"
                    strQry = String.Format(strQry, "QRPOItemFitnessCheck")
                Case "QRPARAM"
                    strQry = String.Format(strQry, "QRQualiltyParameterFields")
                Case "ITEMMEASUREMENT"
                    strQry = String.Format(strQry, "QRPOItemDtl_ItemMeasurement")
                Case "WORKMANSHIP"
                    strQry = String.Format(strQry, "QRAuditBatchDetails")
                Case "PACKINGMEASUREMENT"
                    If SectionID.Contains("_") Then
                        strQry = "Update QRPOItemHDr Set PKG_Me_" & Split(SectionID, "_")(0) & "_Digitals = ISNULL(PKG_Me_" & Split(SectionID, "_")(0) & "_Digitals,'') + Case When ISNULL(PKG_Me_" & Split(SectionID, "_")(0) & "_Digitals,'') <> '' Then ',' Else '' End + '" & sImageRowID & "'" & _
                            " Where pRowID = '" & Split(SectionID, "_")(1) & "'"
                    End If
                Case Else
                    strQry = ""
            End Select
            If Trim(strQry) <> "" Then
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            End If
            ' --------------------------------------------------------------------
            Return sImgID & "|!~" & iMaxImgSqn
        End Function
#End Region

#Region " Warehouse Inspection - Digital Images "
        Private Sub WarehouseInspectionDigitalImages_Load()
            sParam0 = Trim(arrParamString(2))

            sTitle = "Warehouse Inspection - Upload Digital Images"
            tdTopHeader.InnerText = sTitle
        End Sub

        Private Function WarehouseInspectionDigitalImages_Save(ByVal sUploadedFileName As String, ByVal sFile As String, ByVal sExtn As String, ByVal sRWParam As String) As String
            Dim sImageRowID, sValue, sPath, sImgID, arrVal() As String
            Dim iMaxImgSqn As Integer

            arrVal = Split(sRWParam, "|!~")
            sImgID = arrVal(0) : iMaxImgSqn = 0
            If arrVal.Length > 1 Then iMaxImgSqn = Val(arrVal(1))
            If iMaxImgSqn < 1 Then iMaxImgSqn = Val(FrontObject.RetrieveInfo("ClaimItemDtl_Image", "ClaimItemDtlID='" & Trim(arrParamString(1)) & "'", "ISNULL(max(ImageSqn),0)", True))
            iMaxImgSqn += 1

            ' -- Insert Digital Record -------------------------------------------
            sImageRowID = CommonFxn.GenerateNewID("ClaimItemDtl_Image") : sValue = Trim(sImageRowID) & "." & Trim(sExtn)
            strQry = "INSERT INTO ClaimItemDtl_Image (pRowID, LocID, ClaimItemDtlID, " & _
                    "       Title, ImageName, ImageExtn, ImageSymbol, ImageSqn, recEnable, recAddDt, recDt, recUser) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(arrParamString(1)) & "', " & _
                    "       '',  '" & Replace(Trim(sValue), "'", "''") & "', '" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    "       '', " & iMaxImgSqn & ", 1, getDate(),getdate(),'" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            ' --------------------------------------------------------------------

            ' -- Move File -------------------------------------------------------
            sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\"
            sValue = FrontObject.Uploadify_RenameFilesAfterUpload(sUploadedFileName, sPath, sValue)
            If Trim(sValue) = "" Then Return ""
            ' --------------------------------------------------------------------

            ' -- Update Default Value --------------------------------------------
            If Trim(sImgID) = "" AndAlso Trim(arrParamString(1)) <> "" Then
                strQry = " UPDATE ClaimItemDtl Set DefaultImageRowID = '" & sImageRowID & "' " & _
                  "     WHERE ISNULL(DefaultImageRowID,'') = '' " & _
                  "         And pRowID = '" & Trim(arrParamString(1)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
                sImgID = sImageRowID
            End If
            ' --------------------------------------------------------------------
            Return sImgID & "|!~" & iMaxImgSqn
        End Function
#End Region

#Region " Sample Request Image "
        Private Sub SampleRequestImages_Load()
            sParam0 = Trim(arrParamString(1))
            sTitle = " SR No." & FrontObject.removeZeros(arrParamString(0), 3) & " - Upload Digital Images "
            tdTopHeader.InnerText = sTitle
        End Sub
        Private Function SampleRequestImage_Save(ByVal sUploadedFileName As String, ByVal sFile As String, ByVal sExtn As String, ByVal sRWParam As String) As String
            Dim sImageRowID, sValue, sImgName, sPath As String

            ' -- Insert Sample Request Image Detail ------------------------------
            sImageRowID = CommonFxn.GenerateNewID("SampleRqstImage") : sImgName = Trim(sImageRowID) & "." & Trim(sExtn)
            strQry = "INSERT INTO SampleRqstImage (pRowID, LocID, SRID, Title, " & _
                    "       ImageName, ImageExtn, recEnable, recAddDt, recDt, recAdduser, recUser) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(arrParamString(0)) & "', " & _
                    "       '" & Replace(Trim(sFile), "'", "''") & "', " & _
                    "       '" & Replace(Trim(sImgName), "'", "''") & "', '" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    "       1, getDate(), getdate(), '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            ' --------------------------------------------------------------------

            ' -- Move File -------------------------------------------------------
            sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "SRImage\"
            sValue = FrontObject.Uploadify_RenameFilesAfterUpload(sUploadedFileName, sPath, sImgName)
            If Trim(sValue) = "" Then Return ""
            ' --------------------------------------------------------------------

            ' -- Update Default Value --------------------------------------------
            If Trim(sRWParam) = "" Then
                strQry = " Update SampleRqstHdr Set SRImageRowID = '" & sImageRowID & "' " & _
                  " Where ISNULL(SRImageRowID,'') = '' And pRowID = '" & Trim(arrParamString(0)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
                sRWParam = sImageRowID
            End If
            ' --------------------------------------------------------------------

            ' -- Update Default Item Image----------------------------------------
            If Trim(arrParamString(2)) <> "" Then
                strQry = Trim(FrontObject.RetrieveInfo("ItemMst", "pRowID='" & Trim(arrParamString(2)) & "'", "ISNULL(ImageName,'')", True))
                If Trim(strQry) <> "" Then Return sRWParam

                sValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "SRImage\" & sImgName

                sImgName = Trim(arrParamString(2)) & "." & Trim(sExtn)
                sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & sImgName
                Try
                    System.IO.File.Copy(sValue, sPath, True)
                Catch ex As Exception
                    Return sRWParam
                End Try

                strQry = " UPDATE ItemMst SET " & _
                    " ImageName = '" & Replace(Trim(sImgName), "'", "''") & "', ImageExtn='" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    " ImageRecDate = getDate(), ImageRecUser = '" & CommonFxn.User.ID & "' " & _
                    " WHERE pRowID = '" & Trim(arrParamString(2)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""

            End If
            ' --------------------------------------------------------------------

            Return sRWParam
        End Function
#End Region

#Region " Item Master Hologram Images "
        Private Sub HologramImages_Load()
            sParam0 = Trim(arrParamString(1))
            sTitle = " SR No." & FrontObject.removeZeros(arrParamString(0), 3) & " - Upload Digital Images "
            tdTopHeader.InnerText = sTitle
        End Sub
        Private Function HologramImages_Save(ByVal sUploadedFileName As String, ByVal sFile As String, ByVal sExtn As String, ByVal sRWParam As String) As String
            Dim sImageRowID, sValue, sImgName, sPath As String

            ' -- Insert Sample Request Image Detail ------------------------------
            sImageRowID = CommonFxn.GenerateNewID("ItemMst_HologramImages") : sImgName = Trim(sImageRowID) & "." & Trim(sExtn)
            strQry = "INSERT INTO ItemMst_HologramImages (pRowID, LocID, ItemID, Title, " & _
                    "       ImageName, ImageExtn, recEnable, recAddDt, recDt, recAdduser, recUser) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(arrParamString(0)) & "', " & _
                    "       '" & Replace(Trim(sFile), "'", "''") & "', " & _
                    "       '" & Replace(Trim(sImgName), "'", "''") & "', '" & Replace(Trim(sExtn), "'", "''") & "', " & _
                    "       1, getDate(), getdate(), '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            ' --------------------------------------------------------------------

            ' -- Move File -------------------------------------------------------
            sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "HologramImages\"
            sValue = FrontObject.Uploadify_RenameFilesAfterUpload(sUploadedFileName, sPath, sImgName)
            If Trim(sValue) = "" Then Return ""
            ' --------------------------------------------------------------------

            '' -- Update Default Value --------------------------------------------
            'If Trim(sRWParam) = "" Then
            '    strQry = " Update SampleRqstHdr Set SRImageRowID = '" & sImageRowID & "' " & _
            '      " Where ISNULL(SRImageRowID,'') = '' And pRowID = '" & Trim(arrParamString(0)) & "' "
            '    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""
            '    sRWParam = sImageRowID
            'End If
            '' --------------------------------------------------------------------

            '' -- Update Default Item Image----------------------------------------
            'If Trim(arrParamString(2)) <> "" Then
            '    strQry = Trim(FrontObject.RetrieveInfo("ItemMst", "pRowID='" & Trim(arrParamString(2)) & "'", "ISNULL(ImageName,'')", True))
            '    If Trim(strQry) <> "" Then Return sRWParam

            '    sValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "SRImage\" & sImgName

            '    sImgName = Trim(arrParamString(2)) & "." & Trim(sExtn)
            '    sPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & sImgName
            '    Try
            '        System.IO.File.Copy(sValue, sPath, True)
            '    Catch ex As Exception
            '        Return sRWParam
            '    End Try

            '    strQry = " UPDATE ItemMst SET " & _
            '        " ImageName = '" & Replace(Trim(sImgName), "'", "''") & "', ImageExtn='" & Replace(Trim(sExtn), "'", "''") & "', " & _
            '        " ImageRecDate = getDate(), ImageRecUser = '" & CommonFxn.User.ID & "' " & _
            '        " WHERE pRowID = '" & Trim(arrParamString(2)) & "' "
            '    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return ""

            'End If
            '' --------------------------------------------------------------------

            Return sValue
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UploadMultipleFile,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("Uploadify_JQueryMin", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Uploadify/jquery_min.js")
            Page.ClientScript.RegisterClientScriptInclude("Uploadify_JQueryJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Uploadify/jquery.uploadify.js")
            Page.ClientScript.RegisterClientScriptInclude("Uploadify_SWFObjectJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Uploadify/swfobject.js")
            ' ----------------------------------------------------------------------

            '---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('UploadMultipleFile', UploadMultipleFile, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("   var bHasFlash=false, bError = false, _rwParam = '" & FrontObject.FixJSText(Trim(sParam0)) & "', apiSupport=false;" & vbNewLine)
            sbScript.Append("   if(swfobject != null && swfobject.getFlashPlayerVersion().major >= 9)" & vbNewLine)
            sbScript.Append("       bHasFlash = true;" & vbNewLine)
            sbScript.Append("   if (window.File && window.FileReader && window.FileList && window.Blob) " & vbNewLine)
            sbScript.Append("       apiSupport = true; " & vbNewLine)
            sbScript.Append("   if (apiSupport) " & vbNewLine)
            sbScript.Append("       GetObjectByID('" & inp_UploadImage.ClientID & "').setAttribute('multiple', ''); " & vbNewLine)

            ' ----------------------------------------------------------------------

            '--- Upload File --------------------------------------------------------
            sbScript.Append("function Uploadify_SaveFilesAfterUpload(file, data, response) { " & vbNewLine)
            sbScript.Append(" var msg, sEnclType; " & vbNewLine)
            sbScript.Append(" sEnclType = GetValueByID('" & cboEnclosureType.ClientID & "','vcbo'); " & vbNewLine)
            sbScript.Append(" msg = UploadMultipleFile.SaveFilesAfterUpload(file.name, '" & strContextType & "', '" & FrontObject.FixURL(Trim(strParamInfo), False) & "', _rwParam, '" & strContextGroup & "', sEnclType, GetValueByID('chkIsPrivate','nchk')).value;" & vbNewLine)
            sbScript.Append(" if(msg==null || IsBlank(msg)){" & vbNewLine)
            sbScript.Append("   $('#udf_UploadMultipleFiles').uploadify('cancel');" & vbNewLine)

            'strVal = IIf(strContextType = 74, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~103"), "Error, Image Could not Save...") & vbNewLine
            sbScript.Append("   alert('" & IIf(strContextType = 74, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~103"), "Error, Image Could not Save...") & "');" & vbNewLine)
            'sbScript.Append("   alert('Error, Image Could not Save...');" & vbNewLine)
            sbScript.Append("   bError = true;" & vbNewLine)
            sbScript.Append("   return; " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append(" _rwParam = msg;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------------

            ' ---- On Upload File Have Error ---------------------------------------
            sbScript.Append("function Uploadify_onUploadError(file, errorCode, errorMsg, errorString) { " & vbNewLine)
            sbScript.Append("   var sValue = '', sValue2 ='';" & vbNewLine)
            sbScript.Append("   bError = true;" & vbNewLine)
            If strContextType = 74 Then
                sbScript.Append("   sValue = '" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~105")) & " ' + file.name + ' " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~106")) & ": ';" & vbNewLine)
                sbScript.Append("   sValue2 = '" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~105")) & " ' + file.name + ' " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~106")) & ": ';" & vbNewLine)
                sbScript.Append("   alert( sValue + ( sValue  != sValue2 ? ' ' + sValue2 : '') + errorString);" & vbNewLine)
            Else
                sbScript.Append("   alert('The file ' + file.name + ' could not be uploaded: ' + errorString);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------------

            ' ---- On All File Upload ----------------------------------------------
            sbScript.Append("function Uploadify_onAllComplete(iFileCount) {" & vbNewLine)
            sbScript.Append("   if(getNumeric(iFileCount) < 1) return;" & vbNewLine)
            If strBtnPostBack <> "" Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   SetParentWindowAttributeByID('" & strBtnPostBack & "','','click','');" & vbNewLine)
                Else : sbScript.Append("   SetParentAttributeByID('" & strBtnPostBack & "','','click','');" & vbNewLine)
                End If
                sbScript.Append("   if(!bError) jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
                sbScript.Append("   bError = false;" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------------

            '---- On Change File Upload ---------------------------------------------
            sbScript.Append("function CheckFilePath() {   " & vbNewLine)
            sbScript.Append(" if(!IsBlank(GetValueByID('" & inp_UploadImage.ClientID & "',''))) {  " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnSaveSingleFile.ClientID & "', '', 'click', '');  " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------------

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append(" SetAttributeByID('" & inp_UploadImage.ClientID & "', '', 'visibility', ((bHasFlash)? 'hidden' : ''));  " & vbNewLine)
            sbScript.Append(" SetAttributeByID('tblUploadfy', '','display', ((bHasFlash)? '': 'none'));  " & vbNewLine)

            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '500~250'); " & vbNewLine)
                    If (Trim(strPosition) <> "") Then : sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'position', '" & Trim(strPosition) & "'); " & vbNewLine)
                    Else : sbScript.Append("   //jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    End If
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & sTitle & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 250, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            If Trim(sScript) <> "" Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & Trim(sScript) & "</script>", False)
            End If
        End Sub
#End Region

    End Class
End Namespace
