Namespace BuyerEaseBH

    Partial Class GenDetail
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public Dataset As New DataSet
        Public FrontObject As FrontCommon

        Public GenTable, GenDetail1, GenDisplay, GenFormat, GenDetail2, GenDetail3, GenProdDecr As DataTable

        Public strGenID, strGenTypeID, strMainID, strAbbrv, strpGenRowID, strOptionID As String
        Public strHeading, strAuditLog As String
        Public DRRow() As DataRow
        Public intFormClose, intDtFormat, intMode, intGenLevel, intFormHasDate, intFormHasTime, intHelpID, intTextAreaMaxLength As Int16
        Public arrItem(), strCommunityID, strDocumentFolderHttp, strDocumentFolderFtp As String

        Private blnDirty1, blnDirty2, blnSizeGrp, blnProductDescr, blnActivityCheckList, blnCurrency, blnOperation As Boolean
        Public intPrivilege As Int16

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

#Region " Load Details "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here  

            Ajax.Utility.RegisterTypeForAjax(GetType(GenDetail))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strGenID = Trim(Request("GenID"))
            strMainID = Trim(Request("MainID"))
            strpGenRowID = Trim(Request("pRowID"))
            strOptionID = Trim(Request("OptionID"))
            intMode = Val(Request("Mode"))
            strCommunityID = Trim(Request("CommunityID"))

            intTextAreaMaxLength = 100
            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            ' If Trim(CommonFxn.User.CommunityID) <> "" Then strCommunityID = Trim(CommonFxn.User.CommunityID)

            If Not FillGenMast() Then
                Response.Redirect(CommonFxn.GErrorPage)
            End If

            If Not Page.IsPostBack Then
                LoadForm()
            End If

            Me.Title = strHeading
            'btnUpdate.Attributes.Add("onsubmit", "javascript:return callSubmit()")
            ' btnUpdate.Attributes.Add("onclick", "return callsubmit()")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function FillGenMast() As Boolean
            Dim strQry, strMainDesc As String
            Dim DRow As DataRow

            ' -- Load GenDef Settings --------------------------------------------------------
            strQry = "Select Gen.GenLevel, Gen.GenTypeID, Gen.GenDescr, Gen.SubDescr, Gen.IsPrivilege " & _
                " from GenDefExploded Gen " & _
                " /*Inner join UserRight Ur On Ur.extraparam = Gen.GenID+'|' " & _
                "           And SubString(Ur.OptionID,1,6)='" & Mid(strOptionID, 1, 6) & "' and Ur.UserID='" & CommonFxn.User.ID & "'*/ " & _
                " Where Gen.GenID = '" & strGenID & "' " & _
                "	        And " & IIf(CommonFxn.User.ContactType = 2, "Gen.IsPrivilege in (2,3)", IIf(CommonFxn.User.ContactType = 1, "Gen.IsPrivilege in (1,3)", "1=1")) & " "
            If strMainID <> "" Then strQry &= " And Gen.MainID = '" & strMainID & "' "
            Dataset = CommonFxn.GetData(strQry)
            GenTable = Dataset.Tables(0)

            If Dataset.Tables(0).Rows.Count < 1 Then Return False

            intGenLevel = GenTable.Rows(0).Item("GenLevel")
            strGenTypeID = GenTable.Rows(0).Item("GenTypeID")
            strHeading = IIf(intGenLevel = 3, GenTable.Rows(0).Item("SubDescr") & " " & _
                         GenTable.Rows(0).Item("GenDescr"), GenTable.Rows(0).Item("GenDescr"))
            strMainDesc = GenTable.Rows(0).Item("SubDescr")
            intPrivilege = GenTable.Rows(0).Item("IsPrivilege")
            ' --------------------------------------------------------------------------------
            'If intPrivilege > 0 And Trim(strCommunityID) = "" Then Return False

            ' -- Load GenMst -----------------------------------------------------------------
            strQry = "Select Gen.pGenRowID, Gen.LocID, Gen.GenID, Gen.MainID, Gen.SubID, " & _
                " Gen.Abbrv, Gen.MainDescr, Gen.SubDescr, " & _
                " Gen.numVal1, Gen.numVal2, Gen.numVal3, Gen.numVal4, Gen.numVal5, Gen.numVal6, Gen.NumVal7, Gen.NumVal8, Gen.NumVal9,Gen.NumVal10,Gen.NumVal11," & _
                " Gen.chrVal1, Gen.chrVal2, Gen.chrVal3, Gen.dtVal1, " & _
                " ISNULL(Gen.ImageName,'') as ImageName, " & _
                " ISNULL((Select ft.FileIcon From FileTypes ft where ft.FileExtn = Upper(Gen.ImageExtn)),'') as ImageIcon, " & _
                " Gen.recDirty, Gen.recEnable, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Gen.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Gen.recAddDt) recAddDt, " & _
                " Gen.recUser, ISNULL(um.UserName,'') As recUserName, ISNULL(ProuteID,'') as ProuteID, ISNULL(SrouteID,'') as SrouteID,Isnull(chrVal4,'') AS chrVal4 " & _
                " From GenMst Gen " & _
                " Left outer join UserMaster um On um.pUserID = Gen.recUser " & _
                " Where Gen.GenID = '" & strGenID & "' and Gen.pGenRowID = '" & strpGenRowID & "'" & _
                "               " & Chr(253) & "               " & _
                " Select * from GenDetail where GenID = '" & strGenID & "'" & _
                "               " & Chr(253) & "               " & _
                " Select * from GenDetailObj where GenID = '" & strGenID & "'"

            Select Case strGenID
                Case "140" ' Material Category
                    strQry = strQry & "                " & Chr(253) & "               " & _
                        " SELECT " & _
                        " ISNULL(Level1,'') As Level1, ISNULL(Level2,'') As Level2, " & _
                        " ISNULL(Level3,'') As Level3, ISNULL(Level4,'') As Level4, " & _
                        " ISNULL(Level5,'') As Level5, ISNULL(Level6,'') As Level6, " & _
                        " ISNULL(Level7,'') As Level7, ISNULL(Level8,'') As Level8, " & _
                        " ISNULL(Level9,'') As Level9, ISNULL(Level10,'') As Level10, " & _
                        " ISNULL(Level11,'') As Level11, ISNULL(Level12,'') As Level12, " & _
                        " ISNULL(Level13,'') As Level13, ISNULL(Level14,'') As Level14, " & _
                        " ISNULL(Level15,'') As Level15, ISNULL(Level16,'') As Level16, " & _
                        " ISNULL(Level17,'') As Level17, ISNULL(Level18,'') As Level18, " & _
                        " ISNULL(Level19,'') As Level19, ISNULL(Level20,'') As Level20, " & _
                        " ISNULL(Level21,'') As Level21, ISNULL(Level22,'') As Level22, " & _
                        " ISNULL(Level23,'') As Level23, ISNULL(Level24,'') As Level24, " & _
                        " ISNULL(Level25,'') As Level25, ISNULL(Level26,'') As Level26, " & _
                        " ISNULL(Level27,'') As Level27, ISNULL(Level28,'') As Level28, " & _
                        " ISNULL(Level29,'') As Level29, ISNULL(Level30,'') As Level30, " & _
                        " ISNULL(Level31,'') As Level31, ISNULL(Level32,'') As Level32, " & _
                        " ISNULL(Level33,'') As Level33, ISNULL(Level34,'') As Level34, " & _
                        " ISNULL(Level35,'') As Level35, ISNULL(Level36,'') As Level36, " & _
                        " ISNULL(Level37,'') As Level37, ISNULL(Level38,'') As Level38, " & _
                        " ISNULL(Level39,'') As Level39, ISNULL(Level40,'') As Level40, " & _
                        " ISNULL(Level41,'') As Level41, ISNULL(Level42,'') As Level42, " & _
                        " ISNULL(Level43,'') As Level43, ISNULL(Level44,'') As Level44, " & _
                        " ISNULL(Level45,'') As Level45, ISNULL(Level46,'') As Level46, " & _
                        " ISNULL(Level47,'') As Level47, ISNULL(Level48,'') As Level48, " & _
                        " ISNULL(Level49,'') As Level49, ISNULL(Level50,'') As Level50, " & _
                        " Group1, Group2, Group3, Group4, Group5, Group6, Group7, Group8, Group9, Group10, " & _
                        " Group11, Group12, Group13, Group14, Group15, Group16, Group17, Group18, Group19, Group20, " & _
                        " Group21, Group22, Group23, Group24, Group25, Group26, Group27, Group28, Group29, Group30, " & _
                        " Group31, Group32, Group33, Group34, Group35, Group36, Group37, Group38, Group39, Group40, " & _
                        " Group41, Group42, Group43, Group44, Group45, Group46, Group47, Group48, Group49, Group50, " & _
                        " ISNULL(MoreLevel1,'') As MoreLevel1, ISNULL(MoreLevel2,'') As MoreLevel2, " & _
                        " ISNULL(MoreLevel3,'') As MoreLevel3, ISNULL(MoreLevel4,'') As MoreLevel4, " & _
                        " ISNULL(MoreLevel5,'') As MoreLevel5, ISNULL(MoreLevel6,'') As MoreLevel6, " & _
                        " ISNULL(MoreLevel7,'') As MoreLevel7, ISNULL(MoreLevel8,'') As MoreLevel8, " & _
                        " ISNULL(MoreLevel9,'') As MoreLevel9, ISNULL(MoreLevel10,'') As MoreLevel10, " & _
                        " ISNULL(FieldType,'') As FieldType, ISNULL(ShowTotal,'') As ShowTotal " & _
                        " FROM CategoryMst " & _
                        " WHERE CategoryID = '" & strpGenRowID & "' " & _
                        "                " & Chr(253) & "               " & _
                        " SELECT COUNT(pRowID) As MaterialCount " & _
                        " FROM MaterialMst " & _
                        " WHERE CategoryID = '" & strpGenRowID & "' " & _
                        "                " & Chr(253) & "               " & _
                        " SELECT COUNT(dtl.pRowID) As MaterialInspectionCount " & _
                        " FROM QRPOItemDtl_MaterialInspectionDtl dtl " & _
                        " INNER JOIN QRPOItemHdr ON QRPOItemHdr.pRowID = dtl.QRPOItemHdrID " & _
                        " INNER JOIN MaterialMst MM ON MM.pRowID = QRPOItemHdr.BaseMaterialID " & _
                        " WHERE MM.CategoryID = '" & strpGenRowID & "' "
                Case "035"       ' Product Range
                    strQry = strQry & "                " & Chr(253) & "               " & _
                        " Select 0 As ItemCheck, pGenRowID As MainID, MainDescr " & _
                           " From gdProduct where recEnable=1 order by MainDescr "
            End Select

            Select Case strGenID
                Case "435" ' Leave Master
                    strQry = strQry & "                " & Chr(253) & "               " & _
                        " Select IsNull(pRowID,'') As pRowiD, " & _
                        " ISNULL(LName1,'') As LName1, ISNULL(LPYear1,0) As LPYear1, ISNULL(LPMonth1,0) As LPMonth1, ISNULL(LType1,0) As LType1," & _
                        " ISNULL(LName2,'') As LName2, ISNULL(LPYear2,0) As LPYear2, ISNULL(LPMonth2,0) As LPMonth2, ISNULL(LType2,0) As LType2," & _
                        " ISNULL(LName3,'') As LName3, ISNULL(LPYear3,0) As LPYear3, ISNULL(LPMonth3,0) As LPMonth3, ISNULL(LType3,0) As LType3," & _
                        " ISNULL(LName4,'') As LName4, ISNULL(LPYear4,0) As LPYear4, ISNULL(LPMonth4,0) As LPMonth4, ISNULL(LType4,0) As LType4," & _
                        " ISNULL(LName5,'') As LName5, ISNULL(LPYear5,0) As LPYear5, ISNULL(LPMonth5,0) As LPMonth5, ISNULL(LType5,0) As LType5 " & _
                        " From GenLeave " & _
                        " Where GenRowID = '" & strpGenRowID & "'"
            End Select

            Dataset = CommonFxn.GetData(strQry)
            GenTable = Dataset.Tables(0)
            GenDisplay = Dataset.Tables(1)
            GenFormat = Dataset.Tables(2)

            If Dataset.Tables.Count > 3 Then
                GenDetail1 = Dataset.Tables(3)
            End If
            If Dataset.Tables.Count > 4 Then
                GenDetail2 = Dataset.Tables(4)
            End If
            If Dataset.Tables.Count > 4 Then
                GenDetail3 = Dataset.Tables(5)
            End If
      
            If GenDisplay.Rows.Count < 1 Or GenFormat.Rows.Count < 1 Then Return False


            If GenTable.Rows.Count > 0 Then
                strAbbrv = GenTable.Rows(0).Item("Abbrv")
                strAuditLog = "Created on " & Format(GenTable.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If GenTable.Rows(0).Item("recAddDt") < GenTable.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(GenTable.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(GenTable.Rows(0).Item("recUserName"))
                'If intPrivilege > 0 And GenTable.Rows(0).Item("chrVal3") <> strCommunityID Then Return False
            ElseIf GenTable.Rows.Count = 0 Then
                intMode = 1
                DRow = GenTable.NewRow()
                DRow.Item("LocID") = CommonFxn.ApplicationValues.Item("Location")
                DRow.Item("GenID") = strGenID
                DRow.Item("MainID") = IIf(intGenLevel = 3, strMainID, "")
                DRow.Item("SubID") = ""
                DRow.Item("MainDescr") = IIf(intGenLevel = 3, strMainDesc, "")
                DRow.Item("pGenRowID") = ""
                DRow.Item("SubDescr") = ""
                DRow.Item("ImageName") = ""
                DRow.Item("ImageIcon") = ""
                DRow.Item("Abbrv") = ""
                DRow.Item("numVal1") = 0
                DRow.Item("numVal2") = 0
                DRow.Item("numVal3") = 0
                DRow.Item("numVal4") = 0
                DRow.Item("numVal5") = 0
                DRow.Item("numVal6") = 0
                DRow.Item("numVal7") = 0
                DRow.Item("numVal8") = 0
                DRow.Item("numVal9") = 0
                DRow.Item("numVal10") = 0
                DRow.Item("numVal11") = 0
                DRow.Item("chrVal1") = ""
                DRow.Item("chrVal2") = ""
                DRow.Item("chrVal3") = ""
                DRow.Item("recEnable") = 1
                DRow.Item("recDirty") = 1
                DRow.Item("SrouteID") = ""
                DRow.Item("ProuteID") = ""
                DRow.Item("chrVal4") = ""

                GenTable.Rows.Add(DRow)
            End If

            If strGenID = "025" Then                'Size Group
                If GenTable.Rows.Count < 1 Then
                    GenTable.Rows(0).Item("chrVal3") = ""
                End If
                strQry = strQry & "                " & Chr(253) & "               " & _
                      " Select pRowID, SizeGroupDescr, SeqNo, 0 as RemoveFlag, 0 as recDirty, " & _
                      " DeafultID = (Case When pRowID = '" & GenTable.Rows(0).Item("chrVal3") & "' Then 1 Else 0 End) " & _
                      " From GenSizeGroupMst " & _
                      " Where GenRowID = '" & strpGenRowID & "' " & _
                      " Order by SeqNo "

                Dataset = CommonFxn.GetData(strQry)
                GenDetail1 = Dataset.Tables(3)

            ElseIf strGenID = "035" Then                'Product Description
                If GenTable.Rows.Count < 1 Then
                    GenTable.Rows(0).Item("chrVal3") = ""
                End If
                strQry = strQry & "                " & Chr(253) & "               " & _
                      " Select pRowID, SizeGroupDescr, SeqNo, recEnable, " & _
                      "     IsUseCount = (SELECT SUM(v.cnt) FROM (" & _
                      "                         SELECT COUNT(*) As Cnt FROM SampleRqstProdSpecs WHERE ProdSpecsID = GenSizeGroupMst.pRowID " & _
                      "                         UNION SELECT COUNT(*) As Cnt FROM POItemHdrProdSpecs WHERE ProdSpecsID = GenSizeGroupMst.pRowID " & _
                      "                         UNION SELECT COUNT(*) As Cnt FROM QRPOItemDtl_ProdSpecs WHERE ProdSpecsID = GenSizeGroupMst.pRowID " & _
                      "                     ) v" & _
                      "                 WHERE 1=1 ), " & _
                      "     0 as RemoveFlag, 0 as recDirty " & _
                      " From GenSizeGroupMst " & _
                      " Where GenRowID = '" & strpGenRowID & "' " & _
                      " Order by SeqNo "

                Dataset = CommonFxn.GetData(strQry)
                GenProdDecr = Dataset.Tables(4)
            ElseIf strGenID = "045" Then                ' Production Activity
                strQry = strQry & "                " & Chr(253) & "               " & _
                      " Select pRowID, SizeGroupDescr As CheckListDescr, SeqNo, " & _
                      " numVal1, numVal2, numVal3, ISNULL(chrVal1,'') As chrVal1, 1 as IsSelected, 0 as recDirty " & _
                      " From GenSizeGroupMst " & _
                      " Where GenRowID = '" & strpGenRowID & "' " & _
                      " Order by SeqNo "
                Dataset = CommonFxn.GetData(strQry)
                GenDetail1 = Dataset.Tables(3)
            ElseIf strGenID = "180" Then
                If GenTable.Rows.Count < 1 Then
                    GenTable.Rows(0).Item("chrVal3") = ""
                End If
                strQry = strQry & "                " & Chr(253) & "               " & _
                      " Select pRowID, ConvDate, IsNull(ConvINR,0) As ConvINR, IsNull(ConvUS,0) As ConvUS, " & _
                      " 0 as recDirty From GenCurrecyMst " & _
                      " Where GenRowID = '" & strpGenRowID & "' " & _
                      " Order by ConvDate "

                Dataset = CommonFxn.GetData(strQry)
                GenDetail1 = Dataset.Tables(3)
            ElseIf strGenID = "447" Then
                strQry &= "                " & Chr(253) & "               " & _
                      " Select pRowID, EffectiveDate, IsNull(Rate,0) As Rate," & _
                      " 0 as recDirty From RateList " & _
                      " Where OperationID = '" & strpGenRowID & "' " & _
                      " Order by EffectiveDate "

                Dataset = CommonFxn.GetData(strQry)
                GenDetail1 = Dataset.Tables(3)
            End If


            If intGenLevel = 3 Then GenTable.Rows(0).Item("MainDescr") = strMainDesc
            ' --------------------------------------------------------------------------------

            ' -- Set Mode based on Rights ----------------------------------------------------
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strGenID & "|") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strGenID & "|"), 2, 0)
            End If
            ' --------------------------------------------------------------------------------

            ' if Not Page.IsPostback, need to initialize the following two variables
            Dim DRDisplay() As DataRow
            DRDisplay = GenFormat.Select("ObjName = 'txtAddress'")
            If DRDisplay.Length > 0 Then intTextAreaMaxLength = DRDisplay(0).Item("MaxLength")
            'Select Case strGenID
            '    Case "040" 'Yarn Group
            '        intHelpID = 18
            '    Case "205" ' Ecording
            '        intHelpID = 20
            'End Select

            DRDisplay = GenFormat.Select("Dtype = 'D'")
            If DRDisplay.Length > 0 Or InStr("--180--447--", strGenID) > 0 Then intFormHasDate = 1

            DRDisplay = GenFormat.Select("Dtype = 'T'")
            If DRDisplay.Length > 0 Then intFormHasTime = 1

            DRDisplay = GenFormat.Select("Dtype = 'H'")
            If DRDisplay.Length > 0 Then intHelpID = DRDisplay(0).Item("HelpID")
            ' -------------------------------------------

            strDocumentFolderHttp = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                & "Images/"
            strDocumentFolderFtp = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                & "Images\"
            Return True
        End Function
        Private Sub LoadProcessInput()
            Dim arrVal() As String, dRow() As DataRow
            Dim intLoop As Integer
            If GenDetail1.Rows.Count = 0 Or Trim(GenTable.Rows(0).Item("chrVal1")) = "" Then
                Exit Sub
            End If

            arrVal = Split(GenTable.Rows(0).Item("chrVal1"), ",")
            For intLoop = 0 To arrVal.Length - 1
                dRow = GenDetail1.Select("MainID='" & arrVal(intLoop) & "' ")
                If dRow.Length > 0 Then
                    dRow(0).Item("ItemCheck") = 1
                End If
            Next
        End Sub
        Private Sub LoadForm()
            Dim strQry As String
            strQry = ""

            hidDirty.Value = GenTable.Rows(0).Item("recDirty")

            If GenDisplay.Rows.Count < 1 Then Exit Sub

            Select Case strGenID
                Case "035"
                    LoadProcessInput()
            End Select

            SetFormField(txtName, lblName)
            SetFormField(txtAbbrv, lblAbbrv)

            ' Combo boxes
            SetFormField(cboType, lblType)
            SetFormField(cboType1, lblType1)
            SetFormField(cboType3, lblType3)
            SetFormField(cboType2, lblType2)

            ' Text Fields
            SetFormField(hdText, lblText)
            SetFormField(hdID, hdID)
            SetFormField(imgFile, imgFile)
            SetFormField(txtLength, lblLength)
            SetFormField(txtWidth, lblWidth)
            SetFormField(txtHeight, lblHeight)
            SetFormField(txtWeight, lblWeight)
            SetFormField(txtFreight, lblFreight)
            SetFormField(txtFreightHQ, lblFreightHQ)
            SetFormField(txtLeave1, lblLeave1)
            SetFormField(txtLeave2, lblLeave2)
            SetFormField(txtIsoNo, lblIsoNo)
            SetFormField(txtHandling, lblHandling)
            SetFormField(lblTable00, lblTable00)
            SetFormField(txtTable12, lblTable01)
            SetFormField(txtTable22, lblTable02)
            SetFormField(txtTable11, lblTable10)
            SetFormField(txtTable21, lblTable20)

            SetFormField(txtAddress, lblAddress)

            SetFormField(txtFile, lblFile)
            SetFormField(inpFileUp, inpFileUp)
            ''Adedd By Niraj for Production Root and Sample Track 25 feb 2015
            SetFormField(cbopRoute, lblproute) ' Production Root 
            SetFormField(cbosRoute, lblsroute) ' Sample Track

            ' ======Added By Vinay Rai======For date type Txtbox===
            SetFormField(txtDate1, lblDate1)
            ' ======Added By Deepak=========For Conversion Txtbox===
            SetFormField(txtConversion, lblConversion)
            '=======================================================

            imgPreview.Visible = txtFile.Visible And Trim(txtFile.Value) <> ""

            If Trim(GenTable.Rows(0).Item("ImageIcon")) <> "" _
                     And UCase(Dir(strDocumentFolderFtp & Trim(GenTable.Rows(0).Item("ImageIcon")))) = UCase(Trim(GenTable.Rows(0).Item("ImageIcon"))) Then
                imgPreview.Src = strDocumentFolderHttp & Trim(GenTable.Rows(0).Item("ImageIcon"))
            End If

            If strGenID = "035" Then                    '' Product
                strQry = "Select Count(*) From ItemMst Where ProdID = '" & Trim(strpGenRowID) & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Val(Dataset.Tables(0).Rows(0).Item(0)) > 0 Then
                    chkSize.Enabled = False : chkColor.Enabled = False : chkSizeGroup.Enabled = False : chk4.Enabled = False : chk5.Enabled = False
                End If
            ElseIf strGenID = "140" Then                '' Material Category
                strQry = "Select Count(*) From MaterialMst Where CategoryID = '" & Trim(strpGenRowID) & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Val(Dataset.Tables(0).Rows(0).Item(0)) > 0 Then
                    chkColor.Enabled = False : chkSizeGroup.Enabled = False : chk4.Enabled = False : chk5.Enabled = False
                End If
            ElseIf strGenID = "555" Then                '' Inspection Report - UDM
                strQry = "Select Count(*) From QRQualiltyParameterFields Where QualityParameterID = '" & Trim(strpGenRowID) & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Val(Dataset.Tables(0).Rows(0).Item(0)) > 0 Then
                    cboType2.Enabled = False
                End If
            ElseIf strGenID = "595" Then                '' Inspection Report - UDM
                strQry = "Select Count(*) From QRPOItemFitnessCheck Where QRFitnessCheckID = '" & Trim(strpGenRowID) & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Val(Dataset.Tables(0).Rows(0).Item(0)) > 0 Then
                    cboType2.Enabled = False
                End If
            End If

            SetFormField(chkSize, chkSize)
            SetFormField(chkColor, chkColor)
            SetFormField(chkSizeGroup, chkSizeGroup)
            SetFormField(chk4, chk4)
            SetFormField(chk5, chk5)
            SetFormField(chkAddOn, chkAddOn)
            hdID.Visible = True
            imgDate.Visible = intFormHasDate = 1
            If intMode = 0 Then
                btnUpdate.Visible = False
            End If
        End Sub
        Private Sub SetFormField(ByVal objField As Object, ByVal objField2 As Object)
            Dim DRDisplay() As DataRow
            'On Error Resume Next

            objField.Visible = IIf(Trim(GenDisplay.Rows(0).Item(objField.ID)) <> "", True, False)
            objField2.Visible = objField.Visible
            If Not objField.Visible Then Exit Sub

            DRDisplay = GenFormat.Select("ObjName = '" & objField.ID & "'")
            If DRDisplay.Length > 0 Then
                If InStr("--LBL--CHK--", Mid(UCase(objField2.ID), 1, 3)) > 0 Then objField2.Text = DRDisplay(0).Item("Caption")
                If Mid(UCase(objField.ID), 1, 3) = "TXT" Then
                    If UCase(objField.ID) = "TXTADDRESS" Then
                        intTextAreaMaxLength = DRDisplay(0).Item("MaxLength")
                    Else
                        objField.MaxLength = DRDisplay(0).Item("MaxLength")
                    End If
                End If
                objField.Style.Item("TabIndex") = DRDisplay(0).Item("TabIndex")
                objField.Style.Item("Text-Align") = IIf(DRDisplay(0).Item("Dtype") = "N", "Right", "Left")

                If DRDisplay(0).Item("Dtype") = "D" Then
                    intFormHasDate = 1
                ElseIf DRDisplay(0).Item("Dtype") = "H" Then
                    intHelpID = DRDisplay(0).Item("HelpID")
                ElseIf DRDisplay(0).Item("Dtype") = "T" Then
                    intFormHasTime = 1
                End If

                If Mid(UCase(objField.ID), 1, 3) = "CBO" Then
                    If Trim(DRDisplay(0).Item("ComboValue")) <> "" Then
                        FillCombo(objField, Trim(DRDisplay(0).Item("ComboValue")))
                    End If
                    objField.AutoPostback = DRDisplay(0).Item("ComboPostBack") = 1
                End If
            End If

            If Mid(UCase(objField.ID), 1, 3) = "TXT" Or Mid(UCase(objField.ID), 1, 2) = "HD" Then
                If DRDisplay(0).Item("Dtype") = "D" Then
                    objField.Value = CommonFxn.DateCheck.DateToString(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)), , True)
                ElseIf DRDisplay(0).Item("Dtype") = "N" Then
                    objField.Value = Val(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))
                Else
                    objField.Value = Trim(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))
                End If
            ElseIf Mid(UCase(objField.ID), 1, 3) = "CHK" Then
                objField.Checked = GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID))
            ElseIf Mid(UCase(objField.ID), 1, 3) = "CBO" Then
                If UCase(Left(GenDisplay.Rows(0).Item(objField.ID), 1)) = "N" Then
                    If Not objField.Items.FindByValue(Val(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))) Is Nothing Then
                        objField.Items.FindByValue(Val(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))).Selected = True
                    End If
                Else
                    If Not objField.Items.FindByValue(Trim(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))) Is Nothing Then
                        objField.Items.FindByValue(Trim(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)))).Selected = True
                    End If
                End If
                objField.Enabled = objField.Items.Count > 1
                objField.Visible = objField.Items.Count > 0
                objField2.Visible = objField.Items.Count > 0
            End If

            If intMode = 0 Then
                If Mid(UCase(objField.ID), 1, 3) = "CHK" Or Mid(UCase(objField.ID), 1, 3) = "CBO" Then
                    objField.Enabled = False
                Else
                    objField.Disabled = True
                    objField.Style.Item("BORDER-TOP-STYLE") = "None"
                    objField.Style.Item("BORDER-RIGHT-STYLE") = "None"
                    objField.Style.Item("BORDER-LEFT-STYLE") = "None"
                    objField.Style.Item("BORDER-BOTTOM-STYLE") = "None"
                End If
            End If
        End Sub
        Private Sub FillCombo(ByVal objCboName As Object, ByVal strComboValue As String)
            Dim arrElement(), arrValue() As String
            Dim intLoop As Integer

            If Left(strComboValue, 3) = "#$|" Then
                'strQry = "#$|Select MainID, MainDescr from sysdata22 where GenID = '14' order by MainID"
                Dataset = CommonFxn.GetData(Mid(strComboValue, 4))
                For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                    Dim litem As New ListItem
                    litem.Text = Dataset.Tables(0).Rows(intLoop).Item("MainDescr")
                    litem.Value = Dataset.Tables(0).Rows(intLoop).Item("MainID")
                    objCboName.Items.Add(litem)
                Next
            Else
                arrElement = Split(strComboValue, "|")
                For intLoop = 0 To arrElement.Length - 1
                    arrValue = Split(arrElement(intLoop), "~")
                    If arrValue.Length > 1 Then
                        Dim litem As New ListItem
                        litem.Value = arrValue(0)
                        litem.Text = arrValue(1)
                        objCboName.Items.Add(litem)
                    End If
                Next
            End If
        End Sub
#End Region

#Region " Display Details "
        Public Sub DisplaySizeGroupDetails()
            If strGenID <> "025" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Size(s)&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' onclick='SizeGroup_AddRows()' class='InputTopButton' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td valign='top'>")
            Response.Write("<table  name='SizeGroup_Table' ID='SizeGroup_Table' width='100%' font='Arial' cellpadding='1' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' bgColor='white'>")
            If intMode > 0 Then
                Response.Write("<input type='button' disabled id='btnSizeGroup_Shuffle_Top' name='btnSizeGroup_Shuffle_Top' onclick='SizeGroup_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSizeGroup_Shuffle_Up' name='btnSizeGroup_Shuffle_Up' onclick='SizeGroup_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSizeGroup_Shuffle_Dn' name='btnSizeGroup_Shuffle_Dn' onclick='SizeGroup_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSizeGroup_Shuffle_Last' name='btnSizeGroup_Shuffle_Last' onclick='SizeGroup_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSizeGroup_Shuffle_MoveTo' name='btnSizeGroup_Shuffle_MoveTo' onclick='SizeGroup_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='WIDTH:60px' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayProductDescriptionDetails()
            If strGenID <> "035" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Product Specification&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' onclick='ProductDescription_AddRows()' class='InputTopButton' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td valign='top'>")
            Response.Write("<table  name='ProductDescription_Table' ID='ProductDescription_Table' width='100%' font='Arial' cellpadding='1' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' bgColor='white'>")
            If intMode > 0 Then
                Response.Write("<input type='button' disabled id='btnProductDescription_Shuffle_Top' name='btnProductDescription_Shuffle_Top' onclick='ProductDescription_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnProductDescription_Shuffle_Up' name='btnProductDescription_Shuffle_Up' onclick='ProductDescription_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnProductDescription_Shuffle_Dn' name='btnProductDescription_Shuffle_Dn' onclick='ProductDescription_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnProductDescription_Shuffle_Last' name='btnProductDescription_Shuffle_Last' onclick='ProductDescription_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnProductDescription_Shuffle_MoveTo' name='btnProductDescription_Shuffle_MoveTo' onclick='ProductDescription_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='WIDTH:60px' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayProductionActivityCheckList()
            If strGenID <> "045" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Activity Check-List&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAddActivityCheckList' name='btnAddActivityCheckList' value='Add' onclick='ActivityCheckList_AddActivity(2)' class='InputTopButton' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td valign='top'>")
            Response.Write("<table name='ActivityCheckList_Table' ID='ActivityCheckList_Table'  width='100%' font='Arial' cellpadding='1' cellspacing='0' border='0' bordercolor='silver'></table>")
            'Response.Write("<table CLASS='MultiListBoxCheckList' name='tblActivityCheckList' ID='tblActivityCheckList' onload='LoadActivityCheckList()' onRowChange='SetBtnActivityCheckList()' WIDTH='100%' font='Arial' cellpadding='1' cellspacing='0' border='1' bordercolor='#e2e2e2'></table>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' bgColor='white'>")
            If intMode > 0 Then
                Response.Write("<input type='button' disabled id='btnActivityCheckList_Shuffle_Top' name='btnActivityCheckList_Shuffle_Top' onclick='ActivityCheckList_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnActivityCheckList_Shuffle_Up' name='btnActivityCheckList_Shuffle_Up' onclick='ActivityCheckList_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='WIDTH:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnActivityCheckList_Shuffle_Dn' name='btnActivityCheckList_Shuffle_Dn' onclick='ActivityCheckList_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnActivityCheckList_Shuffle_Last' name='btnActivityCheckList_Shuffle_Last' onclick='ActivityCheckList_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='WIDTH:40px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnActivityCheckList_Shuffle_MoveTo' name='btnActivityCheckList_Shuffle_MoveTo' onclick='ActivityCheckList_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='WIDTH:60px' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayActivityDelayDaysCriteira()
            If Trim(strGenID) <> "045" And Trim(strGenID) <> "047" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Delays - Color Configuration&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            Response.Write("<input type='hidden' name='hdSaveDelayDaysCriteria' id='hdSaveDelayDaysCriteria' value='" & Trim(GenTable.Rows(0).Item("chrVal2")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='center' valign='top'>")
            Response.Write("<table  id='DelayColorCode_Table' name='DelayColorCode_Table' cellspacing='0' cellpadding='1' width='300px' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayQualityParameterOptionsDetails()
            If Trim(strGenID) <> "555" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Options List&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            Response.Write("<input type='hidden' name='hdSaveQualityParameterOptions' id='hdSaveQualityParameterOptions' value='" & Trim(GenTable.Rows(0).Item("chrVal2")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='center' valign='top'>")
            Response.Write("<table id='QualityParameterOptions_Table' name='QualityParameterOptions_Table' cellspacing='0' cellpadding='1' width='300px' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayFitnessCheckOptionsDetails()
            If Trim(strGenID) <> "595" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Options List&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            Response.Write("<input type='hidden' name='hdSaveFitnessCheckOptions' id='hdSaveFitnessCheckOptions' value='" & Trim(GenTable.Rows(0).Item("chrVal2")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")

            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='center' valign='top'>")
            Response.Write("<table id='FitnessCheckOptions_Table' name='FitnessCheckOptions_Table' cellspacing='0' cellpadding='1' width='300px' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayMaterialCategory()
            If strGenID <> "140" Then Exit Sub

            Dim intLoop, intItemCount, intInspectionCount, intFieldType As Integer
            Dim strCompName As String
            Dim blnCompDisable, blnGroupSel, blnShowTotal As Boolean

            intItemCount = GenDetail2.Rows(0).Item("MaterialCount")
            intInspectionCount = GenDetail3.Rows(0).Item("MaterialInspectionCount")
            blnCompDisable = IIf(intMode = 0, True, False)

            ' -- Components -----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2'>")
            Response.Write("<table width='100%' cellpadding='1' cellspacing='0' border='0'>")
            Response.Write("<tr class='silver'>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderLeftSilver BorderTopSilver BorderRightWhite XXSmall Bold'>Sr. No.</td>")
            Response.Write("<td width='98%' align='center' valign='middle' class='BorderRightWhite BorderTopSilver XXSmall Bold'>Components</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderRightSilver BorderTopSilver XXSmall Bold'>Group")
            Response.Write("<br /><input type='checkbox' id='chkMaterialCategory_GroupAll' name='chkMaterialCategory_GroupAll'  value=1 " & IIf(blnCompDisable, " disabled ", "") & " onclick=SetArrayValueByID('chkMaterialCategory_Group','chk',this.checked,51,true)  />")
            Response.Write("</td>")
            Response.Write("</tr>")
            For intLoop = 1 To 50
                If GenDetail1.Rows.Count > 0 Then
                    strCompName = GenDetail1.Rows(0).Item("Level" & intLoop)
                    blnGroupSel = GenDetail1.Rows(0).Item("Group" & intLoop) > 0 ', True, False)
                Else
                    strCompName = ""
                    blnGroupSel = False
                End If
                blnCompDisable = IIf(intMode = 0 OrElse (intItemCount > 0 AndAlso Trim(strCompName) = ""), True, False)

                If Trim(strCompName) <> "" OrElse (intMode > 0 AndAlso intItemCount < 1) Or intLoop < 5 Then
                    ' Put Row
                    Response.Write("<tr>")

                    ' Sr. No.
                    Response.Write("<td align='right' width='1%' class='BorderLeftSilver BorderRight BorderTop questext2'>" & intLoop & ".</td>")

                    ' Component
                    Response.Write("<td align='left' width='98%' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtMaterialCategory_Level_" & intLoop & "' id='txtMaterialCategory_Level_" & intLoop & "' maxlength='30' value='" & Replace(Trim(strCompName), "'", "&#39;") & "' " & IIf(blnCompDisable, " readOnly ", "") & " onblur='checkMaterialComponent(" & intLoop & ", " & intMode & ")' class='InputNoBorder questext2' style='width: 98%' />")
                    Response.Write("<input type='hidden' id='txtMaterialCategory_Level2_" & intLoop & "'  name='txtMaterialCategory_Level2_" & intLoop & "' value='" & strCompName & "' />")
                    Response.Write("</td>")

                    ' Group
                    Response.Write("<td align='center' width='1%' class='BorderRightSilver BorderTop questext2'>")
                    Response.Write("<input type='checkbox' id='chkMaterialCategory_Group_" & intLoop & "' name='chkMaterialCategory_Group_" & intLoop & "' value=1 " & IIf(blnCompDisable OrElse Trim(strCompName) = "", " disabled ", "") & " " & IIf(blnGroupSel, " checked ", "") & " />")
                    Response.Write("<input type='hidden' id='hdMaterialCategory_Items_" & intLoop & "' name='hdMaterialCategory_Items_" & intLoop & "' value=" & intItemCount & " />")
                    Response.Write("</td>")
                End If
            Next
            Response.Write("<tr><td colspan='3' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------

            ' -- Fabric Inspection Components -----------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2'>")
            Response.Write("<table width='100%' cellpadding='1' cellspacing='0' border='0'>")
            Response.Write("<tr class='silver'>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderLeftSilver BorderTopSilver BorderRightWhite XXSmall Bold'>Sr. No.</td>")
            Response.Write("<td width='97%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite XXSmall Bold'>Inspection Components</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite XXSmall Bold'>Data Type</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderTopSilver BorderRightSilver XXSmall Bold'>Show Total")
            Response.Write("<br /><input type='checkbox' id='chkFabMaterialCategory_TotalAll' name='chkFabMaterialCategory_TotalAll' value=1 " & IIf(intMode = 0 AndAlso intInspectionCount < 1, " disabled ", "") & "  onclick=SetArrayValueByID('chkFabMaterialCategory_Total','chk',this.checked,11,true) />")
            Response.Write("</td>")
            Response.Write("</tr>")

            For intLoop = 1 To 10
                If GenDetail1.Rows.Count > 0 Then
                    strCompName = GenDetail1.Rows(0).Item("MoreLevel" & intLoop)
                    intFieldType = IIf(UCase(Trim(Mid(Trim(GenDetail1.Rows(0).Item("FieldType")), intLoop, 1))) = "N", 1, 0)
                    blnShowTotal = (Val(Mid(Trim(GenDetail1.Rows(0).Item("ShowTotal")), intLoop, 1)) > 0)
                Else
                    strCompName = ""
                    intFieldType = 0
                    blnShowTotal = False
                End If
                blnCompDisable = IIf(intMode = 0 OrElse (intInspectionCount > 0 AndAlso Trim(strCompName) = ""), True, False)

                If Trim(strCompName) <> "" OrElse (intMode > 0 AndAlso intInspectionCount < 1) OrElse intLoop < 5 Then
                    ' Put Row
                    Response.Write("<tr>")

                    ' Sr. No.
                    Response.Write("<td align='right' width='1%' class='BorderLeftSilver BorderRight BorderTop questext2'>" & intLoop & ".</td>")

                    ' Inspection Component 
                    Response.Write("<td nowrap align='left' width='97%' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtFabMaterialCategory_Level_" & intLoop & "' id='txtFabMaterialCategory_Level_" & intLoop & "' maxlength='30' value='" & Replace(Trim(strCompName), "'", "&#39;") & "' " & IIf(blnCompDisable, " readOnly ", "") & " onblur='checkFabMaterialComponent(" & intLoop & ", " & intMode & ")' class='InputNoBorder questext2' style='width: 98%' />")
                    Response.Write("<input type='hidden' id='txtFabMaterialCategory_Level2_" & intLoop & "'  name='txtFabMaterialCategory_Level2_" & intLoop & "' value='" & strCompName & "' />")
                    Response.Write("</td>")

                    ' Data Field
                    Response.Write("<td nowrap align='left' width='1%' class='BorderRight BorderTop questext2'>")
                    Response.Write(FrontObject.BuildHTMLRadioList("Character~0|Numeric~1", "FabMaterialCategory_DataType_" & intLoop, intFieldType, (Not blnCompDisable AndAlso Trim(strCompName) <> "")))
                    Response.Write("</td>")

                    ' Show Total
                    Response.Write("<td nowrap align='center' width='1%' class='BorderRightSilver BorderTop questext2'>")
                    Response.Write("<input type='checkbox' id='chkFabMaterialCategory_Total_" & intLoop & "' name='chkFabMaterialCategory_Total_" & intLoop & "' value=1 " & IIf((Not blnCompDisable AndAlso Trim(strCompName) <> ""), " ", " disabled ") & " " & IIf(blnShowTotal, " checked ", "") & " />")
                    Response.Write("<input type='hidden' id='hdFabMaterialCategory_InspectionCount_" & intLoop & "' name='hdFabMaterialCategory_InspectionCount_" & intLoop & "' value=" & intInspectionCount & " />")
                    Response.Write("</td>")
                End If
            Next
            Response.Write("<tr><td colspan='4' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------
        End Sub

        Public Sub DisplayCurrencyConversion()
            If strGenID <> "180" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Conversion Rate&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAddCurrency' name='btnAddCurrency' value='Add' onclick='CurrencyConversion_AddCurrencyRow()' class='InputTopButton' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")
            Response.Write("<tr>")
            Response.Write("<td valign='top' colspan='2' align='center'>")
            Response.Write("<table width='300px' name='CurrencyConversion_Table' id='CurrencyConversion_Table'  width='100%' font='Arial' cellpadding='1' cellspacing='0' border='0' bordercolor='silver' ></table>")
            'Response.Write("<table width='300px' class='MultiListBoxCurrency' name='tblCurrency' id='tblCurrency' onload='LoadCurrency()' WIDTH='100%' font='Arial' cellpadding='1' cellspacing='0' border='1' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayLeaveDetails()
            If strGenID <> "435" Then Exit Sub

            Dim intLoop, intItemCount, strLType As Integer
            Dim strLName, strLPYear, strLPMonth As String
            Dim blnCompDisable As Boolean

            Response.Write("<tr>")
            Response.Write("<td colspan='2'>")
            Response.Write("<table width='100%' cellpadding='1' cellspacing='0' border='0'>")
            Response.Write("<tr class='silver'>")
            Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderTopSilver BorderRightWhite XXSmall Bold'>Sr. No.</td>")
            Response.Write("<td align='center' valign='middle' class='BorderRightWhite BorderTopSilver XXSmall Bold'>Leave Type</td>")
            Response.Write("<td align='center' valign='middle' class='BorderRightWhite BorderTopSilver XXSmall Bold'>Yearly</td>")
            Response.Write("<td align='center' valign='middle' class='BorderRightWhite BorderTopSilver XXSmall Bold'>Monthly</td>")
            Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderTopSilver XXSmall Bold'>Type</td>")
            Response.Write("</tr>")

            For intLoop = 1 To 5
                If GenDetail1.Rows.Count > 0 Then
                    strLName = GenDetail1.Rows(0).Item("LName" & intLoop)
                    strLPYear = GenDetail1.Rows(0).Item("LPYear" & intLoop)
                    strLPMonth = GenDetail1.Rows(0).Item("LPMonth" & intLoop)
                    strLType = GenDetail1.Rows(0).Item("LType" & intLoop)
                Else
                    strLName = ""
                    strLPYear = 0
                    strLPMonth = 0
                    strLType = 0
                End If
                blnCompDisable = IIf(intMode = 0 Or (intItemCount > 0 And Trim(strLName) = ""), True, False)

                ' Put Row
                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' width='1%' class='BorderLeftSilver BorderRight BorderTop questions'>" & intLoop & ".</td>")

                ' LName
                Response.Write("<td align='left' width='96%' class='BorderRight BorderTop questions'>")
                Response.Write("<input type='text' name='txtLName' id='txtLName' maxlength='30' value='" & Replace(strLName, "'", "&#39;") & "' " & IIf(blnCompDisable, " readOnly ", "") & " class='InputNoBorder questions' style='width: 100%' />")
                Response.Write("<input type='hidden' name='txtLName2' id='txtLName2' value='" & strLName & "'>")
                Response.Write("</td>")

                ' LYear
                Response.Write("<td align='left' width='1%' class='BorderRight BorderTop questions'>")
                Response.Write("<input type='text' name='txtLPYear' id='txtLPYear' maxlength='5' value='" & Val(strLPYear) & "' " & IIf(blnCompDisable, " readOnly ", "") & " onblur='checkNumeric(this, 0)' class='InputNoBorder questions' style='width: 100%; Text-Align: right;' />")
                Response.Write("<input type='hidden' name='txtLPYear2' id='txtLPYear2' value='" & strLPYear & "'>")
                Response.Write("</td>")

                ' LMonth
                Response.Write("<td align='left' width='1%' class='BorderRight BorderTop questions'>")
                Response.Write("<input type='text' name='txtLPMonth' id='txtLPMonth' maxlength='5' value='" & Val(strLPMonth) & "' " & IIf(blnCompDisable, " readOnly ", "") & " onblur='checkNumeric(this, 0)' class='InputNoBorder questions' style='width: 100%; Text-Align: right;' />")
                Response.Write("<input type='hidden' name='txtLPMonth2' id='txtLPMonth2' value='" & strLPMonth & "'>")
                Response.Write("</td>")

                Response.Write("<td align='left' width='1%' class='BorderRightSilver BorderTop questions'>")
                Response.Write("<select id='cboLType' name='cboLType' class='InputNoBorder questions' style='width: 100px' />")
                Response.Write("<option '" & IIf(Val(strLType) = 0, " selected ", "") & "' value=0>None</option>")
                Response.Write("<option '" & IIf(Val(strLType) = 1, " selected ", "") & "' value=1>Encashable</option>")
                Response.Write("<option '" & IIf(Val(strLType) = 2, " selected ", "") & "' value=2>Carry Forward</option>")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            Response.Write("<tr><td colspan='5' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayOperationRateList()
            If strGenID <> "447" Then Exit Sub

            Response.Write("<tr><td class='BorderBigSepBottom' align='left' colspan='2'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' align='left' valign='top' colspan='2'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<thead>")
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td align='left'>Rate List&nbsp;</td>")
            Response.Write("<td noWrap align='right' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAddRate' name='btnAddRate' value='Add' onclick='OperationRateList_AddRow()' class='InputTopButton' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</thead>")
            Response.Write("<tr>")
            Response.Write("<td valign='top' colspan='2' align='center'>")
            'Response.Write("<table width='300px' class='MultiListBoxOperation' name='tblOperationRateList' id='tblOperationRateList' onload='LoadRateList()' WIDTH='100%' font='Arial' cellpadding='1' cellspacing='0' border='1' bordercolor='silver'></table>")
            Response.Write("<table width='300px' name='OperationRateList_Table' id='OperationRateList_Table' width='100%' font='Arial' cellpadding='1' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
#End Region

#Region " Save Details "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strSubID, strLocID As String
            Dim blnDuplicate As Boolean
            Dim intSaveError As Int16

            If GenDisplay.Rows.Count < 1 Then Exit Sub
            strLocID = CommonFxn.ApplicationValues.Item("Location")

            ' Form Object to DataTable
            If hidDirty.Value <> 2 Then
                blnDirty1 = SetFieldstoTable(txtName, blnDirty1)
            End If

            blnDirty2 = SetFieldstoTable(txtAbbrv, blnDirty2)
            blnDirty2 = SetFieldstoTable(hdText, blnDirty2)
            blnDirty2 = SetFieldstoTable(hdID, blnDirty2)

            blnDirty2 = SetFieldstoTable(cboType, blnDirty2)
            blnDirty2 = SetFieldstoTable(cboType1, blnDirty2)
            blnDirty2 = SetFieldstoTable(cboType3, blnDirty2)
            blnDirty2 = SetFieldstoTable(cboType2, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtLength, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtHeight, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtWidth, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtWeight, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtFile, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtAddress, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtLeave1, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtLeave2, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtIsoNo, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtHandling, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtTable12, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtTable22, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtTable11, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtTable21, blnDirty2)

            blnDirty2 = SetFieldstoTable(txtFreight, blnDirty2)
            blnDirty2 = SetFieldstoTable(txtFreightHQ, blnDirty2)
            blnDirty2 = SetFieldstoTable(chkSize, blnDirty2)
            blnDirty2 = SetFieldstoTable(chkColor, blnDirty2)
            blnDirty2 = SetFieldstoTable(chkSizeGroup, blnDirty2)
            blnDirty2 = SetFieldstoTable(chk4, blnDirty2)
            blnDirty2 = SetFieldstoTable(chk5, blnDirty2)
            blnDirty2 = SetFieldstoTable(chkAddOn, blnDirty2)

            ''Added By Niraj For Production Route and sample track 25_feb-2015
            
            blnDirty2 = SetFieldstoTable(cbopRoute, blnDirty2) ' Production Root
            blnDirty2 = SetFieldstoTable(cbosRoute, blnDirty2) ' Sample Track


            ' ------------------------------------------

            ' ======Added By Vinay Rai======For date type Txtbox===
            blnDirty2 = SetFieldstoTable(txtDate1, blnDirty2)
            ' ======Added By Deepak ======For Conversion Rate Txtbox===
            blnDirty2 = SetFieldstoTable(txtConversion, blnDirty2)
            '=======================================================
            If inpFileUp.Visible And Not IsNothing(inpFileUp.PostedFile) Then
                If Trim(inpFileUp.PostedFile.FileName) <> "" Then
                    GenTable.Rows(0).Item("numVal7") = inpFileUp.PostedFile.ContentLength / 1024
                    blnDirty2 = True
                End If
            End If

            If Trim(strGenID) = "045" Or Trim(strGenID) = "047" Then          ' Production Activity
                If Trim(GenTable.Rows(0).Item("chrVal2")) <> Trim(Request("hdSaveDelayDaysCriteria")) Then
                    GenTable.Rows(0).Item("chrVal2") = Trim(Request("hdSaveDelayDaysCriteria"))
                    blnDirty2 = True
                End If
            ElseIf Trim(strGenID) = "555" Then          ' Quality Parameter Options
                If Trim(GenTable.Rows(0).Item("chrVal2")) <> Trim(Request("hdSaveQualityParameterOptions")) Then
                    GenTable.Rows(0).Item("chrVal2") = Trim(Request("hdSaveQualityParameterOptions"))
                    blnDirty2 = True
                End If
            ElseIf Trim(strGenID) = "595" Then          ' Quality Fitness Check Options
                If Trim(GenTable.Rows(0).Item("chrVal2")) <> Trim(Request("hdSaveFitnessCheckOptions")) Then
                    GenTable.Rows(0).Item("chrVal2") = Trim(Request("hdSaveFitnessCheckOptions"))
                    blnDirty2 = True
                End If
            End If

            Select Case strGenID
                Case "025"          ' Size Group
                    blnSizeGrp = GetSizeGrp()
                Case "035"          ' Product Description
                    blnProductDescr = GetProductDescr()
                Case "045"          ' Production Activity
                    blnActivityCheckList = GetProductionActivityCheckList()
                Case "140"          ' Material Category
                    GetMaterialCategory()
                Case "180"          ' Currency
                    blnCurrency = GetCurrency()
                Case "435"          ' Leaves
                    GetLeave()
                Case "447"          ' Operation
                    blnOperation = GetOperation()
            End Select

            If Not (blnDirty1 Or blnDirty2 Or blnSizeGrp Or blnCurrency Or blnOperation Or blnActivityCheckList Or blnProductDescr) _
                    And (strGenID <> "025" Or strGenID <> "045" Or strGenID <> "140" Or strGenID <> "180" Or strGenID <> "435" Or strGenID <> "447" Or strGenID <> "035") Then
                intFormClose = 1
                Exit Sub
            End If
            ' ------------------------------------------

            ' check for duplicacy
            If blnDirty1 Then
                If intGenLevel = 1 Then
                    blnDuplicate = CommonFxn.ChkIntegrity("GenMst", "MainDescr", Replace(GenTable.Rows(0).Item("MainDescr"), "'", "''"), "GenID", strGenID, " pGenRowID <> '" & GenTable.Rows(0).Item("pGenRowID") & "'")
                Else
                    blnDuplicate = CommonFxn.ChkIntegrity("GenMst", "SubDescr", Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''"), "GenID+'|'+MainID", strGenID & "|" & strMainID, " pGenRowID <> '" & GenTable.Rows(0).Item("pGenRowID") & "'")
                End If
                If Not blnDuplicate Then
                    ErrorCode2Msg(IIf(Trim(lblName.Text) = "", "Description", lblName.Text) & " already exists!")
                    Exit Sub
                End If
            End If

            If blnDirty2 Then
                If lblAbbrv.Visible Then
                    blnDuplicate = CommonFxn.ChkIntegrity("GenMst", "Abbrv", Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''"), "GenID", strGenID, " pGenRowID <> '" & GenTable.Rows(0).Item("pGenRowID") & "'")
                    If Not blnDuplicate Then
                        ErrorCode2Msg(IIf(Trim(lblAbbrv.Text) = "", "Description", lblAbbrv.Text) & " already exists!")
                        Exit Sub
                    End If
                End If
            End If

            ' ------------------------------------------

            ' Check for Existence of Record
            If strpGenRowID <> "" Then
                strQry = "Select pGenRowID from GenMst " & _
                    " where pGenRowID = '" & strpGenRowID & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count < 1 Then intMode = 1
            End If

            ' ------------------------------------------
            intSaveError = CommonFxn.ExecuteQuery("Begin Tran")
            If intSaveError < 0 Then
                ErrorCode2Msg("Database connectivity failed!")
                Exit Sub
            End If
            If intMode = 1 Then
                'Generate the Primary Key
                strQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & strLocID & "'"
                Dataset = CommonFxn.GetData(strQry)
                strpGenRowID = strLocID & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")
                GenTable.Rows(0).Item("pGenRowID") = strpGenRowID
                ' ------------------------------------------
                'Generate the Candidate Key
                If intGenLevel = 1 Then
                    strQry = "Select ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '" & strGenID & "' and LOCID = '" & strLocID & "' "
                    Dataset = CommonFxn.GetData(strQry)
                    strMainID = strLocID & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")
                    GenTable.Rows(0).Item("MainID") = strMainID
                ElseIf intGenLevel = 3 Then
                    strQry = "Select ISNULL(Max(SubID),0) as SubID from GenMst where GenID = '" & strGenID & "' and MainID = '" & strMainID & "' and LOCID = '" & strLocID & "'"
                    Dataset = CommonFxn.GetData(strQry)
                    strSubID = strLocID & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("SubID"), 4)) + 1, "0000000")
                    GenTable.Rows(0).Item("SubID") = strSubID
                End If
                ' ------------------------------------------

                strQry = " Insert into GenMst(pGenRowID, LocID, " & _
                    " GenID, MainID, SubID, Abbrv, MainDescr, SubDescr, numVal1, " & _
                    " numVal2, numVal3, numVal4, numVal5, numVal6,numVal7,numVal8,numVal9,numVal10,numVal11,chrVal1, chrVal2, " & _
                    " chrVal3, dtVal1, recEnable, recDirty, recUser, ProuteID, SrouteID,chrVal4 ) " & _
                    " Values ( '" & GenTable.Rows(0).Item("pGenRowID") & "', " & _
                    " '" & GenTable.Rows(0).Item("LocID") & "', '" & GenTable.Rows(0).Item("GenID") & "', " & _
                    " '" & GenTable.Rows(0).Item("MainID") & "', '" & GenTable.Rows(0).Item("SubID") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("MainDescr"), "'", "''") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', " & _
                    " " & GenTable.Rows(0).Item("numVal1") & ", " & GenTable.Rows(0).Item("numVal2") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal3") & ", " & GenTable.Rows(0).Item("numVal4") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal5") & ", " & GenTable.Rows(0).Item("numVal6") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal7") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal8") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal9") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal10") & ", " & _
                    " " & GenTable.Rows(0).Item("numVal11") & ", " & _
                    " '" & Replace(GenTable.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                    " '" & Replace(Trim(GenTable.Rows(0).Item("chrVal3")), "'", "''") & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenTable.Rows(0).Item("dtVal1"), intDtFormat), intDtFormat) & ", " & _
                    " " & GenTable.Rows(0).Item("recEnable") & ", 1, '" & CommonFxn.User.ID & "', " & _
                    "'" & GenTable.Rows(0).Item("ProuteID") & "', " & _
                    "'" & GenTable.Rows(0).Item("SrouteID") & "', " & _
                    "'" & GenTable.Rows(0).Item("chrVal4") & "')"
                If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & GenTable.Rows(0).Item("pGenRowID"), "Insertion", "General Master") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not insert the record in General Master Table")
                    Exit Sub
                End If
            Else
                strQry = ""
                If blnDirty1 Then
                    strQry &= " MainDescr = '" & Replace(GenTable.Rows(0).Item("MainDescr"), "'", "''") & "', "
                    If intGenLevel = 3 Then strQry &= " SubDescr = '" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', "
                End If

                If blnDirty2 Then
                    If intGenLevel = 1 Then strQry &= " SubDescr='" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', "
                    strQry &= " Abbrv='" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                        " numVal1=" & GenTable.Rows(0).Item("numVal1") & ", " & _
                        " numVal2=" & GenTable.Rows(0).Item("numVal2") & ", " & _
                        " numVal3=" & GenTable.Rows(0).Item("numVal3") & ", " & _
                        " numVal4=" & GenTable.Rows(0).Item("numVal4") & ", " & _
                        " numVal5=" & GenTable.Rows(0).Item("numVal5") & ", " & _
                        " numVal6=" & GenTable.Rows(0).Item("numVal6") & ", " & _
                        " numVal7=" & GenTable.Rows(0).Item("numVal7") & ", " & _
                        " numVal8=" & GenTable.Rows(0).Item("numVal8") & ", " & _
                        " numVal9=" & GenTable.Rows(0).Item("numVal9") & ", " & _
                        " numVal10=" & GenTable.Rows(0).Item("numVal10") & ", " & _
                        " numVal11=" & GenTable.Rows(0).Item("numVal11") & ", " & _
                        " chrVal1='" & Replace(GenTable.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                        " chrVal2='" & Replace(GenTable.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                        " chrVal3 = '" & Replace(GenTable.Rows(0).Item("chrVal3"), "'", "''") & "', " & _
                        " dtVal1 = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenTable.Rows(0).Item("dtVal1"), intDtFormat), intDtFormat) & ", " & _
                        " ProuteID='" & GenTable.Rows(0).Item("ProuteID") & "'," & _
                        " SrouteID='" & GenTable.Rows(0).Item("SrouteID") & "'," & _
                        " chrVal4='" & GenTable.Rows(0).Item("chrVal4") & "',"
                End If
                If Trim(strQry) <> "" Then
                    strQry = "Update GenMst " & _
                        " Set " & strQry & " recUser= '" & CommonFxn.User.ID & "',recDt = getdate(), recDirty=1 " & _
                        " Where pGenRowID='" & strpGenRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & GenTable.Rows(0).Item("pGenRowID"), "Updation", "General Master") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not update the record in GeneralMaster Table")
                        Exit Sub
                    End If
                End If
            End If


            If Trim(strGenID) = "025" And blnSizeGrp Then           ' Size Group
                If Not SaveSizeDescr() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Size Description")
                    Exit Sub
                End If
            End If

            If Trim(strGenID) = "035" And blnProductDescr Then           ' Product Description
                If Not SaveProductDescr() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Prodcuct Description")
                    Exit Sub
                End If
            End If


            If Trim(strGenID) = "045" And blnActivityCheckList Then     ' Production Activity
                If Not SaveProductionActivityCheckList() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Size Description")
                    Exit Sub
                End If
            End If

            If Trim(strGenID) = "180" And blnCurrency Then              ' Currency
                If Not CurrencyConversion_SaveCurrency() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Currency Rate")
                    Exit Sub
                End If
            End If
            If Trim(strGenID) = "447" And blnOperation Then             ' Operations
                If Not SaveOperation() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Operation Rate")
                    Exit Sub
                End If
            End If

            If Trim(strGenID) = "140" Then
                If intSaveError < SaveMaterialCategory() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Material Details")
                    Exit Sub
                End If
            End If

            If Trim(strGenID) = "320" AndAlso Val(GenTable.Rows(0).Item("numVal2")) > 0 Then                              ' Sample Size Code
                strQry = "Update GenMst SET numVal2 = (CASE WHEN pGenRowID = '" & Trim(strpGenRowID) & "' THEN 1 ELSE 0 END) WHERE GenID='320' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Set Default.")
                    Exit Sub
                End If
            End If

            If Trim(strGenID) = "435" Then
                If intSaveError < SaveLeave() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the record of Size Description")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            If inpFileUp.Visible Then
                If Not UploadFile() Then Exit Sub
            End If

            intFormClose = 1
            ErrorCode2Msg()
        End Sub
        Private Function SaveMaterialCategory() As Int16
            Dim intLoop As Int16
            Dim blnInsertMode As Boolean
            Dim strQry, strQry1, strQry2 As String

            strQry1 = "SELECT CategoryID From CategoryMst Where CategoryID = '" & Trim(strpGenRowID) & "' "
            Dataset = CommonFxn.GetData(strQry1)
            blnInsertMode = Dataset.Tables(0).Rows.Count < 1

            If blnInsertMode Then
                strQry1 = " INSERT INTO CategoryMst(ItemTypeID, CategoryID, LocID, " & _
                    "  CategoryName, Abbrv, UnitID, recDirty, recUser, FieldType, ShowTotal "
                strQry2 = " VALUES ('" & Left(GenTable.Rows(0).Item("MainID"), 2) & "', " & _
                    " '" & GenTable.Rows(0).Item("pGenRowID") & "', " & _
                    " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', " & _
                    " '" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                    " " & IIf(Trim(GenTable.Rows(0).Item("chrVal1")) = "", " Null ", "'" & GenTable.Rows(0).Item("chrVal1") & "'") & ", " & _
                    " 1, '" & CommonFxn.User.ID & "', " & _
                    " " & IIf(Trim(GenDetail1.Rows(0).Item("FieldType")) = "", " Null ", "'" & GenDetail1.Rows(0).Item("FieldType") & "'") & ", " & _
                    " " & IIf(Trim(GenDetail1.Rows(0).Item("ShowTotal")) = "", " Null ", "'" & GenDetail1.Rows(0).Item("ShowTotal") & "'") & " "

            Else
                strQry1 = " UPDATE CategoryMst SET " & _
                    " CategoryName='" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', " & _
                    " Abbrv='" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                    " UnitID=" & IIf(Trim(GenTable.Rows(0).Item("chrVal1")) = "", " Null ", "'" & GenTable.Rows(0).Item("chrVal1") & "'") & ", " & _
                    " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate(), " & _
                    " FieldType=" & IIf(Trim(GenDetail1.Rows(0).Item("FieldType")) = "", " Null ", "'" & GenDetail1.Rows(0).Item("FieldType") & "'") & ", " & _
                    " ShowTotal=" & IIf(Trim(GenDetail1.Rows(0).Item("ShowTotal")) = "", " Null ", "'" & GenDetail1.Rows(0).Item("ShowTotal") & "'") & " "

                strQry2 = " WHERE CategoryID = '" & strpGenRowID & "' "
            End If
            For intLoop = 1 To 50
                If blnInsertMode Then
                    strQry1 &= ", Level" & intLoop & ", Group" & intLoop
                    strQry2 &= ", " & IIf(Trim(GenDetail1.Rows(0).Item("Level" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("Level" & intLoop), "'", "''")) & "'") & _
                        ", " & Val(GenDetail1.Rows(0).Item("Group" & intLoop))
                Else
                    strQry1 &= ", Level" & intLoop & "=" & IIf(Trim(GenDetail1.Rows(0).Item("Level" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("Level" & intLoop), "'", "''")) & "'") & _
                        ", Group" & intLoop & "=" & Val(GenDetail1.Rows(0).Item("Group" & intLoop)) & ""
                End If
            Next

            For intLoop = 1 To 10
                If blnInsertMode Then
                    strQry1 &= ", MoreLevel" & intLoop & " "
                    strQry2 &= ", " & IIf(Trim(GenDetail1.Rows(0).Item("MoreLevel" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("MoreLevel" & intLoop), "'", "''")) & "'")
                Else
                    strQry1 &= ", MoreLevel" & intLoop & "=" & IIf(Trim(GenDetail1.Rows(0).Item("MoreLevel" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("MoreLevel" & intLoop), "'", "''")) & "'")
                End If
            Next

            strQry = strQry1 & ") " & strQry2 & ") "
            If blnInsertMode Then
                strQry = strQry1 & ") " & strQry2 & ") "
            Else
                strQry = strQry1 & " " & strQry2 & " "
            End If

            If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & GenTable.Rows(0).Item("pGenRowID")) < 0 Then
                Return -1
            End If

            Return 0
        End Function
        Private Function SaveLeave() As Int16
            Dim intLoop, i As Int16
            Dim blnInsertMode As Boolean
            Dim strQry, strQry1, strQry2, strNewRowID As String


            For i = 0 To GenDetail1.Rows.Count - 1
                If GenDetail1.Rows(i).Item("pRowID") Is DBNull.Value Then
                    blnInsertMode = True
                    strNewRowID = CommonFxn.GenerateNewID("GenLeave")
                    strQry1 = " Insert into GenLeave( " & _
                        " pRowID, LocID, GenRowID, recDirty, recUser "
                    strQry2 = " values ('" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & GenTable.Rows(0).Item("pGenRowID") & "', 1, '" & CommonFxn.User.ID & "' "
                Else
                    strQry1 = " Update GenLeave set " & _
                        " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() "
                    strQry2 = " Where GenRowID = '" & strpGenRowID & "' "
                End If
            Next

            For intLoop = 1 To 5
                If blnInsertMode = True Then
                    strQry1 &= ", LName" & intLoop & ", LPYear" & intLoop & ", LPMonth" & intLoop & ", LType" & intLoop
                    strQry2 &= ", " & IIf(Trim(GenDetail1.Rows(0).Item("LName" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("LName" & intLoop), "'", "''")) & "'") & _
                        ", " & GenDetail1.Rows(0).Item("LPYear" & intLoop) & ", " & GenDetail1.Rows(0).Item("LPMonth" & intLoop) & ", " & GenDetail1.Rows(0).Item("LType" & intLoop)
                ElseIf Trim(GenDetail1.Rows(0).Item("LName" & intLoop)) <> "" Then
                    strQry1 &= ", LName" & intLoop & "=" & IIf(Trim(GenDetail1.Rows(0).Item("LName" & intLoop)) = "", "Null", "'" & Trim(Replace(GenDetail1.Rows(0).Item("LName" & intLoop), "'", "''")) & "'") & _
                        ", LPYear" & intLoop & "=" & GenDetail1.Rows(0).Item("LPYear" & intLoop) & " " & _
                        ", LPMonth" & intLoop & "=" & GenDetail1.Rows(0).Item("LPMonth" & intLoop) & " " & _
                        ", LType" & intLoop & "=" & GenDetail1.Rows(0).Item("LType" & intLoop) & ""
                End If
            Next
            strQry = strQry1 & ") " & strQry2 & ") "
            If blnInsertMode Then
                strQry = strQry1 & ") " & strQry2 & ") "
            Else
                strQry = strQry1 & " " & strQry2 & " "
            End If

            If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & GenTable.Rows(0).Item("pGenRowID")) < 0 Then
                Return -1
            End If

        End Function
        Private Function UploadFile() As Boolean
            Dim strFile, strFileName, strFileExtn, xtr(), strQry As String
            strFile = inpFileUp.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then ' Or UCase(Dir(strDocumentFolderFtp & Trim(strFileName))) = UCase(Trim(strFileName)) Then
                Return True
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))

            On Error GoTo errFlg
            strFile = strDocumentFolderFtp & strFileName
            inpFileUp.PostedFile.SaveAs(strFile)

            strQry = " Update GenMst Set ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "' " & _
                " Where pGenRowID='" & strpGenRowID & "' "
            CommonFxn.ExecuteQuery(strQry)
            If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & GenTable.Rows(0).Item("pGenRowID"), "Upload", "General Master") < 0 Then
                ErrorCode2Msg("Could not upload the file to server")
                Return False
            End If

            GenTable.Rows(0).Item("ImageName") = strFileName
            Return True
            Exit Function

errFlg:
            ErrorCode2Msg("Could not upload the file to server")

        End Function
        Private Sub GetMaterialCategory()
            Dim arrCompLevel(), arrData() As String
            Dim intLoop As Int16
            Dim dRow As DataRow

            ' -- Components -----------------------------------------------------
            arrCompLevel = Split(Request("hdMaterialCategory"), "|~!")
            If IsNothing(arrCompLevel) Then Exit Sub
            If arrCompLevel.Length < 62 Then ReDim Preserve arrCompLevel(61)

            If GenDetail1.Rows.Count < 1 Then
                dRow = GenDetail1.NewRow()
                For intLoop = 1 To 50
                    dRow.Item("Level" & intLoop) = ""
                    dRow.Item("Group" & intLoop) = 0
                Next
                For intLoop = 1 To 10
                    dRow.Item("MoreLevel" & intLoop) = ""
                Next
                dRow.Item("FieldType") = ""
                dRow.Item("ShowTotal") = ""
                GenDetail1.Rows.Add(dRow)
            End If

            ' -- Components -----------------------------------------------------
            For intLoop = 1 To 50
                arrData = Split(Trim(arrCompLevel(intLoop - 1)), "!~|")
                If arrData.Length < 2 Then ReDim Preserve arrData(1)
                If GenDetail1.Rows(0).Item("Level" & intLoop) <> Trim(arrData(0)) Then
                    GenDetail1.Rows(0).Item("Level" & intLoop) = Trim(arrData(0))
                    blnDirty2 = True
                End If
                If GenDetail1.Rows(0).Item("Group" & intLoop) <> Val(arrData(1)) Then
                    GenDetail1.Rows(0).Item("Group" & intLoop) = Val(arrData(1))
                    blnDirty2 = True
                End If
            Next
            ' -------------------------------------------------------------------

            ' -- Inspection Components ------------------------------------------
            For intLoop = 1 To 10
                If GenDetail1.Rows(0).Item("MoreLevel" & intLoop) <> Trim(arrCompLevel(intLoop + 49)) Then
                    GenDetail1.Rows(0).Item("MoreLevel" & intLoop) = Trim(arrCompLevel(intLoop + 49))
                    blnDirty2 = True
                End If
            Next
            If GenDetail1.Rows(0).Item("FieldType") <> Trim(arrCompLevel(60)) OrElse _
                            GenDetail1.Rows(0).Item("ShowTotal") <> Trim(arrCompLevel(61)) Then
                GenDetail1.Rows(0).Item("FieldType") = Trim(arrCompLevel(60))
                GenDetail1.Rows(0).Item("ShowTotal") = Trim(arrCompLevel(61))
                blnDirty2 = True
            End If
            ' -------------------------------------------------------------------
        End Sub
        Private Sub GetLeave()
            Dim strLName(), strLPYear(), strLPMonth(), strLType() As String
            Dim intLoop As Int16
            Dim DRow As DataRow

            strLName = Request.Form.GetValues("txtLName")
            strLPYear = Request.Form.GetValues("txtLPYear")
            strLPMonth = Request.Form.GetValues("txtLPMonth")
            strLType = Request.Form.GetValues("cboLType")

            If IsNothing(strLName) Then Exit Sub

            If GenDetail1.Rows.Count < 1 Then
                DRow = GenDetail1.NewRow()
                For intLoop = 1 To 5
                    DRow.Item("LName" & intLoop) = ""
                    DRow.Item("LPYear" & intLoop) = 0
                    DRow.Item("LPMonth" & intLoop) = 0
                    DRow.Item("LType" & intLoop) = 0
                Next
                GenDetail1.Rows.Add(DRow)
            End If

            If strLName.Length < 5 Then ReDim Preserve strLName(4)

            For intLoop = 1 To 5
                If GenDetail1.Rows(0).Item("LName" & intLoop) <> Trim(strLName(intLoop - 1)) Then
                    GenDetail1.Rows(0).Item("LName" & intLoop) = Trim(strLName(intLoop - 1))
                    blnDirty2 = True
                End If
                If GenDetail1.Rows(0).Item("LPYear" & intLoop) <> Val(strLPYear(intLoop - 1)) Then
                    GenDetail1.Rows(0).Item("LPYear" & intLoop) = Val(strLPYear(intLoop - 1))
                    blnDirty2 = True
                End If

                If GenDetail1.Rows(0).Item("LPMonth" & intLoop) <> Val(strLPMonth(intLoop - 1)) Then
                    GenDetail1.Rows(0).Item("LPMonth" & intLoop) = Val(strLPMonth(intLoop - 1))
                    blnDirty2 = True
                End If

                If GenDetail1.Rows(0).Item("LType" & intLoop) <> Val(strLType(intLoop - 1)) Then
                    GenDetail1.Rows(0).Item("LType" & intLoop) = Val(strLType(intLoop - 1))
                    blnDirty2 = True
                End If

            Next
        End Sub
        Private Function GetSizeGrp() As Boolean
            Dim drSizeDetail(), drSizeNew As DataRow
            Dim arrSize(), arrRowSize() As String
            Dim intCount As Integer

            If Trim(Request("hdSave")) = "" Then Return False
            arrRowSize = Split(Trim(Request("hdSave")), "~")
            If IsNothing(arrRowSize) Then Return False

            For intCount = 0 To arrRowSize.Length - 1
                arrSize = Split(arrRowSize(intCount), "|")
                If arrSize.Length < 5 Then ReDim Preserve arrRowSize(4)
                drSizeDetail = GenDetail1.Select("pRowID='" & Trim(arrSize(0)) & "'")

                If drSizeDetail.Length = 0 Then
                    drSizeNew = GenDetail1.NewRow()
                    drSizeNew.Item("pRowID") = ""
                    drSizeNew.Item("SeqNo") = Val(arrSize(1))
                    drSizeNew.Item("SizeGroupDescr") = Trim(arrSize(2))
                    drSizeNew.Item("DeafultID") = Val(arrSize(3))
                    drSizeNew.Item("RemoveFlag") = Val(arrSize(4))
                    GenDetail1.Rows.Add(drSizeNew)
                    GetSizeGrp = True
                Else
                    If drSizeDetail(0).Item("SeqNo") <> Val(arrSize(1)) _
                            Or drSizeDetail(0).Item("SizeGroupDescr") <> Trim(arrSize(2)) _
                            Or drSizeDetail(0).Item("DeafultID") <> Val(arrSize(3)) _
                            Or drSizeDetail(0).Item("RemoveFlag") <> Val(arrSize(4)) Then
                        drSizeDetail(0).Item("SeqNo") = Val(arrSize(1))
                        drSizeDetail(0).Item("SizeGroupDescr") = Trim(arrSize(2))
                        drSizeDetail(0).Item("DeafultID") = Val(arrSize(3))
                        drSizeDetail(0).Item("RemoveFlag") = Val(arrSize(4))
                        GetSizeGrp = True
                    End If
                End If
            Next
        End Function
        Private Function GetProductDescr() As Boolean
            Dim drProdDecsrDetail(), drProdDecsrNew As DataRow
            Dim arrProdDecsr(), arrRowProdDecsr() As String
            Dim intCount As Integer

            If Trim(Request("hdSave")) = "" Then Return False
            arrRowProdDecsr = Split(Trim(Request("hdSave")), "|~!")
            If IsNothing(arrRowProdDecsr) Then Return False

            For intCount = 0 To arrRowProdDecsr.Length - 1
                arrProdDecsr = Split(arrRowProdDecsr(intCount), "!~|")
                If arrProdDecsr.Length < 5 Then ReDim Preserve arrRowProdDecsr(4)
                drProdDecsrDetail = GenProdDecr.Select("pRowID = '" & Trim(arrProdDecsr(1)) & "' ")

                If drProdDecsrDetail.Length = 0 Then
                    drProdDecsrNew = GenProdDecr.NewRow()
                    drProdDecsrNew.Item("pRowID") = ""
                    drProdDecsrNew.Item("SeqNo") = Val(arrProdDecsr(0))
                    drProdDecsrNew.Item("SizeGroupDescr") = Trim(arrProdDecsr(2))
                    drProdDecsrNew.Item("recEnable") = Val(arrProdDecsr(3))
                    drProdDecsrNew.Item("RemoveFlag") = Val(arrProdDecsr(4))
                    GenProdDecr.Rows.Add(drProdDecsrNew)
                    GetProductDescr = True
                Else
                    If drProdDecsrDetail(0).Item("SeqNo") <> Val(arrProdDecsr(0)) _
                            Or drProdDecsrDetail(0).Item("SizeGroupDescr") <> Trim(arrProdDecsr(2)) _
                            Or drProdDecsrDetail(0).Item("recEnable") <> Val(arrProdDecsr(3)) _
                            Or drProdDecsrDetail(0).Item("RemoveFlag") <> Val(arrProdDecsr(4)) Then
                        drProdDecsrDetail(0).Item("SeqNo") = Val(arrProdDecsr(0))
                        drProdDecsrDetail(0).Item("SizeGroupDescr") = Trim(arrProdDecsr(2))
                        drProdDecsrDetail(0).Item("recEnable") = Val(arrProdDecsr(3))
                        drProdDecsrDetail(0).Item("RemoveFlag") = Val(arrProdDecsr(4))
                        GetProductDescr = True
                    End If
                End If
            Next
        End Function
        Private Function GetProductionActivityCheckList() As Boolean
            Dim drCheckList(), ndrCheckList As DataRow
            Dim arrSize(), arrRowSize() As String
            Dim intCount As Integer
            Dim blnDirty As Boolean = False

            If Trim(Request("hdSave")) = "" Then Return False
            arrRowSize = Split(Trim(Request("hdSave")), "|~!")
            If IsNothing(arrRowSize) Then Return False

            For intCount = 0 To arrRowSize.Length - 1
                arrSize = Split(arrRowSize(intCount), "!~|")
                If arrSize.Length < 8 Then ReDim Preserve arrRowSize(7)
                drCheckList = GenDetail1.Select("pRowID='" & Trim(arrSize(1)) & "'")

                If drCheckList.Length = 0 Then
                    ndrCheckList = GenDetail1.NewRow()
                    ndrCheckList.Item("pRowID") = ""
                    ndrCheckList.Item("SeqNo") = Val(arrSize(0))
                    ndrCheckList.Item("CheckListDescr") = Trim(arrSize(2))
                    ndrCheckList.Item("IsSelected") = Val(arrSize(3))
                    ndrCheckList.Item("chrVal1") = Trim(arrSize(4))
                    ndrCheckList.Item("numVal1") = Val(arrSize(5))
                    ndrCheckList.Item("numVal2") = Val(arrSize(6))
                    ndrCheckList.Item("numVal3") = Val(arrSize(7))
                    ndrCheckList.Item("recDirty") = 1
                    GenDetail1.Rows.Add(ndrCheckList)
                    blnDirty = True
                Else
                    If drCheckList(0).Item("SeqNo") <> Val(arrSize(0)) _
                            Or drCheckList(0).Item("CheckListDescr") <> Trim(arrSize(2)) _
                            Or drCheckList(0).Item("IsSelected") <> Val(arrSize(3)) _
                            Or drCheckList(0).Item("chrVal1") <> Trim(arrSize(4)) _
                            Or drCheckList(0).Item("numVal1") <> Val(arrSize(5)) _
                            Or drCheckList(0).Item("numVal2") <> Val(arrSize(6)) _
                            Or drCheckList(0).Item("numVal3") <> Val(arrSize(7)) Then
                        drCheckList(0).Item("SeqNo") = Val(arrSize(0))
                        drCheckList(0).Item("CheckListDescr") = Trim(arrSize(2))
                        drCheckList(0).Item("IsSelected") = Val(arrSize(3))
                        drCheckList(0).Item("chrVal1") = Trim(arrSize(4))
                        drCheckList(0).Item("numVal1") = Val(arrSize(5))
                        drCheckList(0).Item("numVal2") = Val(arrSize(6))
                        drCheckList(0).Item("numVal3") = Val(arrSize(7))
                        drCheckList(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
        Private Function GetCurrency() As Boolean
            Dim drCurrDetail(), drCurrNew As DataRow
            Dim arrCurr(), arrRowCurr() As String
            Dim intCount As Integer

            If Trim(Request("hdCurrencyConversion_Currency")) = "" Then Return False
            arrRowCurr = Split(Trim(Request("hdCurrencyConversion_Currency")), "~")
            If IsNothing(arrRowCurr) Then Return False

            For intCount = 0 To arrRowCurr.Length - 1
                arrCurr = Split(arrRowCurr(intCount), "|")
                If arrCurr.Length < 3 Then ReDim Preserve arrRowCurr(4)
                drCurrDetail = GenDetail1.Select("pRowID='" & Trim(arrCurr(0)) & "'")

                If drCurrDetail.Length = 0 Then
                    drCurrNew = GenDetail1.NewRow()
                    drCurrNew.Item("pRowID") = ""
                    drCurrNew.Item("ConvDate") = CommonFxn.DateCheck.GetStringToDate(arrCurr(1), 0)
                    drCurrNew.Item("ConvINR") = Val(arrCurr(2))
                    drCurrNew.Item("ConvUS") = Val(arrCurr(3))
                    GenDetail1.Rows.Add(drCurrNew)
                    GetCurrency = True
                Else
                    drCurrDetail(0).Item("ConvDate") = CommonFxn.DateCheck.GetStringToDate(arrCurr(1), 0)
                    drCurrDetail(0).Item("ConvINR") = Val(arrCurr(2))
                    drCurrDetail(0).Item("ConvUS") = Val(arrCurr(3))
                    GetCurrency = True
                End If
            Next
        End Function
        Private Function CurrencyConversion_SaveCurrency() As Boolean
            Dim strQry, strNewRowID, strDefaultID As String
            Dim i As Integer

            strNewRowID = "" : strDefaultID = ""

            'Saving into Database
            For i = 0 To GenDetail1.Rows.Count - 1
                If GenDetail1.Rows(i).Item("pRowID") = "" Then
                    If Not IsDBNull(GenDetail1.Rows(i).Item("ConvDate")) And (Val(GenDetail1.Rows(i).Item("ConvINR")) + Val(GenDetail1.Rows(i).Item("ConvUS"))) > 0 Then
                        strNewRowID = CommonFxn.GenerateNewID("GenCurrecyMst")
                        strQry = " Insert into GenCurrecyMst(pRowID , LocID, GenRowID, ConvDate, " & _
                            " ConvINR, ConvUS, recEnable, recDirty, recUser)Values( " & _
                            " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpGenRowID & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenDetail1.Rows(i).Item("ConvDate"), 0), 0) & ", " & _
                            " " & GenDetail1.Rows(i).Item("ConvINR") & ", " & _
                            " " & GenDetail1.Rows(i).Item("ConvUS") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "GenCurrecyMst") < 0 Then
                            Return False
                        End If
                        GenDetail1.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = GenDetail1.Rows(i).Item("pRowID")
                    If Not IsDBNull(GenDetail1.Rows(i).Item("ConvDate")) And (Val(GenDetail1.Rows(i).Item("ConvINR")) + Val(GenDetail1.Rows(i).Item("ConvUS"))) > 0 Then
                        strQry = " Update GenCurrecyMst Set" & _
                                " ConvDate =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenDetail1.Rows(i).Item("ConvDate"), 0), 0) & ", " & _
                                " ConvINR = " & GenDetail1.Rows(i).Item("ConvINR") & ", " & _
                                " ConvUS = " & GenDetail1.Rows(i).Item("ConvUS") & ", " & _
                                " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                                " recDt = getDate() " & _
                                " Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, GenDetail1.Rows(i).Item("pRowID"), "Updation", "GenCurrecyMst") < 0 Then
                            Return False
                        End If
                    Else
                        If GenDetail1.Rows(i).Item("pRowID") <> "" Then
                            strQry = " Delete GenCurrecyMst Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, GenDetail1.Rows(i).Item("pRowID"), "Updation", "GenCurrecyMst") < 0 Then
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            CurrencyConversion_SaveCurrency = True
        End Function

        Private Function GetOperation() As Boolean
            Dim drCurrDetail(), drCurrNew As DataRow
            Dim arrCurr(), arrRowCurr() As String
            Dim intCount As Integer

            If Trim(Request("hdRateDetail")) = "" Then Return False
            arrRowCurr = Split(Trim(Request("hdRateDetail")), "~")
            If IsNothing(arrRowCurr) Then Return False

            For intCount = 0 To arrRowCurr.Length - 1
                arrCurr = Split(arrRowCurr(intCount), "|")
                If arrCurr.Length < 4 Then ReDim Preserve arrCurr(3)
                drCurrDetail = GenDetail1.Select("pRowID='" & Trim(arrCurr(0)) & "'")

                If drCurrDetail.Length = 0 Then
                    drCurrNew = GenDetail1.NewRow()
                    drCurrNew.Item("pRowID") = ""
                    drCurrNew.Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrCurr(1), 0)
                    drCurrNew.Item("Rate") = Val(arrCurr(2))
                    GenDetail1.Rows.Add(drCurrNew)
                    GetOperation = True
                Else
                    drCurrDetail(0).Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrCurr(1), 0)
                    drCurrDetail(0).Item("Rate") = Val(arrCurr(2))
                    GetOperation = True
                End If
            Next
        End Function
        Private Function SaveOperation() As Boolean
            Dim strQry, strNewRowID, strDefaultID As String
            Dim i As Integer

            strNewRowID = "" : strDefaultID = ""

            'Saving into Database
            For i = 0 To GenDetail1.Rows.Count - 1
                If GenDetail1.Rows(i).Item("pRowID") = "" Then
                    If Not IsDBNull(GenDetail1.Rows(i).Item("EffectiveDate")) And Val(GenDetail1.Rows(i).Item("Rate")) > 0 Then
                        strNewRowID = CommonFxn.GenerateNewID("RateList")
                        strQry = " Insert into RateList(pRowID, LocID, ItemID, MaterialID, OperationID, EffectiveDate, " & _
                            " Rate, recEnable, recDirty, recUser) " & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " null, null, '" & strpGenRowID & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenDetail1.Rows(i).Item("EffectiveDate"), 0), 0) & ", " & _
                            " " & GenDetail1.Rows(i).Item("Rate") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        GenDetail1.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = GenDetail1.Rows(i).Item("pRowID")
                    If Not IsDBNull(GenDetail1.Rows(i).Item("EffectiveDate")) And Val(GenDetail1.Rows(i).Item("Rate")) > 0 Then
                        strQry = " Update RateList Set" & _
                            " EffectiveDate =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenDetail1.Rows(i).Item("EffectiveDate"), 0), 0) & ", " & _
                            " Rate = " & GenDetail1.Rows(i).Item("Rate") & ", " & _
                            " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "' And OperationID = '" & strpGenRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        If GenDetail1.Rows(i).Item("pRowID") <> "" Then
                            strQry = " Delete RateList Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "' And OperationID = '" & strpGenRowID & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            SaveOperation = True
        End Function
        Private Function SaveSizeDescr() As Boolean
            Dim strQry, strNewRowID, strDefaultID As String
            Dim i As Integer

            strNewRowID = "" : strDefaultID = ""

            'Saving into Database
            For i = 0 To GenDetail1.Rows.Count - 1
                If GenDetail1.Rows(i).Item("pRowID") = "" Then
                    If GenDetail1.Rows(i).Item("RemoveFlag") = 0 And Trim(GenDetail1.Rows(i).Item("SizeGroupDescr")) <> "" Then
                        strNewRowID = CommonFxn.GenerateNewID("GenSizeGroupMst")
                        strQry = " Insert into GenSizeGroupMst(pRowID , LocID, GenRowID, " & _
                            " SizeGroupDescr, SeqNo, recEnable, recDirty, recUser)Values( " & _
                            " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpGenRowID & "', " & _
                            " '" & Replace(GenDetail1.Rows(i).Item("SizeGroupDescr"), "'", "''") & "', " & _
                            " " & GenDetail1.Rows(i).Item("SeqNo") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "GenSizeGroupMst") < 0 Then
                            Return False
                        End If
                        GenDetail1.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = GenDetail1.Rows(i).Item("pRowID")
                    If GenDetail1.Rows(i).Item("RemoveFlag") = 0 And Trim(GenDetail1.Rows(i).Item("SizeGroupDescr")) <> "" Then
                        strQry = " Update GenSizeGroupMst Set" & _
                            " SeqNo = " & GenDetail1.Rows(i).Item("SeqNo") & ", " & _
                            " SizeGroupDescr = '" & Replace(GenDetail1.Rows(i).Item("SizeGroupDescr"), "'", "''") & "', " & _
                            " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "' "

                        If CommonFxn.ExecuteQuery(strQry, GenDetail1.Rows(i).Item("pRowID"), "Updation", "GenSizeGroupMst") < 0 Then
                            Return False
                        End If
                    Else
                        If GenDetail1.Rows(i).Item("pRowID") <> "" Then
                            strQry = " Delete GenSizeGroupMst Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, GenDetail1.Rows(i).Item("pRowID"), "Updation", "GenSizeGroupMst") < 0 Then
                                Return False
                            End If
                        End If
                    End If
                End If
                If Val(GenDetail1.Rows(i).Item("RemoveFlag")) = 0 Then
                    If Val(GenDetail1.Rows(i).Item("DeafultID")) = 1 Or Trim(strDefaultID) = "" Then   'Mark Deafult Rate In the SRHdr Table In Case of Edit
                        strDefaultID = strNewRowID
                    End If
                End If
            Next
            If Trim(strDefaultID) <> "" Then   'Mark Deafult Size In the GENMST
                strQry = " Update GenMSt Set ChrVal3 = '" & strDefaultID & "' " & _
                         " Where pGenRowID = '" & strpGenRowID & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Set Size as Default!")
                    Return False
                End If
            End If
            SaveSizeDescr = True
        End Function
        Private Function SaveProductDescr() As Boolean
            Dim strQry, strNewRowID As String
            Dim i As Integer

            'Saving into Database
            For i = 0 To GenProdDecr.Rows.Count - 1
                If GenProdDecr.Rows(i).Item("pRowID") = "" Then
                    If Val(GenProdDecr.Rows(i).Item("RemoveFlag")) < 1 And Trim(GenProdDecr.Rows(i).Item("SizeGroupDescr")) <> "" Then
                        strNewRowID = CommonFxn.GenerateNewID("GenSizeGroupMst")
                        strQry = " Insert into GenSizeGroupMst(pRowID , LocID, GenRowID, " & _
                            " SizeGroupDescr, SeqNo, recEnable, recDirty, recUser)Values( " & _
                            " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpGenRowID & "', " & _
                            " '" & Replace(GenProdDecr.Rows(i).Item("SizeGroupDescr"), "'", "''") & "', " & _
                            " " & GenProdDecr.Rows(i).Item("SeqNo") & ", " & _
                            " " & GenProdDecr.Rows(i).Item("recEnable") & ", 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    strNewRowID = GenProdDecr.Rows(i).Item("pRowID")
                    If Val(GenProdDecr.Rows(i).Item("RemoveFlag")) < 1 And Trim(GenProdDecr.Rows(i).Item("SizeGroupDescr")) <> "" Then
                        strQry = " Update GenSizeGroupMst Set" & _
                            " SeqNo = " & Val(GenProdDecr.Rows(i).Item("SeqNo")) & ", " & _
                            " SizeGroupDescr = '" & Replace(GenProdDecr.Rows(i).Item("SizeGroupDescr"), "'", "''") & "', " & _
                            " recEnable = " & Val(GenProdDecr.Rows(i).Item("recEnable")) & ", recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                        " Where pRowID = '" & GenProdDecr.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    ElseIf GenProdDecr.Rows(i).Item("pRowID") <> "" Then
                            strQry = " Delete GenSizeGroupMst Where pRowID = '" & GenProdDecr.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function SaveProductionActivityCheckList() As Boolean
            Dim strQry, strNewRowID As String
            Dim i As Integer

            strNewRowID = ""

            'Saving into Database
            For i = 0 To GenDetail1.Rows.Count - 1
                If GenDetail1.Rows(i).Item("pRowID") = "" Then
                    If Val(GenDetail1.Rows(i).Item("IsSelected")) > 0 And Trim(GenDetail1.Rows(i).Item("CheckListDescr")) <> "" Then
                        strNewRowID = CommonFxn.GenerateNewID("GenSizeGroupMst")
                        strQry = " Insert into GenSizeGroupMst(pRowID , LocID, GenRowID, " & _
                            " SizeGroupDescr, SeqNo, chrVal1, numVal1, numVal2, numVal3, recEnable, recDirty, recUser)" & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpGenRowID & "', " & _
                            " '" & Replace(GenDetail1.Rows(i).Item("CheckListDescr"), "'", "''") & "', " & _
                            " " & GenDetail1.Rows(i).Item("SeqNo") & ", " & _
                            " " & IIf(Trim(GenDetail1.Rows(i).Item("chrVal1")) = "", "null", "'" & Trim(GenDetail1.Rows(i).Item("chrVal1")) & "'") & ", " & _
                            " " & GenDetail1.Rows(i).Item("numVal1") & ", " & _
                            " " & GenDetail1.Rows(i).Item("numVal2") & ", " & _
                            " " & GenDetail1.Rows(i).Item("numVal3") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        GenDetail1.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = GenDetail1.Rows(i).Item("pRowID")
                    If Val(GenDetail1.Rows(i).Item("IsSelected")) > 0 And Trim(GenDetail1.Rows(i).Item("CheckListDescr")) <> "" Then
                        strQry = " Update GenSizeGroupMst Set" & _
                            " SeqNo = " & GenDetail1.Rows(i).Item("SeqNo") & ", " & _
                            " SizeGroupDescr = '" & Replace(GenDetail1.Rows(i).Item("CheckListDescr"), "'", "''") & "', " & _
                            " chrVal1 = " & IIf(Trim(GenDetail1.Rows(i).Item("chrVal1")) = "", "null", "'" & Trim(GenDetail1.Rows(i).Item("chrVal1")) & "'") & ", " & _
                            " numVal1 = " & GenDetail1.Rows(i).Item("numVal1") & ", " & _
                            " numVal2 = " & GenDetail1.Rows(i).Item("numVal2") & ", " & _
                            " numVal3 = " & GenDetail1.Rows(i).Item("numVal3") & ", " & _
                            " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        If GenDetail1.Rows(i).Item("pRowID") <> "" Then
                            strQry = " Delete GenSizeGroupMst Where pRowID = '" & GenDetail1.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function SetFieldstoTable(ByVal objField As Object, ByVal blnDirty As Boolean) As Boolean
            Dim DRDisplay As DataRow()
            Dim strobjVal As String
            If objField.Visible Then
                DRDisplay = GenFormat.Select("ObjName = '" & objField.ID & "'")
                If DRDisplay.Length > 0 Then
                    If Mid(UCase(objField.ID), 1, 3) = "TXT" Or Mid(UCase(objField.ID), 1, 2) = "HD" Then
                        If DRDisplay(0).Item("Dtype") = "D" Then
                            strobjVal = CommonFxn.DateCheck.GetNearestDate(objField.value, 0)
                            If IsDBNull(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID))) And strobjVal <> "Null" _
                                    Or Not IsDBNull(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID))) And strobjVal = "Null" Then
                                SetFieldstoTable = True
                            ElseIf Not IsDBNull(GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID))) And strobjVal <> "Null" Then
                                If GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) <> strobjVal Then
                                    SetFieldstoTable = True
                                End If
                            End If
                            If SetFieldstoTable Then
                                GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) = IIf(strobjVal = "Null", System.DBNull.Value, strobjVal)
                            End If
                        Else
                            If GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) <> objField.value Then
                                SetFieldstoTable = True
                                GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) = objField.value
                            End If
                        End If
                    ElseIf Mid(UCase(objField.ID), 1, 3) = "CHK" Then
                        If GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) <> objField.Checked Then
                            SetFieldstoTable = True
                            GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) = objField.Checked
                        End If
                    ElseIf Mid(UCase(objField.ID), 1, 3) = "CBO" Then
                        If IsNothing(objField.SelectedItem) Then
                            strobjVal = ""
                        Else
                            strobjVal = objField.SelectedItem.Value
                        End If
                        If GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) <> strobjVal Then
                            SetFieldstoTable = True
                            GenTable.Rows(0).Item(GenDisplay.Rows(0).Item(objField.ID)) = strobjVal
                        End If
                    End If
                End If
            End If
            If Not SetFieldstoTable Then SetFieldstoTable = blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrMsg As String = "")
            lblErrorMsg.Visible = Trim(str0ErrMsg) <> ""
            lblErrorMsg.Text = Trim(str0ErrMsg) & " " & Trim(CommonFxn.GErrorMessage)
            CommonFxn.GErrorMessage = ""
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_CurrencyConversion() As String
            Dim strSomeScript, strHeading, strPRowID, strConvDate, strConvINR, strConvUS As String

            strSomeScript = "" : strHeading = "" : strPRowID = "" : strConvDate = "" : strConvINR = "" : strConvUS = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strHeading = "Sr.|Date" _
                & "|To " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) _
                & "|To " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))

            strSomeScript &= "CurrencyConversion_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ", '" & strHeading & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            Dim p As Integer
            For p = 0 To GenDetail1.Rows.Count - 1

                '' ---------- Initiate Parameters --------------------------------------------------------------
                strPRowID = Trim(GenDetail1.Rows(p).Item("pRowID"))
                strConvDate = CommonFxn.DateCheck.DateToString(GenDetail1.Rows(p).Item("ConvDate"), 0)
                strConvINR = Format(GenDetail1.Rows(p).Item("ConvINR"), "##0.00##")
                strConvUS = Format(GenDetail1.Rows(p).Item("ConvUS"), "##0.00##")
                '' ---------------------------------------------------------------------------------------------

                strSomeScript &= "CurrencyConversion_addItem('" & strPRowID & "', '" & strConvDate & "', '" & strConvINR & "', '" & strConvUS & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "CurrencyConversion_SetIndex(CurrencyConversion_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_ActivityCheckList() As String
            Dim strSomeScript As String

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript = FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("495", "", "", "", ""), "ActivityCheckList_PPMGroup", , "[General]") & vbNewLine
            strSomeScript &= "ActivityCheckList_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            Dim p As Integer
            For p = 0 To GenDetail1.Rows.Count - 1
                strSomeScript &= "ActivityCheckList_addItem( '" & Trim(GenDetail1.Rows(p).Item("pRowID")) & "', " _
                    & " '" & Replace(GenDetail1.Rows(p).Item("CheckListDescr"), "'", "&#39;") & "', " _
                    & " " & Val(GenDetail1.Rows(p).Item("IsSelected")) & ", " _
                    & " '" & Trim(GenDetail1.Rows(p).Item("chrVal1")) & "', " _
                    & " " & Val(GenDetail1.Rows(p).Item("SeqNo")) & ", " _
                    & " " & Val(GenDetail1.Rows(p).Item("numVal1")) & ", " _
                    & " " & Val(GenDetail1.Rows(p).Item("numVal2")) & ", " _
                    & " " & Val(GenDetail1.Rows(p).Item("numVal3")) & " );" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ActivityCheckList_SetIndex(ActivityCheckList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_DelayColorCode() As String
            Dim intLoop As Integer
            Dim strSomeScript, strValue, arrRow(), arrCol(), strDays, strColorHashCode, strRemoveFlag As String
            strSomeScript = "" : strDays = "" : strColorHashCode = "" : strRemoveFlag = ""

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            strSomeScript &= "DelayColorCode_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            strValue = Trim(GenTable.Rows(0).Item("chrVal2"))
            arrRow = Split(strValue, "|")

            For intLoop = 0 To arrRow.Length - 1
                arrCol = Split(arrRow(intLoop), "~")

                strValue = ""
                If arrCol.Length > 1 Then strValue = Trim(arrCol(1))
                If Trim(strValue) = "" Then strValue = "white"

                '' --- Initiate Parameters --------------------------------------------------------------------
                strDays = Format(Val(arrCol(0)), "0") : strColorHashCode = Replace(Trim(strValue), "'", "&#39;") : strRemoveFlag = ""
                '' --------------------------------------------------------------------------------------------

                strSomeScript &= "DelayColorCode_addItem('" & strDays & "', '" & strColorHashCode & "', '" & strRemoveFlag & "'); " & vbNewLine

            Next
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "DelayColorCode_SetIndex(DelayColorCode_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_SizeGroup() As String
            Dim strSomeScript, strRowID, strSeqNo, strSizeGroupDescr, strDefaultID, strRemoveFlag As String
            strSomeScript = "" : strRowID = "" : strSeqNo = "" : strSizeGroupDescr = "" : strDefaultID = "" : strRemoveFlag = ""

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            strSomeScript &= "SizeGroup_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            Dim p As Integer
            For p = 0 To GenDetail1.Rows.Count - 1
                '' --- Initiate Parameters --------------------------------------------------------------------
                strRowID = Trim(GenDetail1.Rows(p).Item("pRowID"))
                strSeqNo = GenDetail1.Rows(p).Item("SeqNo")
                strSizeGroupDescr = Replace(GenDetail1.Rows(p).Item("SizeGroupDescr"), "'", "&#39;")
                strDefaultID = GenDetail1.Rows(p).Item("DeafultID")
                strRemoveFlag = GenDetail1.Rows(p).Item("RemoveFlag")
                '' --------------------------------------------------------------------------------------------
                strSomeScript &= "SizeGroup_addItem('" & strRowID & "', '" & strSeqNo & "', '" & strSizeGroupDescr & "', '" & strDefaultID & "', '" & strRemoveFlag & "' );" & vbNewLine
            Next

            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "SizeGroup_SetIndex(SizeGroup_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Public Function BuildClientSideScript_QualityParameterOptions() As String
            Dim intLoop As Integer
            Dim strSomeScript, strValue, arr(), arrRow(), arrOpt() As String

            strSomeScript = ""
            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            strSomeScript &= "QualityParameterOptions_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            strValue = Trim(GenTable.Rows(0).Item("chrVal2"))
            arr = Split(strValue, ")S(")
            If arr.Length < 2 Then ReDim Preserve arr(1)

            arrRow = Split(arr(0), "|") : arrOpt = Split(arr(1), "|")
            If arrOpt.Length < arrRow.Length Then ReDim Preserve arrOpt(arrRow.Length - 1)

            For intLoop = 0 To arrRow.Length - 1
                arr = Split(Trim(arrRow(intLoop)), "~")
                strSomeScript &= "QualityParameterOptions_addItem('" & FrontObject.FixJSText(arr(0)) & "', '" & Format(Val(arrOpt(intLoop)), "0") & "');" & vbNewLine
            Next
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index -----------------------------------------------------------------------
            strSomeScript &= "QualityParameterOptions_SetIndex(QualityParameterOptions_Heading_Rows);" & vbNewLine
            '    '' ---------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_FitnessCheckOptions() As String
            Dim intLoop As Integer
            Dim strSomeScript, strValue, arr(), arrRow(), arrOpt() As String

            strSomeScript = ""
            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            strSomeScript &= "FitnessCheckOptions_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            strValue = Trim(GenTable.Rows(0).Item("chrVal2"))
            arr = Split(strValue, ")S(")
            If arr.Length < 2 Then ReDim Preserve arr(1)

            arrRow = Split(arr(0), "|") : arrOpt = Split(arr(1), "|")
            If arrOpt.Length < arrRow.Length Then ReDim Preserve arrOpt(arrRow.Length - 1)

            For intLoop = 0 To arrRow.Length - 1
                arr = Split(Trim(arrRow(intLoop)), "~")
                strSomeScript &= "FitnessCheckOptions_addItem('" & FrontObject.FixJSText(arr(0)) & "', '" & Format(Val(arrOpt(intLoop)), "0") & "');" & vbNewLine
            Next
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index -----------------------------------------------------------------------
            strSomeScript &= "FitnessCheckOptions_SetIndex(FitnessCheckOptions_Heading_Rows);" & vbNewLine
            '    '' ---------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_OperationRateList() As String
            Dim strSomeScript, strPRowID, strEffectiveDate, strRate As String

            strSomeScript = "" : strPRowID = "" : strEffectiveDate = "" : strRate = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "OperationRateList_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            Dim p As Integer

            For p = 0 To GenDetail1.Rows.Count - 1

                '' ---------- Initiate Parameters --------------------------------------------------------------
                strPRowID = Trim(GenDetail1.Rows(p).Item("pRowID"))
                strEffectiveDate = CommonFxn.DateCheck.DateToString(GenDetail1.Rows(p).Item("EffectiveDate"), 0)
                strRate = Format(GenDetail1.Rows(p).Item("Rate"), "##0.00##")
                '' ---------------------------------------------------------------------------------------------

                strSomeScript &= "OperationRateList_addItem('" & strPRowID & "', '" & strEffectiveDate & "', '" & strRate & "');" & vbNewLine
            Next

            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "OperationRateList_SetIndex(OperationRateList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript

        End Function
        Protected Function BuildClientSideScript_ProductDescription() As String

            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ProductDescription_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            Dim p As Integer

            For p = 0 To GenProdDecr.Rows.Count - 1

                strSomeScript &= "ProductDescription_addItem('" & Trim(GenProdDecr.Rows(p).Item("pRowID")) & "', " & _
                    " '" & Replace(GenProdDecr.Rows(p).Item("SizeGroupDescr"), "'", "&#39;") & "', " & _
                    " " & Val(GenProdDecr.Rows(p).Item("SeqNo")) & ", " & _
                    " " & Val(GenProdDecr.Rows(p).Item("recEnable")) & ", " & _
                    " " & Val(IIf(IsDBNull(GenProdDecr.Rows(p).Item("IsUseCount")), 0, GenProdDecr.Rows(p).Item("IsUseCount"))) & ", " & _
                    " " & Val(GenProdDecr.Rows(p).Item("RemoveFlag")) & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ProductDescription_SetIndex(ProductDescription_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript

        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GenDetail,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('GENDETAIL', GenDetail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Material Category -----------------------------------------------
            If strGenID = "140" Then
                Page.ClientScript.RegisterClientScriptInclude("MaterialCategoryJS", "MaterialCategory.js")
            End If
            '' ---------------------------------------------------------------------- 

            '' ---- Currency Conversion ---------------------------------------------
            If strGenID = "180" Then
                Page.ClientScript.RegisterClientScriptInclude("CurrencyConversionJS", "CurrencyConv.js")
                sbScript.Append(BuildClientSideScript_CurrencyConversion())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Activity Check List ---------------------------------------------
            If strGenID = "045" Then
                Page.ClientScript.RegisterClientScriptInclude("ActivityCheckListJS", "ActivityCheckList.js")
                sbScript.Append(BuildClientSideScript_ActivityCheckList())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Delay Color Code ------------------------------------------------
            If Trim(strGenID) = "045" Or Trim(strGenID) = "047" Then
                Page.ClientScript.RegisterClientScriptInclude("DelayColorCodeJS", "DelayColorCode.js")
                sbScript.Append(BuildClientSideScript_DelayColorCode())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Size Group Details ----------------------------------------------
            If strGenID = "025" Then
                Page.ClientScript.RegisterClientScriptInclude("SizeGroupJS", "SizeGroup.js")
                sbScript.Append(BuildClientSideScript_SizeGroup())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Size Group Details ----------------------------------------------
            If Trim(strGenID) = "555" Then
                Page.ClientScript.RegisterClientScriptInclude("QualityParameterOptionsJS", "QualityParameterOptions.js")
                sbScript.Append(BuildClientSideScript_QualityParameterOptions())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Size Group Details ----------------------------------------------
            If Trim(strGenID) = "595" Then
                Page.ClientScript.RegisterClientScriptInclude("FitnessCheckOptionsJS", "FitnessCheckOptions.js")
                sbScript.Append(BuildClientSideScript_FitnessCheckOptions())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Operation Rate List ---------------------------------------------
            If strGenID = "447" Then
                Page.ClientScript.RegisterClientScriptInclude("OperationRateListJS", "OperationRateList.js")
                sbScript.Append(BuildClientSideScript_OperationRateList())
            End If
            '' ---------------------------------------------------------------------- 

            '' ---- Product Description ---------------------------------------------
            If strGenID = "035" Then
                Page.ClientScript.RegisterClientScriptInclude("ProductDescriptionJS", "ProductDescription.js")
                sbScript.Append(BuildClientSideScript_ProductDescription())
            End If
            '' ---------------------------------------------------------------------- 

            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If intFormClose = 1 Then
                sbScript.Append("   if(GetParentObjectByID('Form1') != null) {" & vbNewLine)
                sbScript.Append("       if(GetParentObjectByID('buttLookup') != null) {" & vbNewLine)
                sbScript.Append("           SetParentAttributeByID('buttLookup', 'btn', 'click', '');" & vbNewLine)
                sbScript.Append("       } else {" & vbNewLine)
                sbScript.Append("           if(GetParentObjectByID('buttGo') != null)" & vbNewLine)
                sbScript.Append("               SetParentAttributeByID('buttGo', 'btn', 'click', '');" & vbNewLine)
                sbScript.Append("       } // End Else" & vbNewLine)
                sbScript.Append("   } //End If" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            Else
                If intMode <> 0 Then
                    sbScript.Append("   SetAttributeByID('txtName', 'txt', 'focus', '');	" & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            ''========================= Save ========================================
            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function callsubmit() {" & vbNewLine)
            sbScript.Append("   var intLoop, str='';" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtName'))) {" & vbNewLine)
            sbScript.Append("       alert('Name cannot be blank!'); " & vbNewLine)
            sbScript.Append("       GetObjectByID('txtName').focus();" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            If strGenID = "045" Or strGenID = "047" Then            '' Activity
                sbScript.Append("   if(!DelayColorCode_SaveDelayDaysCriteriaDetails()) return false;" & vbNewLine)
            End If
            If strGenID = "025" Then            '' Size Groups
                sbScript.Append("   if(!SizeGroup_SaveSizeGroup()) return false;" & vbNewLine)
            ElseIf strGenID = "035" Then            '' Product Description
                sbScript.Append("   if(!ProductDescription_Save()) return false;" & vbNewLine)
            ElseIf strGenID = "045" Then        '' Production Activity
                sbScript.Append("   if(!ActivityCheckList_SaveActivityCheckList()) return false;" & vbNewLine)
            ElseIf strGenID = "140" Then        '' Material Category
                sbScript.Append("   if(!SaveMaterialComponent()) return false;" & vbNewLine)
            ElseIf strGenID = "180" Then        '' Currency
                sbScript.Append("   if(!CurrencyConversion_SaveCurrency()) return false;" & vbNewLine)
            ElseIf strGenID = "447" Then        '' Operations
                sbScript.Append("   if(!OperationRateList_Save()) return false;" & vbNewLine)
            ElseIf strGenID = "555" Then        '' Quality Parameter Options
                sbScript.Append("   if(!QualityParameterOptions_Save()) return false;" & vbNewLine)
            ElseIf strGenID = "595" Then        '' Fitness Checkr Options
                sbScript.Append("   if(!FitnessCheckOptions_Save()) return false;" & vbNewLine)
            End If
            sbScript.Append("   if(!CheckLen()) return false;" & vbNewLine)


            sbScript.Append("   GetObjectByID('btnUpdate').click();" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '' ----------------------------------------------------------------------
            '' -------------- Check Length ------------------------------------------
            sbScript.Append("function CheckLen() {" & vbNewLine)
            If txtAddress.Visible And intTextAreaMaxLength > 0 Then
                sbScript.Append("   return CheckTextAreaLength(GetObjectByID('txtAddress')," & intTextAreaMaxLength & ");" & vbNewLine)
            Else
                sbScript.Append("   return true;" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' -------------- Check Format ------------------------------------------
            sbScript.Append("function checkformat(jsobj, jI) {" & vbNewLine)

            Dim intLoop As Integer
            For intLoop = 0 To GenFormat.Rows.Count - 1
                sbScript.Append("   if(jsobj.id=='" & GenFormat.Rows(intLoop).Item("objname") & "') {" & vbNewLine)

                If GenFormat.Rows(intLoop).Item("DTYPE") = "N" Then
                    If InStr("_585_586_587_588_590_591_", "_" & Trim(strGenID) & "_") > 0 Then
                        sbScript.Append("       checkNumeric(jsobj,3);" & vbNewLine)
                    Else
                        sbScript.Append("       checkNumeric(jsobj,0);" & vbNewLine)
                    End If

                ElseIf GenFormat.Rows(intLoop).Item("DTYPE") = "D" Then
                    sbScript.Append("       checkDate(jsobj," & intDtFormat & ",0);" & vbNewLine)
                ElseIf GenFormat.Rows(intLoop).Item("DTYPE") = "T" Then
                    sbScript.Append("       checkTime(jsobj,0);" & vbNewLine)
                End If

                sbScript.Append("       return;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            Next

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append("function GetDateCalendar()	{" & vbNewLine)
            sbScript.Append("   ShowCalendar('D', 'txtFreightHQ', '" & CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath & "', " & intDtFormat & ");" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            sbScript.Append("function OpenForm() {" & vbNewLine)
            sbScript.Append("   window.open('../../helps/HelpForm.aspx?HelpNo=" & intHelpID & "&TextAlso=T');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function putfilepath() {" & vbNewLine)
            sbScript.Append("   SetValueByID('txtFile','',GetValueByID('inpFileUp'));" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function ViewDocs() {" & vbNewLine)
            sbScript.Append("   var sVal = GetValueByID('" & txtFile.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sVal)) return;" & vbNewLine)
            sbScript.Append("   window.open('" & strDocumentFolderHttp & "' + sVal);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)



            sbScript.Append("function EditGenDef(jGenID,jRowID) {" & vbNewLine)

            If CommonFxn.User.ContactType > 0 Then sbScript.Append("    return;" & vbNewLine)

            sbScript.Append("   switch (jGenID) {" & vbNewLine)
            sbScript.Append("       case 'TNAMASTERNAV' :     // T n A Master" & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Tna/TnaNav.aspx?OptionID=301064000&ActivityCalendarType=' + jRowID + '&intmode=2');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       default :" & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx" & "?GenID='+jGenID+'&MainID=&pRowID=&GenTypeID=05&OptionID=301085000', 'listCountry', 'toolbars=no, scrollbars, status=no, width=560, height=400');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            ''=======================================================================
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

    End Class
End Namespace
