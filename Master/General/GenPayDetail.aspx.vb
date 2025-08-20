Namespace BuyerEaseBH

    Partial Class GenPayDetail
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsAssoInfo As DataSet
        Public GenTable, dtHdr, dtFirst, dtSecond, dtThird, dtActivity, dtFillCbo As DataTable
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
                LoadCombo()
            End If
            LoadAllCombo()
            LoadData()
            ' If Not Page.IsPostBack Then
            ' ----- Set Combo --------------------------------------------------
            btnsubmit.Attributes.Add("onclick", "return ValidateSalaryHead()")
            ' End If
            Me.Title = "Salary Head Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub LoadCombo()
            Dim intLoop As Integer
            Dim strQry, strRounding As String
            Dim DataSet As DataSet

            strQry = " Select MainID, MainDescr From SysData24 Where GenID = '99' " & _
                "             UNION           " & _
                " Select '' As MainID, '[None]' As MainDescr  Order By MainID "

            DataSet = CommonFxn.GetData(strQry)
            dtFillCbo = DataSet.Tables(0)

            strRounding = "" : cboRounding.Items.Clear()
            For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboRounding, DataSet.Tables(0).Rows(intLoop).Item(1), DataSet.Tables(0).Rows(intLoop).Item(0))
                Next
        End Sub
        Private Sub LoadAllCombo()
            Dim strQry As String
            Dim DataSet As DataSet

            strQry = " Select MainID, MainDescr From SysData24 Where GenID = '99' " & _
                "             UNION           " & _
                " Select '' As MainID, '[None]' As MainDescr  Order By MainID "

            DataSet = CommonFxn.GetData(strQry)
            dtFillCbo = DataSet.Tables(0)

        End Sub
        Public Sub JSComboArray(ByVal dtCbo As DataTable, ByVal strName As String)
            Dim iCboLoop As Integer

            Response.Write("function " & strName & "Record(id, ds)" & vbNewLine)
            Response.Write("{" & vbNewLine)
            Response.Write("this.id = id;" & vbNewLine)
            Response.Write("this.ds = ds;" & vbNewLine)
            Response.Write("}" & vbNewLine)

            Response.Write("" & strName & "Array = new Array(")
            If Not IsNothing(dtCbo) Then
                For iCboLoop = 0 To dtCbo.Rows.Count - 1
                    Response.Write("new " & strName & "Record(" & Chr(34) & dtCbo.Rows(iCboLoop).Item(0) & Chr(34) & "," _
                        & Chr(34) & Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "&#39;") & Chr(34) & ")" _
                        & IIf(iCboLoop <> dtCbo.Rows.Count - 1, ", ", ""))
                Next
            End If
            Response.Write(");" & vbNewLine)
        End Sub
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim DRow As DataRow

            ' -- Load GenMst -----------------------------------------------------------------
            strQry = "Select Gen.pGenRowID, Gen.LocID, Gen.GenID, Gen.MainID, Gen.SubID, " & _
                " Gen.Abbrv, Gen.MainDescr, Gen.SubDescr, " & _
                " Gen.numVal1, Gen.numVal2, Gen.numVal3, Gen.numVal4, Gen.numVal5, Gen.numVal6, Gen.NumVal7, " & _
                " Gen.chrVal1, Gen.chrVal2, Gen.chrVal3, Gen.dtVal1, " & _
                " ISNULL(Gen.ImageName,'') as ImageName, " & _
                " ISNULL((Select ft.FileIcon From FileTypes ft where ft.FileExtn = Upper(Gen.ImageExtn)),'') as ImageIcon, " & _
                " Gen.recDirty, Gen.recEnable, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Gen.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Gen.recAddDt) recAddDt, " & _
                " Gen.recUser, ISNULL(um.UserName,'') As recUserName " & _
                " From GenMst Gen " & _
                " Left outer join UserMaster um On um.pUserID = Gen.recUser " & _
                " Where Gen.GenID = '440' and Gen.pGenRowID = '" & strpRowID & "'" & _
                "               " & Chr(253) & "               " & _
                " Select Sh.pRowID,Sh.GenSalaryID, " & _
                " IsNull(Sh.Fld_Name,'') As Fld_Name,IsNull(Sh.Head_Name,'') As Head_Name,Sh.Head_Type,Sh.RndHead, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recDt) recDt,Sh.SalPosition, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Sh.recDirty, Sh.recEnable " & _
                " From GenSalaryHead Sh " & _
                " Left outer join UserMaster um On um.pUserID = Sh.recUser " & _
                " Where Sh.GenSalaryID = '" & strpRowID & "'" & _
                "               " & Chr(253) & "               " & _
                " Select Sh.pRowID,Sh.GenSalaryID, " & _
                " IsNull(Sh.Fld_Name,'') As Fld_Name,IsNull(Sh.Head_Name,'') As Head_Name,Sh.Head_Type,Sh.RndHead, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Sh.recDirty, Sh.recEnable " & _
                " From GenSalaryHead Sh " & _
                " Left outer join UserMaster um On um.pUserID = Sh.recUser " & _
                " Where Fld_Name Like 'E%' And Sh.GenSalaryID = '" & strpRowID & "'" & _
                " Order By SalPosition " & _
                "               " & Chr(253) & "               " & _
                " Select Sh.pRowID,Sh.GenSalaryID, " & _
                " IsNull(Sh.Fld_Name,'') As Fld_Name,IsNull(Sh.Head_Name,'') As Head_Name,Sh.Head_Type,Sh.RndHead, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Sh.recDirty, Sh.recEnable " & _
                " From GenSalaryHead Sh " & _
                " Left outer join UserMaster um On um.pUserID = Sh.recUser " & _
                " Where Fld_Name Like 'D%' And Sh.GenSalaryID = '" & strpRowID & "'" & _
                " Order By SalPosition " & _
                "               " & Chr(253) & "               " & _
                " Select Sh.pRowID,Sh.GenSalaryID, " & _
                " IsNull(Sh.Fld_Name,'') As Fld_Name,IsNull(Sh.Head_Name,'') As Head_Name,Sh.Head_Type,Sh.RndHead, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Sh.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Sh.recDirty, Sh.recEnable " & _
                " From GenSalaryHead Sh " & _
                " Left outer join UserMaster um On um.pUserID = Sh.recUser " & _
                " Where Fld_Name Like 'L%' And Sh.GenSalaryID = '" & strpRowID & "'" & _
                " Order By SalPosition "

            ds = CommonFxn.GetData(strQry)
            GenTable = ds.Tables(0)
            dtHdr = ds.Tables(1)
            dtFirst = ds.Tables(2)
            dtSecond = ds.Tables(3)
            dtThird = ds.Tables(4)

            If GenTable.Rows.Count = 0 Then
                intMode = 1
                DRow = GenTable.NewRow()
                DRow.Item("LocID") = CommonFxn.ApplicationValues.Item("Location")
                DRow.Item("GenID") = "440"
                DRow.Item("MainID") = ""
                DRow.Item("SubID") = ""
                DRow.Item("MainDescr") = ""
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
                DRow.Item("chrVal1") = ""
                DRow.Item("chrVal2") = ""
                DRow.Item("chrVal3") = ""
                DRow.Item("recEnable") = 1
                DRow.Item("recDirty") = 1
                GenTable.Rows.Add(DRow)
            Else
                'intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(GenTable.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If GenTable.Rows(0).Item("recAddDt") < GenTable.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(GenTable.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(GenTable.Rows(0).Item("recUserName"))
            End If

           
            ' == Check User Rights ======================================================================================
            Dim blnCanApprove As Boolean
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")  '  Approve

            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            btnsubmit.Visible = intMode <> 0
            ' ===========================================================================================================
            If Not Page.IsPostBack Then
                FrontObject.FindDropDown(cboRounding, GenTable.Rows(0).Item("chrVal1"))
            End If
            Return True
        End Function
#End Region

#Region " Save Data "
        'TnAInspecRoute
        Private Sub btnsubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnsubmit.ServerClick
            Dim strQry, strMainID As String
            Dim blnDuplicate, blnDirty2, blnHdrDirty, blnDtlDirty As Boolean
            Dim DataSet As DataSet


            blnHdrDirty = GetSalaryHeader()
            blnDtlDirty = GetSalaryDetail()

            ' check for duplicacy
            If blnHdrDirty Then
                blnDuplicate = CommonFxn.ChkIntegrity("GenMst", "MainDescr", Replace(GenTable.Rows(0).Item("MainDescr"), "'", "''"), "GenID", "440", " pGenRowID <> '" & GenTable.Rows(0).Item("pGenRowID") & "'")
                If Not blnDuplicate Then
                    ErrorCode2Msg(IIf(Trim(lblErrorMsg.Text) = "", "Description", lblErrorMsg.Text) & " already exists!")
                    Exit Sub
                End If
            End If

            If blnHdrDirty Then
                ' Check for Existence of Record
                If strpRowID <> "" Then
                    strQry = "Select pGenRowID from GenMst Where pGenRowID = '" & strpRowID & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count < 1 Then intMode = 1
                End If

                If intMode = 1 Then
                    'Generate the Primary Key
                    strQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "'"
                    DataSet = CommonFxn.GetData(strQry)
                    GenTable.Rows(0).Item("pGenRowID") = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(DataSet.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")
                    ' ------------------------------------------
                    'Generate the Candidate Key
                    strQry = "Select ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '440' and LOCID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    strMainID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(DataSet.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")
                    GenTable.Rows(0).Item("MainID") = strMainID
                    ' ------------------------------------------

                    strQry = " Insert into GenMst(pGenRowID, LocID, " & _
                        " GenID, MainID, SubID, Abbrv, MainDescr, SubDescr, numVal1, " & _
                        " numVal2, numVal3, numVal4, numVal5, numVal6,numVal7, chrVal1, chrVal2, " & _
                        " chrVal3, dtVal1, recEnable, recDirty, recUser ) " & _
                        " Values ( '" & GenTable.Rows(0).Item("pGenRowID") & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', '440', " & _
                        " '" & GenTable.Rows(0).Item("MainID") & "', '" & GenTable.Rows(0).Item("SubID") & "', " & _
                        " '" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                        " '" & Replace(GenTable.Rows(0).Item("MainDescr"), "'", "''") & "', " & _
                        " '" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', " & _
                        " " & GenTable.Rows(0).Item("numVal1") & ", " & GenTable.Rows(0).Item("numVal2") & ", " & _
                        " " & GenTable.Rows(0).Item("numVal3") & ", " & GenTable.Rows(0).Item("numVal4") & ", " & _
                        " " & GenTable.Rows(0).Item("numVal5") & ", " & GenTable.Rows(0).Item("numVal6") & ", " & _
                        " " & GenTable.Rows(0).Item("numVal7") & ", " & _
                        " '" & Replace(GenTable.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                        " '" & Replace(GenTable.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                        " '" & Replace(Trim(GenTable.Rows(0).Item("chrVal3")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenTable.Rows(0).Item("dtVal1"), intDtFormat), intDtFormat) & ", " & _
                        " " & GenTable.Rows(0).Item("recEnable") & ", 1, '" & CommonFxn.User.ID & "' )"
                    If CommonFxn.ExecuteQuery(strQry, "440" & "|" & GenTable.Rows(0).Item("pGenRowID"), "Insertion", "General Master") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not insert the record in General Master Table")
                        Exit Sub
                    End If
                Else
                    strQry = ""
                    If blnDirty2 Then
                        strQry &= " SubDescr='" & Replace(GenTable.Rows(0).Item("SubDescr"), "'", "''") & "', " & _
                            " Abbrv='" & Replace(GenTable.Rows(0).Item("Abbrv"), "'", "''") & "', " & _
                            " numVal1=" & GenTable.Rows(0).Item("numVal1") & ", " & _
                            " numVal2=" & GenTable.Rows(0).Item("numVal2") & ", " & _
                            " numVal3=" & GenTable.Rows(0).Item("numVal3") & ", " & _
                            " numVal4=" & GenTable.Rows(0).Item("numVal4") & ", " & _
                            " numVal5=" & GenTable.Rows(0).Item("numVal5") & ", " & _
                            " numVal6=" & GenTable.Rows(0).Item("numVal6") & ", " & _
                            " numVal7=" & GenTable.Rows(0).Item("numVal7") & ", " & _
                            " chrVal1='" & Replace(GenTable.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                            " chrVal2='" & Replace(GenTable.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                            " chrVal3 = '" & Replace(GenTable.Rows(0).Item("chrVal3"), "'", "''") & "', " & _
                            " dtVal1 = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(GenTable.Rows(0).Item("dtVal1"), intDtFormat), intDtFormat) & ", "
                    End If
                    If Trim(strQry) <> "" Then
                        strQry = "Update GenMst " & _
                            " Set " & strQry & " recUser= '" & CommonFxn.User.ID & "',recDt = getdate(), recDirty=1 " & _
                            " Where pGenRowID='" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry, "440" & "|" & GenTable.Rows(0).Item("pGenRowID"), "Updation", "General Master") < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not update the record in GeneralMaster Table")
                            Exit Sub
                        End If
                    End If
                End If
            End If

            ' ------------------------------------------------------------

            '-----------Save Salary Detail--------------------------------
            Dim intCount As Int16
            Dim strDtlProwID As String

            If blnDtlDirty Then
                For intCount = 0 To dtHdr.Rows.Count - 1
                    If dtHdr.Rows(intCount).Item("pRowID") = "" Then
                        strDtlProwID = CommonFxn.GenerateNewID("GenSalaryHead")
                        strQry = "Insert into GenSalaryHead(pRowID, LocID,SalPosition,GenSalaryID, " & _
                                " Fld_Name,Head_Name,Head_Type,RndHead, " & _
                                " recDirty, recEnable, recUser) " & _
                                " Values ( '" & strDtlProwID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                                " '" & dtHdr.Rows(intCount).Item("SalPosition") & "', " & _
                                " '" & Replace(Trim(GenTable.Rows(0).Item("pGenRowID")), "'", "''") & "', " & _
                                " '" & Replace(Trim(dtHdr.Rows(intCount).Item("Fld_Name")), "'", "''") & "', " & _
                                " '" & Replace(Trim(dtHdr.Rows(intCount).Item("Head_Name")), "'", "''") & "', " & _
                                " '" & Trim(dtHdr.Rows(intCount).Item("Head_Type")) & "', " & _
                                " '" & Trim(dtHdr.Rows(intCount).Item("RndHead")) & "', " & _
                                " 1,1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry, strDtlProwID, "Insertion of SalaryHead", "GenSalaryHead") < 0 Then
                            strpRowID = ""
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert SalaryHead record!")
                            Exit Sub
                        End If
                    Else
                        strDtlProwID = dtHdr.Rows(intCount).Item("pRowID")
                        strQry = "Update GenSalaryHead Set " & _
                                " Fld_Name = '" & Replace(Trim(dtHdr.Rows(intCount).Item("Fld_Name")), "'", "''") & "', " & _
                                " Head_Name = '" & Replace(Trim(dtHdr.Rows(intCount).Item("Head_Name")), "'", "''") & "', " & _
                                " Head_Type = '" & Trim(dtHdr.Rows(intCount).Item("Head_Type")) & "', " & _
                                " SalPosition = '" & dtHdr.Rows(intCount).Item("SalPosition") & "', " & _
                                " RndHead = '" & Trim(dtHdr.Rows(intCount).Item("RndHead")) & "', " & _
                                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                                " Where pRowID = '" & strDtlProwID & "'"
                        If CommonFxn.ExecuteQuery(strQry, strDtlProwID, "Updation of SalaryHead", "GenSalaryHead ") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not update SalaryHead record!")
                            Exit Sub
                        End If
                    End If
                Next
            End If

            '-------------------------------------------------------------------------------------


            CommonFxn.ExecuteQuery("COMMIT TRAN")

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
#End Region

#Region " Get Data "
        Private Function GetSalaryDetail() As Boolean
            Dim drSalaryDetail(), drSalaryNew As DataRow
            Dim arrSalary(), arrRowSalary() As String
            Dim intCount As Integer

            If Trim(Request("hdSalary")) = "" Then Return False
            arrRowSalary = Split(Trim(Request("hdSalary")), "~")
            If IsNothing(arrRowSalary) Then Return False

            For intCount = 0 To arrRowSalary.Length - 1
                arrSalary = Split(arrRowSalary(intCount), "|")
                drSalaryDetail = dtHdr.Select("pRowID='" & Trim(arrSalary(4)) & "'")

                If drSalaryDetail.Length = 0 Or Trim(arrSalary(4)) = "" Then
                    drSalaryNew = dtHdr.NewRow()
                    drSalaryNew.Item("Fld_Name") = Trim(arrSalary(0))
                    drSalaryNew.Item("Head_Name") = Trim(arrSalary(1))
                    drSalaryNew.Item("Head_Type") = Trim(arrSalary(2))
                    drSalaryNew.Item("RndHead") = Trim(arrSalary(3))
                    drSalaryNew.Item("pRowID") = ""
                    drSalaryNew.Item("SalPosition") = Trim(Val(arrSalary(5)))
                    dtHdr.Rows.Add(drSalaryNew)
                    GetSalaryDetail = True
                Else
                    If drSalaryDetail(0).Item("Fld_Name") <> Trim(arrSalary(0)) _
                            Or drSalaryDetail(0).Item("Head_Name") <> Trim(arrSalary(1)) _
                            Or drSalaryDetail(0).Item("Head_Type") <> Trim(arrSalary(2)) _
                            Or drSalaryDetail(0).Item("RndHead") <> Trim(arrSalary(3)) _
                            Or drSalaryDetail(0).Item("SalPosition") <> Trim(arrSalary(5)) Then
                        drSalaryDetail(0).Item("Fld_Name") = arrSalary(0)
                        drSalaryDetail(0).Item("Head_Name") = arrSalary(1)
                        drSalaryDetail(0).Item("Head_Type") = Val(arrSalary(2))
                        drSalaryDetail(0).Item("RndHead") = Trim(arrSalary(3))
                        drSalaryDetail(0).Item("SalPosition") = Trim(arrSalary(5))
                        GetSalaryDetail = True
                    End If
                End If
            Next
        End Function
        Private Function GetSalaryHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("MainDescr", Trim(Request("txtCategory")), blnDirty)
            blnDirty = GetOneValuesToOneField("ChrVal1", cboRounding.SelectedItem.Value, blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(GenTable.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    GenTable.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(GenTable.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    GenTable.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(GenTable.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If GenTable.Rows(0).Item(strFieldName) <> strObjVal Then
                        GenTable.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(GenTable.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    GenTable.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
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
            sbScript.Append(" InitJS('GenPayDetail', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
