Namespace BuyerEaseBH

    Partial Class ComplianceRight
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public dtHdr, dtCriteria, dtQues As DataTable
        Public strOptionID, strpRowID, strParentID, strRemoveStatus, strAuditLog, strHeading, strComplianceID As String
        Public Blndelete As Boolean
        Public intOpenMode, intMode, intDtFormat, intLevel, intSaveSuccess As Int16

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ComplianceRight))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strpRowID = Trim(Request("pRowID"))
            strParentID = Trim(Request("ParentID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            btnDelete.Attributes.Add("onclick", "return confirm('Are you sure to DELETE " & IIf(intLevel = 2, "Sub-Section", IIf(intLevel = 2, "Section", "Compliance")) & " " & Replace(dtHdr.Rows(0).Item("Descr"), "'", "\'") & "?')")

            Me.Title = strHeading
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            ' === Get Header Record ===============================================================
            strQry = " Select ch0.pRowID, ch0.Descr, " & _
                " ISNULL(ch0.ParentID,'') As ParentID, ISNULL(ch1.Descr,'') as ParentDescr, " & _
                " ISNULL(ch1.ParentID,'') As GParentID, ISNULL(ch2.Descr,'') as GParentDescr, " & _
                " ch0.SeqNo, ch0.Rating, ch0.MaxRating, ch0.Caption1, ch0.Caption2, ch0.ComplianceType, " & _
                " ISNULL((Select Count(*) From ComplianceHeader ch9 Where ch9.ParentID = ch0.pRowID),0) As MyChildren, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ch0.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ch0.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName,  " & _
                " ISNULL(umAdd.UserName,'') As recAddUserName  " & _
                " From ComplianceHeader ch0 " & _
                " Left join ComplianceHeader ch1 on ch1.pRowID = ch0.ParentID " & _
                " Left join ComplianceHeader ch2 on ch2.pRowID = ch1.ParentID " & _
                " Left outer join UserMaster um On um.pUserID = ch0.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = ch0.recAddUser " & _
                " Where ch0.pRowID = '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = strpRowID
                drow.Item("Descr") = ""
                drow.Item("SeqNo") = 0
                drow.Item("ComplianceType") = 0
                drow.Item("Rating") = 0
                drow.Item("MaxRating") = 0
                drow.Item("Caption1") = ""
                drow.Item("Caption2") = ""
                drow.Item("MyChildren") = 0

                ' -- Get Parent Description -----------------------------------
                strQry = " Select ISNULL(ch1.pRowID,'') as pRowID, ISNULL(ch1.Descr,'') as Descr1, " & _
                    " ISNULL(ch2.pRowID,'') as ParentID, ISNULL(ch2.Descr,'') as Descr2 " & _
                    " From ComplianceHeader ch1 " & _
                    " Left join ComplianceHeader ch2 on ch2.pRowID = ch1.ParentID " & _
                    " Where ch1.pRowID " & IIf(Trim(strParentID) = "", "is null", "= '" & Trim(strParentID) & "'") & " "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count < 1 Then
                    drow.Item("ParentID") = ""
                    drow.Item("ParentDescr") = ""
                    drow.Item("GParentID") = ""
                    drow.Item("GParentDescr") = ""
                Else
                    drow.Item("ParentID") = Dataset.Tables(0).Rows(0).Item("pRowID")
                    drow.Item("ParentDescr") = Dataset.Tables(0).Rows(0).Item("Descr1")
                    drow.Item("GParentID") = Dataset.Tables(0).Rows(0).Item("ParentID")
                    drow.Item("GParentDescr") = Dataset.Tables(0).Rows(0).Item("Descr2")
                End If
                strParentID = drow.Item("ParentID")
                ' -------------------------------------------------------------
                dtHdr.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If

            If Trim(dtHdr.Rows(0).Item("GParentID")) = "" And Trim(dtHdr.Rows(0).Item("ParentID")) = "" Then
                intLevel = 0
                strComplianceID = Trim(dtHdr.Rows(0).Item("pRowID"))
            ElseIf Trim(dtHdr.Rows(0).Item("ParentID")) <> "" And Trim(dtHdr.Rows(0).Item("GParentID")) = "" Then
                intLevel = 1
                strComplianceID = IIf(Trim(dtHdr.Rows(0).Item("pRowID")) <> "", Trim(dtHdr.Rows(0).Item("ParentID")), "")
            ElseIf Trim(dtHdr.Rows(0).Item("ParentID")) <> "" And Trim(dtHdr.Rows(0).Item("GParentID")) <> "" Then
                intLevel = 2
                strComplianceID = IIf(Trim(dtHdr.Rows(0).Item("pRowID")) <> "", Trim(dtHdr.Rows(0).Item("GParentID")), "")
            ElseIf Trim(dtHdr.Rows(0).Item("pRowID")) = "" Then
                strComplianceID = ""
            End If

            strHeading = ""
            If Trim(dtHdr.Rows(0).Item("GParentID")) <> "" Then
                strHeading &= "<a class='AncHomePage' href='javascript:OpenCompliance(" & Chr(34) & Trim(dtHdr.Rows(0).Item("GParentID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("GParentDescr")) & "</a>"
                strHeading &= "<span class='questions XXSmall'>&nbsp;-&gt;&nbsp;</span>"
            End If
            If Trim(dtHdr.Rows(0).Item("ParentID")) <> "" Then
                strHeading &= "<a class='AncHomePage' href='javascript:OpenCompliance(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ParentID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("ParentDescr")) & "</a>"
                strHeading &= "<span class='questions XXSmall'>&nbsp;-&gt;&nbsp;</span>"
            End If
            If Trim(dtHdr.Rows(0).Item("Descr")) <> "" Then
                strHeading &= "<span class='questions XXSmall'>" & Trim(dtHdr.Rows(0).Item("Descr")) & "</span>"
            Else
                strHeading &= "<span class='questions XXSmall'>" & "New " & IIf(intLevel = 2, "Sub-Section", IIf(intLevel = 1, "Section", "Compliance")) & "</span>"
            End If
            ' =====================================================================================

            ' === Get Additional Information ======================================================
            ' -- Get Compliance Grading -----------------------------------
            strQry = " Select pRowID, CriteriaDescr, CriteriaDescription, Color, Marks, SignDescr, 0 as RemoveFlag " & _
                " from ComplianceCriteria " & _
                " Where HdrID = '" & strpRowID & "' " & _
                " Order by SignDescr Desc, Marks Desc "
            ' -------------------------------------------------------------
            ' -- Get List of questions ------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select pRowID, QuesDescr, Critical, MaxMarks, SeqNo, 0 as RemoveFlag " & _
                " from ComplianceQuestion " & _
                " Where HdrID = '" & strpRowID & "' " & _
                " Order by SeqNo "
            ' -------------------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtCriteria = Dataset.Tables(0)
            dtQues = Dataset.Tables(1)
            ' =====================================================================================

            ' --- Set Mode ------------------------------------------------
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            Blndelete = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021"), 2, 0)

            btnUpdate.Visible = intMode > 0
            btnDelete.Visible = Blndelete And dtHdr.Rows(0).Item("pRowID") <> ""
            ' -------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim intLoop, intSeqNo As Integer
            Dim strQry, strNewID, strSql As String
            Dim blnHdrDirty, blnQuesDetail, blnCriteriaDetail As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetComplianceHeader()
            blnCriteriaDetail = GetCriteriaDetails()
            blnQuesDetail = GetQuestionDetails()
            ' -----------------------------------------------------------

            ' -- Server side Validations ----------------------------
            strQry = " Select Descr from ComplianceHeader " & _
                " Where pRowID <> '" & strpRowID & "' " & _
                "       And Descr = '" & Replace(dtHdr.Rows(0).Item("Descr"), "'", "''") & "' " & _
                "       And ParentID " & IIf(Trim(dtHdr.Rows(0).Item("ParentID")) = "", "is null", " = '" & dtHdr.Rows(0).Item("ParentID") & "'") & " "
            Dataset = CommonFxn.GetData(strQry)

            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg(IIf(intLevel = 2, "Sub-Section", IIf(intLevel = 2, "Section", "Compliance")) & " already exists! Cannot Save.")
                Exit Sub
            End If
            ' -------------------------------------------------------

            ' -- Save DataTable to Database -------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If blnHdrDirty Or blnCriteriaDetail Or blnQuesDetail Then
                If strpRowID = "" Then
                    '--Geting SeqNo -----
                    strSql = " Select ISNULL(Max(SeqNo),0)+1 As SeqNo " & _
                        " From ComplianceHeader " & _
                        " Where ParentID " & IIf(Trim(dtHdr.Rows(0).Item("ParentID")) = "", "is null", " = '" & dtHdr.Rows(0).Item("ParentID") & "'") & " "
                    Dataset = CommonFxn.GetData(strSql)
                    intSeqNo = Dataset.Tables(0).Rows(0).Item("SeqNo")
                    '--------------------
                    'Generate strpRowID
                    strpRowID = CommonFxn.GenerateNewID("ComplianceHeader")
                    'Inserting the Data
                    strQry = "Insert into ComplianceHeader ( pRowID, LocID, Descr, ParentID, " & _
                        " SeqNo, Rating, MaxRating, Caption1, Caption2, ComplianceType, recUser, recEnable, recDirty, recAddUser) " & _
                        " Values ( '" & Trim(strpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(dtHdr.Rows(0).Item("Descr"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ParentID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ParentID")) & "'") & ", " & _
                        " " & intSeqNo & ", " & dtHdr.Rows(0).Item("Rating") & ", " & dtHdr.Rows(0).Item("MaxRating") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("Caption1")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("Caption2")), "'", "''") & "', " & _
                        " " & dtHdr.Rows(0).Item("ComplianceType") & ", " & _
                        " '" & CommonFxn.User.ID & "', 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Compliance Header") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the header record!")
                        Exit Sub
                    End If
                Else
                    strQry = " Update ComplianceHeader set " & _
                        " Descr = '" & Replace(dtHdr.Rows(0).Item("Descr"), "'", "''") & "', " & _
                        " SeqNo = " & dtHdr.Rows(0).Item("SeqNo") & ", " & _
                        " Rating = " & dtHdr.Rows(0).Item("Rating") & ", " & _
                        " MaxRating = " & dtHdr.Rows(0).Item("MaxRating") & ", " & _
                        " Caption1 = '" & Replace(Trim(dtHdr.Rows(0).Item("Caption1")), "'", "''") & "', " & _
                        " Caption2 = '" & Replace(Trim(dtHdr.Rows(0).Item("Caption2")), "'", "''") & "', " & _
                        " ComplianceType = " & dtHdr.Rows(0).Item("ComplianceType") & ", " & _
                        " recDt = getdate(), " & _
                        " recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Header ", "Compliance Header") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update the header record!")
                        Exit Sub
                    End If
                End If
            End If
            '-- End Header -----------------------------------------

            ' -- Save Criteria Details -----------------------------
            If blnCriteriaDetail Then
                For intLoop = 0 To dtCriteria.Rows.Count - 1
                    If Trim(dtCriteria.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtCriteria.Rows(intLoop).Item("RemoveFlag")) = 0 Then    ' Insert
                            strNewID = CommonFxn.GenerateNewID("ComplianceCriteria")
                            strQry = "Insert into ComplianceCriteria " & _
                                " (pRowID, LocID, HdrID, CriteriaDescr, CriteriaDescription, Color, SignDescr, Marks, " & _
                                " recEnable, recDirty, recAddUser, recUser) " & _
                                " Values ('" & Trim(strNewID) & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strpRowID) & "', " & _
                                " '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("CriteriaDescr")), "'", "''") & "', " & _
                                " '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("CriteriaDescription")), "'", "''") & "', " & _
                                " '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("Color")), "'", "''") & "', " & _
                                " '" & Trim(dtCriteria.Rows(intLoop).Item("SignDescr")) & "', " & _
                                " " & dtCriteria.Rows(intLoop).Item("Marks") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "ComplianceCriteria") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not insert the Criteria Details!")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Val(dtCriteria.Rows(intLoop).Item("RemoveFlag")) = 0 Then    'Update 
                            strQry = "Update ComplianceCriteria Set " & _
                                " CriteriaDescr = '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("CriteriaDescr")), "'", "''") & "', " & _
                                " CriteriaDescription = '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("CriteriaDescription")), "'", "''") & "', " & _
                                " Color = '" & Replace(Trim(dtCriteria.Rows(intLoop).Item("Color")), "'", "''") & "', " & _
                                " SignDescr = '" & Trim(dtCriteria.Rows(intLoop).Item("SignDescr")) & "', " & _
                                " Marks = " & dtCriteria.Rows(intLoop).Item("Marks") & ", " & _
                                " recDt = getdate() " & _
                                " Where pRowID = '" & dtCriteria.Rows(intLoop).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtCriteria.Rows(intLoop).Item("pRowID"), "Updation of Criteria", "ComplianceCriteria") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Update the Criteria Details!")
                                Exit Sub
                            End If
                        Else                                                            ' Delete
                            strQry = "Delete ComplianceCriteria " & _
                                " Where pRowID = '" & dtCriteria.Rows(intLoop).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtCriteria.Rows(intLoop).Item("pRowID"), "Deleting Criteria", "ComplianceCriteria") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Remove the Criteria Details!")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If
            ' --- End Criteria --------------------------------------

            ' -- Save questions Details -----------------------------
            If blnQuesDetail Then
                For intLoop = 0 To dtQues.Rows.Count - 1
                    If Trim(dtQues.Rows(intLoop).Item("pRowID")) = "" Then        ' Inserting
                        If Val(dtQues.Rows(intLoop).Item("RemoveFlag")) = 0 Then
                            strNewID = CommonFxn.GenerateNewID("ComplianceQuestion")
                            strQry = "Insert into ComplianceQuestion " & _
                                " (pRowID, LocID, HdrID, QuesDescr, Critical, MaxMarks, SeqNo, " & _
                                " recEnable, recDirty, recUser, recAddUser) " & _
                                " Values ('" & Trim(strNewID) & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strpRowID) & "', " & _
                                " '" & Replace(Trim(dtQues.Rows(intLoop).Item("QuesDescr")), "'", "''") & "', " & _
                                " " & dtQues.Rows(intLoop).Item("Critical") & ", " & _
                                " " & dtQues.Rows(intLoop).Item("MaxMarks") & ", " & _
                                " " & dtQues.Rows(intLoop).Item("SeqNo") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "ComplianceQuestion") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not insert the Question Details!")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Val(dtQues.Rows(intLoop).Item("RemoveFlag")) = 0 Then  ' Updating
                            strQry = "Update ComplianceQuestion Set " & _
                                " QuesDescr= '" & Replace(Trim(dtQues.Rows(intLoop).Item("QuesDescr")), "'", "''") & "', " & _
                                " Critical= " & dtQues.Rows(intLoop).Item("Critical") & ", " & _
                                " MaxMarks = " & dtQues.Rows(intLoop).Item("MaxMarks") & ", " & _
                                " SeqNo = " & dtQues.Rows(intLoop).Item("SeqNo") & ", " & _
                                " recDt = getdate() " & _
                                " Where pRowID='" & dtQues.Rows(intLoop).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtQues.Rows(intLoop).Item("pRowID"), "Updation of questions", "ComplianceQuestion") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Update the Question Details!")
                                Exit Sub
                            End If
                        Else                                                ' Deleting
                            strQry = "Delete ComplianceQuestion " & _
                                " Where pRowID='" & dtQues.Rows(intLoop).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtQues.Rows(intLoop).Item("pRowID"), "Deletion of questions", "ComplianceQuestion") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Delete the Question Details!")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If
            '---End Ques--------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            If LoadDataTables() Then
                intSaveSuccess = 1
            Else
                intSaveSuccess = 7
            End If
            ErrorCode2Msg()
        End Sub
        Private Function GetAndSetSeqNo(ByVal str0ParentID As String, ByVal int0SeqNo As Integer) As Integer
            Dim strQry As String
            Dim intSeqAction As Int16

            intSeqAction = Val(Request("hdOptOrder"))
            If intSeqAction <> 1 And intSeqAction <> 2 Then Return int0SeqNo

            strQry = "Select pRowID, SeqNo From ComplianceHeader " & _
                " Where ParentID " & IIf(Trim(str0ParentID) = "", "is null", " = '" & str0ParentID & "'") & " " & _
                "       And SeqNo " & IIf(intSeqAction = 1, "<", ">") & " " & int0SeqNo & " " & _
                " Order By SeqNo " & IIf(intSeqAction = 1, "Desc", "Asc") & " "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return int0SeqNo


            strQry = " Update ComplianceHeader set SeqNo = " & int0SeqNo & " " & _
                " Where pRowID = '" & Dataset.Tables(0).Rows(0).Item("pRowID") & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return int0SeqNo
            Else
                Return Dataset.Tables(0).Rows(0).Item("SeqNo")
            End If
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the record(s) could not be removed", "")
        End Sub

#Region " Get Data "
        Private Function GetComplianceHeader() As Boolean
            Dim blnDirty As Boolean
            Dim intSeqNo As Integer
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("Descr", Trim(Request("txtName")), blnDirty)
            blnDirty = GetOneValuesToOneField("Rating", Val(Request("hdRatingChk")), blnDirty)
            blnDirty = GetOneValuesToOneField("ComplianceType", Val(Request("hdComplianceType")), blnDirty)
            blnDirty = GetOneValuesToOneField("MaxRating", Val(Request("txtMaxRating")), blnDirty)
            blnDirty = GetOneValuesToOneField("Caption1", Trim(Request("txtInfo1")), blnDirty)
            blnDirty = GetOneValuesToOneField("Caption2", Trim(Request("txtInfo2")), blnDirty)

            intSeqNo = GetAndSetSeqNo(Trim(dtHdr.Rows(0).Item("ParentID")), dtHdr.Rows(0).Item("SeqNo"))
            blnDirty = GetOneValuesToOneField("SeqNo", intSeqNo, blnDirty)
            '--------------------------------------------------------------
            Return blnDirty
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
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Function GetQuestionDetails() As Boolean
            Dim intCounter As Integer
            Dim arr(), arrRow() As String
            Dim drDetail(), drNew As DataRow

            If Trim(Request("hdQuesDetail")) = "" Then Return False

            arrRow = Split(Trim(Request("hdQuesDetail")), "~")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 6 Then ReDim Preserve arrRow(5)
                drDetail = dtQues.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDetail.Length < 1 Then
                    drNew = dtQues.NewRow()
                    drNew.Item("pRowID") = ""
                    drNew.Item("QuesDescr") = Trim(arr(1))
                    drNew.Item("Critical") = Trim(arr(2))
                    drNew.Item("MaxMarks") = Val(arr(3))
                    drNew.Item("SeqNo") = Val(arr(4))
                    drNew.Item("RemoveFlag") = Val(arr(5))
                    dtQues.Rows.Add(drNew)
                    GetQuestionDetails = True
                Else
                    If drDetail(0).Item("QuesDescr") <> Trim(arr(1)) _
                            Or drDetail(0).Item("Critical") <> Trim(arr(2)) _
                            Or drDetail(0).Item("MaxMarks") <> Val(arr(3)) _
                            Or drDetail(0).Item("SeqNo") <> Val(arr(4)) _
                            Or drDetail(0).Item("RemoveFlag") <> Val(arr(5)) Then
                        drDetail(0).Item("QuesDescr") = Trim(arr(1))
                        drDetail(0).Item("Critical") = Trim(arr(2))
                        drDetail(0).Item("MaxMarks") = Val(arr(3))
                        drDetail(0).Item("SeqNo") = Val(arr(4))
                        drDetail(0).Item("RemoveFlag") = Val(arr(5))
                        GetQuestionDetails = True
                    End If
                End If
            Next
        End Function
        Private Function GetCriteriaDetails() As Boolean
            Dim intCounter1, intMarks As Integer
            Dim strSign, arrVal(), arrRowVal() As String
            Dim drDtl(), drNewRow As DataRow

            If Trim(Request("hdCriteriaDetail")) = "" Then Return False
            arrRowVal = Split(Trim(Request("hdCriteriaDetail")), "~")
            If IsNothing(arrRowVal) Then Return False

            intMarks = 0 : strSign = "<="
            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 5 Then ReDim Preserve arrRowVal(6)
                drDtl = dtCriteria.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                strSign = Trim(arrVal(3))       '' IIf(intCounter1 < arrRowVal.Length - 1, "<=", ">")
                intMarks = Val(arrVal(4))   '' IIf(intCounter1 < arrRowVal.Length - 1, Val(arrVal(4)), intMarks)
                If drDtl.Length < 1 Then
                    drNewRow = dtCriteria.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("CriteriaDescr") = Trim(arrVal(1))
                    drNewRow.Item("Color") = Trim(arrVal(2))
                    drNewRow.Item("SignDescr") = strSign
                    drNewRow.Item("Marks") = intMarks
                    drNewRow.Item("CriteriaDescription") = Trim(arrVal(5))
                    drNewRow.Item("RemoveFlag") = Val(arrVal(6))
                    dtCriteria.Rows.Add(drNewRow)
                    GetCriteriaDetails = True
                Else
                    If drDtl(0).Item("CriteriaDescr") = Trim(arrVal(1)) _
                            Or drDtl(0).Item("Color") = Trim(arrVal(2)) _
                            Or drDtl(0).Item("SignDescr") = strSign _
                            Or drDtl(0).Item("Marks") = intMarks _
                            Or drDtl(0).Item("CriteriaDescription") = Trim(arrVal(5)) _
                            Or drDtl(0).Item("RemoveFlag") = Val(arrVal(6)) Then
                        drDtl(0).Item("CriteriaDescr") = Trim(arrVal(1))
                        drDtl(0).Item("Color") = Trim(arrVal(2))
                        drDtl(0).Item("SignDescr") = strSign
                        drDtl(0).Item("Marks") = intMarks
                        drDtl(0).Item("CriteriaDescription") = Trim(arrVal(5))
                        drDtl(0).Item("RemoveFlag") = Val(arrVal(6))
                        GetCriteriaDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region

#Region " Delete Compliance, Section, or Sub-Section "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strQuery, strQryTemp As String
            Dim ds, dsTemp As DataSet
            Dim j, k, intCanDelete As Integer
            intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

            If intLevel = 0 Then 'At Audit Level

                strQuery = " Select pRowID from ComplianceHeader " & _
                    " Where ParentID = '" & strpRowID & "' "

                ds = CommonFxn.GetData(strQuery)
                '-- Deleting SubSection
                If ds.Tables(0).Rows.Count > 0 Then
                    For j = 0 To ds.Tables(0).Rows.Count - 1
                        strQryTemp = " Select pRowID from ComplianceHeader " & _
                            " Where ParentID = '" & ds.Tables(0).Rows(j).Item("pRowID") & "' "
                        dsTemp = CommonFxn.GetData(strQryTemp)
                        If dsTemp.Tables(0).Rows.Count > 0 Then
                            For k = 0 To dsTemp.Tables(0).Rows.Count - 1
                                If intCanDelete >= 0 Then
                                    strQuery = " Delete from ComplianceQuestion " & _
                                        " Where HdrID = '" & dsTemp.Tables(0).Rows(k).Item("pRowID") & "'"
                                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, dsTemp.Tables(0).Rows(k).Item("pRowID"), "Delete ", "ComplianceQuestion")
                                End If

                            Next
                        End If
                        If intCanDelete >= 0 Then
                            strQuery = " Delete from ComplianceHeader " & _
                                " Where ParentID = '" & ds.Tables(0).Rows(j).Item("pRowID") & "'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQuery, ds.Tables(0).Rows(j).Item("pRowID"), "Delete ", "ComplianceHeader")
                        End If
                    Next
                End If

                '--Deleting Section
                strQuery = " Select pRowID from ComplianceHeader " & _
                    " Where ParentID = '" & strpRowID & "' "

                ds = CommonFxn.GetData(strQuery)
                '-- Deleting Question
                If ds.Tables(0).Rows.Count > 0 Then
                    For j = 0 To ds.Tables(0).Rows.Count - 1
                        If intCanDelete >= 0 Then
                            strQuery = " Delete from ComplianceQuestion " & _
                                " Where HdrID = '" & ds.Tables(0).Rows(j).Item("pRowID") & "'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQuery, ds.Tables(0).Rows(j).Item("pRowID"), "Delete ", "ComplianceQuestion")
                        End If
                    Next
                End If
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceHeader " & _
                        " Where ParentID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If

                '--Deleting Audit Criteria
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceCriteria " & _
                        " Where HdrID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If

                '--Deleting Audit
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceHeader " & _
                        " Where pRowID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If

            ElseIf intLevel = 1 Then 'At Section Level

                strQuery = " Select pRowID from ComplianceHeader " & _
                    " Where ParentID = '" & strpRowID & "' "

                ds = CommonFxn.GetData(strQuery)
                '-- Deleting SubSection
                If ds.Tables(0).Rows.Count > 0 Then
                    For j = 0 To ds.Tables(0).Rows.Count - 1
                        If intCanDelete >= 0 Then
                            strQuery = " Delete from ComplianceQuestion " & _
                                " Where HdrID = '" & ds.Tables(0).Rows(j).Item("pRowID") & "'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQuery, ds.Tables(0).Rows(j).Item("pRowID"), "Delete ", "ComplianceQuestion")
                        End If

                        If intCanDelete >= 0 Then
                            strQuery = " Delete from ComplianceHeader " & _
                                " Where pRowID = '" & ds.Tables(0).Rows(j).Item("pRowID") & "'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQuery, ds.Tables(0).Rows(j).Item("pRowID"), "Delete ", "ComplianceHeader")
                        End If
                    Next
                End If

                '--Deleting Section questions
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceQuestion " & _
                        " Where HdrID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceQuestion")
                End If

                '--Deleting Section
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceHeader " & _
                        " Where pRowID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If

            ElseIf intLevel = 2 Then 'Subsection

                '--Deleting Sub Section questions
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceQuestion " & _
                        " Where HdrID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If

                '--Deleting Sub Section
                If intCanDelete >= 0 Then
                    strQuery = " Delete from ComplianceHeader " & _
                        " Where pRowID = '" & strpRowID & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQuery, strpRowID, "Delete ", "ComplianceHeader")
                End If


            End If

            If intCanDelete >= 0 Then
                CommonFxn.ExecuteQuery("Commit Tran")
            Else
                CommonFxn.ExecuteQuery("Rollback Tran")
            End If
            intSaveSuccess = 7
            'LoadDataTables()
            'ErrorCode2Msg()

        End Sub
#End Region
#Region " Client Side Script "
        Public Function BuildClientSideScript_Criteria() As String
            Dim intCount, iRemoveFlag As Integer
            Dim strSomeScript, strPRowID, strCriteriaDescr, strColor, strMarks, strCriteriaDescription As String

            strPRowID = "" : strCriteriaDescr = "" : strColor = "" : strMarks = "" : strCriteriaDescription = "" : strSomeScript = ""
            iRemoveFlag = 0

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("CriteriaJS", "HTC/Criteria.js")
            strSomeScript &= "Criteria_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            For intCount = 0 To dtCriteria.Rows.Count - 1

                strPRowID = Trim(dtCriteria.Rows(intCount).Item("pRowID"))
                strCriteriaDescr = Replace(Trim(dtCriteria.Rows(intCount).Item("CriteriaDescr")), "'", "&#39;")
                strColor = Replace(Trim(dtCriteria.Rows(intCount).Item("Color")), "'", "&#39;")
                strMarks = Format(dtCriteria.Rows(intCount).Item("Marks"), "0")
                strCriteriaDescription = Replace(Trim(dtCriteria.Rows(intCount).Item("CriteriaDescription")), "'", "&#39;")
                iRemoveFlag = Val(dtCriteria.Rows(intCount).Item("RemoveFlag"))

                strSomeScript &= "Criteria_addItem('" & strPRowID & "', '" & strCriteriaDescr & "', '" & strColor & "', '" & strMarks & "', '" & strCriteriaDescription & "'," & iRemoveFlag & "); " & vbNewLine

            Next
            If intCount = 0 Then strSomeScript &= "Criteria_addItem('', 'A', '', '', '',0); " & vbNewLine
            strSomeScript &= "Criteria_CheckCriteria();" & vbNewLine

            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Criteria_SetIndex(Criteria_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_Questions() As String
            Dim intCount, iSeqNo, iCritical, iMaxMarks, iRemoveFlag As Integer
            Dim strSomeScript, strPRowID, strQuesDescr As String

            strSomeScript = "" : strPRowID = "" : strQuesDescr = ""
            iSeqNo = 0 : iCritical = 0 : iMaxMarks = 0 : iRemoveFlag = 0

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QuestionsJS", "HTC/Questions.js")
            strSomeScript &= "Questions_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            For intCount = 0 To dtQues.Rows.Count - 1
                strPRowID = Trim(dtQues.Rows(intCount).Item("pRowID"))
                iSeqNo = Val(dtQues.Rows(intCount).Item("SeqNo"))
                strQuesDescr = Replace(Replace(Replace(Trim(dtQues.Rows(intCount).Item("QuesDescr")), "'", "&#39;"), Chr(10), ""), Chr(13), "<br>")
                iCritical = Val(dtQues.Rows(intCount).Item("Critical"))
                iMaxMarks = Val(dtQues.Rows(intCount).Item("MaxMarks"))
                iRemoveFlag = Val(dtQues.Rows(intCount).Item("RemoveFlag"))
                strSomeScript &= "Questions_addItem( '" & strPRowID & "'," & iSeqNo & " ,'" & strQuesDescr & " '," & iCritical & " ," & iMaxMarks & " ," & iRemoveFlag & " ); " & vbNewLine
            Next
            'If intCount = 0 Then strSomeScript &= "Questions_addItem('', 'A', '', '', '',0); " & vbNewLine
            'strSomeScript &= "Questions_CheckQuestions();" & vbNewLine

            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Questions_SetIndex(Questions_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

     

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ComplianceRight,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPLIANCERIGHT', 'ComplianceRight', '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Criteria --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Criteria())
            '' ----------------------------------------------------------------------

            '' ---- Questions -------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Questions())
            '' ----------------------------------------------------------------------

            '' ---- Call Submit ----------------------------------------------------- 
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtName'))) { " & vbNewLine)
            sbScript.Append("       alert('Please specify Name!');  " & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtName','','focus','');" & vbNewLine)
            sbScript.Append("       return false; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   if(GetValueByID('ChkRating','chk') && getInteger(GetValueByID('txtMaxRating')) <= 0) { " & vbNewLine)
            sbScript.Append("       alert('Please specify Rating!');  " & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtMaxRating','','focus','');" & vbNewLine)
            sbScript.Append("       return false;    " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            If intLevel = 0 Then
                sbScript.Append("   if(!Criteria_Save()) return false; " & vbNewLine)
            Else
                sbScript.Append("   if(!Questions_Save()) return false; " & vbNewLine)
            End If

            sbScript.Append("   SetValueByID('hdRatingChk','', GetValueByID('ChkRating','nchk')); " & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("}	 " & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("    CheckRatingClick();" & vbNewLine)

            If intSaveSuccess > 0 Then
                sbScript.Append("   OpenCompliance('" & IIf(intSaveSuccess = 7, "", strpRowID) & "');" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append("function CheckRatingClick() {" & vbNewLine)
            sbScript.Append("   SetAttributeByID('txtMaxRating','','disabled',GetValueByID('ChkRating','chk'));" & vbNewLine)
            sbScript.Append("   if(!SetAttributeByID('txtMaxRating','','disabled'))  SetAttributeByID('txtMaxRating','','focus','');" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)


            sbScript.Append("function AddSection()  {" & vbNewLine)
            sbScript.Append("   parent.ComplianceRight.location='ComplianceRight.aspx?OptionID=" & strOptionID & "&pRowID=&ParentID=" & strpRowID & "&Mode=" & intMode & "&OpenMode=" & intOpenMode & "';" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("function OpenCompliance(jpRowID) {" & vbNewLine)
            sbScript.Append("   parent.ComplianceLeft.location='ComplianceLeft.aspx?OptionID=" & strOptionID & "&pRowID=' + jpRowID + '&OpenMode=" & intOpenMode & "';" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)

            sbScript.Append("function PrintTemplate() {" & vbNewLine)
            sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?OptionID=" & strOptionID & "&ParamInfo=" & strComplianceID & "&rptType=COMPLIANCETEMPLATE');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
