Imports Microsoft.VisualBasic
Public Class AttentionValues
    Dim _ID As String
    Dim _Icon As Integer
    Dim _Image As String
    Dim _HTML As String
    Dim _Values As String
    Dim _Message As String
    Dim _URL As String

    Public Sub New(Optional ByVal strCID As String = "")
        _ID = strCID
        _Icon = 0
        _Image = ""
        _HTML = ""
        _Values = ""
        _Message = ""
        _URL = ""
    End Sub

    Public Property ID() As String
        Get
            Return _ID
        End Get
        Set(ByVal value As String)
            _ID = value
        End Set
    End Property
    Public Property Icon() As Integer
        Get
            Return _Icon
        End Get
        Set(ByVal value As Integer)
            _Icon = value
        End Set
    End Property
    Public Property Image() As String
        Get
            Return _Image
        End Get
        Set(ByVal value As String)
            _Image = value
        End Set
    End Property

    Public Property HTML() As String
        Get
            Return _HTML
        End Get
        Set(ByVal value As String)
            _HTML = value
        End Set
    End Property
    Public Property Values() As String
        Get
            Return _Values
        End Get
        Set(ByVal value As String)
            _Values = value
        End Set
    End Property
    Public Property Message() As String
        Get
            Return _Message
        End Get
        Set(ByVal value As String)
            _Message = value
        End Set
    End Property
    Public Property URL() As String
        Get
            Return _URL
        End Get
        Set(ByVal value As String)
            _URL = value
        End Set
    End Property
End Class
Partial Public Class Attentions
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass

    Private DateFormat As Int16
    Private strQry, strErrorMessage, strFileName, strBusinessPKName As String
    Public Property ErrorMessage() As String
        Get
            ErrorMessage = strErrorMessage
        End Get
        Set(ByVal value As String)
            strErrorMessage = value
        End Set
    End Property

    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)

        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        ErrorMessage = ""
    End Sub

    Public Function LoadContentAttention() As Collection
        Dim objLoadContentAttention As New Collection
        Dim dsAttentions As DataSet
        Dim dtApplicableAttn As DataTable
        Dim strContentID, strParamString As String
        Dim avContent As AttentionValues


        ' -- Password Expiry --------------------------------------------
        avContent = GetPasswordExpiry()
        If Not IsNothing(avContent) Then objLoadContentAttention.Add(avContent, "PasswordExpiry")
        ' ---------------------------------------------------------------

        ' -- Load Applicable Contents -----------------------------------
        dsAttentions = LoadAllApplicableAttentions()
        dtApplicableAttn = dsAttentions.Tables(0)
        ' ---------------------------------------------------------------

        ' -- Load Attention Contents' Values ----------------------------
        Dim intAttnLoop As Integer
        For intAttnLoop = 0 To dtApplicableAttn.Rows.Count - 1
            strContentID = Trim(dtApplicableAttn.Rows(intAttnLoop).Item("ContentID"))
            strParamString = Trim(dtApplicableAttn.Rows(intAttnLoop).Item("sysConfig"))

            avContent = LoadAttentionContent(strContentID, GetCollectionFromString(strParamString))
            If Not IsNothing(avContent) Then
                If Val(avContent.Values) > 0 Or dtApplicableAttn.Rows(intAttnLoop).Item("ShowNoShow") > 1 Then
                    objLoadContentAttention.Add(avContent, strContentID)
                End If
            End If
        Next
        ' ---------------------------------------------------------------

        Return objLoadContentAttention
    End Function

#Region " Load Attention List as per Configuration "
    Private Function LoadAllApplicableAttentions() As DataSet
        Dim strQry As String

        strQry = "Select sys.ContentID, ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow,  " & _
            " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo ,dbo.GetAttentionSelectionCriteria('DASHBOARDATTENTION',sys.ContentID,'" & CommonFxn.User.ID & "') as sysConfig " & _
            " From sysFormConfig sys  " & _
            " Inner Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & CommonFxn.User.ID & "'  " & _
            " Inner Join OptionTable opt on opt.OptionID = sys.OptionID  " & _
            " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID            And DefUr.pUserID is null  " & _
            " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID            And ur.pUserID = '" & CommonFxn.User.ID & "'  " & _
            " Where sys.FormID = 'DASHBOARDATTENTION'    And ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) > 0" & _
            "       And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
            "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
            " Order by SeqNo, sys.ContentID "
        LoadAllApplicableAttentions = CommonFxn.GetData(strQry)
    End Function
#End Region

#Region " Purchase Order "
#Region " 14 - PO having TnA pending "
    Private Function GetATTN14POHavingTnAPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intRole, intTnAPending As Integer
        Dim strSQL, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intRole = Val(GetCollectionValues(colParamValues, "1", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select Count(*) From POHdr Where 1=1"
        ' -- Status - Open or On Hold POs --------
        strSQL &= " And Convert( int, POHdr.Status) in (0,20)  "

        ' -- Team Mode ---------------------------
        If intRole = 11 Then        ' Is TnA Owner
            strValue = "0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))
        Else : strValue = ""
        End If
        strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' -- PO Types ----------------------------
        strSQL &= "And Convert(int, POHdr.POType) < 50 "
        If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If

        ' -- PO has items (open, on hold) where TnA is not made 
        strSQL &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
          " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
             " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status in (0,20) " & _
                " 		And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                             " Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
           " ) "
        intTnAPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "017" & Replace(Space(23), " ", "|") & IIf(intRole = 11, 42, 41) _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intTnAPending
        If intTnAPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intTnAPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intTnAPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intTnAPending > 0, Format(intTnAPending, "##,##0"), "None of the ") & "</span> POs having TnA pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intTnAPending, "##,##0") & " POs having TnA pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 62 - POs ready for Invoicing "
    Private Function GetATTN62POPendingInvoicing(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intPOReadyForInvoicing, intShowToMR, intShowToCoordinator As Integer
        Dim strSQL, strParamInfo, strValue, strValue1, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowToMR = Val(GetCollectionValues(colParamValues, "11", 0))
        intShowToCoordinator = Val(GetCollectionValues(colParamValues, "12", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select Count(*) As Count From POHdr " & _
            " Where 1=1 "

        ' -- PO Ready for Invoicing ----------------------------    
        strSQL &= " And POHdr.pRowID in (Select tbl.POID " & _
            "           From (" & POFxn.GetShippablePOView(False, True) & ") tbl " & _
            "           Where  tbl.POID = POHdr.pRowID) "

        ' -- PO Types ----------------------------
        strSQL &= "And Convert(int, POHdr.POType) < 50 "
        If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If

        ' -- Team Mode ---------------------------
        strValue = "2"
        If intShowToMR > 0 Then strValue &= ",1"
        If intShowToCoordinator > 0 Then strValue &= ",0"
        strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' ----------------------------------------
        intPOReadyForInvoicing = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strParamInfo = "017" & Replace(Space(23), " ", "|") & "60" _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intPOReadyForInvoicing
        If intPOReadyForInvoicing > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML = "<a class='questext2' " & IIf(intPOReadyForInvoicing > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intPOReadyForInvoicing > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intPOReadyForInvoicing, "##,##0") & "</span> POs Ready for invoicing</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intPOReadyForInvoicing, "##,##0") & " POs Ready for invoicing"

        Return avAttn
        Return Nothing
    End Function
#End Region
#End Region

#Region " Quality Inspection "
#Region " 32, 34, 36 - Quality Inspections pending to plan (i.e., Inspector allocation) "
    Private Function GetATTN32InspectionsPendingToPlan(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intInspectionPlanPending, intShowTo, intDueInDays, intShowToMR, intShowToQPA, intShowToCoordinator As Integer
        Dim strSQL, strSubSQL, strSysActID, strSysActDs, strDateTill, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowTo = Val(GetCollectionValues(colParamValues, "1", 0))
        intDueInDays = Val(GetCollectionValues(colParamValues, "2", 0))
        intShowToMR = Val(GetCollectionValues(colParamValues, "11", 0))
        intShowToQPA = Val(GetCollectionValues(colParamValues, "12", 0))
        intShowToCoordinator = Val(GetCollectionValues(colParamValues, "13", 0))
        ' ---------------------------------------------------------------

        ' -- Initialize Variables ---------------------------------------
        If Trim(strContID) = "ATTN34" Then
            strSysActID = "SYS0000001" : strSysActDs = "Inline"
        ElseIf Trim(strContID) = "ATTN36" Then
            strSysActID = "SYS0000002" : strSysActDs = "Mid"
        Else : strSysActID = "SYS0000003" : strSysActDs = "Final"
        End If

        strDateTill = CommonFxn.DateCheck.DateToString(Now().AddDays(intDueInDays), DateFormat)
        ' ---------------------------------------------------------------

        ' -- Check Role -------------------------------------------------
        strSubSQL = "" : strValue = ""
        If intShowTo < 10 Then
            strSubSQL = " POHdr.QRID in (Select sQR.pRowID From SubTeamHdr sQR " & _
                " Where sQR.pRowID = POHdr.QRID And sQR.UserType = '03' And sQR.HeadUserID = '" & CommonFxn.User.ID & "') "
        Else : strValue = "3"
        End If
        If intShowToMR > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "1"
        If intShowToQPA > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "4"
        If intShowToCoordinator > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "0"
        strSubSQL &= IIf(Trim(strSubSQL) <> "" And Trim(strValue) <> "", " OR ", "")
        If Trim(strValue) <> "" Then strSubSQL &= " " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select Count(*) As POCount From POHdr Where 1=1"
        ' -- Status - Open or On Hold POs --------
        strSQL &= " And Convert( int, POHdr.Status) in (0,20)  "

        ' -- Team Mode ---------------------------
        If Trim(strSubSQL) <> "" Then strSQL &= " And (" & strSubSQL & ") "

        ' -- PO Types ----------------------------
        'strSQL &= "And Convert(int, POHdr.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If

        ' -- PO has items (open, on hold) where Inspection Plan is Pending 
        strSQL &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
            " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActivityID = '" & strSysActID & "' And POTnA.ActualDt is null " & _
            " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status in (0,20) " & _
            "       And POTnA.EstimatedDt <= " & CommonFxn.DateCheck.GetStr2DateToSave(strDateTill, DateFormat) & "  " & _
            "       And POItemDtl.OrderQty > ISNULL((Select Sum(Case " & _
            "                   When AnyQRHdr.Status in ('00', '10', '30') Then AnyQRPO.OrderQty " & _
            "                   When AnyQRHdr.Status in ('40', '45', '50') Then AnyQRItem.AcceptedQty " & _
            "                   Else AnyQRItem.AvailableQty End) " & _
            "           From QRPOItemDtl AnyQRItem " & _
            "           Inner Join QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
            "               And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
            "               And AnyQRHdr.Status in ('00', '10', '30', '40', '45', '50') " & _
            "           Inner Join POItemDtl AnyQRPO on AnyQRPO.pRowID = AnyQRItem.POItemDtlRowID " & _
            "           Where AnyQRItem.POItemDtlRowID = POItemDtl.pRowID),0) " & _
            "   ) "
        ' ===============================================================

        ' == Get Count ==================================================
        Try
            intInspectionPlanPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return Nothing
        End Try
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "220||1/1/2000|" & Trim(strDateTill) & Replace(Space(22), " ", "|") _
            & "045@" & strSysActID & "|10|10|||||" & IIf(intShowTo < 10, "10", "") _
            & Replace(Space(29), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=220&OptionID=401041000&&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intInspectionPlanPending
        If intInspectionPlanPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intInspectionPlanPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intInspectionPlanPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intInspectionPlanPending > 0, Format(intInspectionPlanPending, "##,##0"), "None of the ") & "</span>" _
            & " POs having <b>" & strSysActDs & "</b> inspection(s) pending to plan</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intInspectionPlanPending, "##,##0") & " POs having " & strSysActDs & " inspection(s) pending to plan"

        Return avAttn
    End Function
#End Region
#Region " 38, 40, 42 - Quality Inspections pending for entry "
    Private Function GetATTN38InspectionsPendingToEnter(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intInspectionPlanEntry, intAddDays, intShowToQR, intShowToQRDays, intShowToMR, intShowToMRDays, _
            intShowToQPA, intShowToQPADays, intShowToCoordinator, intShowToCoordinatorDays As Integer
        Dim strSQL, strSubSQL, strSysActID, strSysActDs, strDateTill, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowToQR = Val(GetCollectionValues(colParamValues, "11", 0))
        intShowToQRDays = Val(GetCollectionValues(colParamValues, "11", 1))
        intShowToMR = Val(GetCollectionValues(colParamValues, "12", 0))
        intShowToMRDays = Val(GetCollectionValues(colParamValues, "12", 1))
        intShowToQPA = Val(GetCollectionValues(colParamValues, "13", 0))
        intShowToQPADays = Val(GetCollectionValues(colParamValues, "13", 1))
        intShowToCoordinator = Val(GetCollectionValues(colParamValues, "14", 0))
        intShowToCoordinatorDays = Val(GetCollectionValues(colParamValues, "14", 1))
        ' ---------------------------------------------------------------

        ' -- Initialize Variables ---------------------------------------
        If Trim(strContID) = "ATTN40" Then
            strSysActID = "SYS0000001" : strSysActDs = "Inline"
        ElseIf Trim(strContID) = "ATTN42" Then
            strSysActID = "SYS0000002" : strSysActDs = "Mid"
        Else : strSysActID = "SYS0000003" : strSysActDs = "Final"
        End If

        intAddDays = 0
        If intShowToQR > 0 And intShowToQRDays > intAddDays Then intAddDays = intShowToQRDays
        If intShowToMR > 0 And intShowToMRDays > intAddDays Then intAddDays = intShowToMRDays
        If intShowToQPA > 0 And intShowToQPADays > intAddDays Then intAddDays = intShowToQPADays
        If intShowToCoordinator > 0 And intShowToCoordinatorDays > intAddDays Then intAddDays = intShowToCoordinatorDays

        strDateTill = CommonFxn.DateCheck.DateToString(Now().AddDays(intAddDays), DateFormat)
        ' ---------------------------------------------------------------

        ' == Build Base Query ===========================================
        strSubSQL = " Select QRHdr.pRowID From QRFeedbackhdr QRHdr " & _
            " Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Where QRHdr.pRowID = QRFeedbackhdr.pRowID And QRHdr.Status in ('00','10','30') " & _
            "       And Convert(int,POHdr.Status) in (0,20) And POItemHdr.Status in (0,20) " & _
            "       And QRHdr.InspectionDt <= " & CommonFxn.DateCheck.GetStr2DateToSave(strDateTill, DateFormat) & " " & _
            "       And QRHdr.ActivityID = '" & strSysActID & "' "


        ' -- Check Role -------------------------------------------------
        strValue = ""
        If intShowToQR + intShowToMR + intShowToQPA + intShowToCoordinator > 0 Then
            If intShowToQR > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "3"
            If intShowToMR > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "1"
            If intShowToQPA > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "4"
            If intShowToCoordinator > 0 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "0"
            If Trim(strValue) <> "" Then strSubSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "
        Else : strSubSQL &= " And QRHdr.InspectorID = '" & CommonFxn.User.ID & "' "
        End If
        ' ---------------------------------------------------------------
        ' ===============================================================

        ' == Build Query ================================================
        strSQL = " Select Count(*) As QRCount From QRFeedbackhdr " & _
            " Where QRFeedbackhdr.pRowID in (" & strSubSQL & ")"
        ' ===============================================================

        ' == Get Count ==================================================
        Try
            intInspectionPlanEntry = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return Nothing
        End Try
        ' ===============================================================


        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "220||1/1/2000|" & Trim(strDateTill) & Replace(Space(22), " ", "|") _
            & "045@" & strSysActID & "|20|10|||||" & IIf(intShowToQR + intShowToMR + intShowToQPA + intShowToCoordinator > 0, "", "20") _
            & Replace(Space(29), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=220&OptionID=401041000&&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intInspectionPlanEntry
        If intInspectionPlanEntry > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intInspectionPlanEntry > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intInspectionPlanEntry > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intInspectionPlanEntry > 0, Format(intInspectionPlanEntry, "##,##0"), "None of the ") & "</span>" _
            & " <b>" & strSysActDs & "</b> Inspection report(s) pending for entry</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intInspectionPlanEntry, "##,##0") & " " & strSysActDs & " Inspection report(s) pending for entry"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 44 - Quality Inspections Accepted / Rejected "
    Private Function GetATTN44InspectionsAcceptedRejected(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intInspectionCompleted, intShowTo, intShowForDays As Integer
        Dim strSQL, strSubSQL, strSysActID, strSysActDs, strDateFrom, strParamInfo, strValue1, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowTo = Val(GetCollectionValues(colParamValues, "1", 0))
        intShowForDays = Val(GetCollectionValues(colParamValues, "2", 0))
        ' ---------------------------------------------------------------

        ' -- Initialize Variables ---------------------------------------
        If Trim(strContID) = "ATTN44IN" Then
            strSysActID = "SYS0000001" : strSysActDs = "Inline"
        ElseIf Trim(strContID) = "ATTN44MD" Then
            strSysActID = "SYS0000002" : strSysActDs = "Mid"
        Else : strSysActID = "SYS0000003" : strSysActDs = "Final"
        End If

        strDateFrom = CommonFxn.DateCheck.DateToString(Now().AddDays(0 - intShowForDays), DateFormat)
        ' ---------------------------------------------------------------

        ' == Build Base Query ===========================================
        strSubSQL = " Select QRHdr.pRowID From QRFeedbackhdr QRHdr " & _
            " Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Where QRHdr.pRowID = QRFeedbackhdr.pRowID And QRHdr.Status in ('40','45','50','60','62','65') " & _
            "       And QRHdr.InspectionDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDateFrom, DateFormat) & " " & _
            "       And QRHdr.ActivityID = '" & strSysActID & "' "


        ' -- Check Role -------------------------------------------------
        strSubSQL &= " And " & POFxn.GetUserInPOTeamCount(IIf(intShowTo > 0, "3", "")) & " > 0 "
        ' ---------------------------------------------------------------
        ' ===============================================================

        ' == Build Query ================================================
        strSQL = " Select Count(*) As QRCount From QRFeedbackhdr " & _
            " Where QRFeedbackhdr.pRowID in (" & strSubSQL & ")"
        ' ===============================================================

        ' == Get Count ==================================================
        Try
            intInspectionCompleted = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return Nothing
        End Try
        ' ===============================================================


        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "120||" & Trim(strDateFrom) & "|1/1/2020" & Replace(Space(21), " ", "|") _
            & "1|" & strSysActID & "|994" _
            & Replace(Space(35), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=120&OptionID=401042000&&&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intInspectionCompleted
        If intInspectionCompleted > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intInspectionCompleted > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intInspectionCompleted > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intInspectionCompleted > 0, Format(intInspectionCompleted, "##,##0"), "None of the ") & "</span>" _
            & " " & strSysActDs & " Inspection(s) completed " & IIf(intShowForDays > 0, "in last " & Format(intShowForDays, "0") & " days", "today") & "</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intInspectionCompleted, "##,##0") & " " & strSysActDs & " Inspection(s) completed " & IIf(intShowForDays > 0, "in last " & Format(intShowForDays, "0") & " days", "today") & ""

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 48 - Quality Inspections Waiting for approval "
    Private Function GetATTN48InspectionsPendingApproval(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intInspectionPendingApproval, intAddDays, intShowToQPA, intShowToQPADays, intShowToCoordinator, intShowToCoordinatorDays As Integer
        Dim strSQL, strSubSQL, strSysActID, strSysActDs, strDateFrom, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowToQPA = Val(GetCollectionValues(colParamValues, "11", 0))
        intShowToQPADays = Val(GetCollectionValues(colParamValues, "11", 1))
        intShowToCoordinator = Val(GetCollectionValues(colParamValues, "12", 0))
        intShowToCoordinatorDays = Val(GetCollectionValues(colParamValues, "12", 1))
        ' ---------------------------------------------------------------

        ' -- Initialize Variables ---------------------------------------
        If Trim(strContID) = "ATTN48IN" Then
            strSysActID = "SYS0000001" : strSysActDs = "Inline"
        ElseIf Trim(strContID) = "ATTN48MD" Then
            strSysActID = "SYS0000002" : strSysActDs = "Mid"
        Else : strSysActID = "SYS0000003" : strSysActDs = "Final"
        End If

        intAddDays = 0
        If intShowToQPA > 0 And intShowToQPADays > intAddDays Then intAddDays = intShowToQPADays
        If intShowToCoordinator > 0 And intShowToCoordinatorDays > intAddDays Then intAddDays = intShowToCoordinatorDays

        strDateFrom = CommonFxn.DateCheck.DateToString(Now().AddDays(0 - intAddDays), DateFormat)
        ' ---------------------------------------------------------------

        ' == Build Base Query ===========================================
        strSubSQL = " Select QRHdr.pRowID From QRFeedbackhdr QRHdr " & _
            " Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Where QRHdr.pRowID = QRFeedbackhdr.pRowID And QRHdr.recApproveDt is null And QRHdr.Status in ('40','45','50','60','62','65') " & _
            "       And QRHdr.InspectionDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDateFrom, DateFormat) & " " & _
            "       And QRHdr.ActivityID = '" & strSysActID & "' "

        ' -- Check Role -------------------------------------------------
        strValue = "3"
        If intShowToQPA > 0 Then strValue &= ",4"
        If intShowToCoordinator > 0 Then strValue &= ",0"
        strSubSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "
        ' ---------------------------------------------------------------
        ' ===============================================================

        ' == Build Query ================================================
        strSQL = " Select Count(*) As QRCount From QRFeedbackhdr " & _
            " Where QRFeedbackhdr.pRowID in (" & strSubSQL & ")"
        ' ===============================================================

        ' == Get Count ==================================================
        Try
            intInspectionPendingApproval = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return Nothing
        End Try
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "120||" & Trim(strDateFrom) & "|1/1/2020" & Replace(Space(21), " ", "|") _
            & "1|" & strSysActID & "|998" _
            & Replace(Space(35), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=120&OptionID=401042000&&&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intInspectionPendingApproval
        If intInspectionPendingApproval > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intInspectionPendingApproval > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intInspectionPendingApproval > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intInspectionPendingApproval > 0, Format(intInspectionPendingApproval, "##,##0"), "None of the ") & "</span>" _
            & " " & strSysActDs & " Inspection(s) waiting for approval</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intInspectionPendingApproval, "##,##0") & " " & strSysActDs & " Inspection(s) waiting for approval"

        Return avAttn
        Return Nothing
    End Function
#End Region
#End Region

#Region " Invoicing, Shippment, & Commission "
    Private Function GetATTN64TO70InvoiceStats(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intInvoiceCount, intRole As Integer
        Dim strSQL, strParamInfo, strValue, strValue1, strInnerHTML, strCaption As String

        strValue = "" : strCaption = "" : intRole = 0

        ' == Build Query ================================================
        strSQL = " Select Count(*) As InvoiceCount From InvoiceHdr iHdr " & _
            " Left Join VesselAWBDtl awb On awb.pRowID = iHdr.AWBNo " & _
            " Left Join VesselHeader vessel On vessel.pRowID = awb.VesselHdrID " & _
            " Where 1=1 "

        ' -- Invoice Status ----------------------------    
        strSQL &= " And iHdr.status <>'50' "

        ' -- Team Mode ---------------------------------
        strValue = ""
        Select Case Trim(strContID)
            Case "ATTN64"               ' Pending For MR Approval
                strValue = "1"
                If Val(GetCollectionValues(colParamValues, "11", 0)) > 0 Then strValue &= ",2"
                If Val(GetCollectionValues(colParamValues, "12", 0)) > 0 Then strValue &= ",0"
            Case "ATTN66", "ATTN68", "ATTN70"
                strValue = "2"
                If Val(GetCollectionValues(colParamValues, "11", 0)) > 0 Then strValue &= ",1"
                If Val(GetCollectionValues(colParamValues, "12", 0)) > 0 Then strValue &= ",0"
            Case Else
        End Select
        If Trim(strValue) <> "" Then
            strSQL &= " And iHdr.pRowID in (Select iDtl.InvHdrID From InvoicePODtl iDtl " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = iDtl.PoItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Where iDtl.InvHdrID = iHdr.pRowID And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0)"
        End If
        ' ---------------------------------------------

        ' --------Main Query---------------------------
        Select Case Trim(strContID)
            Case "ATTN64"                               'Pending For Approval
                strSQL &= " And iHdr.AWBNo is null " & _
                    " And iHdr.pRowID in (Select InvItem.InvHdrID From InvoicePoDtl InvItem " & _
                    "               Where InvItem.InvHdrID = iHdr.pRowID And InvItem.MRApproval is null) "
                strCaption = " Invoices pending for MR Approval"
                intRole = 40

            Case "ATTN66"                               ' Pending Completion, i.e., yet not Ready
                strSQL &= " And iHdr.Status = 0 And iHdr.AwbNo is null "
                strCaption = " Invoices pending Completion"
                intRole = 10

            Case "ATTN68"                               ' Not yet Loaded, i.e., AWB / BL missing
                strSQL &= " And iHdr.Status  = 20 And iHdr.AwbNo is null " & _
                    " And iHdr.pRowID in (Select InvHdrID from InvoicePoDtl invPO where invPo.InvHdrID = iHdr.pRowID )"
                strCaption = " Invoice not yet Loaded"
                intRole = 20

            Case "ATTN70"                               ' Invoice Ready For Shipment, i.e., Loaded, but not Shipped
                strSQL &= " And iHdr.Status in(20) " & _
                          " And iHdr.AwbNo is not null And vessel.ActETD is not null "
                strCaption = " Invoices Ready for shipment"
                intRole = 60

            Case "ATTN74"                               ' Invoices Sailed-out, but yet not Commission
                If (Not CommonFxn.GetFeature("301041012") Or Not CommonFxn.GetOption("301041012")) _
                        And (Not CommonFxn.GetFeature("301043011") Or Not CommonFxn.GetOption("301043011")) Then Return Nothing

                If CommonFxn.GetFeature("301041012") Then
                    strSQL &= " And iHdr.CommissionDt is null "
                Else
                    strSQL &= " iHdr.pRowID in (Select dn.InvHdrID From DNInvoiceDtlOutstanding dn " & _
                        " Where dn.InvHdrID = iHdr.pRowID And dn.CommissionAmount > 0) "
                End If
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~01")) > 0 Then
                    strSQL &= " And iHdr.Status = 20 "
                Else : strSQL &= " And vessel.ActETD is not null "
                End If

                strCaption = " Invoices pending Commission"
                intRole = 81

            Case Else
        End Select

        ' ---------------------------------------------
        intInvoiceCount = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "021" & Replace(Space(25), " ", "|") & intRole _
                & Replace(Space(36), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=021&OptionID=401051000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intInvoiceCount
        If intInvoiceCount > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intInvoiceCount > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intInvoiceCount > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intInvoiceCount, "##,##0") & "</span> " & Trim(strCaption) & "</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intInvoiceCount, "##,##0") & " " & Trim(strCaption) & " "

        Return avAttn
        Return Nothing
    End Function
    Private Function GetATTN76CommissionPendingToReceive(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        If Not CommonFxn.GetOption("301045011") Then Return Nothing

        Dim avAttn As New AttentionValues(strContID)
        Dim intCommissionNotePending As Integer
        Dim strSQL, strParamInfo, strValue1, strDateTill, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select DISTINCT DNHdr.pRowID From DNHdr Where 1=1 "

        ' -- Open Commission Notes Only ---------------------------------
        strSQL &= " And DNHdr.Status < 20 "

        ' -- Commission Notes have pending to receive -------------------
        strSQL &= " And DNHdr.DNAmount > ISNULL( (Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
            " From DNRcptDtl Inner Join DNDtl on DNRcptDtl.DNDtlID=DNDtl.pRowID " & _
            " Where DNDtl.DNHdrID = DNHdr.pRowID),0) "

        ' -- Build Main Query -------------------------------------------
        strSQL = " Select Count(*) From (" & strSQL & ")t "

        ' ---------------------------------------------
        intCommissionNotePending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ---------------------------------------------------------------

        strInnerHTML = ""
        strParamInfo = "DN01" & Replace(Space(28), " ", "|") _
            & "1" & Replace(Space(35), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=DN01&OptionID=401058000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------d

        avAttn.Values = intCommissionNotePending
        If intCommissionNotePending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intCommissionNotePending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intCommissionNotePending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intCommissionNotePending, "##,##0") & "</span>  Commision Pending To Receive</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intCommissionNotePending, "##,##0") & " Commision Pending To Receive"

        Return avAttn
    End Function
#End Region

#Region " Compliance "
#Region " Initial Compliance Audit Pending "
    Private Function GetATTN82InitialComplianceAuditPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        If Not CommonFxn.GetOption("301054011") Then Return Nothing

        Dim avAttn As New AttentionValues(strContID)
        Dim intCount, intShowVendors As Integer
        Dim strSQL, strParamInfo, strValue1, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intShowVendors = GetCollectionValues(colParamValues, "1", 0)
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select count(*) From AssoHeader AshV " & _
                 " Where AshV.AssociateTypeID = '02' "

        ' -- Intial Compliance Pending ---------------------------------
        strSQL &= " And ISNULL((Select Count(*) From ComplianceHeader mComp  Where mComp.ComplianceType = 1 " & _
                " And mComp.pRowID not in (Select vComp.ComplianceID From AssoComplianceHeader vComp " & _
                " Where vComp.ComplianceID = mComp.pRowID And vComp.VendorID=AshV.pRowID)),0) > 0   "
        ' ---------------------------------------------

        ' - Vendors Having PO's And SR-----------------
        If intShowVendors > 0 Then
            strSQL &= " And AshV.pRowID in (Select VendorID from POHdr where POHDR.VendorID=AshV.pRowID  " & _
                "                             UNION                                                " & _
                "                     Select VendorID From SampleRqstHdr  where SampleRqstHdr.VendorID = AshV.pRowID )"
        End If
        ' ---------------------------------------------
        intCount = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)


        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "ASSO02" & Replace(Space(25), " ", "|") & "11" _
                & Replace(Space(36), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=ASSO02&OptionID=401026000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intCount
        If intCount > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intCount > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intCount > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intCount, "##,##0") & "</span> Vendors have Initial Complaince Pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intCount, "##,##0") & " Vendors have Initial Complaince Pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " Compliance Re-Audit Pending to Plan "
    Private Function GetATTN84ComplianceReAuditPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        If Not CommonFxn.GetOption("301054011") Then Return Nothing

        Dim avAttn As New AttentionValues(strContID)
        Dim intComplianceReAuditPending, intDueInDays As Integer
        Dim strSQL, strParamInfo, strValue1, strDateTill, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intDueInDays = Val(GetCollectionValues(colParamValues, "1", 0))
        strDateTill = CommonFxn.DateCheck.DateToString(Now().AddDays(intDueInDays), DateFormat)
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select count(*) as ComplianceReAuditPending " & _
            " From AssoComplianceHeader ACHdr " & _
            " Inner Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID " & _
            " Where 1=1 "
        ' -- Approved Compliance Audit ----------------------------------
        strSQL &= " And Convert(int,AChdr.Status) = 1    "

        ' -- Re-Audit is expected by Date -------------------------------
        strSQL &= " And ACHdr.ReauditDate <= " & CommonFxn.DateCheck.GetStr2DateToSave(strDateTill, DateFormat) & " "

        ' -- Re-Audit is yet not planned --------------------------------
        strSQL &= " And ACHdr.VendorID +'|'+ ACHdr.ComplianceID not in " & _
            " (Select ACHdr1.VendorID +'|'+ ACHdr1.ComplianceID From AssoComplianceHeader ACHdr1 " & _
            "       Where ACHdr1.VendorID = ACHdr.VendorID And ACHdr1.ComplianceID = ACHdr.ComplianceID " & _
            "           And ACHdr1.AuditDate >= ACHdr.ReauditDate) "

        ' -- Team Mode --------------------------------------------------
        If CommonFxn.User.ContactType = 2 Then
            strSQL &= " And ACHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
        ElseIf CommonFxn.User.ContactType = 1 Then
            strSQL &= " And ACHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
        End If

        ' ---------------------------------------------
        intComplianceReAuditPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ---------------------------------------------------------------

        strInnerHTML = ""
        strParamInfo = "127||1/1/2000|" & Trim(strDateTill) & Replace(Space(22), " ", "|") _
            & "2||1" & Replace(Space(35), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=127&OptionID=401046000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intComplianceReAuditPending
        If intComplianceReAuditPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intComplianceReAuditPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intComplianceReAuditPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intComplianceReAuditPending, "##,##0") & "</span>  Compliance Re-Audit Pending to Plan</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intComplianceReAuditPending, "##,##0") & " Compliance Re-Audit Pending to Plan"

        Return avAttn
    End Function
#End Region
#Region " Compliance Audit Pending for Approval "
    Private Function GetATTN86ComplianceAuditPendingApproval(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        If Not CommonFxn.GetOption("301054020") Then Return Nothing

        Dim avAttn As New AttentionValues(strContID)
        Dim intComplianceAuditPendingApproval As Integer
        Dim strSQL, strParamInfo, strValue1, strInnerHTML As String


        ' == Build Query ================================================
        strSQL = " Select Count(*) as ComplianceAuditPendingApproval " & _
            " From AssoComplianceHeader ACHdr " & _
            " Inner Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID " & _
            " Where Convert(int,AChdr.Status) = 0 "

        If CommonFxn.User.ContactType = 2 Then
            strSQL &= " And ACHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
        ElseIf CommonFxn.User.ContactType = 1 Then
            strSQL &= " And ACHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
        End If

        ' ---------------------------------------------
        intComplianceAuditPendingApproval = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ---------------------------------------------------------------

        strInnerHTML = ""
        strParamInfo = "127" & Replace(Space(26), " ", "|") & "0" _
                & Replace(Space(35), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=127&OptionID=401046000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intComplianceAuditPendingApproval
        If intComplianceAuditPendingApproval > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intComplianceAuditPendingApproval > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intComplianceAuditPendingApproval > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intComplianceAuditPendingApproval, "##,##0") & "</span>  Compliance Audit Pending for Approval</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intComplianceAuditPendingApproval, "##,##0") & " Compliance Audit Pending for Approval"

        Return avAttn
    End Function
#End Region
#End Region

#Region " 92 - Comment Unread "
    Private Function GetAttn92CommentUnread(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intPeriod, intUnreadComments As Integer
        Dim strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intPeriod = GetCollectionValues(colParamValues, "1", 0)
        ' ---------------------------------------------------------------

        strInnerHTML = ""
        strParamInfo = "096" & Replace(Space(25), " ", "|") & Format(intPeriod, "0") _
            & "|1|3" & Replace(Space(75), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=096&OptionID=401096000&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1

        Dim RepFxn As ReportFxn
        RepFxn = New ReportFxn(CommonFxn, "096", strParamInfo, 0, Nothing)
        strValue = RepFxn.CommentLog96Query(True)
        intUnreadComments = CommonFxn.GetData(strValue).Tables(0).Rows(0).Item(0)

        avAttn.Values = intUnreadComments
        avAttn.Image = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/sysImages/" & IIf(intUnreadComments > 0, "clipred.gif", "clip.gif")

        strInnerHTML &= "<a class='questext2' " & IIf(intUnreadComments > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "You have <span " & IIf(intUnreadComments > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & Format(intUnreadComments, "##,##0") & "</span> comments unread</a>"
        avAttn.HTML = strInnerHTML

        avAttn.Message = "You have  " & Format(intUnreadComments, "##,##0") & " comments unread"

        Return avAttn
    End Function
#End Region
#Region " 94 - MRP pending " 'Added By vinay Rai 14/Nov/2014
    Private Function GetATTN94POMRPPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intRole, intMRPPending As Integer
        Dim strSQL, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intRole = Val(GetCollectionValues(colParamValues, "1", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select count(pIdtl.pRowID) from POHDr pHdr " & _
             " Inner Join POItemHdr pIhdr on PIhdr.POID=pHdr.pRowId " & _
             " Inner join  POItemdtl pIdtl on pIdtl.POItemHdrId=PIhdr.pRowID " & _
             " where Convert( int, pHdr.Status) in (0,20) "

        ' -- Team Mode ---------------------------
        If intRole = 11 Then        ' Is TnA Owner
            strValue = "0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))
        Else : strValue = ""
        End If
        strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' -- PO Types ----------------------------
        strSQL &= "And Convert(int, POHdr.POType) < 50 "
        If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If

        ' -- PO has items (open, on hold) where TnA is not made 
        strSQL &= "and pIdtl.pRowID not in (select PoItemdtlID from poMrpHdr) "
        intMRPPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "017" & Replace(Space(23), " ", "|") & IIf(intRole = 11, 42, 41) _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intMRPPending
        If intMRPPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intMRPPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intMRPPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intMRPPending > 0, Format(intMRPPending, "##,##0"), "None of the ") & "</span> MRP pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intMRPPending, "##,##0") & " MRP pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 96 - Process pending " ''Added By vinay Rai 15/Nov/2014
    Private Function GetATTN96ProcessPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intRole, intMRPPending As Integer
        Dim strSQL, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intRole = Val(GetCollectionValues(colParamValues, "1", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " select count(*) from vpohdr where vpotypeid='11' and status not in (50,65) "

        ' -- Team Mode ---------------------------
        If intRole = 11 Then        ' Is TnA Owner
            strValue = "0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))
        Else : strValue = ""
        End If
        'strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' -- PO Types ----------------------------
        'strSQL &= "And Convert(int, POHdr.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If

        '' -- PO has items (open, on hold) where TnA is not made 
        'strSQL &= "and pIdtl.pRowID not in (select PoItemdtlID from poMrpHdr) "
        intMRPPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "017" & Replace(Space(23), " ", "|") & IIf(intRole = 11, 42, 41) _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intMRPPending
        If intMRPPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intMRPPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intMRPPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intMRPPending > 0, Format(intMRPPending, "##,##0"), "None of the ") & "</span> Process Order pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intMRPPending, "##,##0") & " Process pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 108 - Internal Job Order pending " ''Added By vinay Rai 15/Nov/2014
    Private Function GetATTN108InternalJOPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intRole, intMRPPending As Integer
        Dim strSQL, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intRole = Val(GetCollectionValues(colParamValues, "1", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select count(*) from vpohdr where vpotypeid='36' and status not in (50,65) "

        ' -- Team Mode ---------------------------
        If intRole = 11 Then        ' Is TnA Owner
            strValue = "0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))
        Else : strValue = ""
        End If
        'strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' -- PO Types ----------------------------
        'strSQL &= "And Convert(int, POHdr.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If

        '' -- PO has items (open, on hold) where TnA is not made 
        'strSQL &= "and pIdtl.pRowID not in (select PoItemdtlID from poMrpHdr) "
        intMRPPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "017" & Replace(Space(23), " ", "|") & IIf(intRole = 11, 42, 41) _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intMRPPending
        If intMRPPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intMRPPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intMRPPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intMRPPending > 0, Format(intMRPPending, "##,##0"), "None of the ") & "</span> Process pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intMRPPending, "##,##0") & " Process pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " 110 - External Job Order pending "
    Private Function GetATTN110ExternalJOPending(ByVal strContID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim avAttn As New AttentionValues(strContID)
        Dim intRole, intMRPPending As Integer
        Dim strSQL, strParamInfo, strValue1, strValue, strInnerHTML As String

        ' -- Identify Config Setting ------------------------------------
        intRole = Val(GetCollectionValues(colParamValues, "1", 0))
        ' ---------------------------------------------------------------

        ' == Build Query ================================================
        strSQL = " Select count(*) from vpohdr where vpotypeid='31' and status not in (50,65) "

        ' -- Team Mode ---------------------------
        If intRole = 11 Then        ' Is TnA Owner
            strValue = "0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))
        Else : strValue = ""
        End If
        'strSQL &= " And " & POFxn.GetUserInPOTeamCount(strValue) & " > 0 "

        ' -- PO Types ----------------------------
        'strSQL &= "And Convert(int, POHdr.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If

        '' -- PO has items (open, on hold) where TnA is not made 
        'strSQL &= "and pIdtl.pRowID not in (select PoItemdtlID from poMrpHdr) "
        intMRPPending = CommonFxn.GetData(strSQL).Tables(0).Rows(0).Item(0)
        ' ===============================================================

        ' ---------------------------------------------------------------
        strInnerHTML = ""
        strParamInfo = "017" & Replace(Space(23), " ", "|") & IIf(intRole = 11, 42, 41) _
            & Replace(Space(38), " ", "|") & "1" & Replace(Space(90), " ", "|")
        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Reports/DtToHtml.aspx?ParamInfo=017&OptionID=401031000&&CommunityID=" _
            & "&setDefValue=" & strParamInfo & "&SetText=" _
            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
        avAttn.URL = strValue1
        ' ---------------------------------------------------------------

        avAttn.Values = intMRPPending
        If intMRPPending > 0 Then avAttn.Icon = Asc("6")
        strInnerHTML &= "<a class='questext2' " & IIf(intMRPPending > 0, "href='" & strValue1 & "'", "") & ">"
        strInnerHTML &= "<span " & IIf(intMRPPending > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
            & IIf(intMRPPending > 0, Format(intMRPPending, "##,##0"), "None of the ") & "</span> Process pending</a>"
        avAttn.HTML = strInnerHTML
        avAttn.Message = "" & Format(intMRPPending, "##,##0") & " Process pending"

        Return avAttn
        Return Nothing
    End Function
#End Region
#Region " Password Expiry "
    Private Function GetPasswordExpiry() As AttentionValues
        Dim objPasswordDtl As New AttentionValues
        objPasswordDtl.ID = "Password"

        If Not CommonFxn.User.LoggedIn Or CommonFxn.User.UserPreferences.Item("PasswordExpired") < 1 Then
            objPasswordDtl.Message = ""
            Return Nothing
        End If

        objPasswordDtl.Image = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/key.gif"

        objPasswordDtl.Values = Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "0") & "" _
                & " of " & Format(CommonFxn.Company.Company.Item("GraceLogin"), "0")

        objPasswordDtl.Message = "Change your password now"



        Dim strInnerHTML, strValue, strValue1 As String

        strInnerHTML = "<tr>" & vbNewLine
        strInnerHTML &= "<td width='1%' align='left' valign='top' class='BorderTop'>" & vbNewLine
        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/key.gif"
        strValue1 = "javascript:LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ")"
        strInnerHTML &= "<img style='cursor: pointer' onclick='" & strValue1 & "' " & _
                " alt='Change Password' src='" & strValue & "' />" & vbNewLine
        strInnerHTML &= "</td>" & vbNewLine
        strInnerHTML &= "<td width='99%' align='left' valign='middle' class='BorderTop  questext2'>" & vbNewLine
        strInnerHTML &= "<span class='ErrorMessage'>Password expired</span>"
        If CommonFxn.Company.Company.Item("GraceLogin") > 0 Then
            strInnerHTML &= "<br />Using " & Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "0") & "" _
                & " of " & Format(CommonFxn.Company.Company.Item("GraceLogin"), "0") & " grace logins"
        End If
        strInnerHTML &= "<br /><a class='questext2' href='" & strValue1 & ")'>"
        strInnerHTML &= "Change your password now</a>" & vbNewLine
        strInnerHTML &= "</td>" & vbNewLine
        strInnerHTML &= "</tr>" & vbNewLine
        ' =============================================================================================
        objPasswordDtl.HTML = strInnerHTML
        Return objPasswordDtl
    End Function
#End Region

#Region " Load ONE Content Values "
    Private Function LoadAttentionContent(ByVal str00ContentID As String, ByVal colParamValues As Collection) As AttentionValues
        Dim av0Attn As AttentionValues
        av0Attn = Nothing

        Try
            Select Case str00ContentID
                Case "ATTN14"                   ' PO having TnA pending
                    av0Attn = GetATTN14POHavingTnAPending(str00ContentID, colParamValues)

                Case "ATTN32", "ATTN34", "ATTN36"                   ' PO having Quality Inspections Pending to Plan" - Final, In-line, Mid
                    av0Attn = GetATTN32InspectionsPendingToPlan(str00ContentID, colParamValues)
                Case "ATTN38", "ATTN40", "ATTN42"                   ' Quality Inspections Pending for Entry - Final, In-line, Mid
                    av0Attn = GetATTN38InspectionsPendingToEnter(str00ContentID, colParamValues)
                Case "ATTN44"                   ' Quality Inspections recently Accepted or Rejected"
                    av0Attn = GetATTN44InspectionsAcceptedRejected(str00ContentID, colParamValues)
                Case "ATTN48"                   ' Quality Inspections Pending for Approval"
                    av0Attn = GetATTN48InspectionsPendingApproval(str00ContentID, colParamValues)

                Case "ATTN62"                   ' PO ready for Invoicing"
                    av0Attn = GetATTN62POPendingInvoicing(str00ContentID, colParamValues)

                Case "ATTN64"                   ' Invoices Pending for MR Approval
                    av0Attn = GetATTN64TO70InvoiceStats(str00ContentID, colParamValues)
                Case "ATTN66"                   ' Invoices Pending Completion, i.e., yet not Ready
                    av0Attn = GetATTN64TO70InvoiceStats(str00ContentID, colParamValues)
                Case "ATTN68"                   ' Invoice yet not Loaded
                    av0Attn = GetATTN64TO70InvoiceStats(str00ContentID, colParamValues)
                Case "ATTN70"                   ' Invoices Ready for Shipment
                    av0Attn = GetATTN64TO70InvoiceStats(str00ContentID, colParamValues)
                Case "ATTN74"                   ' Invoices yet not Commission
                    av0Attn = GetATTN64TO70InvoiceStats(str00ContentID, colParamValues)

                Case "ATTN76"                   ' Commission Pending to Receive"
                    av0Attn = GetATTN76CommissionPendingToReceive(str00ContentID, colParamValues)

                Case "ATTN82"                   ' Initial Compliance Audit Pending
                    av0Attn = GetATTN82InitialComplianceAuditPending(str00ContentID, colParamValues)
                Case "ATTN84"                   ' Compliance Re-Audit Pending to Plan
                    av0Attn = GetATTN84ComplianceReAuditPending(str00ContentID, colParamValues)
                Case "ATTN86"                   ' Compliance Audit Pending for Approval
                    av0Attn = GetATTN86ComplianceAuditPendingApproval(str00ContentID, colParamValues)

                Case "ATTN92"                   ' Comment Unread
                    av0Attn = GetAttn92CommentUnread(str00ContentID, colParamValues)
                Case "ATTN94"                   ' MRP Pending
                    av0Attn = GetATTN94POMRPPending(str00ContentID, colParamValues)
                Case "ATTN96"                   ' Process Pending
                    av0Attn = GetATTN96ProcessPending(str00ContentID, colParamValues)
                Case "ATTN108"                   ' Internal Job Order Pending
                    av0Attn = GetATTN108InternalJOPending(str00ContentID, colParamValues)
                Case "ATTN110"                   ' External Job Order Pending
                    av0Attn = GetATTN110ExternalJOPending(str00ContentID, colParamValues)
            End Select
        Catch ex As Exception
            ErrorMessage = ex.Message
        End Try
        Return av0Attn
    End Function
#End Region

#Region " Supporting Functions "
    Private Function GetCollectionFromString(ByVal strToConvert As String) As Collection
        Dim arrStr(), arrValues() As String
        Dim returnValue As New Collection

        Dim intloop As Integer
        arrStr = strToConvert.Split("|")
        For intloop = 0 To arrStr.Length - 1
            arrValues = arrStr(intloop).Split("~")
            returnValue.Add(arrValues, arrValues(0))
        Next
        Return returnValue
    End Function

    Private Function GetCollectionValues(ByVal ValueCollection As Collection, ByVal key As String, ByVal index As Integer) As String
        index = index + 1
        Dim arrValues() As String
        Try
            arrValues = ValueCollection.Item(key)
        Catch
            Return ""
        End Try

        If index < arrValues.Length And index >= 0 Then
            Return arrValues(index)
        End If

        Return ""
    End Function

#End Region

End Class


#Region " Attentions V1 "
'    '    Private Function LoadContentAttentionV1(ByVal str00ContentID As String) As String
'    '        Dim strDisplayString As String
'    '        Dim dtAttentions As New DataTable
'    '        strDisplayString = "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine
'    '        ' === Build Inner HTML ========================================================================
'    '        ' -- Password Expiry --------------------------------------------
'    '        strDisplayString &= LoadContentAttentionPasswordExpiryV1()
'    '        ' ---------------------------------------------------------------

'    '        ' -- Unread Comments Log ----------------------------------------
'    '        strDisplayString &= LoadContentAttentionCommentLogV1()
'    '        ' ---------------------------------------------------------------
'    '        ' =============================================================================================
'    '        strDisplayString &= "</table>" & vbNewLine

'    '        Return strDisplayString
'    '    End Function
'    '    Private Function LoadContentAttentionPasswordExpiryV1() As String
'    '        If Not CommonFxn.User.LoggedIn Or CommonFxn.User.UserPreferences.Item("PasswordExpired") < 1 Then Return ""

'    '        Dim strInnerHTML, strValue, strValue1 As String

'    '        ' == Password Expiry ==========================================================================
'    '        strInnerHTML = "<tr>" & vbNewLine
'    '        strInnerHTML &= "<td width='1%' align='left' valign='top' class='BorderTop'>" & vbNewLine
'    '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/key.gif"
'    '        strValue1 = "javascript:LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ")"
'    '        strInnerHTML &= "<img style='cursor: pointer' onclick='" & strValue1 & "' " & _
'    '                " alt='Change Password' src='" & strValue & "' />" & vbNewLine
'    '        strInnerHTML &= "</td>" & vbNewLine
'    '        strInnerHTML &= "<td width='99%' align='left' valign='middle' class='BorderTop  questext2'>" & vbNewLine
'    '        strInnerHTML &= "<span class='ErrorMessage'>Password expired</span>"
'    '        If CommonFxn.Company.Company.Item("GraceLogin") > 0 Then
'    '            strInnerHTML &= "<br />Using " & Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "0") & "" _
'    '                & " of " & Format(CommonFxn.Company.Company.Item("GraceLogin"), "0") & " grace logins"
'    '        End If
'    '        strInnerHTML &= "<br /><a class='questext2' href='" & strValue1 & ")'>"
'    '        strInnerHTML &= "Change your password now</a>" & vbNewLine
'    '        strInnerHTML &= "</td>" & vbNewLine
'    '        strInnerHTML &= "</tr>" & vbNewLine
'    '        ' =============================================================================================

'    '        Return strInnerHTML
'    '    End Function
'    '    Private Function LoadContentAttentionCommentLogV1() As String
'    '        Dim strInnerHTML, strValue, strValue1, strParamInfo As String
'    '        Dim intUnreadComments As Integer

'    '        ' === Build URL ===============================================================================
'    '        strParamInfo = "096" & Replace(Space(25), " ", "|") & "2|1|3" & Replace(Space(75), " ", "|")
'    '        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
'    '            & "/Reports/DtToHtml.aspx?ParamInfo=096&OptionID=401096000&CommunityID=" _
'    '            & "&setDefValue=" & strParamInfo & "&SetText=" _
'    '            & "&FullSetText=&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"
'    '        strValue1 = "javascript:LoadLink(91," & Chr(34) & strValue1 & Chr(34) & ")"
'    '        ' =============================================================================================

'    '        ' === Load Unread Comment's Count =============================================================
'    '        Dim RepFxn As ReportFxn
'    '        RepFxn = New ReportFxn(CommonFxn, "096", strParamInfo, 0, Nothing)
'    '        strValue = RepFxn.CommentLog96Query(True)
'    '        intUnreadComments = CommonFxn.GetData(strValue).Tables(0).Rows(0).Item(0)
'    '        ' =============================================================================================

'    '        ' === Build Inner HTML ========================================================================
'    '        strInnerHTML = "<tr>" & vbNewLine
'    '        strInnerHTML &= "<td width='1%' align='left' valign='top' class='BorderTop'>" & vbNewLine
'    '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
'    '            & "/sysImages/" & IIf(intUnreadComments > 0, "clipred.gif", "clip.gif")
'    '        strInnerHTML &= "<img " & IIf(intUnreadComments > 0, "style='cursor: pointer' onclick='" & strValue1 & "'", "") & " " & _
'    '                " alt='" & Format(intUnreadComments, "##,##0") & " Unread comments' src='" & strValue & "' />" & vbNewLine
'    '        strInnerHTML &= "</td>" & vbNewLine
'    '        strInnerHTML &= "<td width='99%' align='left' valign='middle' class='BorderTop questext2'>" & vbNewLine
'    '        strInnerHTML &= "<a class='questext2' " & IIf(intUnreadComments > 0, "href='" & strValue1 & "'", "") & ">"
'    '        strInnerHTML &= "You have <span " & IIf(intUnreadComments > 0, "class='ErrorMessage'", "class='questext2'") & ">" _
'    '            & Format(intUnreadComments, "##,##0") & "</span> comments unread</a>"
'    '        strInnerHTML &= "</td>" & vbNewLine
'    '        strInnerHTML &= "</tr>" & vbNewLine
'    '        ' =============================================================================================

'    '        Return strInnerHTML
'    '    End Function
'    '#End Region

'#Region " Attentions "

'    'Private Function LoadContentAttentionPasswordExpiry() As String
'    '    If Not CommonFxn.User.LoggedIn Or CommonFxn.User.UserPreferences.Item("PasswordExpired") < 1 Then Return ""

'    '    Dim strInnerHTML, strValue, strValue1 As String

'    '    ' == Password Expiry ==========================================================================
'    '    strInnerHTML = "<tr>" & vbNewLine
'    '    strInnerHTML &= "<td width='1%' align='left' valign='top' class='BorderTop'>" & vbNewLine
'    '    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/key.gif"
'    '    strValue1 = "javascript:LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ")"
'    '    strInnerHTML &= "<img style='cursor: pointer' onclick='" & strValue1 & "' " & _
'    '            " alt='Change Password' src='" & strValue & "' />" & vbNewLine
'    '    strInnerHTML &= "</td>" & vbNewLine
'    '    strInnerHTML &= "<td width='99%' align='left' valign='middle' class='BorderTop  questext2'>" & vbNewLine
'    '    strInnerHTML &= "<span class='ErrorMessage'>Password expired</span>"
'    '    If CommonFxn.Company.Company.Item("GraceLogin") > 0 Then
'    '        strInnerHTML &= "<br />Using " & Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "0") & "" _
'    '            & " of " & Format(CommonFxn.Company.Company.Item("GraceLogin"), "0") & " grace logins"
'    '    End If
'    '    strInnerHTML &= "<br /><a class='questext2' href='" & strValue1 & ")'>"
'    '    strInnerHTML &= "Change your password now</a>" & vbNewLine
'    '    strInnerHTML &= "</td>" & vbNewLine
'    '    strInnerHTML &= "</tr>" & vbNewLine
'    '    ' =============================================================================================

'    '    Return strInnerHTML
'    'End Function

#End Region


