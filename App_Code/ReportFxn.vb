Imports Microsoft.VisualBasic
Imports System.Data

Partial Public Class ReportFxn

#Region " Class Level Variables & Constructor "
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass
    Public strSelectionString, strSummary, strShipStatus As String
    Public dtUserColumnName As DataTable
    Private ds As DataSet
    Private dsCurrencyRowId As DataSet
    Private dsCurrencyINR As DataSet
    Private strRepID, strDelayDaysCriteria, strQry, strReportName, strUserID, strContactID, strAssoContactID, strSelectionCriteria, arrParamString() As String
    Private intContactType, intDtFormat, intReportMode As Integer
    Private blnIsSrMgmt, blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal RepID As String = "", Optional ByVal SelectionCriteria As String = "", Optional ByVal ReportMode As Integer = 0, Optional ByVal DtColumnToPrint As DataTable = Nothing)
        Dim intLoop As Integer
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)

        strDelayDaysCriteria = Trim(CommonFxn.Company.Company.Item("DelayDaysCriteria"))
        intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        strRepID = RepID
        strSelectionCriteria = SelectionCriteria
        intReportMode = ReportMode       ' 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Doc
        dtUserColumnName = DtColumnToPrint

        SetLoggedInUser()

        arrParamString = Split(strSelectionCriteria, "|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        If Trim(strRepID) = "" Then

        End If
    End Sub
    Public Property ReportName() As String
        Get
            ReportName = strReportName
        End Get
        Set(ByVal value As String)
            strReportName = value
        End Set
    End Property
#End Region

#Region " Simulate User "
    Private ReadOnly Property UserID() As String
        Get
            UserID = strUserID
        End Get
    End Property
    Private ReadOnly Property ContactID() As String
        Get
            ContactID = strContactID
        End Get
    End Property
    Private ReadOnly Property AssoContactID() As String
        Get
            AssoContactID = strAssoContactID
        End Get
    End Property
    Private ReadOnly Property IsSrMgmt() As Boolean
        Get
            IsSrMgmt = blnIsSrMgmt
        End Get
    End Property
    Private ReadOnly Property ContactType() As Int16
        Get
            ContactType = intContactType
        End Get
    End Property
    Private Sub SetLoggedInUser()
        strUserID = CommonFxn.User.ID
        strContactID = CommonFxn.User.ContactID
        strAssoContactID = CommonFxn.User.AssoContactID
        intContactType = CommonFxn.User.ContactType
        blnIsSrMgmt = CommonFxn.User.IsSrMgmt
    End Sub
    Public Sub SetUserValues(ByVal strpUserID As String)
        ' If User is same
        If strpUserID = strUserID Then Exit Sub

        ' If user is the logged-in User
        If strpUserID = CommonFxn.User.ID Then
            SetLoggedInUser()
            Exit Sub
        End If

        ' If Other than Logged-in, Set ContactType, ContactID, and AssoContactID
        Dim str0SQL As String
        Dim ds0 As DataSet

        str0SQL = " Select um.pUserID, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType, " & _
            " ISNULL(um.fContactID,'') As fContactID, ISNULL(um.fCommunityID,'') As fAssoContactID, " & _
            " (Select Count(*) From SubTeamHdr sh Inner Join SubTeamDtl st on st.SubTeamHdrID = sh.pRowID " & _
            "       Where Convert(int, sh.UserType) = 5 And st.UserID = um.pUserID) As IsSrMgmt " & _
            " From UserMaster um " & _
            " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
            " Where um.pUserID = '" & strpUserID & "'  "
        '  And um.recEnable = 1 And DateDiff( d, getdate(), um.LeaseTill) >= 0
        ds0 = CommonFxn.GetData(str0SQL)
        If ds0.Tables(0).Rows.Count < 1 Then Exit Sub

        strUserID = ds0.Tables(0).Rows(0).Item("pUserID")
        strContactID = ds0.Tables(0).Rows(0).Item("fContactID")
        strAssoContactID = ds0.Tables(0).Rows(0).Item("fAssoContactID")
        intContactType = ds0.Tables(0).Rows(0).Item("ContactType")
        blnIsSrMgmt = ds0.Tables(0).Rows(0).Item("IsSrMgmt") > 0
    End Sub
#End Region

#Region " Data Retrieval "
    Public Function RetrieveInfo(ByVal strTableName As String, ByVal strFilter As String, ByVal strFieldName As String) As String
        Dim intLoop As Integer
        Dim strQry, strReturnString As String
        Dim ds As DataSet

        If Trim(strFieldName) = "" Then Return ""

        strQry = " Select " & strFieldName & " From " & strTableName & " Where " & strFilter & " "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count = 0 Then Return ""

        strReturnString = ""
        For intLoop = 0 To ds.Tables(0).Columns.Count - 1
            strReturnString &= IIf(Trim(strReturnString) = "", "", "|") & Trim(ds.Tables(0).Rows(0).Item(intLoop))
        Next
        Return strReturnString
    End Function
    Private Function GetSelectedActivityList(ByVal strColumnNoPrefix As String) As String
        Dim iLoop As Integer
        Dim strValue, arrValue() As String
        Dim dr() As DataRow
        dr = dtUserColumnName.Select("ColumnNo like '" & Replace(Trim(strColumnNoPrefix), "'", "''") & "~%'")
        strValue = ""
        For iLoop = 0 To dr.Length - 1
            arrValue = Trim(dr(iLoop).Item("ColumnNo")).Split("~")
            If arrValue.Length > 1 And InStr(strValue, "'" & Trim(arrValue(1)) & "'") < 1 Then
                strValue &= IIf(Trim(strValue) = "", "", ",") & "'" & Trim(arrValue(1)) & "'"
            End If
        Next
        Return strValue
    End Function


    'Private Function GetActivityCriteriaFilter(ByVal sActivityCriteriaList As String) As String
    '    Dim intLoop, isAny, intComboID, iVal As Integer
    '    Dim strQry, strClause, strValue, arr(), arrActID(), arrCriteriaComboID(), arrDayValue() As String

    '    '' ------ Extract Parameters ---------------------------------------------------
    '    arr = sActivityCriteriaList.Split("~")
    '    If Trim(arr(0)) = "" Then Return ""

    '    arrActID = arr(0).Split(",")

    '    strValue = ""
    '    If arr.Length > 1 Then strValue = arr(1)
    '    arrCriteriaComboID = strValue.Split(",")
    '    If arrCriteriaComboID.Length < arrActID.Length Then ReDim Preserve arrCriteriaComboID(arrActID.Length - 1)

    '    strValue = ""
    '    If arr.Length > 2 Then strValue = arr(2)
    '    arrDayValue = strValue.Split(",")
    '    If arrDayValue.Length < arrActID.Length Then ReDim Preserve arrDayValue(arrActID.Length - 1)

    '    isAny = 0
    '    If arr.Length > 3 Then If Val(arr(3)) > 0 Then isAny = 1
    '    '' -----------------------------------------------------------------------------

    '    '' ------ Build Where Clause ---------------------------------------------------
    '    strQry = ""
    '    For intLoop = 0 To arrActID.Length - 1
    '        If Trim(arrActID(intLoop)) = "" Then Continue For

    '        intComboID = Val(arrCriteriaComboID(intLoop))
    '        iVal = (intComboID Mod 10)

    '        strValue = IIf((intComboID / 10) < 0, "", "Start")

    '        If iVal < 5 Then
    '            strClause = " TnA." & strValue & "EstimatedDt is null "
    '            If iVal = 2 Or iVal = 4 Then
    '                strClause = " DATEDIFF(dd,TnA." & strValue & "EstimatedDt, dbo.CDate(getdate())) " _
    '                    & IIf(iVal = 2, " <= ", " >= ") & Val(arrDayValue(intLoop)) & " "
    '            End If
    '        Else
    '            strClause = " TnA." & strValue & "ActualDt is not null "
    '            If iVal = 8 Then
    '                strClause = " DATEDIFF(dd, TnA." & strValue & "EstimatedDt, TnA." & strValue & "ActualDt) >= " & Val(arrDayValue(intLoop)) & " "
    '            End If
    '        End If
    '        strQry &= IIf(Trim(strQry) = "", "", IIf(isAny > 0, " OR ", " AND ")) & " (" & strClause & ") "
    '    Next
    '    '' -----------------------------------------------------------------------------
    '    If Trim(strQry) <> "" Then strQry = " AND (" & Trim(strQry) & ") "
    '    Return strQry
    'End Function
#End Region

    Public Function GetDate(ByVal strdate As String, ByVal DtFormat As Int16) As Date
        Dim mSep As String, anarray() As String
        Dim mDate As Int16, mMonth As Int16, mYear As Int16
        'Dim somedate As Date

        'If Len(Trim(strdate)) < 1 Then
        '    GetDate = "Null"
        '    Exit Function
        'End If
        mSep = ""
        If (strdate.IndexOf("/") > 0) Then
            mSep = "/"
        ElseIf (strdate.IndexOf("-") > 0) Then
            mSep = "-"
        ElseIf (strdate.IndexOf(".") > 0) Then
            mSep = "."
        End If
        anarray = strdate.Split(mSep)

        If anarray.Length < 3 Then ReDim Preserve anarray(3)

        Select Case (DtFormat)
            Case 5 ' mm/dd
                mMonth = Val(anarray(0))
                mDate = Val(anarray(1))
                mYear = 2003
            Case 4 ' dd/mm
                mDate = Val(anarray(0))
                mMonth = Val(anarray(1))
                mYear = 2003
            Case 3 ' mm/yyyy
                mDate = 1
                mMonth = Val(anarray(0))
                mYear = Val(anarray(1))

            Case 2 ' mm/dd/yyyy
                mMonth = Val(anarray(0))
                mDate = Val(anarray(1))
                mYear = Val(anarray(2))

            Case Else 'dd/mm/yyyy
                mDate = Val(anarray(0))
                mMonth = Val(anarray(1))
                mYear = Val(anarray(2))
        End Select
        If mDate = 0 Or mMonth = 0 Or mYear = 0 Then
            'GetDate = "Null"
        Else
            GetDate = DateSerial(mYear, mMonth, mDate)
            'GetDate = Format(somedate, "dd/MMM/yyyy")
        End If
    End Function

#Region " 096 - Comment Log Report "
    Public Function CommentLog096() As DataTable
        Dim strSql As String
        strReportName = "Comment Log"
        strSql = CommentLog96Query()
        ds = CommonFxn.GetData(strSql)

        'To make Activity String for PM Tracker
        If (arrParamString(81) = "" Or arrParamString(81) = "'91'") And Not ds Is Nothing Then
            FormatPMTrackerActivity(ds)
        End If

        CommentLog096 = ds.Tables(0)
    End Function
    Public Function CommentLog96Query(Optional ByVal Summary As Boolean = False) As String
        Dim strView, strSql, strValue As String
        Dim dtUserRights As DataTable
        dtUserRights = FrontObject.GetOption("301052|301057|301061|301015|301016|302015|302016|301006|301021|301031|301041|301042|301034|301054|301010")
        strView = "" : strSql = ""

        ' ------------------------------ Associate Master -------------------------------------
        strValue = ""
        If FrontObject.GetOption(dtUserRights, "301052", "01") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'01'") Then
            strValue &= IIf(Trim(strValue) = "", "", ",") & "'01'"
        End If
        If FrontObject.GetOption(dtUserRights, "301052", "02") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'02'") Then
            strValue &= IIf(Trim(strValue) = "", "", ",") & "'02'"
        End If
        If FrontObject.GetOption(dtUserRights, "301052", "21") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'21'") Then
            strValue &= IIf(Trim(strValue) = "", "", ",") & "'21'"
        End If
        If FrontObject.GetOption(dtUserRights, "301057", "81") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'81'") Then
            strValue &= IIf(Trim(strValue) = "", "", ",") & "'81'"
        End If
        If FrontObject.GetOption(dtUserRights, "301057", "82") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'82'") Then
            strValue &= IIf(Trim(strValue) = "", "", ",") & "'82'"
        End If

        If False And Trim(strValue) <> "" Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, AssH.DisplayName As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " Customer_Information = Case AssH.DisplayName When '' Then '' Else '<b>'+'Name: '+'</b>'+AssH.DisplayName End, " & _
                " '' as Vendor_Information, '' as Item_Description, '' as Ref_No, '' as Ref_Date, '' as Team " & _
                " From Comment Cmt " & _
                " Inner Join AssoHeader AssH on AssH.pRowId = Cmt.ContextID " & _
                " Where Cmt.ContextType in (" & Trim(strValue) & ") "
            If intContactType > 0 Then
                strView &= "And Cmt.ContextType = '" & Format(intContactType, "00") & "' And Cmt.ContextID = '" & Trim(strContactID) & "' "
            End If
        End If
        ' ------------------------------ Item Master ------------------------------------------
        If FrontObject.GetOption(dtUserRights, "301061") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'11'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, Imst.ItemNo As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " '' as Customer_Information, '' as Vendor_Information, " & _
                " Item_Description  = '<b>'+'Item Code: '+'</b>'+Imst.ItemNo " & _
                "           + (Case ISNULL(Genp.MainDescr, '') When '' Then '' Else '; <b>'+'Product: '+'</b>'+ISNULL(Genp.MainDescr, '') End) " & _
                "           + (Case ISNULL(Imst.ItemDescr, '') When '' Then '' Else '; <b>'+'Item Description: '+'</b>'+ISNULL(Imst.ItemDescr, '') End), " & _
                " '' as Ref_No, '' as Ref_Date, '' as Team " & _
                " From Comment Cmt " & _
                " Inner Join ItemMst Imst on Imst.PRowId = Cmt.ContextID  " & _
                " Left Join GenMst GenP On GenP.pGenRowID = Imst.ProdID And GenP.GenID = '035' " & _
                " Where Cmt.ContextType = '11' "
            If intContactType > 0 Then strView &= "And 1=2"
        End If

        ' ------------------------------ Purchase Order ---------------------------------------
        If (FrontObject.GetOption(dtUserRights, "301015") Or FrontObject.GetOption(dtUserRights, "302015") Or FrontObject.GetOption(dtUserRights, "301016") Or FrontObject.GetOption(dtUserRights, "302016")) _
                And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'51'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, " & _
                " _h_ContextString = (Case When POHdr.BuyerPONo <> '' Then POHdr.BuyerPONo Else POHdr.IIPONo End) " & _
                "           + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                " _h_MoreParam= 'Buyer PO No. - ' + ISNULL(POHdr.BuyerPONo,'') + '; Temp PO No. - ' + POHdr.IIPONo + '; Customer - ' + Cust.DisplayName + '; Vendor - ' + Ven.DisplayName, " & _
                " Customer_Information = Case Isnull(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+Isnull(Cust.DisplayName,'') End " & _
                "       + Case Isnull(AC.DisplayName,'') When '' Then '' Else '; <b>'+'Buyer: '+'</b>'+Isnull(AC.DisplayName,'') End " & _
                "       + Case Isnull(Dept.MainDescr,'') When '' Then '' Else '; <b>'+'Department: '+'</b>'+Isnull(Dept.MainDescr,'') End, " & _
                " Vendor_Information = Case Isnull(Ven.DisplayName,'') When '' Then '' Else ' <b>'+'Vendor: '+'</b>'+Isnull(Ven.DisplayName,'') End,  " & _
                " '' as Item_Description, " & _
                " Ref_No = Case ISNULL(POHdr.BuyerPONo,'') When '' Then '<b>'+'PO No.: '+'</b>'+ISNULL(POHdr.IIPONo,'') Else '<b>'+'Buyer PO No.: '+'</b>'+ISNULL(POHdr.BuyerPONo,'') End " & _
                "           + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                " Ref_Date = Case When POHdr.BuyerPODt is null Then '' Else '; <b>'+'Buyer PO Date: '+'</b>'+ ISNULL(Cast(POHdr.BuyerPODt as varchar(12)),'') End " & _
                "       + Case When POHdr.ReciptDate is null Then '' Else '<b>'+'Recipt Date: '+'</b>'+ ISNULL(Cast(POHdr.ReciptDate As varchar(12)),'') End, " & _
                " Team = Case ISNULL(Team.TeamDescr,'') When '' Then '' Else '<b>'+'Team: '+'</b>'+ISNULL(Team.TeamDescr,'') End " & _
                "       + Case ISNULL(umMR.UserName,'') When '' Then '' Else '; <b>'+'MR: '+'</b>'+ISNULL(umMR.UserName,'') End " & _
                "       + Case ISNULL(umQR.UserName,'') When '' Then '' Else '; <b>'+'QR: '+'</b>'+ISNULL(umQR.UserName,'') End " & _
                "       + Case ISNULL(umLR.UserName,'') When '' Then '' Else '; <b>'+'LR: '+'</b>'+ISNULL(umLR.UserName,'') End " & _
                "       + Case ISNULL(umQPA.UserName,'') When '' Then '' Else '; <b>'+'QPA: '+'</b>'+ISNULL(umQPA.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join POHdr on POHdr.PRowId = Cmt.ContextID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoContact AC On AC.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Where Cmt.ContextType = '51' "
            strView &= " And " & POFxn.GetUserInPOTeamCount(, , ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "
        End If

        ' ------------------------------ PO Item ----------------------------------------------
        If (FrontObject.GetOption(dtUserRights, "301015") Or FrontObject.GetOption(dtUserRights, "302015") Or FrontObject.GetOption(dtUserRights, "301016") Or FrontObject.GetOption(dtUserRights, "302016")) _
                And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'52'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, " & _
                " _h_ContextString = (Case When POHdr.BuyerPONo <> '' Then POHdr.BuyerPONo Else POHdr.IIPONo End) " & _
                "       + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) " & _
                "       + (Case When POIH.CustomerItemRef <> '' Then POIH.CustomerItemRef Else (Case When ISNULL(Itm.ItemNo,'') <> '' Then Itm.ItemNo Else POIH.ItemSet End) End), " & _
                " _h_MoreParam= 'Buyer PO No. - ' + ISNULL(POHdr.BuyerPONo,'') + '; Temp PO No. - ' + POHdr.IIPONo + '; Customer - ' + Cust.DisplayName + '; Vendor - ' + Ven.DisplayName +'; Item - ' + (Case When POIH.CustomerItemRef <> '' Then POIH.CustomerItemRef Else (Case When ISNULL(Itm.ItemNo,'') <> '' Then Itm.ItemNo Else POIH.ItemSet End) End), " & _
                " Customer_Information = Case Isnull(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+Isnull(Cust.DisplayName,'') End " & _
                "       + Case Isnull(AC.DisplayName,'') When '' Then '' Else '; <b>'+'Buyer: '+'</b>'+Isnull(AC.DisplayName,'') End " & _
                "       + Case Isnull(Dept.MainDescr,'') When '' Then '' Else '; <b>'+'Department: '+'</b>'+Isnull(Dept.MainDescr,'') End, " & _
                " Vendor_Information = Case Isnull(Ven.DisplayName,'') When '' Then '' Else ' <b>'+'Vendor: '+'</b>'+Isnull(Ven.DisplayName,'') End,  " & _
                " Item_Description = '<b>'+'Item Code: '+'</b>'+ Case When Itm.ItemNo is null Then POIH.ItemSet Else Itm.ItemNo End " & _
                "       + Case ISNULL(Itm.ItemDescr,'') When '' Then '' Else '; <b>'+'Item Description: '+'</b>'+ISNULL(Itm.ItemDescr,'') End " & _
                "       + Case ISNULL(POIH.CustomerItemRef,'') When '' Then '' Else '; <b>'+'Customer Item Ref: '+'</b>'+ISNULL(POIH.CustomerItemRef,'') End " & _
                "       + Case ISNULL(POIH.CustomerItemDescr,'') When '' Then '' Else '; <b>'+'Customer Item Description: '+'</b>'+ISNULL(POIH.CustomerItemDescr,'') End, " & _
                " Ref_No = Case ISNULL(POHdr.BuyerPONo,'') When '' Then '<b>'+'PO No.: '+'</b>'+ISNULL(POHdr.IIPONo,'') Else '<b>'+'Buyer PO No.: '+'</b>'+ISNULL(POHdr.BuyerPONo,'') End " & _
                "           + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                " Ref_Date = Case When POHdr.BuyerPODt is null Then '' Else '<b>'+'Buyer PO Date: '+'</b>'+ ISNULL(Cast(POHdr.BuyerPODt as varchar(12)),'') End " & _
                "       + Case When POHdr.ReciptDate is null Then '' Else '; <b>'+'Receipt Date: '+'</b>'+ ISNULL(Cast(POHdr.ReciptDate As varchar(12)),'') End " & _
                "       + Case When POIH.DeliveryDt is null Then '' Else '; <b>'+'Delivery Date: '+'</b>'+ ISNULL(Cast(POIH.DeliveryDt As varchar(12)),'') End " & _
                "       + Case When POIH.ConfirmDelDt is null Then '' Else '; <b>'+'Conf. Delivery Date: '+'</b>'+ ISNULL(Cast(POIH.ConfirmDelDt As varchar(12)),'') End " & _
                "       + Case When POIH.ExtendedDt is null Then '' Else '; <b>'+'Extended Date: '+'</b>'+ ISNULL(Cast(POIH.ExtendedDt As varchar(12)),'') End " & _
                "       + Case When POIH.ExFactory is null Then '' Else '; <b>'+'Recipt Date: '+'</b>'+ ISNULL(Cast(POIH.ExFactory As varchar(12)),'') End, " & _
                " Team = Case ISNULL(Team.TeamDescr,'') When '' Then '' Else '<b>'+'Team: '+'</b>'+ISNULL(Team.TeamDescr,'') End " & _
                "       + Case ISNULL(umMR.UserName,'') When '' Then '' Else '; <b>'+'MR: '+'</b>'+ISNULL(umMR.UserName,'') End " & _
                "       + Case ISNULL(umQR.UserName,'') When '' Then '' Else '; <b>'+'QR: '+'</b>'+ISNULL(umQR.UserName,'') End " & _
                "       + Case ISNULL(umLR.UserName,'') When '' Then '' Else '; <b>'+'LR: '+'</b>'+ISNULL(umLR.UserName,'') End " & _
                "       + Case ISNULL(umQPA.UserName,'') When '' Then '' Else '; <b>'+'QPA: '+'</b>'+ISNULL(umQPA.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join POItemHdr POIH on POIH.PRowId = Cmt.ContextID " & _
                " Inner Join POHdr on POHdr.PRowId = POIH.POID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoContact AC On AC.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POIH.ItemID " & _
                " Where Cmt.ContextType = '52' "
            strView &= " And " & POFxn.GetUserInPOTeamCount(, , ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "
        End If

        '-------------------------------------PO Tna---------------------------------------------
        If (FrontObject.GetOption(dtUserRights, "301015") Or FrontObject.GetOption(dtUserRights, "302015") Or FrontObject.GetOption(dtUserRights, "301016") Or FrontObject.GetOption(dtUserRights, "302016")) _
                And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'41'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, '' As _h_ContextString, " & _
                " _h_MoreParam= 'Buyer PO No. - ' + ISNULL(POHdr.BuyerPONo,'') + '; Temp PO No. - ' + ISNULL(POHdr.IIPONo,'') + '; Customer - ' + Cust.DisplayName +  " & _
                            " '; Customer Item Description - ' + ISNULL(POItemHdr.CustomerItemDescr,'') + '; Customer Ref. - ' + ISNULL(POItemHdr.CustomerItemRef,'') + '; Vendor Ref. - ' + ISNULL(POItemHdr.CustomerItemRef,'') +  " & _
                            " 'Activity - ' + ISNULL(POActivity.MainDescr,'') + '; Vendor - ' + Vend.DisplayName , " & _
                " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(cust.DisplayName,'') End " & _
                    " + Case ISNULL(AssContact.Name,'') When '' Then '' Else '; <b>'+'Buyer: '+'</b>'+ ISNULL(AssContact.Name,'') End " & _
                    " + Case ISNULL(Dept.MainDescr,'') When '' Then '' Else '; <b>'+'Department: '+'</b>'+ ISNULL(Dept.MainDescr,'') End, " & _
                " Vendor_Information = Case ISNULL(Vend.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Vend.DisplayName,'') End, " & _
                " Item_Description = Case ISNULL(POItemHdr.CustomerItemRef,'') When '' Then '' Else '<b>'+'Customer Item Ref: '+'</b>'+ ISNULL(POItemHdr.CustomerItemRef,'') End " & _
                    " + Case ISNULL(POItemHdr.CustomerItemDescr,'') When '' Then '' Else '; <b>'+'Customer Item Description: '+'</b>'+ ISNULL(POItemHdr.CustomerItemDescr,'') End " & _
                    " + Case ISNULL(Itm.ItemNo,'') When '' Then '' Else '; <b>'+'Item Code: '+'; </b>'+ ISNULL(Itm.ItemNo,'') End " & _
                    " + Case ISNULL(Itm.ItemDescr,'') When '' Then '' Else '; <b>'+'Item Description: '+'</b>'+ ISNULL(Itm.ItemDescr,'') End " & _
                    " + Case ISNULL(POActivity.MainDescr,'') When '' Then '' Else '; <b>'+'Activity: '+'</b>'+ ISNULL(POActivity.MainDescr,'') End, " & _
                " Ref_No = Case ISNULL(POHdr.BuyerPONo,'') When '' Then '' Else '<b>'+'Buyer PO No: '+'</b>'+ ISNULL(POHdr.BuyerPONo,'') End " & _
                "           + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) " & _
                    " + Case ISNULL(POHdr.IIPONo,'') When '' Then '' Else '; <b>'+'Temporary PO No: '+'</b>'+ ISNULL(POHdr.IIPONo,'') End, " & _
                " Ref_Date = Case When POHdr.BuyerPODt is null Then '' Else '<b>'+'Buyer PO Date: '+'</b>'+ ISNULL(Cast(POHdr.BuyerPODt as varchar(12)),'') End " & _
                    " + Case When Pohdr.recAddDt is null Then '' Else '; <b>'+'Temporary PO Date: '+'</b>'+ ISNULL(Cast(Pohdr.recAddDt as varchar(12)),'') End " & _
                    " + Case When POItemHdr.DeliveryDt is null Then '' Else '; <b>'+'Delivery Date: '+'</b>'+ ISNULL(Cast(POItemHdr.DeliveryDt as varchar(12)),'') End " & _
                    " + Case When ISNULL(POItemHdr.ExtendedDt,ConfirmDelDt) is null Then '' Else '; <b>'+'Extended Delivey Date: '+'</b>'+ ISNULL(Cast(ISNULL(POItemHdr.ExtendedDt,ConfirmDelDt) as varchar(12)),'') End, " & _
                " Team = Case ISNULL(Team.TeamDescr,'') When '' Then '' Else '<b>'+'Team: '+'</b>'+ ISNULL(Team.TeamDescr,'') End " & _
                    " + Case ISNULL(UMR.UserName,'') When '' Then '' Else '; <b>'+'MR: '+'</b>'+ ISNULL(UMR.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join POTna POTna on POTna.pRowid = Cmt.ContextID " & _
                " Inner Join POItemDtl  on   POItemDtl.pRowID =POTna.POItemDtlRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join SubTeamHDr STMR on STMR.pRowID = POHdr.MRTeam " & _
                " Left Join UserMaster UMR on UMR.pUserID = STMR.HeadUserID " & _
                " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                " Left join AssoContact AssContact on AssContact.pRowID=POhdr.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                   " And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join TeamHdr Team On  Team.pRowID = POHdr.TeamID " & _
                " Inner Join GenMst POActivity on POActivity.pGenRowID=POTNA.ActivityID And POActivity.GenID='045' " & _
                " Inner Join SubTeamHDr STH on STH.pRowID  = PoTnA.SubTeamID " & _
                " Inner Join USerMaster Us on Us.pUserID  = STH.HeadUserID " & _
                " Where Cmt.ContextType = '41' "
            strView &= " And " & POFxn.GetUserInPOTeamCount(, , ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "
        End If

        ' ------------------------------ Sample Request ----------------------------------------
        If FrontObject.GetOption(dtUserRights, "301006") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'61'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, " & _
                " _h_ContextString = SRHdr.pRowID +' - '+ ItemMst.ItemNo +' '+ ISNULL(GenColor.MainDescr,''), " & _
                " _h_MoreParam= 'SR No. - ' + SRHdr.pRowID + '; Item - ' + ItemMst.ItemNo +' '+ ISNULL(GenColor.MainDescr,''), " & _
                " Customer_Information = Case Isnull(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+Isnull(Cust.DisplayName,'') End " & _
                "       + Case Isnull(AC.DisplayName,'') When '' Then '' Else '; <b>'+'Buyer: '+'</b>'+Isnull(AC.DisplayName,'') End " & _
                "       + Case Isnull(Dept.MainDescr,'') When '' Then '' Else '; <b>'+'Department: '+'</b>'+Isnull(Dept.MainDescr,'') End, " & _
                " Vendor_Information = Case Isnull(Ven.DisplayName,'') When '' Then '' Else ' <b>'+'Vendor: '+'</b>'+Isnull(Ven.DisplayName,'') End,  " & _
                " Item_Description = Case ISNULL(SRHdr.CustRefNo,'') When '' Then '' Else '<b>'+'Customer Item Ref: '+'</b>'+ISNULL(SRHdr.CustRefNo,'') End " & _
                "       + Case ISNULL(SRHdr.VenRefNo,'') When '' Then '' Else '; <b>'+'Vendor Item Ref: '+'</b>'+ISNULL(SRHdr.VenRefNo,'') End " & _
                "       + Case ItemMst.ItemNo When '' Then '' Else '; <b>'+'Item Code: '+'</b>'+ItemMst.ItemNo End " & _
                "       + Case ItemMst.ItemDescr When '' Then '' Else '; <b>'+'Item Description: '+'</b>'+ItemMst.ItemDescr End, " & _
                " Ref_No = SRHdr.pRowID, " & _
                " Ref_Date = Case When SRHdr.RqstDt is null Then '' Else '<b>'+'Request Date: '+'</b>'+ ISNULL(Cast(SRHdr.RqstDt as varchar(12)),'') End " & _
                "       + Case When SRHdr.RecvdDt is null Then '' Else '; <b>'+'Receipt Date: '+'; </b>'+ ISNULL(Cast(SRHdr.RecvdDt As varchar(12)),'') End " & _
                "       + Case When SRHdr.ReqdDt is null Then '' Else '; <b>'+'Required by: '+'; </b>'+ ISNULL(Cast(SRHdr.ReqdDt As varchar(12)),'') End " & _
                "       + Case When SRHdr.VendorTargetDt is null Then '' Else '; <b>'+'Vendor Target Date: '+'</b>'+ ISNULL(Cast(SRHdr.VendorTargetDt As varchar(12)),'') End " & _
                "       + Case When SRHdr.TnAEndDt is null Then '' Else '; <b>'+'TnA End Date: '+'</b>'+ ISNULL(Cast(SRHdr.TnAEndDt As varchar(12)),'') End, " & _
                " Team = Case ISNULL(Team.TeamDescr,'') When '' Then '' Else '<b>'+'Team: '+'</b>'+ISNULL(Team.TeamDescr,'') End " & _
                "       + Case ISNULL(umMR.UserName,'') When '' Then '' Else '; <b>'+'MR: '+'</b>'+ISNULL(umMR.UserName,'') End " & _
                "       + Case ISNULL(umQR.UserName,'') When '' Then '' Else '; <b>'+'QR: '+'</b>'+ISNULL(umQR.UserName,'') End " & _
                "       + Case ISNULL(umLR.UserName,'') When '' Then '' Else '; <b>'+'LR: '+'</b>'+ISNULL(umLR.UserName,'') End " & _
                "       + Case ISNULL(umQPA.UserName,'') When '' Then '' Else '; <b>'+'QPA: '+'</b>'+ISNULL(umQPA.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join SampleRqstHdr SRHdr on SRHdr.PRowId = Cmt.ContextID " & _
                " Inner Join ItemMst ItemMst On ItemMst.pRowID = SRHdr.ItemID " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SRHdr.ColorID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = SRHdr.CustomerID " & _
                " Left Join AssoContact AC On AC.pRowID = SRHdr.CustBuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                " And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SRHdr.CustDeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID  " & _
                " Left Join AssoHeader Ven On Ven.pRowID = SRHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = SRHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = SRHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = SRHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = SRHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = SRHdr.QPAID " & _
                " Where Cmt.ContextType = '61' "
            If intContactType = 1 Then          ' Customer
                strView &= " And SRHdr.CustomerID = '" & strContactID & "' "
                If Trim(strAssoContactID) <> "" Then strView &= " And SRHdr.CustBuyerID = '" & Trim(strAssoContactID) & "' "
            ElseIf intContactType = 2 Then      ' Vendor
                strView &= " And SRHdr.VendorID = '" & strContactID & "' "
                If Trim(strAssoContactID) <> "" Then strView &= " And SRHdr.VenMerchID = '" & Trim(strAssoContactID) & "' "
            ElseIf Val(Trim(arrParamString(26))) > 0 Then
                strView &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.SubTeamID in (SRHdr.TeamID, SRHdr.MRTeam, ISNULL(SRHdr.QRID, ''), ISNULL(SRHdr.QPAID,''), ISNULL(SRHdr.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & strUserID & "'),'-1')) >= 0 "
            End If
        End If

        ' ------------------------------Quality Inspection--------------------------------
        If FrontObject.GetOption(dtUserRights, "301021") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'71'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, 'Inspection No. ' + QRHdr.pRowID As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(cust.DisplayName,'') End, " & _
                " Vendor_Information = Case ISNULL(Ven.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Ven.DisplayName,'') End " & _
                            " + Case ISNULL(AssAddr.DisplayName,'') When '' Then '' Else '; <b>'+'Vendor Location: '+'</b>'+ ISNULL(AssAddr.DisplayName,'') End, " & _
                " Item_Description = Case ISNULL(sysStatus.MainDescr,'') When '' Then '' Else '<b>'+'Status: '+'</b>'+ ISNULL(sysStatus.MainDescr,'') End " & _
                    " + Case ISNULL(gActivity.MainDescr,'') When '' Then '' Else '; <b>'+'Activity: '+'</b>'+ ISNULL(gActivity.MainDescr,'') End, " & _
                " Ref_No = Case QRHdr.pRowID When '' Then '' Else '<b>'+'Inspection No: '+'</b>'+ QRHdr.pRowID End, " & _
                " Ref_Date = Case When QRHdr.InspectionDt is null Then '' Else '<b>'+'Inspection Date: '+'</b>'+ ISNULL(Cast(QRHdr.InspectionDt as varchar(12)),'') End, " & _
                " Team = Case ISNULL(shQR.UserName,'') When '' Then '' Else '<b>'+'QR: '+'</b>'+ ISNULL(shQR.UserName,'') End " & _
                    " + Case ISNULL(sdQR.UserName,'') When '' Then '' Else '; <b>'+'Inspector: '+'</b>'+ ISNULL(sdQR.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join QRFeedbackhdr QRHdr  on QRHdr.pRowid = Cmt.ContextID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID  " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID  " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID  " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status)  " & _
                " Left Join UserMaster um On um.pUserID = QRHdr.recUser " & _
                " Left Join AssoAddress  AssAddr on AssAddr.pRowID=QRHdr.VendorAddress " & _
                " Where Cmt.ContextType = '71' "
            If intContactType = 1 Then          ' Customer
                strView &= " And QRHdr.CustomerID = '" & strContactID & "' "
            ElseIf intContactType = 2 Then      ' Vendor
                strView &= " And QRHdr.VendorID = '" & strContactID & "' "
            ElseIf Val(Trim(arrParamString(26))) > 0 Then
                strView &= " AND ISNULL((" & POFxn.GetQRTeamMode("QRHdr", strUserID) & "),'-1') >= 0 "
            End If
        End If

        ' ------------------------------ Shipping Invoice ---------------------------------
        If FrontObject.GetOption(dtUserRights, "301031") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'66'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, Inv.pRowId As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(Cust.DisplayName,'') End, " & _
                " Vendor_Information = Case ISNULL(Ven.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Ven.DisplayName,'') End, " & _
                " '' as Item_Description, " & _
                " Ref_No = Case Inv.InvNo When '' Then '' Else '<b>'+'Invoice No: '+'</b>'+ Inv.InvNo End  " & _
                        " + Case ISNULL(awb.AWBNo,'') When '' Then '' Else '; <b>'+'[BL/AWB] NO: '+'</b>'+ISNULL(awb.AWBNo,'') End,  " & _
                " Ref_Date = Case When Inv.InvDt is null Then '' Else '<b>'+'Invoice Date: '+'</b>'+ ISNULL(Cast(Inv.InvDt as varchar(12)),'') End  " & _
                        " + Case When awb.AWBDate is null Then '' Else '; <b>'+'[BL/AWB] Date: '+'</b>'+ ISNULL(Cast(awb.AWBDate as varchar(12)),'') End,  " & _
                " Team = Case ISNULL(sh.UserName,'') When '' Then '' Else '<b>'+'LR: '+'</b>'+ ISNULL(sh.UserName,'') End  " & _
                " From Comment Cmt  " & _
                " Inner Join InvoiceHdr Inv  on Inv.PRowId = Cmt.ContextID  " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID  " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID  " & _
                " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo  " & _
                " Left Join SubTeamHeader sh on sh.pRowID = Inv.LRID and sh.UserType in ('02') " & _
                " Where Cmt.ContextType = '66' "
            If intContactType = 1 Then          ' Customer
                strView &= " And Inv.CustomerID = '" & strContactID & "' "
            ElseIf intContactType = 2 Then      ' Vendor
                strView &= " And Inv.VendorID = '" & strContactID & "' "
            ElseIf Val(Trim(arrParamString(26))) > 0 Then
                strView &= " And ISNULL((" & POFxn.GetLRTeamMode("Inv", strUserID) & "),'-1') >= 0 "
            End If
        End If

        ' ------------------------------ Claim ----------------------------------------
        If FrontObject.GetOption(dtUserRights, "301042") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'69'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, Hdr.pRowID As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " Customer_Information = Case ISNULL(Asso.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(Asso.DisplayName,'') End " & _
                        " + Case ISNULL(AC.DisplayName,'') When '' Then '' Else '; <b>'+'Buyer: '+'</b>'+ ISNULL(AC.DisplayName,'') End, " & _
                " Vendor_Information = Case ISNULL(Ven.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Ven.DisplayName,'') End, " & _
                " '' as Item_Description, " & _
                " Ref_No = Case Hdr.ClaimNo When '' Then '' Else '<b>'+'Temporary Claim No: '+'</b>'+ Hdr.ClaimNo End  " & _
                            " + Case Hdr.OwnNo When '' Then '' Else '; <b>'+'Claim No: '+'</b>'+ Hdr.OwnNo End , " & _
                " Ref_Date = Case When Hdr.ClaimDt is null Then '' Else '<b>'+'Claim Date: '+'</b>'+ ISNULL(Cast(Hdr.ClaimDt as varchar(12)),'') End, " & _
                " '' as Team " & _
                " From Comment Cmt " & _
                " Inner Join ClaimHdr Hdr  on Hdr.pRowid = Cmt.ContextID  " & _
                " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID   " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID   " & _
                " Left Join UserMaster um On um.pUserID = Hdr.recUser   " & _
                " Left Join AssoContact AC On AC.pRowID = Hdr.BuyerID  " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Asso.AssociateTypeID And BuyDept.AssoID = Asso.pRowID And BuyDept.pRowID = Hdr.DepartmentID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Where Cmt.ContextType = '69' "
            If intContactType = 1 Then          ' Customer
                strView &= " And Hdr.CustomerID = '" & strContactID & "' "
                If Trim(strAssoContactID) <> "" Then strView &= " And Hdr.BuyerID = '" & Trim(strAssoContactID) & "' "
            ElseIf intContactType = 2 Then      ' Vendor
                strView &= " And Hdr.VendorID = '" & strContactID & "' "
            End If
        End If

        ' ------------------------------ Payment --------------------------------------------
        If False And FrontObject.GetOption(dtUserRights, "301041") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'68'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, Hdr.pRowId As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(cust.DisplayName,'') End, " & _
                " Vendor_Information = Case ISNULL(Ven.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Ven.DisplayName,'') End, " & _
                " '' as Item_Description, " & _
                " Ref_No = Case Hdr.InvNo When '' Then '' Else '<b>'+'Invoice No: '+'</b>'+ Hdr.InvNo End  " & _
                    " + Case Hdr.AWBNO When '' Then '' Else '; <b>'+'[BL/AWB] No: '+'</b>'+ Hdr.AWBNO End , " & _
                " Ref_Date = Case When Hdr.InvDt is null Then '' Else '<b>'+'Invoice Date: '+'</b>'+ ISNULL(Cast(Hdr.InvDt as varchar(12)),'') End  " & _
                    " + Case When VesselAWBDtl.AWBDate is null Then '' Else '; <b>'+'[BL/AWB] Date: '+'</b>'+ ISNULL(Cast(VesselAWBDtl.AWBDate as varchar(12)),'') End, " & _
                " Team = Case ISNULL(lrST.UserName,'') When '' Then '' Else '<b>'+'LR: '+'</b>'+ ISNULL(lrST.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join InvoiceHdr Hdr  on Hdr.pRowid = Cmt.ContextID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                " Left Join SubTeamHeader lrST on lrST.pRowID = Hdr.LRID " & _
                " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = Hdr.AWBNO  " & _
                " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
                " Where(Hdr.AWBNO Is Not Null And VesselHeader.ACTETD Is Not Null) " & _
                " and Cmt.ContextType = '68' "
            If intContactType = 1 Then          ' Customer
                strView &= " And Hdr.CustomerID = '" & strContactID & "' "
            ElseIf intContactType = 2 Then      ' Vendor
                strView &= " And Hdr.VendorID = '" & strContactID & "' "
            ElseIf Val(Trim(arrParamString(26))) > 0 Then
                strView &= " And ISNULL((" & POFxn.GetLRTeamMode("Hdr", strUserID) & "),'-1') >= 0 "
            End If
        End If

        ' ------------------------------ Shipping Consolidation --------------------------------
        If FrontObject.GetOption(dtUserRights, "301034") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'67'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, VH.pRowId As _h_ContextString, " & _
                " '' As _h_MoreParam, " & _
                " '' as Customer_Information, " & _
                " Vendor_Information = Case ISNULL(gds.Maindescr,'') When '' Then '' Else '; <b>'+'Service Provider: '+'</b>'+ ISNULL(gds.Maindescr,'') End, " & _
                " '' as Item_Description, " & _
                " Ref_No = Case ISNULL(VH.VesselDescr,'') When '' Then '' Else '<b>'+'Vessel: '+'</b>'+ ISNULL(VH.VesselDescr,'') End " & _
                    " + Case ISNULL(GMShip.MainDescr,0) When '' Then '' Else '; <b>'+'Ship Via: '+'</b>'+ ISNULL(GMShip.MainDescr,0) End " & _
                    " + Case ISNULL(GMLoad.MainDescr,'') When '' Then '' Else '; <b>'+'Port of Loading: '+'</b>'+ ISNULL(GMLoad.MainDescr,'') End " & _
                    " + Case ISNULL(GMDisc.MainDescr,'') When '' Then '' Else '; <b>'+'Port of Discharge: '+'</b>'+ ISNULL(GMDisc.MainDescr,'') End, " & _
                " Ref_Date = Case When VH.ETD is null Then '' Else '<b>'+'ETD: '+'</b>'+ ISNULL(Cast(VH.ETD as varchar(12)),'') End " & _
                    " + Case When VH.ETA is null Then '' Else '; <b>'+'ETA: '+'</b>'+ ISNULL(Cast(VH.ETA as varchar(12)),'') End, " & _
                " Team = Case ISNULL(shLR.UserName,'') When '' Then '' Else '<b>'+'LR: '+'</b>'+ ISNULL(shLR.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join VesselHeader VH  on VH.pRowid = Cmt.ContextID " & _
                " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Left Join gdserviceprovider gds on gds.pGenRowID = VH.ServiceProviderID " & _
                " Where Cmt.ContextType = '67' "
            If intContactType > 0 Then strView &= "And 1=2"
        End If

        '----------------------------Compliance Audit Entry---------------------------------------------
        If FrontObject.GetOption(dtUserRights, "301054") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'72'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, ISNULL(CHdr.Descr,'') As _h_ContextString, " & _
                            " '' As _h_MoreParam, " & _
                " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(cust.DisplayName,'') End, " & _
                " Vendor_Information = Case ISNULL(Vendor.DisplayName,'') When '' Then '' Else '<b>'+'Vendor: '+'</b>'+ ISNULL(Vendor.DisplayName,'') End " & _
                            " + Case ISNULL(AssAddr.DisplayName,'') When '' Then '' Else '; <b>'+'Vendor Location: '+'</b>'+ ISNULL(AssAddr.DisplayName,'') End, " & _
                " '' as Item_Description, " & _
                " Ref_No = Case ISNULL(CHdr.Descr,'') When '' Then '' Else '<b>'+'Compliance Name: '+'</b>'+ ISNULL(CHdr.Descr,'') End " & _
                    " + Case ISNULL(sys.MainDescr,'') When '' Then '' Else '; <b>'+'Audit Type: '+'</b>'+ ISNULL(sys.MainDescr,'') End " & _
                    " + Case ISNULL(ACHdr.Agency,'') When '' Then '' Else '; <b>'+'Agency: '+'</b>'+ ISNULL(ACHdr.Agency,'') End, " & _
                " Ref_Date = Case When ACHdr.AuditDate is null Then '' Else '<b>'+'Audit Date: '+'</b>'+ ISNULL(Cast(ACHdr.AuditDate as varchar(12)),'') End, " & _
                " Team = Case ISNULL(Auditor.UserName,'') When '' Then '' Else '<b>'+'Auditor Name: '+'</b>'+ ISNULL(Auditor.UserName,'') End " & _
                " From Comment Cmt " & _
                " Inner Join AssoComplianceHeader ACHdr on ACHdr.pRowid = Cmt.ContextID " & _
                " Left Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID " & _
                " Left Join ComplianceCriteria CCri on CCri.HdrID = ACHdr.ComplianceID And CCri.pRowID = ACHdr.ComplianceCriteriaID " & _
                " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
                " Left outer join UserMaster um On um.pUserID = ACHdr.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = ACHdr.recAddUser " & _
                " Left Join ComplianceHeader CHdr on CHdr.pRowID = ACHdr.ComplianceID " & _
                " Left Join SysData22 sys on sys.MainID = ACHdr.AuditTypeID  and sys.GenID = '17' " & _
                " Left Join AssoHeader Cust on Cust.AssociateTypeID = '01' And Cust.pRowID = ACHdr.CustomerID " & _
                " Left Join AssoAddress  AssAddr on AssAddr.pRowID=ACHdr.LocationID " & _
                " where Cmt.ContextType = '72' "
            If intContactType > 0 Then strView &= "And 1=2"
        End If

        '--------------------------------- PM Tracker ------------------------------------------------
        If FrontObject.GetOption(dtUserRights, "301010") And (Trim(arrParamString(81)) = "" Or Trim(arrParamString(81)) = "'91'") Then
            If Trim(strView) <> "" Then strView &= " UNION "
            strView &= " Select Cmt.pRowID as _h_CommentID, PMHdr.ProjectDescr As _h_ContextString, " & _
                    " '' As _h_MoreParam, " & _
                    " Customer_Information = Case ISNULL(Cust.DisplayName,'') When '' Then '' Else '<b>'+'Customer: '+'</b>'+ ISNULL(Cust.DisplayName,'') End, " & _
                    " '' as Vendor_Information, " & _
                    " '' as Item_Description, " & _
                    " Ref_No = Case PMHdr.ProjectDescr When '' Then '' Else '<b>'+'Project: '+'</b>'+ PMHdr.ProjectDescr End, " & _
                    " '' as Ref_Date,  " & _
                    " Team = Case ISNULL(TeamHdr.TeamDescr,'') When '' Then '' Else '<b>'+'Team: '+'</b>'+ PMHdr.ProjectDescr End " & _
                    " From Comment Cmt " & _
                    " Inner Join ProjectTrackerHdr PMHdr  on PMHdr.pRowid = Cmt.ContextID " & _
                    " Left Join TeamHdr on TeamHdr.pRowID=PMHdr.TeamID " & _
                    " Inner Join AssoHeader Cust on Cust.pRowID=PMHdr.CustomerID " & _
                    " Where Cmt.ContextType = '91' "
            If intContactType > 0 Then strView &= "And 1=2"
        End If
        ' ==============================================================================================

        If Summary Then
            strSql = "Select Count(*)  As UnReadCommentCount From (" & strView & ") tbl " & _
                " Inner Join Comment c on c.pRowID = tbl._h_CommentID " & _
                " Inner Join UserMaster um on um.pUserID = c.recUser " & _
                " Where 1=1 "
        Else
            strSql = " Select Status_ = (Case (Select Count(*) From CommentLog cl " & _
                "                                           Where cl.CommentHdrID = c.pRowID And cl.recUser = '" & strUserID & "') " & _
                "                           When 0 Then 'Unread' Else 'Read' End), " & _
                " Visibility_ = (Case c.Visibility When 1 Then 'Starred' Else '' End), " & _
                " um.UserName As Comment_By, c.recDt as Comment_On, c.Description as Comment, " & _
                " c.ContextType as _h_ContextType, c.ContextId as _h_ContextID, c.recUser as _h_CommentByID, " & _
                " 'pRowID=' + c.pRowID + '&intmode=2&ContextType=' + c.ContextType + '&ContextID=' + c.ContextID + '&ContextString=' + lTrim(rTrim(tbl._h_ContextString)) + '&MoreParam=' + lTrim(rTrim(tbl._h_MoreParam)) + '' as _h_CommentNvgString, " & _
                " tbl.Customer_Information, tbl.Vendor_Information, tbl.Item_Description, tbl.Ref_No, tbl.Ref_Date, tbl.Team " & _
                " From ( " & strView & " ) tbl  " & _
                " Inner Join Comment c on c.pRowID = tbl._h_CommentID " & _
                " Inner Join UserMaster um on um.pUserID = c.recUser " & _
                " Where 1=1 "
        End If

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1           ' 1 - Modification Date
                strSql &= " And c.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                   " And DateAdd(d, -1, c.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Comments Status -------------------------------------
        If Val(arrParamString(25)) > 0 Then
            strSql &= " And c.pRowID " & IIf(Val(arrParamString(25)) = 1, "", "not") & " in " & _
                "       (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "               Where cl1.CommentHdrID = c.pRowID " & _
                "                    And cl1.recUser = '" & UserID & "') "
        End If
        ' -- End - Comments Status -------------------------------

        ' -- Comments Validity -----------------------------------
        If Val(arrParamString(27)) > 0 Then ' 0 - All; 1 - Past Week; 2 - Past Fornight; 3 - Past 1 Month; 4 - Past 3 Months; 5 - Past 6 Months
            If Val(arrParamString(27)) = 1 Then
                strValue = "DateAdd(wk, -1, getdate())"
            ElseIf Val(arrParamString(27)) = 2 Then
                strValue = "DateAdd(wk, -2, getdate())"
            ElseIf Val(arrParamString(27)) = 3 Then
                strValue = "DateAdd(mm, -1, getdate())"
            ElseIf Val(arrParamString(27)) = 4 Then
                strValue = "DateAdd(mm, -3, getdate())"
            ElseIf Val(arrParamString(27)) = 5 Then
                strValue = "DateAdd(mm, -6, getdate())"
            Else
            End If
            strSql &= " And c.recDt >= " & strValue & " "
        End If
        ' -- End - Comments Status -------------------------------

        ' -- Visibility ------------------------------------------
        If Val(arrParamString(28)) > 0 Then
            strSql &= " And c.Visibility = " & IIf(Val(arrParamString(28)) = 2, 0, 1) & " "
        End If
        ' -- End - Visibility ------------------------------------

        ' -- Free Search  ----------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strSql &= " And ( c.Description like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or um.UserName like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Customer_Information like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Vendor_Information like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Item_Description like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Ref_No like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Ref_Date like '%" & Trim(arrParamString(46)) & "%' " & _
                " Or tbl.Team like '%" & Trim(arrParamString(46)) & "%' ) "
        End If
        ' -- End - Free Search -----------------------------------

        ' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("c.ContextType", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("c.recUser", Trim(arrParamString(82)))
        ' -- End - Selection Critera -----------------------------

        If Not Summary Then
            strSql &= " Order By c.recDt "
        End If
        Return strSql
    End Function

    Private Sub FormatPMTrackerActivity(ByRef dsTemp As DataSet)
        Dim strQry, strContextID, strResult As String
        Dim intLoop As Integer
        Dim dr(), drActivity() As DataRow
        Dim dsPMTrackerDtl As DataSet

        strQry = " Select PTAct.HdrID as RowId, PTAct.pRowID, ISNULL(PTAct.GroupActivityID,'') As GroupActivityID, " & _
               " ISNULL(GrpActMst.GroupActivity,'') As GroupActivity, " & _
               " PTAct.ActivityDesc, PTAct.ActivityType, " & _
               " ISNULL(venAct.pRowID,'') As venActRowID, " & _
               " ISNULL(venAct.ActivityID,'') As ActivityID, " & _
               " ISNULL(Asso.DisplayName,'') As VendorName, " & _
               " Lvl1StartDate = Case ISNULL(venAct.pRowID,'') " & _
               "   When '' Then PTAct.StartDate " & _
               "   Else (Select Min(StartDate) As StartDt " & _
               "           From ProjectTrackerVendorActivity " & _
               "           Where HdrID = PTAct.HdrID " & _
               "           And ActivityID = PTAct.pRowID " & _
               "           And IsSelect = 1) " & _
               "   End, " & _
               " Lvl1EndDate = Case ISNULL(venAct.pRowID,'') " & _
               "   When '' Then PTAct.EndDate " & _
               "   Else (Select Max(EndDate) As StartDt " & _
               "           From ProjectTrackerVendorActivity " & _
               "           Where HdrID = PTAct.HdrID " & _
               "           And ActivityID = PTAct.pRowID " & _
               "           And IsSelect = 1) " & _
               "   End, " & _
               " Lvl1CompletionDate = Case ISNULL(venAct.pRowID,'') " & _
               "   When '' Then PTAct.CompletionDate " & _
               "   Else Case (Select Count(*) As RCount " & _
               "               From ProjectTrackerVendorActivity " & _
               "               Where HdrID = PTAct.HdrID And ActivityID = PTAct.pRowID " & _
               "               And IsSelect = 1 And CompletionDate is null) " & _
               "       When 0 Then (Select Max(CompletionDate) As CompletionDate " & _
               "                       From ProjectTrackerVendorActivity " & _
               "                       Where HdrID = PTAct.HdrID " & _
               "                       And ActivityID = PTAct.pRowID " & _
               "                       And IsSelect = 1) " & _
               "       Else Null " & _
               "       End " & _
               "   End, " & _
               " venAct.StartDate As Lvl2StartDate, venAct.EndDate As Lvl2EndDate, " & _
               " venAct.CompletionDate As Lvl2CompletionDate " & _
               " From ProjectTrackerActivity PTAct " & _
               " Left Join ProjectTrackerGroupActivityMst GrpActMst " & _
               "           On GrpActMst.pRowID = PTAct.GroupActivityID " & _
               "           And GrpActMst.HdrID = PTAct.HdrID " & _
               " Left Join ProjectTrackerVendorActivity venAct " & _
               "           On venAct.ActivityID = PTAct.pRowID " & _
               "           And venAct.IsSelect = 1 " & _
               " Left Join ProjectTrackerVendor ven On ven.pRowID = venAct.VendorRowID " & _
               " Left Join AssoHeader Asso On Asso.pRowID = ven.VendorID " & _
               " Order by GrpActMst.SeqNo, /*ActivityID, Lvl2StartDate, venActRowID*/ " & _
               " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.StartDate Else (Select Min(StartDate) As StartDt            From ProjectTrackerVendorActivity            Where HdrID = PTAct.HdrID            And ActivityID = PTAct.pRowID            And IsSelect = 1) End,  " & _
               " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.EndDate Else (Select Max(EndDate) As StartDt            From ProjectTrackerVendorActivity            Where HdrID = PTAct.HdrID            And ActivityID = PTAct.pRowID            And IsSelect = 1) End, " & _
               " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.CompletionDate Else Case (Select Count(*) As RCount                From ProjectTrackerVendorActivity                Where HdrID = PTAct.HdrID And ActivityID = PTAct.pRowID                And IsSelect = 1 And CompletionDate is null)        When 0 Then (Select Max(CompletionDate) As CompletionDate                        From ProjectTrackerVendorActivity                        Where HdrID = PTAct.HdrID                        And ActivityID = PTAct.pRowID                        And IsSelect = 1)        Else Null        End End, " & _
               " Lvl2StartDate, Lvl2EndDate, Lvl2CompletionDate "

        dsPMTrackerDtl = CommonFxn.GetData(strQry)

        dr = dsTemp.Tables(0).Select("_h_ContextType = '91'")
        If dr.Length > 0 Then
            For intLoop = 0 To dr.Length - 1
                strContextID = dr(intLoop).Item("_h_ContextID")

                drActivity = dsPMTrackerDtl.Tables(0).Select("RowId = '" & strContextID & "'")

                If drActivity.Length > 0 Then
                    strResult = MakeActivityString(drActivity)
                End If

                dr(intLoop).Item("Item_Description") = strResult
            Next
        End If
    End Sub

    Private Function MakeActivityString(ByVal drActivity() As DataRow) As String
        Dim intLoop As Integer
        Dim strGroupActID, strActID, strAnchor, strValue, strText As String

        strGroupActID = "" : strActID = "" : strAnchor = "" : strValue = "" : strText = ""

        For intLoop = 0 To drActivity.Length - 1
            ' -- Group Activity -----------------------------
            If Trim(drActivity(intLoop).Item("GroupActivity")) <> "" Then
                If strGroupActID <> Trim(drActivity(intLoop).Item("GroupActivityID")) Then
                    strText &= " <br><b>Group Activity:</b> " & drActivity(intLoop).Item("GroupActivity")
                End If
            End If
            ' -----------------------------------------------
            strGroupActID = Trim(drActivity(intLoop).Item("GroupActivityID"))

            ' -- Activity -----------------------------------
            If strGroupActID = Trim(drActivity(intLoop).Item("GroupActivityID")) Then
                If strActID <> Trim(drActivity(intLoop).Item("pRowID")) Then
                    strText &= " <b>Activity:</b> " & drActivity(intLoop).Item("ActivityDesc")
                End If
            End If
            ' -----------------------------------------------
            strActID = Trim(drActivity(intLoop).Item("pRowID"))

            ' --Vendors--------------------------------------
            If drActivity(intLoop).Item("ActivityID") = Trim(drActivity(intLoop).Item("pRowID")) Then
                If Not drActivity(intLoop).Item("VendorName") = "" Then
                    strText &= " <b>Vendor:</b> " & drActivity(intLoop).Item("VendorName")
                End If
            End If
            ' -----------------------------------------------
        Next
        Return strText
    End Function
#End Region

#Region " Exceptions Reporting "

#Region " Build Exceptions Query - Called from My Home -> Alerts"
    Public Function BuildExceptionsQuery(Optional ByVal sAlertType As String = "") As String
        Dim strQry As String
        Dim intAlertLevel As Int16
        strQry = ""

        ' --- Build PO Query ------------------------------------------------
        If Trim(sAlertType) = "" Or Trim(sAlertType) = "045" Then
            intAlertLevel = CommonFxn.User.UserPreferences.Item("AlertLevel")
            If intAlertLevel > 2 Then intAlertLevel = 0
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsQuery(9, intAlertLevel)
        End If
        ' -------------------------------------------------------------------

        ' --- Build SR Query ------------------------------------------------
        If Trim(sAlertType) = "" Or Trim(sAlertType) = "047" Then
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsQuery()
        End If
        ' -------------------------------------------------------------------

        ' --- Build Task to-do Query ----------------------------------------
        If Trim(sAlertType) = "" Or Trim(sAlertType) = "048" Then
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildTaskToDoExceptionsQuery()
        End If
        ' -------------------------------------------------------------------

        ' --- Build PO Query ------------------------------------------------
        If Trim(sAlertType) = "1" Or Trim(sAlertType) = "049" Then
            intAlertLevel = CommonFxn.User.UserPreferences.Item("AlertLevel")
            If intAlertLevel > 2 Then intAlertLevel = 0
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildMRPExceptionsQuery(9, intAlertLevel)
        End If
        ' -------------------------------------------------------------------
        
        ' -------------------------------------------------------------------
        Return strQry
    End Function
    Public Function BuildSysExceptionsQuery(Optional ByVal sAlertType As String = "") As String
        Dim strQry As String
        Dim intAlertLevel As Int16
        strQry = ""

        ' --- Build Stock-FG ------------------------------------------------
        If Trim(sAlertType) = "1" Or Trim(sAlertType) = "050" Then
            intAlertLevel = CommonFxn.User.UserPreferences.Item("AlertLevel")
            If intAlertLevel > 2 Then intAlertLevel = 0
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildFGStockExceptionsQuery(9, intAlertLevel)
        End If
        ' -------------------------------------------------------------------
        ' --- Build Stock-RM ------------------------------------------------
        If Trim(sAlertType) = "1" Or Trim(sAlertType) = "051" Then
            intAlertLevel = CommonFxn.User.UserPreferences.Item("AlertLevel")
            If intAlertLevel > 2 Then intAlertLevel = 0
            strQry &= IIf(Trim(strQry) = "", "", " UNION ALL") & BuildRMStockExceptionsQuery(9, intAlertLevel)
        End If
        ' -------------------------------------------------------------------

        ' --- Build Enquiry Alert Query -------------------------------------
        If CommonFxn.GetOption("301026000") Then    'Enquiry
            If Trim(sAlertType) = "1" Or Trim(sAlertType) = "052" Then
                intAlertLevel = CommonFxn.User.UserPreferences.Item("AlertLevel")
                If intAlertLevel > 2 Then intAlertLevel = 0
                arrParamString(24) = 3  'Set Period as Next Follow up date (required for alerts)
                strQry &= IIf(Trim(strQry) = "", "", " UNION ALL") & BuildEnquiryExceptionsQuery(9, intAlertLevel)
            End If
        End If
        ' -------------------------------------------------------------------
        Return strQry
    End Function
#End Region
#End Region

#Region " Get Users In Team "
    Private Function GetUsersInTeam(ByVal strUser77ID As String) As String
        GetUsersInTeam = " Select tbl.UserID From ( " & _
            " Select td.UserID from TeamHdr th " & _
            " Inner join TeamDtl td on td.TeamHdrID = th.pRowID " & _
            " Inner join SubTeamDtl sd on sd.SubTeamHdrID = td.SubTeamID " & _
            " Where th.CoUserID = '" & strUser77ID & "' " & _
            " UNION " & _
            " Select d2.UserID From SubTeamDtl d1 " & _
            " Inner join SubTeamHeader h on h.pRowID = d1.SubTeamHdrID " & _
            " Inner join SubTeamDetail d2 on d2.SubTeamHdrID = h.pRowID " & _
            " Where d1.UserID = '" & strUser77ID & "' " & _
            " ) tbl Group by tbl.UserID "
    End Function
#End Region

#Region "RepID=EMAILLOG Generate - EMailLogFile"
    '10 June 2015 By Deepak
    Public Function EMailLogFile() As DataTable
        Dim strSql, strValue As String
        strSql = "Select " & _
            "L.pRowID,L.ModuleType,L.ModuleDesc, " & _
            "(Case When Isnull(EU.DisplayName,'')<>'' Then Isnull(EU.DisplayName,'') When Isnull(EAHDRID.DisplayName,'')<>'' Then Isnull(EAHDRID.DisplayName,'') " & _
            "When Isnull(EAADDRESS.DisplayName,'')<>'' Then Isnull(EAADDRESS.DisplayName,'') When Isnull(EACONTACT.DisplayName,'')<>'' Then Isnull(EACONTACT.DisplayName,'') Else '' End) As UserType, " & _
            "Isnull(L.EMailID,'') As EMailID,Isnull(L.Subject,'') Subject,Isnull(L.Body,'') Body, " & _
            "(Case When Isnull(L.IsAttachment,0)>0 Then 'Yes' Else 'No' End) As Attachment,Isnull(L.AttachmentType,'') As AttachmentType,L.SentDt, " & _
            "LTRIM(RIGHT(CONVERT(VARCHAR(20), L.SentDt, 100), 7)) As SentTime,Isnull(UM.USerName,'') AS SenderUser,L.SenderID, " & _
            "(Case When L.Status>0 Then 'Sent Successfully' Else 'Sent Falied' End) MailStatus " & _
            "From EMailSendingLog L " & _
            "Inner Join UserMaster UM on UM.pUserID=L.SentUserID " & _
            "Left Join EmailAddressBook EU on EU.EmailType<100 And EU.EmailTypeID=Isnull(L.UserMasterID,'') " & _
            "Left Join EmailAddressBook EAHDRID on EAHDRID.EmailType>100 ANd EAHDRID.EmailType<200 And EAHDRID.EmailTypeID=Isnull(L.AssoHdrID,'') " & _
            "Left Join EmailAddressBook EAADDRESS on EAADDRESS.EmailType>200 ANd EAADDRESS.EmailType<300 And EAADDRESS.EmailTypeID=Isnull(L.AssoAddressID,'') " & _
            "Left Join EmailAddressBook EACONTACT on EACONTACT.EmailType>300 ANd EACONTACT.EmailType<400 And EACONTACT.EmailTypeID=Isnull(L.AssoContactID,'') " & _
            "Where 1=1 "
        ' -- End - Selection Criteria ----------------------------


        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1          ' 1 - EMail Date
                strValue = "SentDt"
                strSql &= " And L." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, L." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End Select


        ' -- EMail Status ----------------------------------------------
        If Val(arrParamString(25)) > 0 Then strSql &= " And L.Status = " & IIf(Val(arrParamString(25)) = 1, 1, 0) & " "


        ' -- EMail Validity -----------------------------------
        If Val(arrParamString(26)) > 0 Then ' 0 - All; 1 - Past Week; 2 - Past Fornight; 3 - Past 1 Month; 4 - Past 3 Months; 5 - Past 6 Months
            If Val(arrParamString(26)) = 1 Then
                strValue = "DateAdd(wk, -1, getdate())"
            ElseIf Val(arrParamString(26)) = 2 Then
                strValue = "DateAdd(wk, -2, getdate())"
            ElseIf Val(arrParamString(26)) = 3 Then
                strValue = "DateAdd(mm, -1, getdate())"
            ElseIf Val(arrParamString(26)) = 4 Then
                strValue = "DateAdd(mm, -3, getdate())"
            ElseIf Val(arrParamString(26)) = 5 Then
                strValue = "DateAdd(mm, -6, getdate())"
            Else
            End If
            strSql &= " And L.SentDt >= " & strValue & " "
        End If


        ' -- Free Search  ----------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSql &= " And ( L.ModuleDesc like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or UM.UserName like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(EU.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(EAHDRID.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(EAADDRESS.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(EACONTACT.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' ) "
        End If
        ' -- End - Free Search -----------------------------------


        ' == End - Advance Search ====================================================================

        ' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("L.ModuleType", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("L.AssoHdrID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("L.UserMasterID", Trim(arrParamString(85)))
        strSql &= FrontObject.GetMultiSelectionHelp("L.AssoAddressID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("L.AssoContactID", Trim(arrParamString(84)))
        ' -- End - Selection Critera -----------------------------
        strSql &= " Order By L.pRowID "
        ds = CommonFxn.GetData(strSql)
        Return ds.Tables(0)

    End Function
#End Region

#Region "RepID=OFFLINELOG Generate - Offline Access History"
    Public Function OFFLINELOG() As DataTable
        Dim strSql, sSelect, sJoin, strValue As String
        strSql = "Select Row_Number() over (Order By ID desc) As SNo," & _
            "UM.pUserID,IsNull(UM.UserName,'') As UserName,Isnull(UM.OffLineInspectionStaticIP,'') As StaticIP,Isnull(UM.OffLineInspectionMACID,'') As MACID,Isnull(UM.OffLineInspectionHDDSNo,'') As HDDSNo,  " & _
            "(Case When UM.IsOffLineInspection=2 Then 'Offline/Online' When UM.IsOffLineInspection=1 Then 'Offline' Else 'Online' End) AS Permission, " & _
            "(Case When O.DataFlag='S' Then 'Sent Data To BuyerEase' Else 'Get Data From BuyerEase' End) AS DataStatus, " & _
            "O.TranxDate,LTRIM(RIGHT(CONVERT(VARCHAR(20), O.TranxDate, 100), 7)) As SentTime, " & _
            "(Case When O.Status=0 Then 'Synchronization Failed' Else 'Synchronization Success' End) As Status,IsNull(O.Msg,'') As Remarks " & _
            "From [OffLineAccessHistory] O " & _
            "Inner Join UserMaster UM on UM.pUserID=O.UserID " & _
            "Where 1=1 "
        ' -- End - Selection Criteria ----------------------------


        '' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1          ' 1 - Synchronization Date
                strValue = "TranxDate"
                strSql &= " And O." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, O." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End Select


        '' -- Synchronization Status ----------------------------------------------
        If Val(arrParamString(25)) > 0 Then strSql &= " And O.Status = " & Val(arrParamString(25)) & " "

        '' -- Synchronization Log Type ----------------------------------------------
        If Trim(arrParamString(26)) = "S" Or Trim(arrParamString(26)) = "G" Then strSql &= " And O.DataFlag = '" & Trim(arrParamString(26)) & "' "



        ' -- EMail Validity -----------------------------------
        If Val(arrParamString(27)) > 0 Then ' 0 - All; 1 - Past Week; 2 - Past Fornight; 3 - Past 1 Month; 4 - Past 3 Months; 5 - Past 6 Months
            If Val(arrParamString(27)) = 1 Then
                strValue = "DateAdd(wk, -1, getdate())"
            ElseIf Val(arrParamString(27)) = 2 Then
                strValue = "DateAdd(wk, -2, getdate())"
            ElseIf Val(arrParamString(27)) = 3 Then
                strValue = "DateAdd(mm, -1, getdate())"
            ElseIf Val(arrParamString(27)) = 4 Then
                strValue = "DateAdd(mm, -3, getdate())"
            ElseIf Val(arrParamString(27)) = 5 Then
                strValue = "DateAdd(mm, -6, getdate())"
            Else
            End If
            strSql &= " And O.TranxDate >= " & strValue & " "
        End If


        '' -- Free Search  ----------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSql &= " And ( O.Msg like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or UM.UserName like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(UM.OffLineInspectionMACID,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(UM.OffLineInspectionStaticIP,'') like '%" & Trim(arrParamString(47)) & "%' ) "
        End If
        '' -- End - Free Search -----------------------------------


        '' == End - Advance Search ====================================================================

        '' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("UM.pUserID", Trim(arrParamString(81)))
        '' -- End - Selection Critera -----------------------------

        ds = CommonFxn.GetData(strSql)
        Return ds.Tables(0)

    End Function
#End Region

#Region "RepID=COSTSHEET Generate - COSTSHEET"
    '01 July 2015 By VInay
    Public Function LoadCostSheet() As DataTable
        Dim strSql As String
        Dim dt As DataTable
        strSql = "With Finance as( " & _
          " Select Comp.DisplayName,Fin.pRowID,FinYearID,YearName,Month,Months,NetSale,G_Profit,G_Prifit_Per,CmpExp,Agent1,Agent2,Agent3,Agent4,Agent5,( Fin.G_Profit-Fin.CmpExp-Fin.Agent1-Fin.Agent2-Fin.Agent3-Fin.Agent4-Fin.Agent5) as NetProfit," & _
          " (case when Fin.NetSale>0 then  (( Fin.G_Profit-Fin.CmpExp-Fin.Agent1-Fin.Agent2-Fin.Agent3-Fin.Agent4-Fin.Agent5)/Fin.NetSale)*100 else 0 end) as NetProfitPer " & _
          " from MonthWiseFin Fin Inner JOin AssoHeader Comp on Comp.pRowId=Fin.pRowID and Comp.AssociateTypeID='91') Select DisplayName,pRowID,FinYearID,YearName,Month,NetSale,G_Profit,G_Prifit_Per,CmpExp,Agent1,Agent2,Agent3,Agent4,Agent5," & _
          " NetProfit,NetProfitPer from Finance tbl  where 1=1"
            ' -- End - Selection Criteria ----------------------------

        If Trim(arrParamString(23)) <> "" Then strSql &= " and tbl.pRowID='" & Trim(arrParamString(23)) & "'"
        strSql &= " and tbl.FinYearID='" & Trim(arrParamString(24)) & "'"



        '    ' -- End - Selection Critera -----------------------------
        strSql &= "  order by FinYearId ,convert(int,Months),DisplayName "
        ds = CommonFxn.GetData(strSql)
        If ds Is Nothing Then
            Return ds.Tables(0)
        Else
            dt = ds.Tables(0)
            dt.Columns.Add("Balance", GetType(Double))
            dt.Columns.Add("Cost", GetType(String))
            Try
                For i = 0 To dt.Rows.Count - 1
                    If i = 0 Then
                        dt.Rows(i).Item("Balance") = CDbl(dt.Rows(i).Item("NetProfit"))
                    Else
                        dt.Rows(i).Item("Balance") = CDbl(dt.Rows(i).Item("NetProfit")) + CDbl(dt.Rows(i - 1).Item("Balance"))
                    End If

                Next
                If dt.Rows.Count > 0 Then
                    Dim dr As DataRow = dt.NewRow()
                    dr.Item("DisplayName") = ""
                    dr.Item("YearName") = ""
                    dr.Item("Month") = "TOTAL"
                    dr.Item("NetSale") = dt.Compute("Sum(NetSale)", "")
                    dr.Item("G_Profit") = dt.Compute("Sum(G_Profit)", "")
                    dr.Item("G_Prifit_Per") = dt.Compute("Avg(G_Prifit_Per)", "")
                    dr.Item("CmpExp") = dt.Compute("Sum(CmpExp)", "")
                    dr.Item("Agent1") = dt.Compute("Sum(Agent1)", "")
                    dr.Item("Agent2") = dt.Compute("Sum(Agent2)", "")
                    dr.Item("Agent3") = dt.Compute("Sum(Agent3)", "")
                    dr.Item("Agent4") = dt.Compute("Sum(Agent4)", "")
                    dr.Item("Agent5") = dt.Compute("Sum(Agent5)", "")
                    dr.Item("NetProfit") = dt.Compute("Sum(NetProfit)", "")
                    dr.Item("NetProfitPer") = dt.Compute("Avg(NetProfitPer)", "")
                    dr.Item("Balance") = dt.Rows(dt.Rows.Count - 1).Item("Balance")
                    dt.Rows.Add(dr)
                End If


            Catch ex As Exception

            End Try
            Return dt
        End If
         
        'Return ds.Tables(0)

    End Function
#End Region

#Region "RepID=VPO_PDTL Generate - Payment Details Listing Against VPO"
    '23 July 2015 By Deepak
    Public Function VPO_PaymentDtl_Listing() As DataTable
        Dim strSql, strValue As String
        strSql = "Select " & _
            "Row_Number() over (Order By PD.pRowID desc) As SNo,PD.pRowID,Isnull(PD.PaymentNo,'') As PaymentNo,PD.OrderType,ISNULL(Co.DisplayName,'') As CompanyDS,PD.CompanyID,PD.VendorID,ISNULL(Ven.DisplayName,'') As VendorDS, " & _
            "PD.CurrencyID,Isnull((Curr.MainDescr + Case Curr.Abbrv When '' Then '' Else ' ('+ Curr.Abbrv +')' End),'') As CurrencyDS,PD.PaymentDate,PD.TotalAmt,PD.Status,PD.recAddUser,PD.recAdddt,PD.recDt,IsNull(UM.UserName,'') As UserName,IsNull(UM_M.UserName,'') As UserName_M, " & _
            "PD.PaymentMode,Isnull(PMode.MainDescr,'') AS PaymentModeDS,Isnull(PD.RefNo,'') RefNo,Isnull(PD.BankName,'') BankName,PD.TranDate, " & _
            "(Case When PD.OrderType='01' Then 'Supplier Purchase Order' When PD.OrderType='11' Then 'Process Order' When PD.OrderType='31' Then 'Job Work Order' When PD.OrderType='36' Then 'Internal Work Order' When PD.OrderType='41' Then 'Vendor PO' Else 'General' End) As OrderDS, " & _
            "(Case When PD.Status='18' Then 'Hold' When PD.Status='50' Then 'Cancelled' When PD.Status='65' Then 'Closed' When PD.Status='70' Then 'Approved' Else 'In Process' End) As StatusDS, " & _
            "Isnull(VIV.InvoiceNo,'') As InvoiceNo,Isnull(VIV.TempInvoiceNo,'') As TempInvoiceNo,VIV.InvoiceDate,Isnull(VIV.TotalValue,0) As InvoiceAmt, " & _
            "Isnull(PDR.CurrConv,0) As CurrConv,Isnull(PDR.ActualpaidAmt,0) As ActualPaidAmt " & _
            "from PaymentDetailRcptDtl PDR " & _
            "Inner Join PaymentDetails PD On PD.pRowID=PDR.PaymentDetailID " & _
            "Inner Join VPOInvoice_View VIV on VIV.pRowID=PDR.VPOInvoiceHdrID " & _
            "Left JOIN AssoHeader Ven On Ven.pRowID = PD.VendorID " & _
            "Left JOIN AssoHeader co on co.pRowID = PD.CompanyID " & _
            "Left JOIN GenMst PMode on PMode.pGenRowID = PD.PaymentMode And PMode.GenID = '110' " & _
            "Left JOIN GenMst Curr on Curr.pGenRowID = PD.CurrencyID And Curr.GenID = '180' " & _
            "Left Join UserMaster UM on UM.pUserID=PD.recAddUser " & _
            "Left Join UserMaster UM_M on UM_M.pUserID=PD.recUser " & _
            "Where 1=1 "
        ' -- End - Selection Criteria ----------------------------


        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 98, 99          ' 1 - Period Date
                strValue = IIf(Val(arrParamString(24)) = 99, "recAdddt", IIf(Val(arrParamString(24)) = 98, "recDt", "PaymentDate"))
                strSql &= " And PD." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PD." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End Select


        '' -- Status ----------------------------------------------
        If Val(arrParamString(25)) > 0 Then strSql &= " And PD.Status = " & IIf(Trim(arrParamString(25)) = 1, 0, Val(arrParamString(25))) & " "


        '' -- Order Type ----------------------------------------------
        If Val(arrParamString(26)) > 0 Then strSql &= " And PD.OrderType = " & Trim(arrParamString(26)) & " "


        ' -- Free Search  ----------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSql &= " And ( PD.pRowID like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(PD.PaymentNo,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or ISNULL(Co.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or ISNULL(Ven.DisplayName,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(PMode.MainDescr,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(PD.RefNo,'') like '%" & Trim(arrParamString(47)) & "%' " & _
                " Or Isnull(PD.BankName,'') like '%" & Trim(arrParamString(47)) & "%' ) "
        End If
        ' -- End - Free Search -----------------------------------


        '' == End - Advance Search ====================================================================

        '' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("PD.PaymentMode", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("PD.CurrencyID", Trim(arrParamString(84)))
        '' -- End - Selection Critera -----------------------------
        'strSql &= " Order By PD.pRowID "
        ds = CommonFxn.GetData(strSql)
        Return ds.Tables(0)

    End Function
#End Region

#Region "RepID=ARTICLE40L,ARTICLE39L Generate - Article Issue/Receive Listing"
    '09 Oct 2015 By Deepak
    Public Function Article39_Listing() As DataTable
        Dim strSql, strValue As String
        strSql = "Select ROW_NUMBER() OVER(Order By AIH.pRowID Desc)  AS SNo, " & _
            "AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID, " & _
            "AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,AIH.ArticleDate,AIH.Purpose,AIH.IsReturnable,AIH.Status, " & _
            "Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason,(Case When AIH.IsReturnable>0 Then 'Yes' Else 'No' End) As ReturnableDS, " & _
            "(Case When AIH.Purpose='D' Then 'Development' Else 'General' End) As PurposeDS, " & _
            "(Case When AIH.AssoType='02' Then 'Vendor' Else 'Customer' End) As AssoTypeDS, " & _
            "(Case When AIH.Status='70' Then 'Approved' When AIH.Status='65' Then 'Closed' When AIH.Status='50' Then 'Cancel' When AIH.Status='20' Then 'Ready' When AIH.Status='18' Then 'Hold' Else 'In-Process' End) As StatusDS, " & _
            "Isnull(AIH.Remarks,'') As Remarks,AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS, " & _
            "Isnull(AssoContact.DisplayName,'') As AssoContactDS,Isnull(Co.DisplayName,'') As CompanyDS,ISNULL(Addum.UserName,'') As recAddUserName, " & _
            "ISNULL(um.UserName,'') As recUserName,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty, " & _
            "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code,Itm.IntroCode As Item_Ref_No,ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeGroupDS, " & _
            "LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description,dbo.RemoveZero(Isnull(SRH.pRowiD,''),3) As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS,AID.SampleRqstHdrID " & _
            "from ArticleIssueHdr AIH  " & _
            "Left Join ArticleIssueDtl AID on AID.ArticleIssueHdrID=AIH.pRowID " & _
            "Left Join UserMaster um On um.pUserID = AIH.recUser  " & _
            "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
            "Left JOIN AssoHeader Co On Co.pRowID = AIH.CompanyID " & _
            "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
            "Left JOIN AssoContact Assocontact On Assocontact.pRowID = Isnull(AIH.AssoContactID,'') " & _
            "Left Join ItemMst Itm on Itm.pRowID=AID.ItemID " & _
            "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035' " & _
            "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID " & _
            "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' " & _
            "LEFT JOIN GenSizeGroupMst On GenSizeGroupMst.pRowID = AID.SizeID " & _
            "Where AIH.recEnable=1  "
        ' -- End - Selection Criteria ----------------------------


        If Trim(arrParamString(23)) <> "" Then strSql &= " And AIH.CompanyID = '" & Trim(arrParamString(23)) & "' "

        'Period Start
        If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
            Select Case Val(arrParamString(24))
                Case 1, 2, 99, 98
                    strValue = IIf(Val(arrParamString(24)) = 1, "AIH.ArticleDate", IIf(Val(arrParamString(24)) = 98, "AIH.recDt", "AIH.recAddDt"))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                       " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End Select
        End If
        'Period End


        'Status Start
        If Not arrParamString(25) Is Nothing Then
            Select Case Val(arrParamString(25))
                Case 1, 20, 18, 50, 65, 70, 80, 85
                    strValue = IIf(Val(arrParamString(25)) = 1, "00", arrParamString(25))
                    strSql &= " And AIH.Status='" & strValue & "' "
            End Select
        End If
        'Status End

        If Not arrParamString(26) Is Nothing Then
            Select Case Val(arrParamString(26))
                Case 1, 2
                    strValue = arrParamString(26)
                    strSql &= " And AIH.AssoType='" & strValue & "' "
            End Select
        End If

        If Not arrParamString(27) Is Nothing Then
            Select Case Trim(arrParamString(27))
                Case "G", "D"
                    strValue = Trim(arrParamString(27))
                    strSql &= " And AIH.Purpose='" & strValue & "' "
            End Select
        End If


        ' -- Free Search  ----------------------------------------
        'Allocation No Search
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And (AIH.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or AIH.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or AIH.IIVArticleNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or Isnull(Itm.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or LTRIM(RTRIM(Itm.ItemDescr)) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If
        'Allocation No Search
        ' -- End - Free Search -----------------------------------


        '' == End - Advance Search ====================================================================

        '' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(84)))
        '' -- End - Selection Critera -----------------------------

        ds = CommonFxn.GetData(strSql)
        Return ds.Tables(0)

    End Function
    Public Function Article40_Listing() As DataTable
        Dim strSql, strValue As String
        strSql = "Select ROW_NUMBER() OVER(Order By AIH.pRowID Desc)  AS SNo,Isnull(ISSUEHDR.IIVArticleNo,'') As IssueANo,ISSUEHDR.ArticleDate As IssueADate, " & _
            "AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID, " & _
            "AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,AIH.ArticleDate,AIH.Purpose,AIH.Status, " & _
            "Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason, " & _
            "(Case When AIH.Purpose='D' Then 'Development' Else 'General' End) As PurposeDS, " & _
            "(Case When AIH.AssoType='02' Then 'Vendor' Else 'Customer' End) As AssoTypeDS, " & _
            "(Case When AIH.Status='70' Then 'Approved' When AIH.Status='65' Then 'Closed' When AIH.Status='50' Then 'Cancel' When AIH.Status='20' Then 'Ready' When AIH.Status='18' Then 'Hold' Else 'In-Process' End) As StatusDS, " & _
            "Isnull(AIH.Remarks,'') As Remarks,AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS, " & _
            "Isnull(AssoContact.DisplayName,'') As AssoContactDS,Isnull(Co.DisplayName,'') As CompanyDS,ISNULL(Addum.UserName,'') As recAddUserName,  " & _
            "ISNULL(um.UserName,'') As recUserName,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty, " & _
            "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code,Itm.IntroCode As Item_Ref_No, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeGroupDS, " & _
            "LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description,dbo.RemoveZero(Isnull(SRH.pRowiD,''),3) As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS,AID.SampleRqstHdrID " & _
            "from ArticleReceiveHdr AIH " & _
            "Inner Join ArticleIssueHdr ISSUEHDR on ISSUEHDR.pRowID=AIH.ArticleIssueHdrID " & _
            "Left Join ArticleReceiveDtl AID on AID.ArticleReceiveHdrID=AIH.pRowID " & _
            "Left Join UserMaster um On um.pUserID = AIH.recUser  " & _
            "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
            "Left JOIN AssoHeader Co On Co.pRowID = AIH.CompanyID  " & _
            "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
            "Left JOIN AssoContact Assocontact On Assocontact.pRowID = Isnull(AIH.AssoContactID,'') " & _
            "Left Join ItemMst Itm on Itm.pRowID=AID.ItemID " & _
            "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035' " & _
            "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID " & _
            "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' " & _
            "LEFT JOIN GenSizeGroupMst On GenSizeGroupMst.pRowID = AID.SizeID " & _
            "Where AIH.recEnable=1  "
        ' -- End - Selection Criteria ----------------------------

        If Trim(arrParamString(23)) <> "" Then strSql &= " And AIH.CompanyID = '" & Trim(arrParamString(23)) & "' "

        'Period Start
        If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
            Select Case Val(arrParamString(24))
                Case 1, 2, 99, 98
                    strValue = IIf(Val(arrParamString(24)) = 1, "AIH.ArticleDate", IIf(Val(arrParamString(24)) = 98, "AIH.recDt", "AIH.recAddDt"))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                       " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End Select
        End If
        'Period End


        'Status Start
        If Not arrParamString(25) Is Nothing Then
            Select Case Val(arrParamString(25))
                Case 1, 20, 18, 50, 65, 70, 80, 85
                    strValue = IIf(Val(arrParamString(25)) = 1, "00", arrParamString(25))
                    strSql &= " And AIH.Status='" & strValue & "' "
            End Select
        End If
        'Status End

        If Not arrParamString(26) Is Nothing Then
            Select Case Val(arrParamString(26))
                Case 1, 2
                    strValue = arrParamString(26)
                    strSql &= " And AIH.AssoType='" & strValue & "' "
            End Select
        End If

        If Not arrParamString(27) Is Nothing Then
            Select Case Trim(arrParamString(27))
                Case "G", "D"
                    strValue = Trim(arrParamString(27))
                    strSql &= " And AIH.Purpose='" & strValue & "' "
            End Select
        End If


        ' -- Free Search  ----------------------------------------
        'Allocation No Search
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And (AIH.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or AIH.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or AIH.IIVArticleNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or Isnull(Itm.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or LTRIM(RTRIM(Itm.ItemDescr)) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If
        'Allocation No Search
        ' -- End - Free Search -----------------------------------


        '' == End - Advance Search ====================================================================

        '' -- Selection Critera -----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(84)))
        '' -- End - Selection Critera -----------------------------
        ds = CommonFxn.GetData(strSql)
        Return ds.Tables(0)

    End Function
#End Region

End Class
