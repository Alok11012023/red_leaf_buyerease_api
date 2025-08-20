Imports Microsoft.VisualBasic

Public Class QRProductionStatus
    Private CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private dtQRProductionStatus As DataTable

    Dim strQRID As String
    Dim intMode, intOpenMode As Integer

    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal objDic As DictionaryCaption = Nothing)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
    End Sub

    Public Sub LoadQRProductionStatusDetails(ByVal iMode As Integer, ByVal sQRID As String, Optional ByVal bCheckPrint As Boolean = False)

        strQRID = sQRID
        intMode = iMode

        If Trim(strQRID) = "" Then Exit Sub
        If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~94") > 0 Then Exit Sub
        Dim dsQRPStatus As DataSet
        Dim strQry, strWhere As String

        ' ------------ Build Where ----------------------------------------
        strWhere = ""
        ' -----------------------------------------------------------------

        ' ------------ Load Saved Values ----------------------------------
        strQry = " SELECT ISNULL(QRPStatus.pRowID,'') As pRowID, " & _
            " QRPStatus.QRProdStatusID As QRPStatusID, ISNULL(gm.MainDescr,'') As Name, " & _
            " QRPStatus.Percentage, 0 As recDirty  " & _
            "  " & _
            " FROM GenMst gm " & _
            " INNER JOIN QRProductionStatus QRPStatus on QRPStatus.QRProdStatusID = gm.pGenRowID " & _
            " " & _
            " WHERE gm.GenId = '594' And QRPStatus.QRHdrID = '" & Trim(strQRID) & "' " & _
            " " & strWhere
        ' -----------------------------------------------------------------

        ' ------------ Load Balance Values --------------------------------
        If intMode > 0 Then
            strQry &= "     UNION           " & _
                " SELECT '' As pRowID, " & _
                " gm.pGenRowID As QRPStatusID, ISNULL(gm.MainDescr,'') As Name, " & _
                " NULL As Percentage, 0 As recDirty " & _
                " FROM GenMst gm " & _
                " WHERE gm.GenId = '594' AND gm.recEnable = 1 " & strWhere & _
                "   AND gm.pGenRowID NOT IN ( SELECT QRPStatus.QRProdStatusID FROM QRProductionStatus QRPStatus " & _
                "           WHERE QRPStatus.QRProdStatusID = gm.pGenRowID AND QRPStatus.QRHdrID = '" & Trim(strQRID) & "' " & _
                "          " & strWhere & " ) "

        End If
        ' -----------------------------------------------------------------
        strQry &= " ORDER BY QRPStatusID "

        dsQRPStatus = CommonFxn.GetData(strQry)
        If IsNothing(dsQRPStatus) OrElse dsQRPStatus.Tables.Count < 1 Then Exit Sub
        dtQRProductionStatus = dsQRPStatus.Tables(0)
    End Sub

    Public Function DisplayQRProductionStatusDetails() As String
        Dim sHTML, strAnchor As String
        Dim intLoop, iSr, iPosition As Integer

        If IsNothing(dtQRProductionStatus) OrElse dtQRProductionStatus.Rows.Count < 1 Then Return ""

        sHTML = "<input type='hidden' id='hdQRPStatus_SaveData' name='hdQRPStatus_SaveData' value = '' /> "
        sHTML &= "<table cellspacing='0' cellpadding='0' width='100%' border='0'>"

        intLoop = 0 : iPosition = -1 : iSr = 0
        While intLoop < dtQRProductionStatus.Rows.Count

            strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "594" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRProductionStatus.Rows(intLoop).Item("QRPStatusID") & Chr(34) & ");'>"

            sHTML &= "<tr height='20px'>" : iSr += 1
            sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"
            sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
            sHTML &= "" & strAnchor & " " & Trim(dtQRProductionStatus.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
            sHTML &= "<input type='hidden' id='hdQRPStatus_ID_" & intLoop & "' name='hdQRPStatus_ID_" & intLoop & "' value = '" & Trim(dtQRProductionStatus.Rows(intLoop).Item("pRowID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRPStatus_QRPStatusID_" & intLoop & "' name='hdQRPStatus_QRPStatusID_" & intLoop & "' value = '" & Trim(dtQRProductionStatus.Rows(intLoop).Item("QRPStatusID")) & "' /> "
            sHTML &= "<input type='hidden' id='hdQRPStatus_Name_" & intLoop & "' name='hdQRPStatus_Name_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRProductionStatus.Rows(intLoop).Item("Name"))) & "' /> "
            sHTML &= "</td>"

            '' Percentage
            sHTML &= "<td width = '80%' nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;"

            sHTML &= "<input type='text' id='txtQRPStatus_Percentage_" & intLoop & "' maxLength='3' onblur='javascript:checkInteger(this)' name='txtQRPStatus_Percentage_" & intLoop & "' " _
                & " " & IIf(intMode > 0, "", "readonly") & " " _
                & " value = '" & dtQRProductionStatus.Rows(intLoop).Item("Percentage") & "' style='text-align:right;' " _
                & " class='InputBorder questext2' style='width:5%;' />&nbsp;%"

            sHTML &= "</td>"
            sHTML &= "</tr>"

            intLoop += 1
        End While

        sHTML &= "</table>"
        Return sHTML
    End Function

    Public Function SaveQRProductionStatusDetails(ByVal strQRHdrID As String, ByVal sSaveString As String) As Boolean
        Dim strQry, strNewID, arr(), arrRow() As String
        Dim intType As Integer
        If Trim(strQRHdrID) = "" OrElse Trim(sSaveString) = "" Then Return True

        arr = Split(sSaveString, "|~!")
        If IsNothing(arr) Then Return True

        For intType = 0 To arr.Length - 1
            arrRow = Split(arr(intType), "!~|")
            If arrRow.Length < 4 Then ReDim Preserve arrRow(3)
            strNewID = Trim(arrRow(0))

            If Trim(strNewID) = "" OrElse Trim(strNewID).Length < 10 Then
                strNewID = FrontObject.RetrieveInfo("QRProductionStatus", "QRHdrID = '" & Trim(strQRHdrID) & "' AND QRProdStatusID='" & Trim(arrRow(1)) & "'", "pRowID")
            End If

            If Trim(strNewID) = "" Then
                strNewID = CommonFxn.GenerateNewID("QRProductionStatus")
                strQry = " INSERT INTO QRProductionStatus (pRowID, LocID, QRHdrID, QRProdStatusID, Percentage, recUser) " & _
                    " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRHdrID & "', " & _
                    " '" & Trim(arrRow(1)) & "', " & _
                    " " & IIf(Val(arrRow(2)) <= 0, "NULL", Val(arrRow(2))) & ",  " & _
                    " '" & CommonFxn.User.ID & "')"
            Else
                strQry = " UPDATE QRProductionStatus SET " & _
                    "   Percentage = " & IIf(Val(arrRow(2)) <= 0, "NULL", Val(arrRow(2))) & ",  " & _
                    "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                    " WHERE pRowID = '" & strNewID & "' And QRProdStatusID = '" & Trim(arrRow(1)) & "'  "
            End If
            If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next

        Return True
    End Function

    Public Function jsQRProductionStatusScript() As System.Text.StringBuilder
        Dim sScript As New System.Text.StringBuilder

        ' ------------ Save Values  ---------------------------------------
        sScript.Append("function QRPStatus_SaveData() {" & vbNewLine)
        sScript.Append("    var i, str = '',  strFldSep = '!~|';" & vbNewLine)

        If Not IsNothing(dtQRProductionStatus) AndAlso dtQRProductionStatus.Rows.Count > 0 Then
            sScript.Append("    for(i=0;i< " & dtQRProductionStatus.Rows.Count & "; i++) {" & vbNewLine)

            sScript.Append("        str += ((str == '') ? '' : '|~!')" & vbNewLine)
            sScript.Append("            + GetValueByID('hdQRPStatus_ID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + GetValueByID('hdQRPStatus_QRPStatusID_' + i)" & vbNewLine)
            sScript.Append("            + strFldSep + GetValueByID('txtQRPStatus_Percentage_' + i);" & vbNewLine)
            sScript.Append("    }   //for" & vbNewLine)
        End If
        sScript.Append("    SetValueByID('hdQRPStatus_SaveData', '', str);" & vbNewLine)
        sScript.Append("}" & vbNewLine)
        ' -----------------------------------------------------------------

        Return sScript

    End Function

End Class
