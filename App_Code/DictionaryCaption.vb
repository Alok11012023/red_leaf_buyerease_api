Imports System.Collections.Generic

Public Class DictionaryCaption
    Private CommonFxn As CommonLayer.Common
    Public aDicCaption As Dictionary(Of String, ArrayList)

    Public Enum LanguageType
        None = -1
        English = 0
        BaseLanguage = 1
        SecondLanguage = 2
        BaseAndSecondLanguage = 3
    End Enum

    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
    End Sub

    Public Sub LoadDictionaryCaption(ByVal strModuleID As String, Optional ByVal blnMoreParamApplicable As Boolean = False)
        Dim aList As ArrayList
        Dim sQry As String
        Dim ds As DataSet
        Dim iLoop As Integer
        If Trim(strModuleID) = "" Then Exit Sub

        sQry = " SELECT v.*, Language3 = (CASE WHEN RTRIM(LTRIM(v.Language1)) <> RTRIM(LTRIM(v.Language2)) THEN v.Language1 + ' ' + v.Language2 ELSE v.Language1 END)" & _
            " FROM (" & _
            "       SELECT DISTINCT sd.MainID+'~'+sd.SubID AS KeyID, ISNULL(sd.SubDescr,'') As Language0, " & _
            "       Language1 = (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.SubDescr,'') END), " & _
            "       Language2 = (CASE WHEN ISNULL(uSL.SubDescr,'') <> '' THEN ISNULL(uSL.SubDescr,'') " & _
            "               ELSE (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.SubDescr,'') END) END) " & _
            "       FROM sysData35 sd " & _
            "       LEFT JOIN userDictionaryData35 uBL on uBl.GenID = sd.GenID And uBL.MainID = sd.MainID And uBL.SubID = sd.SubID " & _
            "          AND uBL.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("BaseLanguage")), Trim(CommonFxn.Company.Company.Item("BaseLanguage"))) & "' " & _
            "       LEFT JOIN userDictionaryData35 uSL on uSl.GenID = sd.GenID And uSl.MainID = sd.MainID And uSl.SubID = sd.SubID " & _
            "          AND uSl.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("SecondLanguage")), Trim(CommonFxn.Company.Company.Item("SecondLanguage"))) & "' " & _
            "       WHERE sd.GenID = '88' AND (sd.MainID in('00', '" & Trim(strModuleID) & "') OR sd.UseIN  Like ('%|" & Trim(strModuleID) & "|%')) "

        If blnMoreParamApplicable Then
            sQry &= "      UNION                  " & _
                    "   SELECT DISTINCT '61'+'~'+LTRIM(RTRIM(sd.GroupID))+'00' AS KeyID, ISNULL(sd.GroupDescr,'') As Language0, " & _
                    "   Language1 = (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.GroupDescr,'') END), " & _
                    "   Language2 = (CASE WHEN ISNULL(uSL.SubDescr,'') <> '' THEN ISNULL(uSL.SubDescr,'') " & _
                    "          ELSE (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.GroupDescr,'') END) END)" & _
                    "   FROM QRPOItemMoreParamHdr sd " & _
                    "   LEFT JOIN userDictionaryData35 uBL on uBl.GenID = '88' And uBL.MainID = '61' And uBL.SubID = LTRIM(RTRIM(sd.GroupID))+'00' " & _
                    "      AND uBL.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("BaseLanguage")), Trim(CommonFxn.Company.Company.Item("BaseLanguage"))) & "' " & _
                    "   LEFT JOIN userDictionaryData35 uSL on uSl.GenID = '88' And uSl.MainID = '61' And uSl.SubID = LTRIM(RTRIM(sd.GroupID))+'00' " & _
                    "      AND uSl.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("SecondLanguage")), Trim(CommonFxn.Company.Company.Item("SecondLanguage"))) & "' " & _
                    "   " & _
                    "          UNION                  " & _
                    "   SELECT '62'+'~'+ LTRIM(RTRIM(sd.GroupID))+LTRIM(RTRIM(sd.SubGroupID)) AS KeyID, ISNULL(sd.SubGroupDescr,'') As Language0, " & _
                    "   Language1 = (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.SubGroupDescr,'') END), " & _
                    "   Language2 = (CASE WHEN ISNULL(uSL.SubDescr,'') <> '' THEN ISNULL(uSL.SubDescr,'') " & _
                    "          ELSE (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.SubGroupDescr,'') END) END) " & _
                    "   FROM QRPOItemMoreParamHdr sd " & _
                    "   LEFT JOIN userDictionaryData35 uBL on uBl.GenID = '88' And uBL.MainID = '62' And uBL.SubID = LTRIM(RTRIM(sd.GroupID))+LTRIM(RTRIM(sd.SubGroupID)) " & _
                    "      AND uBL.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("BaseLanguage")), Trim(CommonFxn.Company.Company.Item("BaseLanguage"))) & "' " & _
                    "   LEFT JOIN userDictionaryData35 uSL on uSl.GenID = '88' And uSl.MainID = '62' And uSl.SubID = LTRIM(RTRIM(sd.GroupID))+LTRIM(RTRIM(sd.SubGroupID))" & _
                    "      AND uSl.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("SecondLanguage")), Trim(CommonFxn.Company.Company.Item("SecondLanguage"))) & "' " & _
                    "   WHERE ISNULL(sd.SubGroupDescr,'') <> '' " & _
                    "          UNION                  " & _
                    "   SELECT '63'+'~'+ LTRIM(RTRIM(SUBSTRING(pRowID, 6, 9))) AS KeyID, ISNULL(sd.ObjectDescr,'') As Language0, " & _
                    "   Language1 = (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.ObjectDescr,'') END), " & _
                    "   Language2 = (CASE WHEN ISNULL(uSL.SubDescr,'') <> '' THEN ISNULL(uSL.SubDescr,'') " & _
                    "          ELSE (CASE WHEN ISNULL(uBL.SubDescr,'') <> '' THEN ISNULL(uBL.SubDescr,'') ELSE ISNULL(sd.ObjectDescr,'') END) END) " & _
                    "   FROM QRPOItemMoreParamDtl sd " & _
                    "   LEFT JOIN userDictionaryData35 uBL on uBl.GenID = '88' And uBL.MainID = '63' And uBL.SubID = LTRIM(RTRIM(SUBSTRING(pRowID, 6, 9))) " & _
                    "      AND uBL.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("BaseLanguage")), Trim(CommonFxn.Company.Company.Item("BaseLanguage"))) & "' " & _
                    "   LEFT JOIN userDictionaryData35 uSL on uSl.GenID = '88' And uSl.MainID = '63' And uSl.SubID = LTRIM(RTRIM(SUBSTRING(pRowID, 6, 9))) " & _
                    "      AND uSl.LangID = '" & IIf(CommonFxn.User.LoggedIn, Trim(CommonFxn.User.UserPreferences.Item("SecondLanguage")), Trim(CommonFxn.Company.Company.Item("SecondLanguage"))) & "' "
          
        End If

        sQry &= " ) v " & _
            " ORDER BY v.KeyID "


        ds = CommonFxn.GetData(sQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Exit Sub
        aDicCaption = New Dictionary(Of String, ArrayList)
        For iLoop = 0 To ds.Tables(0).Rows.Count - 1
            aList = New ArrayList()
            aList.Add(Trim(ds.Tables(0).Rows(iLoop).Item("Language0")))
            aList.Add(Trim(ds.Tables(0).Rows(iLoop).Item("Language1")))
            aList.Add(Trim(ds.Tables(0).Rows(iLoop).Item("Language2")))
            aList.Add(Trim(ds.Tables(0).Rows(iLoop).Item("Language3")))
            aDicCaption.Add(Trim(ds.Tables(0).Rows(iLoop).Item("KeyID")), aList)
        Next
    End Sub

    Public Function GetDictionaryCaption(ByVal iLangType As LanguageType, ByVal sKeyID As String) As String
        Dim sRtnVal As String
        Dim aList As ArrayList
        If Trim(sKeyID) = "" OrElse IsNothing(aDicCaption) OrElse Not aDicCaption.ContainsKey(Trim(sKeyID)) Then Return ""
        aList = aDicCaption.Item(Trim(sKeyID))
        If IsNothing(aList) OrElse aList.Count < iLangType + 1 Then Return ""
        Try
            sRtnVal = Trim(aList.Item(iLangType))
        Catch ex As Exception
            sRtnVal = ""
        End Try

        Return sRtnVal
    End Function

    Public Function GetDictionaryCaptionJS(ByVal iLangType As LanguageType, ByVal sKeyID As String, Optional ByVal sSuffix As String = "") As String
        Dim sRtnVal As String
        Dim aList As ArrayList
        If Trim(sKeyID) = "" OrElse IsNothing(aDicCaption) OrElse Not aDicCaption.ContainsKey(Trim(sKeyID)) Then Return ""
        aList = aDicCaption.Item(Trim(sKeyID))
        If IsNothing(aList) OrElse aList.Count < iLangType + 1 Then Return ""
        Try
            sRtnVal = Trim(aList.Item(iLangType))
        Catch ex As Exception
            sRtnVal = ""
        End Try
        sRtnVal = " var sCap_" & Replace(Trim(sKeyID), "~", "_") & IIf(sSuffix <> "", "_" & sSuffix, "") & " = " & Chr(34) & FixJSText(sRtnVal) & Chr(34) & ";"
        Return sRtnVal
    End Function

    Public Function FixJSText(ByVal sVal As String) As String
        sVal = Replace(sVal, "\", "\\")
        sVal = Replace(sVal, "'", "\'")
        sVal = Replace(sVal, Chr(34), "\" & Chr(34))
        sVal = Replace(sVal, vbCrLf, "\n")
        Return sVal
    End Function
End Class
