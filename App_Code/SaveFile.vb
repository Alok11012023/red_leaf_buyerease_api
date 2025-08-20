Imports System
Imports System.Collections
Imports System.ComponentModel
Imports System.Data
Imports System.Drawing
Imports System.Web
Imports System.Web.SessionState
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Web.UI.HtmlControls

Imports System.Runtime.InteropServices
Imports System.Text
Imports Microsoft.VisualBasic

Public Class SaveFile
    Const LOGON32_LOGON_INTERACTIVE As Integer = 2
    Const LOGON32_LOGON_NETWORK As Integer = 3
    Const LOGON32_LOGON_BATCH As Integer = 4
    Const LOGON32_LOGON_SERVICE As Integer = 5
    Const LOGON32_LOGON_UNLOCK As Integer = 7
    Const LOGON32_LOGON_NETWORK_CLEARTEXT As Integer = 8
    Const LOGON32_LOGON_NEW_CREDENTIALS As Integer = 9
    Const LOGON32_PROVIDER_DEFAULT As Integer = 0
    Private Common As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    <DllImport("advapi32.dll", SetLastError:=True)> _
    Public Shared Function LogonUser(ByVal lpszUsername As String, ByVal lpszDomain As String, ByVal lpszPassword As String, ByVal dwLogonType As Integer, ByVal dwLogonProvider As Integer, ByRef phToken As IntPtr) As Integer
    End Function
    <DllImport("advapi32.dll", SetLastError:=True)> _
    Public Shared Function ImpersonateLoggedOnUser(ByVal hToken As IntPtr) As Integer
    End Function

    <DllImport("advapi32.dll", SetLastError:=True)> _
    Private Shared Function RevertToSelf() As Integer
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function CloseHandle(ByVal hObject As IntPtr) As Integer
    End Function
    Public Sub New(ByVal CommonObject As CommonLayer.Common, Optional ByVal OptionID As String = "")
        Common = CommonObject
        FrontObject = New BuyerEaseBH.FrontCommon(Common)
    End Sub
    Public Function SaveExcelFile(ByVal FileTosave As Object, ByVal UserName As String, ByVal password As String, ByVal domain As String, ByVal repName As String) As String
        SaveExcelFile = ""

        SaveExcelFile = SaveExcelFile & UserName & "| | " & password

        If UserName = "" And password = "" Then
            SaveFile(FileTosave, repName)
            Return SaveExcelFile & "    Success 1"
        End If
        Dim lnToken As IntPtr
        Dim TResult As Integer
        Try
            TResult = LogonUser(UserName, domain, password, LOGON32_LOGON_NETWORK, LOGON32_PROVIDER_DEFAULT, lnToken)
            SaveExcelFile = SaveExcelFile & TResult.ToString()
            If TResult > 0 Then
                ImpersonateLoggedOnUser(lnToken)
                SaveExcelFile = SaveExcelFile & " -- Impersonation success "
                SaveFile(FileTosave, repName)
                SaveExcelFile = SaveExcelFile & " -- File Saved "

                RevertToSelf()
                SaveExcelFile = SaveExcelFile & " -- Reverting "

                CloseHandle(lnToken)
                SaveExcelFile = SaveExcelFile & " -- Closing "

            End If
        Catch ex As Exception
            SaveExcelFile = SaveExcelFile & ex.Message.ToString()
        End Try


        ' HttpContext.Current.Response.WriteFile(Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Activity.log")

        Return SaveExcelFile & "    Success 2"
    End Function
    Public Sub SaveFile(ByVal FileTosave As Object, ByVal repName As String)
        Dim strExcelFilePath, strExcelFileName As String

        ' -- Generate File Path & Name -------------------------------------------
        strExcelFilePath = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        strExcelFileName = repName
        '' If Val(Common.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strExcelFileName &= "x"
        If Val(Common.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) < 1 Then
            FileTosave.SaveAs(strExcelFilePath & strExcelFileName)   ' Excel.XlFileFormat.xlExcel8()
        Else
            FileTosave.SaveAs(strExcelFilePath & strExcelFileName, 56)   ' Excel.XlFileFormat.xlExcel8()
        End If
    End Sub

    Public Function JustLogMein(ByVal UserName As String, ByVal password As String, ByVal domain As String) As IntPtr
        If UserName = "" And password = "" Then
            Return Nothing
        End If
        Dim lnToken As IntPtr
        Dim TResult As Integer
        Try
            TResult = LogonUser(UserName, domain, password, LOGON32_LOGON_NETWORK, LOGON32_PROVIDER_DEFAULT, lnToken)

            If TResult > 0 Then
                ImpersonateLoggedOnUser(lnToken)

                RevertToSelf()


                '' CloseHandle(lnToken)


            End If
        Catch ex As Exception

        End Try
        Return lnToken
    End Function

    Public Sub JustLogMeOut(ByVal Token As IntPtr)
        If Token = Nothing Then Return
        CloseHandle(Token)


    End Sub
End Class
