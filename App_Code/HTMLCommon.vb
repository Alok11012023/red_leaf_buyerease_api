Imports System.Collections.Generic
Imports System.IO
Imports Microsoft.VisualBasic
Imports System.Text.RegularExpressions
Imports System
Imports System.Data
Imports System.Text

Public Class HTMLCommon
#Region " Class Level Variables "
    Public Const _MAXINDENT As Int16 = 6
    Public FolderPath As String
    Public FileName As String
    Public RepCreatedBy As String

    Public Shared _HTMLFileWriter As System.IO.StreamWriter
    'Private Formats As New Dictionary(Of String, String())()
    Private LevelFormatting As New Dictionary(Of String, String())()

    'private Dictionary<string, string> _Indent = new Dictionary<string, string>();
    Private _Color As New Dictionary(Of String, String)()

#End Region

#Region " HTML "

    Public Function BuildFileContent(ByVal strInnerContent As String) As String
        Dim strContent As String = ""
        strContent &= "<!DOCTYPE HTML PUBLIC " & Chr(34) & "-//W3C//DTD HTML 3.2//EN" & Chr(34) & " > " & vbNewLine
        strContent &= "<html>" & vbNewLine & _
                "   <head></head>" & vbNewLine & _
                "       <body>" & vbNewLine & _
                "           <table style='width:100%;' border='0'>" & vbNewLine

        ' ------ Populate Inner Content -----------------------------------
        strContent &= strInnerContent
        ' -----------------------------------------------------------------
        strContent &= "           </table>" & vbNewLine & _
                        "       </body>" & vbNewLine & _
                        "</html>"

        Return strContent
    End Function

#Region " ADD Cell "
    Public Function BuildCellContent(ByVal strVal As String, ByVal strColWidth As String, ByVal strColHeight As String, ByVal strFontFamily As String, _
                    ByVal strFontSize As String, ByVal strFontWeight As String, ByVal strVAlign As String, ByVal strHAlign As String, Optional ByVal intColSpan As Integer = 1, _
                    Optional ByVal intRowSpan As Integer = 1, Optional ByVal strBorderLeft As String = "", Optional ByVal strBorderRight As String = "", _
                    Optional ByVal strBorderTop As String = "", Optional ByVal strBorderBottom As String = "", Optional ByVal IsColWidthAuto As Boolean = True) As String

        Dim strRowTag As String
        strRowTag = ""
        If IsColWidthAuto AndAlso Trim(strColWidth) = "" Then strColWidth = (intColSpan * 100).ToString() & "px"

        strRowTag &= "<td wrap style='width:" & strColWidth & "; " & _
                    IIf(Trim(strColHeight) <> "", "height:" & strColHeight & ";", "") & " " & _
                    IIf(Trim(strBorderLeft) <> "", " border-left:" & strBorderLeft & ";", "") & _
                    IIf(Trim(strBorderRight) <> "", " border-right:" & strBorderRight & ";", "") & _
                    IIf(Trim(strBorderTop) <> "", " border-top:" & strBorderTop & ";", "") & _
                    IIf(Trim(strBorderBottom) <> "", " border-bottom:" & strBorderBottom & ";", "") & _
                    IIf(Trim(strFontFamily) <> "", " font-family:" & strFontFamily & ";", "") & _
                    IIf(Trim(strFontSize) <> "", " font-size:" & strFontSize & ";", "") & _
                    IIf(intColSpan > 1, " colspan='" & intColSpan & "'", "") & _
                    IIf(intRowSpan > 1, " rowspan='" & intRowSpan & "'", "") & _
                    IIf(Trim(strVAlign) = "" Or Trim(strVAlign).ToLower() = "baseline", "", " valign='" & strVAlign & "'") & _
                    IIf(Trim(strHAlign) = "" Or Trim(strHAlign).ToLower() = "left", "", " align='" & strHAlign & "'") & _
                    " >" & _
                    IIf(Trim(strFontWeight).ToLower = "bold", "<b>&nbsp;" & strVal & "</b>", strVal) & "</td>" & vbNewLine


        Return strRowTag
    End Function
#End Region

#End Region

    Public Function CreateHTMLFile(ByVal filename As String, ByVal FilePath As String, ByVal sFileContent As String) As String

        Dim file As System.IO.StreamWriter

        Try
            '----Checking for Folder Path---------------------------------------------------------

            If Directory.Exists(FilePath) Then

                Try
                    file = New System.IO.StreamWriter(FilePath & filename)
                    file.WriteLine(sFileContent)
                    file.Close()

                    '-------------------------------------------------------------------------------------
                Catch ex As Exception
                    'file.Close()
                End Try
            End If

        Catch ex As Exception

        End Try

        Return filename
    End Function


End Class