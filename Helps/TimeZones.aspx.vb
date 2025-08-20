Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.IO

Partial Class Helps_TimeZones
    Inherits System.Web.UI.Page
    Public CommonFxn As CommonLayer.Common

    Protected Sub Page_Load(sender As Object, e As System.EventArgs) Handles Me.Load

        'If (Not IsPostBack) Then
        '    Dim timeZones As ReadOnlyCollection(Of TimeZoneInfo) = TimeZoneInfo.GetSystemTimeZones()
        '    For Each timeZone As TimeZoneInfo In timeZones

        '    Next

        '            ListItem li = new ListItem(tzi.ToString(), tzi.Id);
        '            ddlTimeZone1.Items.Add(li);
        '            ddlTimeZone2.Items.Add(li);
        '            ddlTimeZone3.Items.Add(li);


        '        }



        'End If


    End Sub
    Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
        BuildClientSideScript()
    End Sub
#Region " Client Side Script "
    Protected Sub BuildClientSideScript()
        Dim sbScript As System.Text.StringBuilder
        sbScript = New System.Text.StringBuilder

        ' ---- Include Script Files --------------------------------------------
        Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
        ' ----------------------------------------------------------------------

        ' ---- Initiate JS -----------------------------------------------------
        sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
        sbScript.Append(" InitJS('HELPS_TIMEZONES', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
        ' ----------------------------------------------------------------------            

        sbScript.Append(" </script> " & vbNewLine)

        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

    End Sub

#End Region
End Class
