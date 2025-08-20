
Partial Class HDDNo
    Inherits System.Web.UI.Page
    <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Auto)> _
    Private Shared Function GetVolumeInformation(ByVal Volume As String, ByVal VolumeName As System.Text.StringBuilder, ByVal VolumeNameSize As UInteger, ByRef SerialNumber As UInteger, ByRef SerialNumberLength As UInteger, ByRef flags As UInteger, _
 ByVal fs As System.Text.StringBuilder, ByVal fs_size As UInteger) As Boolean
    End Function

    Public Function GetHDDNo() As String
        Dim serialNum As UInteger, serialNumLength As UInteger, flags As UInteger
        Dim volumename As New System.Text.StringBuilder(256)
        Dim fstype As New System.Text.StringBuilder(256)
        Dim ok As Boolean = False

        ok = GetVolumeInformation("C:\", volumename, CUInt(volumename.Capacity) - 1, serialNum, serialNumLength, flags, _
         fstype, CUInt(fstype.Capacity) - 1)
        If ok Then Return serialNum.ToString()
        Return "Unable to get Volume Serial No."
    End Function
End Class
