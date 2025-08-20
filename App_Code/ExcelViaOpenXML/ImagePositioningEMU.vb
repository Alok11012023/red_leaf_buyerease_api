Class ImagePositioningEMU
    Private ReadOnly _maxWidth As Integer
    Private ReadOnly _maxHeight As Integer

    Private ReadOnly _width As Integer
    Private ReadOnly _height As Integer

    Private ReadOnly _offsetX As Integer
    Private ReadOnly _offsetY As Integer

    Private ReadOnly _verticalResolution As Single
    Private ReadOnly _horizontalResolution As Single

    Public ReadOnly Property MaxWidth() As Integer
        Get
            Return ConvertToEmu(_maxWidth, _horizontalResolution)
        End Get
    End Property

    Public ReadOnly Property MaxHeight() As Integer
        Get
            Return ConvertToEmu(_maxHeight, _verticalResolution)
        End Get
    End Property

    Public ReadOnly Property Width() As Integer
        Get
            Return ConvertToEmu(_width, _horizontalResolution)
        End Get
    End Property

    Public ReadOnly Property Height() As Integer
        Get
            Return ConvertToEmu(_height, _verticalResolution)
        End Get
    End Property

    Public ReadOnly Property OffsetX() As Integer
        Get
            Return ConvertToEmu(_offsetX, _horizontalResolution)
        End Get
    End Property

    Public ReadOnly Property OffsetY() As Integer
        Get
            Return ConvertToEmu(_offsetY, _verticalResolution)
        End Get
    End Property

    Private Function ConvertToEmu(ByVal pixels As Integer, ByVal resolution As Single) As Integer
        Return CInt(System.Math.Truncate(914400 * pixels / resolution))
    End Function

    Public Sub New(ByVal fileName As String, ByVal maxWidth As Integer, ByVal maxHeight As Integer, ByVal offsetX As Integer, ByVal offsetY As Integer)
        _maxWidth = maxWidth
        _maxHeight = maxHeight
        _offsetX = offsetX
        _offsetY = offsetY

        Using bitmap = New Drawing.Bitmap(fileName)
            _width = bitmap.Width
            _height = bitmap.Height
            _horizontalResolution = bitmap.HorizontalResolution
            _verticalResolution = bitmap.VerticalResolution
        End Using
    End Sub
End Class