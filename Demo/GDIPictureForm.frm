VERSION 5.00
Begin VB.Form GDIPictureForm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "GDIPicture & GDIPictureBox Demo (32-Bit ARGB GDI+)"
   ClientHeight    =   5880
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7860
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5880
   ScaleWidth      =   7860
   StartUpPosition =   1  'CenterOwner
   Begin ComCtlsDemo.FrameW fraBackdrop 
      Height          =   4695
      Left            =   180
      TabIndex        =   15
      Top             =   180
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   8281
      BackColor       =   15259844
      Caption         =   "Alpha Compositing Backdrop"
      Begin ComCtlsDemo.GDIPictureBox gdpPreview 
         Height          =   4095
         Left            =   240
         Top             =   360
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   7223
         BorderStyle     =   3
         MouseTrack      =   -1  'True
         Transparent     =   -1  'True
      End
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "Load Image..."
      Height          =   345
      Left            =   5220
      TabIndex        =   0
      Top             =   240
      Width           =   1155
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save Image..."
      Height          =   345
      Left            =   6480
      TabIndex        =   1
      Top             =   240
      Width           =   1155
   End
   Begin VB.CommandButton cmdReset 
      Caption         =   "Reset Sample"
      Height          =   345
      Left            =   5220
      TabIndex        =   2
      Top             =   660
      Width           =   2415
   End
   Begin VB.CommandButton cmdRotate90 
      Caption         =   "Rotate 90 CW"
      Height          =   345
      Left            =   5220
      TabIndex        =   3
      Top             =   1080
      Width           =   1155
   End
   Begin VB.CommandButton cmdFlipH 
      Caption         =   "Flip Horiz"
      Height          =   345
      Left            =   6480
      TabIndex        =   4
      Top             =   1080
      Width           =   1155
   End
   Begin VB.ComboBox cboScaleMode 
      Height          =   315
      Left            =   5220
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   1740
      Width           =   2415
   End
   Begin VB.ComboBox cboInterpolation 
      Height          =   315
      Left            =   5220
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2340
      Width           =   2415
   End
   Begin VB.ComboBox cboBorderStyle 
      Height          =   315
      Left            =   5220
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   2940
      Width           =   2415
   End
   Begin ComCtlsDemo.ScrollBar scbOpacity 
      Height          =   285
      Left            =   5220
      TabIndex        =   11
      Top             =   3600
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   503
      LargeChange     =   25
      Max             =   255
      SmallChange     =   5
      Value           =   255
   End
   Begin VB.CheckBox chkTransparent 
      Caption         =   "Transparent Alpha Composite"
      Height          =   255
      Left            =   5220
      TabIndex        =   12
      Top             =   4020
      Value           =   1  'Checked
      Width           =   2415
   End
   Begin VB.CheckBox chkAutoSize 
      Caption         =   "AutoSize"
      Height          =   255
      Left            =   5220
      TabIndex        =   13
      Top             =   4320
      Width           =   2415
   End
   Begin VB.CheckBox chkDPIScale 
      Caption         =   "DPIScale"
      Height          =   255
      Left            =   5220
      TabIndex        =   14
      Top             =   4620
      Width           =   2415
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   5220
      TabIndex        =   16
      Top             =   5220
      Width           =   2415
   End
   Begin VB.Label lblStatus 
      Caption         =   "Ready"
      Height          =   675
      Left            =   180
      TabIndex        =   17
      Top             =   5040
      Width           =   4815
   End
   Begin VB.Label lblOpacity 
      Caption         =   "Opacity: 255"
      Height          =   225
      Left            =   5220
      TabIndex        =   18
      Top             =   3360
      Width           =   2415
   End
   Begin VB.Label lblBorderStyle 
      Caption         =   "BorderStyle:"
      Height          =   225
      Left            =   5220
      TabIndex        =   9
      Top             =   2700
      Width           =   2415
   End
   Begin VB.Label lblInterpolation 
      Caption         =   "Interpolation:"
      Height          =   225
      Left            =   5220
      TabIndex        =   7
      Top             =   2100
      Width           =   2415
   End
   Begin VB.Label lblScaleMode 
      Caption         =   "ScaleMode:"
      Height          =   225
      Left            =   5220
      TabIndex        =   5
      Top             =   1500
      Width           =   2415
   End
End
Attribute VB_Name = "GDIPictureForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Loading As Boolean

Private Sub CreateSampleGraphic()
    Dim Pic As GDIPicture
    Set Pic = New GDIPicture
    If Pic.CreateBlank(160, 160, 0&) = False Then Exit Sub

    Dim X As Long, Y As Long
    Dim DX As Double, DY As Double, Dist As Double
    Dim A As Long, R As Long, G As Long, B As Long
    Dim AlphaSum As Double, RedSum As Double, GreenSum As Double, BlueSum As Double

    For Y = 0 To 159
        For X = 0 To 159
            If X < 4 Or X >= 156 Or Y < 4 Or Y >= 156 Then
                ' Crisp dark slate translucent frame
                Call Pic.SetPixelARGB(X, Y, GdpMakeARGB(220, 40, 60, 90))
            Else
                RedSum = 0: GreenSum = 0: BlueSum = 0: AlphaSum = 0
                ' Soft overlapping ARGB circles (red, green, blue)
                DX = CDbl(X) - 60#: DY = CDbl(Y) - 62#
                Dist = Sqr(DX * DX + DY * DY)
                If Dist < 50# Then
                    A = CLng((1# - (Dist / 50#)) * 210#)
                    If A > AlphaSum Then AlphaSum = A
                    RedSum = RedSum + CDbl(A)
                End If
                DX = CDbl(X) - 100#: DY = CDbl(Y) - 62#
                Dist = Sqr(DX * DX + DY * DY)
                If Dist < 50# Then
                    A = CLng((1# - (Dist / 50#)) * 210#)
                    If A > AlphaSum Then AlphaSum = A
                    GreenSum = GreenSum + CDbl(A)
                End If
                DX = CDbl(X) - 80#: DY = CDbl(Y) - 102#
                Dist = Sqr(DX * DX + DY * DY)
                If Dist < 50# Then
                    A = CLng((1# - (Dist / 50#)) * 210#)
                    If A > AlphaSum Then AlphaSum = A
                    BlueSum = BlueSum + CDbl(A)
                End If
                If AlphaSum > 0# Then
                    R = CLng((RedSum / AlphaSum) * 255#): If R > 255 Then R = 255
                    G = CLng((GreenSum / AlphaSum) * 255#): If G > 255 Then G = 255
                    B = CLng((BlueSum / AlphaSum) * 255#): If B > 255 Then B = 255
                    If AlphaSum > 255# Then AlphaSum = 255#
                    Call Pic.SetPixelARGB(X, Y, GdpMakeARGB(CByte(AlphaSum), CByte(R), CByte(G), CByte(B)))
                End If
            End If
        Next X
    Next Y

    Set gdpPreview.Picture = Pic
End Sub

Private Sub UpdateStatus()
    If gdpPreview.HasImage Then
        lblStatus.Caption = "Image: " & CStr(gdpPreview.ImageWidth) & " x " & CStr(gdpPreview.ImageHeight) & " px" & _
            " | DPI: " & Format$(gdpPreview.Picture.DpiX, "0") & "x" & Format$(gdpPreview.Picture.DpiY, "0") & _
            " | Alpha: " & IIf(gdpPreview.Picture.HasAlpha, "Yes", "No") & vbCrLf & _
            "Frames: " & CStr(gdpPreview.Picture.FrameCount) & _
            " | GDI+ Tokens: " & CStr(GdpTokenRefCount()) & _
            " | Opacity: " & CStr(gdpPreview.Opacity)
    Else
        lblStatus.Caption = "No image loaded | GDI+ Tokens: " & CStr(GdpTokenRefCount())
    End If
End Sub

Private Sub Form_Load()
    Call SetupVisualStylesFixes(Me)
    m_Loading = True
    With cboScaleMode
        .AddItem "0 - ActualSize": .ItemData(.NewIndex) = GdpScaleModeActualSize
        .AddItem "1 - Fit": .ItemData(.NewIndex) = GdpScaleModeFit
        .AddItem "2 - Fill": .ItemData(.NewIndex) = GdpScaleModeFill
        .AddItem "3 - Stretch": .ItemData(.NewIndex) = GdpScaleModeStretch
        .AddItem "4 - Center": .ItemData(.NewIndex) = GdpScaleModeCenter
        .AddItem "5 - Tile": .ItemData(.NewIndex) = GdpScaleModeTile
        .ListIndex = 1
    End With
    With cboInterpolation
        .AddItem "0 - Default": .ItemData(.NewIndex) = GdpInterpolationDefault
        .AddItem "3 - Bilinear": .ItemData(.NewIndex) = GdpInterpolationBilinear
        .AddItem "5 - NearestNeighbor": .ItemData(.NewIndex) = GdpInterpolationNearestNeighbor
        .AddItem "7 - HighQualityBicubic": .ItemData(.NewIndex) = GdpInterpolationHighQualityBicubic
        .ListIndex = 3
    End With
    With cboBorderStyle
        .AddItem "0 - None": .ItemData(.NewIndex) = CCBorderStyleNone
        .AddItem "1 - Single": .ItemData(.NewIndex) = CCBorderStyleSingle
        .AddItem "2 - Thin": .ItemData(.NewIndex) = CCBorderStyleThin
        .AddItem "3 - Sunken": .ItemData(.NewIndex) = CCBorderStyleSunken
        .AddItem "4 - Raised": .ItemData(.NewIndex) = CCBorderStyleRaised
        .ListIndex = 3
    End With
    m_Loading = False
    Call CreateSampleGraphic
    Call UpdateStatus
End Sub

Private Sub Form_Unload(Cancel As Integer)
    gdpPreview.Clear
End Sub

Private Sub cmdLoad_Click()
    Dim strFile As String
    If ComCtlsShowOpenFileDialog(Me.hWnd, "Image Files (*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.ico)|*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.ico|All Files (*.*)|*.*", "Load GDI+ Image", strFile) Then
        If gdpPreview.LoadFile(strFile) = False Then
            MsgBox "Failed to decode image file.", vbExclamation + vbOKOnly, "GDIPicture"
        End If
        Call UpdateStatus
    End If
End Sub

Private Sub cmdSave_Click()
    If gdpPreview.HasImage = False Then
        MsgBox "No image loaded to save.", vbInformation + vbOKOnly, "GDIPicture"
        Exit Sub
    End If
    Dim strFile As String
    strFile = "export.png"
    If ComCtlsShowSaveFileDialog(Me.hWnd, "PNG Image (*.png)|*.png|JPEG Image (*.jpg)|*.jpg|Bitmap (*.bmp)|*.bmp|TIFF Image (*.tif)|*.tif", "Save GDI+ Image", strFile) Then
        If gdpPreview.Picture.SaveFile(strFile, GdpSaveFormatAuto, 90) = False Then
            MsgBox "Failed to save image file.", vbExclamation + vbOKOnly, "GDIPicture"
        End If
    End If
End Sub

Private Sub cmdReset_Click()
    Call CreateSampleGraphic
    Call UpdateStatus
End Sub

Private Sub cmdRotate90_Click()
    If gdpPreview.HasImage Then
        gdpPreview.Picture.RotateFlip GdpRotate90FlipNone
        If gdpPreview.AutoSize Then gdpPreview.AutoSize = True
        gdpPreview.Refresh
        Call UpdateStatus
    End If
End Sub

Private Sub cmdFlipH_Click()
    If gdpPreview.HasImage Then
        gdpPreview.Picture.RotateFlip GdpRotateNoneFlipX
        gdpPreview.Refresh
        Call UpdateStatus
    End If
End Sub

Private Sub cboScaleMode_Click()
    If Not m_Loading And cboScaleMode.ListIndex > -1 Then
        gdpPreview.ScaleMode = cboScaleMode.ItemData(cboScaleMode.ListIndex)
    End If
End Sub

Private Sub cboInterpolation_Click()
    If Not m_Loading And cboInterpolation.ListIndex > -1 Then
        gdpPreview.Interpolation = cboInterpolation.ItemData(cboInterpolation.ListIndex)
    End If
End Sub

Private Sub cboBorderStyle_Click()
    If Not m_Loading And cboBorderStyle.ListIndex > -1 Then
        gdpPreview.BorderStyle = cboBorderStyle.ItemData(cboBorderStyle.ListIndex)
    End If
End Sub

Private Sub scbOpacity_Scroll()
    gdpPreview.Opacity = CByte(scbOpacity.Value)
    lblOpacity.Caption = "Opacity: " & CStr(scbOpacity.Value)
    Call UpdateStatus
End Sub

Private Sub scbOpacity_Change()
    gdpPreview.Opacity = CByte(scbOpacity.Value)
    lblOpacity.Caption = "Opacity: " & CStr(scbOpacity.Value)
    Call UpdateStatus
End Sub

Private Sub chkTransparent_Click()
    gdpPreview.Transparent = CBool(chkTransparent.Value = vbChecked)
End Sub

Private Sub chkAutoSize_Click()
    If chkAutoSize.Value = vbChecked Then
        gdpPreview.AutoSize = True
    Else
        gdpPreview.AutoSize = False
        gdpPreview.Move 240, 360, 4335, 4095
    End If
End Sub

Private Sub chkDPIScale_Click()
    gdpPreview.DPIScale = CBool(chkDPIScale.Value = vbChecked)
End Sub

Private Sub gdpPreview_PictureChanged()
    Call UpdateStatus
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
