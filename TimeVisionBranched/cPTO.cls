VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cPTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_Badge As String
Private m_UPTOInSpr As Integer
Private m_PTOInSpr As Integer
Private m_SickInSpr As Integer
Private m_AvailUPTO As Integer
Private m_AvailPTO As Integer
Private m_AvailSick As Integer
Private m_AvailPaidEmergency As Integer
Private m_AvailUnPaidEmergency As Integer
Private m_PostUPTOInSpr As Integer
Private m_PostPTOInSpr As Integer
Private m_PostSickInSpr As Integer
Private m_YTDUPTO As Integer
Private m_YTDPTO As Integer
Private m_YTDSick As Integer





Public Property Get AvailPaidEmergency() As Integer

    AvailPaidEmergency = m_AvailPaidEmergency
    
End Property

Public Property Get AvailUnPaidEmergency() As Integer

    AvailUnPaidEmergency = m_AvailUnPaidEmergency
    
End Property


Public Property Get AvailUPTO() As Integer

    AvailUPTO = m_AvailUPTO
    
End Property

Public Property Let AvailUPTO(ByVal vNewValue As Integer)

    m_AvailUPTO = vNewValue
    
End Property

Public Property Let AvailPTO(ByVal vNewValue As Integer)

    m_AvailPTO = vNewValue
    
End Property

Public Property Get UPTOInSpr() As Integer

   UPTOInSpr = m_UPTOInSpr
   
End Property

Public Property Let UPTOInSpr(ByVal vNewValue As Integer)

    m_UPTOInSpr = vNewValue
    
End Property

Public Property Get PostUPTOInSpr() As Integer

    PostUPTOInSpr = m_PostUPTOInSpr
    
End Property

Public Property Let PostUPTOInSpr(ByVal vNewValue As Integer)

    m_PostUPTOInSpr = vNewValue
    
End Property

Public Property Get badge() As String
    
    badge = m_Badge
    
End Property

Public Property Let badge(ByVal vNewValue As String)

    m_Badge = vNewValue
    
End Property


Public Property Get AvailPTO() As Integer

    AvailPTO = m_AvailPTO
    
End Property



Public Property Get PostPTOInSpr() As Variant

    PostPTOInSpr = m_PostPTOInSpr
    
End Property

Public Property Let PostPTOInSpr(ByVal vNewValue As Variant)

    m_PostPTOInSpr = vNewValue
    
End Property


Public Property Get PTOInSpr() As Variant

    PTOInSpr = m_PTOInSpr
    
End Property

Public Property Let PTOInSpr(ByVal vNewValue As Variant)

    m_PTOInSpr = vNewValue
    
End Property

Public Property Get YTDPTO() As Variant

    YTDPTO = m_YTDPTO
    
End Property

Public Property Let YTDPTO(ByVal vNewValue As Variant)

    m_YTDPTO = vNewValue
    
End Property

Public Property Get YTDUPTO() As Variant

    YTDUPTO = m_YTDUPTO
    
End Property

Public Property Let YTDUPTO(ByVal vNewValue As Variant)

    m_YTDUPTO = vNewValue
    
End Property

Public Property Get AvailSick() As Variant

    AvailSick = m_AvailSick
    
End Property

Public Property Let AvailSick(ByVal vNewValue As Variant)

    m_AvailSick = vNewValue
    
End Property

Public Property Let AvailPaidEmergency(ByVal vNewValue As Integer)

    m_AvailPaidEmergency = vNewValue
    
End Property

Public Property Let AvailUnPaidEmergency(ByVal vNewValue As Integer)

    m_AvailUnPaidEmergency = vNewValue
    
End Property

Public Property Get PostSickInSpr() As Variant

    PostSickInSpr = m_PostSickInSpr
    
End Property

Public Property Let PostSickInSpr(ByVal vNewValue As Variant)

    m_PostSickInSpr = vNewValue
    
End Property

Public Property Get YTDSick() As Variant

    YTDSick = m_YTDSick
    
End Property

Public Property Let YTDSick(ByVal vNewValue As Variant)

    m_YTDSick = vNewValue
    
End Property

Public Property Let SickInSpr(ByVal vNewValue As Variant)

    m_SickInSpr = vNewValue
    
End Property

Public Property Get SickInSpr() As Variant

    SickInSpr = m_SickInSpr
    
End Property
