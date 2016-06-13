Imports System.IO
Imports System.Configuration
Imports System.Reflection

Friend NotInheritable Class Util
    Private Sub New()
    End Sub
    Private Shared m_serviceName As String = Nothing

    ''' <summary>
    ''' Extracts the Service Name from config file.
    ''' </summary>
    Public Shared ReadOnly Property ServiceName() As String
        Get
            If m_serviceName Is Nothing Then
                Dim config As Configuration = ConfigurationManager.OpenExeConfiguration(Assembly.GetExecutingAssembly().Location)

                m_serviceName = config.AppSettings.Settings("ServiceName").Value
            End If

            Return m_serviceName
        End Get
    End Property
End Class



