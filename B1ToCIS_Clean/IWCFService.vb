Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.ServiceModel
Imports System.Text

' NOTE: You can use the "Rename" command on the "Refactor" menu to change the interface name "IWCFService" in both code and config file together.
<ServiceContract(SessionMode := SessionMode.Required)> _
Public Interface IWCFService
    <OperationContract()> _
    Function Perform(operation As String, data As String, source As String) As String
    Function B1Available() As Boolean
End Interface
