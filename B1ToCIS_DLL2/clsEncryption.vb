Imports System.IO
Imports System.Security.Cryptography
Imports System.Text

Namespace Encryption
    Public NotInheritable Class AESThenHMAC

        Private Sub New()
        End Sub

        Private Shared ReadOnly Random As RandomNumberGenerator = RandomNumberGenerator.Create()

        'Preconfigured Encryption Parameters
        Public Shared ReadOnly BlockBitSize As Integer = 128
        Public Shared ReadOnly KeyBitSize As Integer = 256

        'Preconfigured Password Key Derivation Parameters
        Public Shared ReadOnly SaltBitSize As Integer = 64
        Public Shared ReadOnly Iterations As Integer = 10000
        Public Shared ReadOnly MinPasswordLength As Integer = 12


        ''' <summary>
        ''' Helper to convert a byte array to a hex string.
        ''' </summary>
        ''' <param name="key"></param>
        ''' <returns></returns>
        ''' <remarks></remarks>
        Public Shared Function BytesToHexString(key As Byte()) As String
            Return New System.Runtime.Remoting.Metadata.W3cXsd2001.SoapHexBinary(key).ToString()
        End Function

        ''' <summary>
        ''' Helper to convert a hex string to a byte array.
        ''' </summary>
        ''' <param name="value"></param>
        ''' <returns></returns>
        ''' <remarks></remarks>
        Public Shared Function HexStringToBytes(value As String) As Byte()
            Return System.Runtime.Remoting.Metadata.W3cXsd2001.SoapHexBinary.Parse(value).Value
        End Function

        ''' <summary>
        ''' Simple Encryption (AES) then Authentication (HMAC) for a UTF8 Message.
        ''' </summary>
        ''' <param name="secretMessage">The secret message.</param>
        ''' <param name="cryptKey">The crypt key.</param>
        ''' <param name="authKey">The auth key.</param>
        ''' <param name="nonSecretPayload">(Optional) Non-Secret Payload.</param>
        ''' <returns>
        ''' Encrypted Message
        ''' </returns>
        ''' <exception cref="System.ArgumentException">Secret Message Required!;secretMessage</exception>
        ''' <remarks>
        ''' Adds overhead of (Optional-Payload + BlockSize(16) + Message-Padded-To-Blocksize +  HMac-Tag(32)) * 1.33 Base64
        ''' </remarks>
        Public Shared Function SimpleEncrypt(secretMessage As String, cryptKey As Byte(), authKey As Byte(), Optional nonSecretPayload As Byte() = Nothing) As String
            If String.IsNullOrEmpty(secretMessage) Then
                Throw New ArgumentException("Secret Message Required!", "secretMessage")
            End If

            Dim plainText = Encoding.UTF8.GetBytes(secretMessage)
            Dim cipherText = SimpleEncrypt(plainText, cryptKey, authKey, nonSecretPayload)
            Return Convert.ToBase64String(cipherText)
        End Function

        ''' <summary>
        ''' Simple Authentication (HMAC) then Decryption (AES) for a secrets UTF8 Message.
        ''' </summary>
        ''' <param name="encryptedMessage">The encrypted message.</param>
        ''' <param name="cryptKey">The crypt key.</param>
        ''' <param name="authKey">The auth key.</param>
        ''' <param name="nonSecretPayloadLength">Length of the non secret payload.</param>
        ''' <returns>
        ''' Decrypted Message
        ''' </returns>
        ''' <exception cref="System.ArgumentException">Encrypted Message Required!;encryptedMessage</exception>
        Public Shared Function SimpleDecrypt(encryptedMessage As String, cryptKey As Byte(), authKey As Byte(), Optional nonSecretPayloadLength As Integer = 0) As String
            If String.IsNullOrWhiteSpace(encryptedMessage) Then
                Throw New ArgumentException("Encrypted Message Required!", "encryptedMessage")
            End If

            Dim cipherText = Convert.FromBase64String(encryptedMessage)
            Dim plainText = SimpleDecrypt(cipherText, cryptKey, authKey, nonSecretPayloadLength)
            Return If(plainText Is Nothing, Nothing, Encoding.UTF8.GetString(plainText))
        End Function

        Public Shared Function SimpleEncrypt(secretMessage As Byte(), cryptKey As Byte(), authKey As Byte(), Optional nonSecretPayload As Byte() = Nothing) As Byte()
            'User Error Checks
            If cryptKey Is Nothing OrElse cryptKey.Length <> KeyBitSize / 8 Then
                Throw New ArgumentException([String].Format("Key needs to be {0} bit!", KeyBitSize), "cryptKey")
            End If

            If authKey Is Nothing OrElse authKey.Length <> KeyBitSize / 8 Then
                Throw New ArgumentException([String].Format("Key needs to be {0} bit!", KeyBitSize), "authKey")
            End If

            If secretMessage Is Nothing OrElse secretMessage.Length < 1 Then
                Throw New ArgumentException("Secret Message Required!", "secretMessage")
            End If

            'non-secret payload optional
            nonSecretPayload = If(nonSecretPayload, New Byte() {})

            Dim cipherText As Byte()
            Dim iv As Byte()

            Using aes = New AesManaged() With { _
              .KeySize = KeyBitSize, _
              .BlockSize = BlockBitSize, _
              .Mode = CipherMode.CBC, _
              .Padding = PaddingMode.PKCS7 _
            }

                'Use random IV
                aes.GenerateIV()
                iv = aes.IV

                Using encrypter = aes.CreateEncryptor(cryptKey, iv)
                    Using cipherStream = New MemoryStream()
                        Using cryptoStream = New CryptoStream(cipherStream, encrypter, CryptoStreamMode.Write)
                            Using binaryWriter = New BinaryWriter(cryptoStream)
                                'Encrypt Data
                                binaryWriter.Write(secretMessage)
                            End Using
                        End Using

                        cipherText = cipherStream.ToArray()
                    End Using

                End Using
            End Using

            'Assemble encrypted message and add authentication
            Using hmac = New HMACSHA256(authKey)
                Using encryptedStream = New MemoryStream()
                    Using binaryWriter = New BinaryWriter(encryptedStream)
                        'Prepend non-secret payload if any
                        binaryWriter.Write(nonSecretPayload)
                        'Prepend IV
                        binaryWriter.Write(iv)
                        'Write Ciphertext
                        binaryWriter.Write(cipherText)
                        binaryWriter.Flush()

                        'Authenticate all data
                        Dim tag = hmac.ComputeHash(encryptedStream.ToArray())
                        'Postpend tag
                        binaryWriter.Write(tag)
                    End Using
                    Return encryptedStream.ToArray()
                End Using
            End Using

        End Function

        ''' <summary>
        ''' Simple Authentication (HMAC) then Decryption (AES) for a secrets UTF8 Message.
        ''' </summary>
        ''' <param name="encryptedMessage">The encrypted message.</param>
        ''' <param name="cryptKey">The crypt key.</param>
        ''' <param name="authKey">The auth key.</param>
        ''' <param name="nonSecretPayloadLength">Length of the non secret payload.</param>
        ''' <returns>Decrypted Message</returns>
        Public Shared Function SimpleDecrypt(encryptedMessage As Byte(), cryptKey As Byte(), authKey As Byte(), Optional nonSecretPayloadLength As Integer = 0) As Byte()

            'Basic Usage Error Checks
            If cryptKey Is Nothing OrElse cryptKey.Length <> KeyBitSize / 8 Then
                Throw New ArgumentException([String].Format("CryptKey needs to be {0} bit!", KeyBitSize), "cryptKey")
            End If

            If authKey Is Nothing OrElse authKey.Length <> KeyBitSize / 8 Then
                Throw New ArgumentException([String].Format("AuthKey needs to be {0} bit!", KeyBitSize), "authKey")
            End If

            If encryptedMessage Is Nothing OrElse encryptedMessage.Length = 0 Then
                Throw New ArgumentException("Encrypted Message Required!", "encryptedMessage")
            End If

            Using hmac = New HMACSHA256(authKey)
                Dim sentTag = New Byte(hmac.HashSize / 8 - 1) {}
                'Calculate Tag
                Dim calcTag = hmac.ComputeHash(encryptedMessage, 0, encryptedMessage.Length - sentTag.Length)
                Dim ivLength = (BlockBitSize / 8)

                'if message length is to small just return null
                If encryptedMessage.Length < sentTag.Length + nonSecretPayloadLength + ivLength Then
                    Return Nothing
                End If

                'Grab Sent Tag
                Array.Copy(encryptedMessage, encryptedMessage.Length - sentTag.Length, sentTag, 0, sentTag.Length)

                'Compare Tag with constant time comparison
                Dim compare = 0
                For i As Integer = 0 To sentTag.Length - 1
                    compare = compare Or sentTag(i) Xor calcTag(i)
                Next

                'if message doesn't authenticate return null
                If compare <> 0 Then
                    Return Nothing
                End If

                Using aes = New AesManaged() With { _
                  .KeySize = KeyBitSize, _
                  .BlockSize = BlockBitSize, _
                  .Mode = CipherMode.CBC, _
                  .Padding = PaddingMode.PKCS7 _
                }

                    'Grab IV from message
                    Dim iv = New Byte(ivLength - 1) {}
                    Array.Copy(encryptedMessage, nonSecretPayloadLength, iv, 0, iv.Length)

                    Using decrypter = aes.CreateDecryptor(cryptKey, iv)
                        Using plainTextStream = New MemoryStream()
                            Using decrypterStream = New CryptoStream(plainTextStream, decrypter, CryptoStreamMode.Write)
                                Using binaryWriter = New BinaryWriter(decrypterStream)
                                    'Decrypt Cipher Text from Message
                                    binaryWriter.Write(encryptedMessage, nonSecretPayloadLength + iv.Length, encryptedMessage.Length - nonSecretPayloadLength - iv.Length - sentTag.Length)
                                End Using
                            End Using
                            'Return Plain Text
                            Return plainTextStream.ToArray()
                        End Using
                    End Using
                End Using
            End Using
        End Function


    End Class
End Namespace

