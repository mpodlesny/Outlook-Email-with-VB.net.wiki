Welcome to the Outlook-Email-with-VB.net wiki!
 Public Sub SendMail(ByVal strTO As String, ByVal strSUBJECT As String, ByVal strMESSAGE As String, ByVal strATTACHMENT As String, ByVal bSend As Boolean, ByVal bHTML As Boolean)
        Dim objApp As Object
        Dim objEmail As Object

        Try
            objApp = CreateObject("Outlook.Application")    'create the email message as an object of Outlook since that is CAC's email program

            objEmail = objApp.CreateItem(0) 'initiate an email item
            With objEmail
                .To = strTO 'set our To field - who this email is going to

                .Subject = strSUBJECT   'set the subject line of the email
                If bHTML Then   'check to see if we are sending an HTML friendly email to account for HTML tags if they are used
                    .HTMLBody = strMESSAGE
                Else
                    .body = strMESSAGE
                End If

                'check to see if there is an attachment to the email
                If CStr("" & strATTACHMENT).Trim.Length > 0 Then
                    If System.IO.File.Exists(strATTACHMENT) Then
                        .attachments.add(strATTACHMENT)
                    Else
                        MessageBox.Show("Error creating email message. The attachment, " & strATTACHMENT & ", does not exist.", gmsgboxCaption, MessageBoxButtons.OK, MessageBoxIcon.Error)
                    End If
                End If

                'check to see if we are sending the email without displaying it on the screen first
                If bSend Then
                    .send()
                Else
                    .display()
                End If


            End With
            objEmail = Nothing  'remove our objects from memory
            objApp = Nothing


        Catch ex As Exception
            MessageBox.Show("Error creating email message.  " & ex.Message, gmsgboxCaption, MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub