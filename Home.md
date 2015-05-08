Use the following routine to send emails from within VB.Net using Outlook which has to be installed on the client machine. <br><br>
<b>strTO</b> - This variable is who the email is going to<br>
<b>strSUBJECT </b>- The subject line of the email<br>
<b>strMESSAGE </b>- the body of the email message<br>
<b>strATTACHMENT </b>- the drive location and name of the file that is being attached to the email<br>
<b>bSend</b> - When set to TRUE the email will be sent automatically without it first popping up on the screen for review.  If it is false, the email will pop up on the screen.<br>
<b>bHTML</b> - When set to true, the email should be in HTML format.  False means it is a plain text email.
<br><br>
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