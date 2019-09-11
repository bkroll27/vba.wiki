Step 1. 
We need to turn on Developer options in Outlook.
Navigate to File > Options
 
Locate the far right pane titled “Customize the Ribbon:” Scroll down and check the box next to Developer:
 
Click OK
STEP 2. Next we need to create a Macro that will populate the fixed text and include the attachment. 
Navigate to “Developer” in the blue ribbon and click on “Visual Basic”: 
 

Visual Basic for Applications will launch. Click on the “Insert” tab and then click “Module”:
 








Copy and Paste the following script into the module window: (Please let me know if you’d like to sit down and understand what the script is doing. I’d be happy to talk code!). 
VERY IMPORTANT: Update the text highlighted in yellow. You need to change the network path to where your document lives!
Sub DataGathering()
 Dim myinspector As Outlook.Inspector
 Dim myItem As Outlook.MailItem
 Dim myAttachments As Outlook.Attachments
 
 Set myinspector = Application.ActiveInspector
 Set myItem = myinspector.CurrentItem
 Set myAttachments = myItem.Attachments
 
 myAttachments.Add "C:\Users\A164132\Documents\Security_Templates\RSAM_Data_Gathering_Questions-Updated_3-15-2019.docx", _
 olByValue, 1, "Data Gathering Form"
 
 With myItem
 .Display
 
 .HTMLBody = "<BODY style=font-size:11pt;font-family:Calibri> Hello NAME, <p>I am the assessor assigned to this risk assessment. I have attached the initial data gathering form that you will need to complete. Once I receive the completed form, I will schedule some time with you to go over the answers and discuss next steps. <p> In the meantime, please let me know if you have any questions. <p> Thanks, <p> Brad" & .HTMLBody
 End With
 End Sub


Once copied over and updated, save the module and close out of Visual Basic for Applications. 

Step 3. Finally, we need to create the button to run the macro in the Email ribbon.
Click on New Email:
 
Right click on the Gray Ribbon and click on “Customize Ribbon”:
 
Click on New Group:
 

With the New Group selected, Click on “Rename”:
 
Call the New Group “Quick” (or whatever you’d like) and then click “OK”:
 







Navigate to the Left Pane titled “Choose commands from” and click Macros: 
 
Select your Macro and Add it to the Quick Group:
 





With the Macro selected, click on Rename: 
 
Select a Symbol and change the Display name to your liking:
 
You now have a built in Macro button that will populate a fixed message and attachment:
 
One caveat here: 
You have to have the email message “Popped out” to access the Macro button. Simply double click on the email you’re replying to or click the “Pop out” button in the email interface:
 
