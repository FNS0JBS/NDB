<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="ChangePassword.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Home.ChangePassword" %>
<ndb8:tabmenu id="TabMenu" title="Change Password" runat="server" 
	tabid="1"></ndb8:tabmenu><ndb8:header id="Header" title="Change Password" runat="server"></ndb8:header>
<form id="frmChangePassword" method="post" runat="server">
	<table id="TableSignIn" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" align="left" border="0">
		<tr>
			<td width="130"><asp:Label id="lblPassword" runat="server"><u>P</u>assword</asp:Label></td>
			<td><asp:textbox id="Password" accessKey="P" runat="server" textmode="Password" width="260px" cssclass="ndbTextBox"
					MaxLength="30"></asp:textbox></td>
		</tr>
		<tr>
			<td><asp:Label id="lblNewPassword" runat="server"><u>N</u>ew Password</asp:Label></td>
			<td><asp:textbox id="NewPassword" accessKey="P" runat="server" textmode="Password" width="260px"
					cssclass="ndbTextBox" MaxLength="30"></asp:textbox>
				<asp:label id="lblPasswordFootnote1" runat="server" ForeColor="darkblue" Width="3px">
					<sup>*</sup></asp:label></td>
		</tr>
		<tr>
			<td><asp:Label id="lblConfirmPassword" runat="server"><u>C</u>onfirm Password</asp:Label></td>
			<td><asp:textbox id="ConfirmPassword" accessKey="P" runat="server" textmode="Password" width="260px"
					cssclass="ndbTextBox" MaxLength="30"></asp:textbox></td>
		</tr>
		<tr>
			<td colspan="2"><asp:Label id="lblMinimumPasswordAge" runat="server" CssClass="ndbError" Visible="False">You have changed your password within the last 6 days.</asp:Label>
			</td>
		</tr>
		<tr>
			<td colSpan="2">&nbsp;<INPUT id="hiddenMessage" type="hidden" runat="server"></td>
		</tr>
		<tr>
			<td colSpan="2">
				<table>
					<tr>
						<td align="left" valign="top"><asp:button id="ButtonChange" cssclass="ndbButton" runat="server" text="Change" onclick="ButtonChange_Click"></asp:button>&nbsp;
							<asp:button id="ButtonCancel" cssclass="ndbButton" runat="server" text="Cancel" onclick="ButtonCancel_Click"></asp:button></td>
						<td>&nbsp;</td>
						<td><asp:label id="lblMessage" runat="server" Width="500px"></asp:label></td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td height="24">&nbsp;</td>
		</tr>
		<tr>
			<td colspan="2"><asp:label id="lblPasswordFootnote2" runat="server" ForeColor="darkblue" Width="384px"><sup>
						<!--*</sup> Please enter a password that:<br>&nbsp;&nbsp;&nbsp;1) is at least 12 characters in length<br>&nbsp;&nbsp;&nbsp;2) does not contain blank space(s)<br>&nbsp;&nbsp;&nbsp;3) includes at least 3 of the following four types of characters:<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Lowercase letters (a-z)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Uppercase letters (A-Z)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Numbers (0-9)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Special characters (e.g., !@#$%^&amp;*?)</asp:label>
						*</sup> Please enter a password that:<br>&nbsp;&nbsp;&nbsp;1) is at least 12 characters in length<br>&nbsp;&nbsp;&nbsp;2) does not contain blank space(s)<br>&nbsp;&nbsp;&nbsp;3) includes at least one of the each following three types of characters:<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Lowercase letters (a-z) or Uppercase letters (A-Z)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Numbers (0-9)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Special characters (e.g., !@#$%^&amp;*?)</asp:label>
						<!-- CER 1425 from 8 chars to 12 chars -->
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<script language="javascript">
function LTrim(str) {
	for (var i=0; str.charAt(i)==" "; i++);
	return str.substring(i,str.length);
}
function RTrim(str) {
	for (var i=str.length-1; str.charAt(i)==" "; i--);
	return str.substring(0,i+1);
}
function Trim(str) {
	return LTrim(RTrim(str));
}

//var vUserName = document.forms.frmChangePassword.UserName;
var vPassword = document.forms.frmChangePassword.Password;
var vNewPassword = document.forms.frmChangePassword.NewPassword;
var vConfirmPassword = document.forms.frmChangePassword.ConfirmPassword;
var vMessage = document.getElementById("lblMessage");
var vAlertMessage = document.forms.frmChangePassword.hiddenMessage;

function ValidatePassword(password) {
	var vTypeCount = 0;
	var msg = "\n\nPlease enter a password that:\n";
	msg += "1) is at least 12 characters in length\n";	//CER 1425 from 8 charsd to 12 chars
	msg += "2) does not contain blank space(s)\n";
//	msg += "3) includes at least 3 of the following four types of characters:\n";
	msg += "3) includes at least one of the each following three types of characters:\n";
	msg += "    Lowercase letters (a-z) or Uppercase letters (A-Z)\n";
//	msg += "    Uppercase letters (A-Z)\n";	//CER 1425
	msg += "    Numbers (0-9)\n";
	msg += "    Special characters (e.g., !@#$%^&*?)";
	
	vMessage.innerHTML = "";
	
	var re = /\s/
	if (re.test(password)){
		alert("Password cannot contain blank space." + msg);
		return false;
	}
	
/*	
	if (password.length < 8){
		alert("Password must be at least 8 characters in length." + msg);
		return false;
	}
*/

	//CER 1425 from 8 chars to 12 chars
	if (password.length < 12){
		alert("Password must be at least 12 characters in length." + msg);
		return false;
	}

    /********************************************************	
	re = /^[a-zA-Z]/
	if (!re.test(password)){
		alert("Password must begin with a letter." + msg);
		return false;
	}
	********************************************************/
/*	
	re = /[a-z]/
	if (re.test(password)) vTypeCount++;
	re = /[A-Z]/
	if (re.test(password)) vTypeCount++;
*/

	re = /[a-zA-Z]/
	if (re.test(password)) vTypeCount++;
	re = /[0-9]/
	if (re.test(password)) vTypeCount++;
	re = /\W/
	if (re.test(password)) vTypeCount++;
	else{
		re = /_/
		if (re.test(password)) vTypeCount++;
	}
	if (vTypeCount < 3){
		alert("Invalid Password." + msg);
		return false;
	}
	else{
		return true;
	}
}

function ValidateChange(){
   if (Trim(vPassword.value) == ""){
      alert("Please enter Password.");
      vPassword.select();
      vPassword.focus();
      return false;
   }

   if (Trim(vNewPassword.value) == ""){
      alert("Please enter New Password.");
      vNewPassword.select();
	  vNewPassword.focus();
      return false;
   }
   else{
      if (!ValidatePassword(vNewPassword.value)){
		vNewPassword.select();
		vNewPassword.focus();
		return false;
      }
   }
     
   if (Trim(vConfirmPassword.value) == ""){
      alert("Please re-type the new password in Confirm Password.");
      vConfirmPassword.select();
	  vConfirmPassword.focus();
      return false;
   }

   if (vNewPassword.value != vConfirmPassword.value){
      alert("Unable to confirm new password.\n\nPlease re-type the new password in Confirm Password.");
      vConfirmPassword.select();
	  vConfirmPassword.focus();
      return false;
   }   

   return true;
}	

/*******************************************************************
 Enable the following if displaying error message in pop-up window
 *******************************************************************/
if (vAlertMessage.value != ""){
   alert(vAlertMessage.value);
}


</script>

