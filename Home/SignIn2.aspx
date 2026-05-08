<%@ Page language="c#" Codebehind="SignIn2.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Home.SignIn2" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<style type="text/css">
    .auto-style2 {
        width: 240px;
    }
    .auto-style3 {
        width: 276px;
    }
</style>
<ndb8:tabmenu id="TabMenu" title="Sign In" runat="server" focusfield="frmSignIn.UserId" tabid="0"></ndb8:tabmenu><ndb8:header id="Header" title="Sign In" runat="server"></ndb8:header>
<!--
<script type="text/javascript">


	function clearCookies(){
			alert(document.cookie);
			setOneValueCookie("ratioCookie", "");
			setOneValueCookie("elementCookie", "");
			setOneValueCookie("locationCookie", "");
			setOneValueCookie("timeCookie", "");
			setOneValueCookie("reportIdCookie", "");
			alert("Cookies Cleared!");
			alert(document.cookie);
	}

	function setOneValueCookie(cookieName, cookieValue){
		var theCookie = cookieName + "="+escape(cookieValue);
		document.cookie= theCookie;
	}
	
clearCookies();
</script>
-->
<form id="frmSignIn" method="post" runat="server">
	<table>
		<tr>
			<td width="800"><asp:label id="lblNewPasswordRequired" runat="server" Font-Bold="True" ForeColor="Blue" Visible="False">
					Your password has expired.&nbsp;&nbsp;Please enter a new password.
				</asp:label></td>
		</tr>
		<tr>
			<td colSpan="2"></td>
		</tr>
		</TR>
		<tr>
			<td>
				<table id="TableSignIn" cellSpacing="0" cellPadding="0" width="50%" align="left" border="0"
					runat="server">
					<tr>
						<td width="100"><asp:label id="lblUserId" runat="server"><u>U</u>ser ID</asp:label></td>
						<td align="left" width="290"><asp:textbox id="UserId" accessKey="U" runat="server" cssclass="ndbTextBox" width="120px"></asp:textbox></td>
					</tr>
					<tr>
						<td width="100"></td>
						<TD align="left"><asp:label id="NoPass" runat="server" ForeColor="#C04000"></asp:label></TD>
						<td align="left"></td>
					</tr>
					<tr>
						<td width="100" height="43"><asp:label id="lblNewPassword" runat="server" Visible="False"><u>N</u>ew Password</asp:label></td>
						<td align="left" height="43"><asp:textbox id="NewPassword" accessKey="N" runat="server" Visible="False" cssclass="ndbTextBox"
								width="260px" MaxLength="30" textmode="Password"></asp:textbox><sup><asp:label id="lblPasswordFootnote1" runat="server" ForeColor="DarkBlue" Visible="False">*</asp:label></sup></td>
					</tr>
					<tr>
						<td width="100"><asp:button id="ButtonSignIn" runat="server" cssclass="ndbButton" text="Sign In"></asp:button></td>
						<td align="left">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
						<td align="left"></td>
					</tr>
				</table>
				<table id="TableMessage" style="border-color: #F0F0F0; BORDER-TOP-STYLE: dotted; BORDER-RIGHT-STYLE: dotted; BORDER-LEFT-STYLE: dotted; BORDER-BOTTOM-STYLE: dotted"
					width="50%" runat="server">
					<tr>
						<td><asp:label id="lblMessage1" runat="server" ForeColor="#C04000" BorderColor="White"></asp:label></td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td width="800" height="22">
				<table>
					<tr>
						<td align="left"><asp:label id="lblMessage" runat="server"></asp:label></td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td width="800" height="26"></td>
		</tr>
		<tr>
			<td>
				<table width="30%" align="left" height="638">
					<tr>
						<td align="left"></td>
					</tr>
				</table>
				<table id="TableContacts" style="MARGIN-BOTTOM: 7px; BORDER-STYLE: solid; border-color: #A0A0A0; border-width: 1.5px"
					height="638" cellSpacing="0" cellPadding="1" width="70%" bgColor="#f5f5f5" border="0">
					<tr>
						<td>&nbsp;</td>
					</tr>
					<tr>
						<td colSpan="2"><font color="darkblue"><i><STRONG>NDB New Account Set Up, Password and/or 
										Reactivate Account Request and Program Contacts for Questions:</STRONG></i></font>
							<br>
							&nbsp;
						</td>
					</tr>
					<tr>
						<td colSpan="2" height="8">
							<ul>
								<li>
									<STRONG>New Account Set Up: <A href="NDB Auth Form.pdf" target="_blank">Download NDB Authorization Form</A></STRONG>
									<br>
                                    <STRONG>Email completed form to: <A href="mailto:SM.FN.NDB_Access@usda.gov">SM.FN.NDB_Access@usda.gov</A></STRONG>
									<br>
								&nbsp;
								<li>
									<STRONG>Password Reset and/or Reactivate Account Request:
										<br>
										<font color="darkblue"><A href="mailto:SM.FN.NDB_Access@usda.gov">
												SM.FN.NDB_Access@usda.gov</A></font></STRONG>
									<br>
								&nbsp;
								<li>
									<STRONG>NDB Contacts by Program:</STRONG><br>
									<i>(Click on the contact name to initiate an e-mail)</i>
								</li>
							</ul>
						</td>
					</tr>
					<tr style="MARGIN-TOP: 0px">
						<td>
							<table style="MARGIN-LEFT: 20px; MARGIN-RIGHT: 30px; border-top: 1px solid #F0F0F0; border-left: 1px solid #F0F0F0; border-right: 1px solid #A0A0A0;border-bottom: 1px solid #A0A0A0;" height="200" cellSpacing="1" cols="6"
								cellPadding="1" width="480" align="left" border="1">
								<TR align="center">
									<%--<TD width="185" bgColor="activeborder" height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">Program</TD>
									<TD width="105" bgColor="activeborder" height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">Contact</TD>
									<TD width="190" bgColor="activeborder" height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">Phone Number/<br />
                                        Fax Number</TD>--%>
                                   <TD  bgColor=#C0C0C0 height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">Program</TD>
									<TD bgColor=#C0C0C0 height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2">Contact</TD>
									<%--<TD width="190" bgColor=#C0C0C0 height="51" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">Phone Number/<br />
                                        Fax Number</TD>--%>
								</TR>
								<TR align="center">
									<TD height="40" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">Child Nutrition <b>(CN)</b></TD>
									<TD height="45" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2"><font color="darkblue"><A href="mailto:Karen.meade@usda.gov">Karen Meade</A></font></TD>
									<%--<TD width="190" height="48" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">(703) 605-0497
                                      <br></br>
                                    </TD>--%>
								</TR>
								<TR align="center">
									<TD height="45" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">Supplemental Nutrition<br>
										Assistance Program <b>(SNAP)</b>
										<br>
									</TD>
									<TD height="40" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2"><font color="darkblue"><A href="mailto:Angela.truax@usda.gov">Angela Truax</A></font></TD>
									<%--<TD width="190" height="82" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">(703) 305-2109
                                     <br>(855) 767-1884 (fax)</br>
                                    </TD>--%>
								</TR>
								<TR align="center">
									<TD height="45" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">Women, Infants and Children
										<br>
										<b>(WIC, FMNP &amp; SFMNP)</b>
										<br>
									</TD>
									<TD height="40" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2"><A href="mailto:candy.mountjoy@usda.gov">Candy Mountjoy</A></FONT></TD>
									<%--<TD width="190" height="85" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">(703) 305-2113
                                     <br>(855) 651-8054 (fax)</br>
                                    </TD>--%>
								</TR>
								<TR align="center">
									<TD height="40" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">Food Distribution
										<br>
										<b>(CSFP, FDPIR &amp; TEFAP)</b>
										<br>
									</TD>
									<TD height="40" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2"><A href="mailto:Tim.Kreh@usda.gov">Tim Kreh</A></FONT></TD>
									<%--<TD width="190" height="70" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">(703) 305-2178
                                    <br>(855) 651-8057 (fax)</br>
                                    </TD>--%>
								</TR>
								<TR align="center">
									<TD style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style3">NDB System Administrator-
										<br>
										NDB General System Issues and Enhancement suggestions.
									</TD>
									<TD style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; " class="auto-style2"><font color="darkblue"><A href="mailto:Tim.Kreh@usda.gov">Tim Kreh 
												</A></font></TD>
									<%--<TD width="190" height="70" style="border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0; ">(703) 305-2339
										<br>(855) 823-1874 (fax)</br>
										<br>
										Fax <A href="NDB Auth Form.pdf" target="_blank">NDB Authorization Form </A>to:<br>
										(855) 823-1874 
 
									</TD>--%>
								</TR>
							</table>
						</td>
					</tr>
					<tr>
						<td>&nbsp;</td>
					</tr>
				</table>
				&nbsp;
				<asp:label id="lblPasswordFootnote2" runat="server" Visible="False" ForeColor="darkblue" Width="384px">
					<!--* Please enter a password that:<br>&nbsp;&nbsp;&nbsp;1) is at least 8 characters in length<br>&nbsp;&nbsp;&nbsp;2) does not contain blank space(s)<br>&nbsp;&nbsp;&nbsp;3) includes at least 3 of the following four types of characters:<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Lowercase letters (a-z)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Uppercase letters (A-Z)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Numbers (0-9)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Special characters (e.g., !@#$%^&amp;*?)--></asp:label></td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<script language="javascript">
function LTrim(str) {
	for (var i=0; str.charAt(i)==" "; i++);
	return str.substring(i, str.length);
}
function RTrim(str) {
	for (var i=str.length-1; str.charAt(i)==" "; i--);
	return str.substring(0, i+1);
}
function Trim(str) {
	return LTrim(RTrim(str));
}

var vMessage = document.getElementById("lblMessage");

function ValidatePassword(password) {
	var vTypeCount = 0;
	var msg = "\n\nPlease enter a password that:\n";
	msg += "1) is at least 12 characters in length\n";	//CER 1425 from 8 chars to 12 chars
	msg += "2) does not contain blank space(s)\n";
//	msg += "3) includes at least 3 of the following four types of characters:\n";
	msg += "3) includes at least one of the each following three types of characters:\n";
	msg += "    Lowercase letters (a-z)\n";
	msg += "    Uppercase letters (A-Z)\n";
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

	//CER 1425 for 8 chars to 12 chars
	if (password.length < 12){
		alert("Password must be at least 12 characters in length." + msg);
		return false;
	}
	
	/*******************************************************
	re = /^[a-zA-Z]/
	if (!re.test(password)){
		alert("Password must begin with a letter." + msg);
		return false;
	}
	*******************************************************/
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

var vNewPassword = document.forms.frmSignIn.NewPassword;
var vConfirmPassword = document.forms.frmSignIn.ConfirmPassword;

function ValidateChangePassword(){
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
</script>
