<%@ Page language="c#" Codebehind="SignIn.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.SignIn" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN" >
<HTML>
	<HEAD>
        <meta http-equiv="X-UA-Compatible" content="IE=11" />
		<title>Ndb8.2 - Log On</title>
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="C#" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<link href="<%= Request.ApplicationPath %>/stylesheets/default.css" type="text/css" rel="StyleSheet">
	</HEAD>
	<body MS_POSITIONING="GridLayout">
		<form id="Form1" method="post" runat="server">
			<table cellSpacing="0" cellPadding="0" width="100%" border="0">
				<tr>
					<td height="36"><IMG height="36" src="<%= Request.ApplicationPath %>/images/title.gif" width="400"></td>
				</tr>
			</table>
			<br>
			<br>

<!--			<TABLE style="LEFT: 40px; BORDER-TOP-STYLE: ridge; BORDER-RIGHT-STYLE: ridge; BORDER-LEFT-STYLE: ridge; BORDER-BOTTOM-STYLE: ridge"-->
			<TABLE style="LEFT: 40px; BORDER-STYLE: solid; border-color: #A0A0A0; border-width: 1.5px"
				height="50%" width="800" align="center" border="0">
				<tr>
					<td></td>
				</tr>
				<tr>
					<td></td>
				</tr>
				<TR align="center">
					<TD><STRONG><font size="4">Official Warning</font></STRONG>
					</TD>
				</TR>
				<TR align="center">
					<TD>&nbsp;
					</TD>
				</TR>
				<TR align="left">
					<td style="FONT-SIZE: 80%">
						<ul style="MARGIN-LEFT: 20px; MARGIN-RIGHT: 30px">
							<li>
								You are accessing a U.S. Government information system, which includes (1) this 
								computer, (2) this computer network, (3) all computers connected to this 
								network, and (4) all devices and storage media attached to this network or to a 
								computer on this network. This information system is provided for U.S. 
								Government-authorized use only.
								<br>
							&nbsp;
							<li>
								Unauthorized or improper use of this system may result in disciplinary action, 
								as well as civil and criminal penalties.
								<br>
							&nbsp;
							<li>
								By using this information system, you understand and consent to the following:
								<br>
								&nbsp;
								<ul>
									<li>
										You have no reasonable expectation of privacy regarding any communications or 
										data transiting or stored on this information system. At any time, the 
										government may for any lawful government purpose monitor, intercept, search and 
										seize any communication or data transiting or stored on this information 
										system.
										<br>
									&nbsp;
									<li>
										Any communications or data transiting or stored on this information system may 
										be disclosed or used for any lawful government purpose.
										<br>
									&nbsp;
									<li>
										Your consent is final and irrevocable. You may not rely on any statements or 
										informal policies purporting to provide you with any expectation of privacy 
										regarding communications on this system, whether oral or written, by your 
										supervisor or any other official, except USDA's Chief Information Officer.</li></ul>
							</li>
						</ul>
					</td>
				</TR>
				<tr align="center">
					<td>
						<asp:Button Runat="server" ID="btnAgree" cssclass="ndbButton" Text="I Agree" onclick="btnAgree_Click"></asp:Button>
					</td>
				</tr>
				<TR align="center">
					<TD>&nbsp;
					</TD>
				</TR>
			</TABLE>
		</form>
	</body>
</HTML>
