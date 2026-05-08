<%@ Page language="c#" Codebehind="ElementDefinition.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.ElementDefinition" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN" >
<HTML>
	<HEAD>
		<title>ElementDefinition</title>
		<meta name="vs_showGrid" content="True">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="C#" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<LINK href="/Ndb8.1/stylesheets/default.css" type="text/css" rel="StyleSheet">
		<LINK href="/Ndb8.1/stylesheets/xmenu.css" type="text/css" rel="StyleSheet">
	</HEAD>
	<body MS_POSITIONING="GridLayout">
		<form id="Form1" method="post" runat="server">
			<TABLE id="Table2" style="Z-INDEX: 101; LEFT: 3px; POSITION: absolute; TOP: 2px" cellSpacing="1"
				cellPadding="1" width="300" border="0">
				<TR>
					<TD style="FONT-WEIGHT: bold; WIDTH: 300px" colspan="2" align ="center"><h1>Data Definition USDA/FNS</h1></TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2" bgcolor="#6699cc">Program</TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2"><%= programName %></TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2" bgcolor="#6699cc">Description</TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2"><%= elementDescription %></TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2" bgcolor="#6699cc">Definition</TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2"><%= elementDefinition %></TD>
				</TR>
                <TR>
					<TD style="WIDTH: 300px" colspan="2" bgcolor="#6699cc">Element ID</TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2"><%= elementId %></TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2" bgcolor="#6699cc">Note</TD>
				</TR>
				<TR>
					<TD style="WIDTH: 300px" colspan="2"><%= elementNote %></TD>
				</TR>
				<TR/>
					<TD style="WIDTH: 300px" colspan="2" align="center"><input type="button" OnClick="window.close();" class="ndbButton" value="Close"></input></TD>
				</TR>
			</TABLE>
		</form>
	</body>
</HTML>
