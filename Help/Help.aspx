<%@ Page language="c#" Codebehind="Help.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Help.Help" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN" > 

<html>
<head>
	<title>Ndb 8.0 - Help</title>
</head>
<frameset rows="*,30, 0" frameborder="0" border="0">
	<frame name="help" marginwidth="5" src="<%= url %>" scrolling="auto" />
	<frame name="command" frameborder="no" border=0 src="HelpCommand.htm" scrolling="no" />
	<frame name="popupstore" />
</frameset>

<noframes>
</noframes>

</html>
