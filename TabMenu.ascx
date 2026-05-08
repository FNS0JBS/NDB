<%@ Control Language="c#" AutoEventWireup="True" Codebehind="TabMenu.ascx.cs" Inherits="Ndb8.Web.TabMenu" TargetSchema="http://schemas.microsoft.com/intellisense/ie5" %>
<!doctype html public "-//w3c//dtd html 4.0 transitional//en" > 
<html>
<head>
<meta http-equiv="X-UA-Compatible" content="IE=11" />
<!--<?x-ua-compatible content="IE=11" ?> --> 
<title>Ndb 8.2 - <%= Title %></title>
<link href="<%= Request.ApplicationPath %>/stylesheets/default.css" type="text/css" rel="StyleSheet">
<link href="<%= Request.ApplicationPath %>/stylesheets/xmenu.css" type="text/css" rel="StyleSheet">
<script type="text/javascript" src="<%= Request.ApplicationPath %>/scripts/xmenu.js"></script>
<script type="text/javascript" src="<%= Request.ApplicationPath %>/scripts/jquery.js"></script>    
</head>

<body style="margin: 5px" <%= onLoadFocus %>>

<script type="text/javascript">var menu = new WebFXMenuBar;<%= menuHtml %></script>

<table cellspacing="0" cellpadding="0" width="100%" border="0">
<tr>
<td height="36"><img src="<%= Request.ApplicationPath %>/images/title.gif" height="36" width="400"></td>
<td align="right" valign="top"><%= signOutLink %>&nbsp;&nbsp;</td>
</tr>
</table>

<table cellspacing="0" cellpadding="0" width="100%" border="0">
<tr><td><%= tabHtml %></td></tr>
</table>

<table class='onTab' cellspacing='0' cellpadding='0' width='100%' height='5' border='0'>
<tr><td height='5'></td></tr>
</table>

<table class='menuTop' cellspacing='0' cellpadding='0' width='100%' border='0'>
<tr><td height="18px"><script type='text/javascript'>document.write(menu);</script></td>
<td>&nbsp;</td>
<!--<td width='130' align="right"><%= myShortCut %></td>-->
</tr>
</table>
