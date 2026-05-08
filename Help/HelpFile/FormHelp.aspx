<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="FormHelp.aspx.cs" Inherits="Ndb8.Help.HelpFile.FormHelp" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <title>Form</title>
    <link href="../../stylesheets/default.css" type="text/css" rel="StyleSheet">
</head>
<body>
    <form id="form1" runat="server">
        <table cellspacing="0" cellpadding="0" width="100%" border="0" id="Table1">
			<tr>
				<td>
					<h3>Use "%" to denote wildcard to locate FNS Forms. For example, "10%" will find 10 
						and 101. Eligible forms include:</h3>
				</td>
			</tr>
		</table>
		<br>
        <table width="100%" border="0" style="BORDER-BOTTOM:black 2px solid;BORDER-LEFT:black 2px solid;BORDER-TOP:black 2px solid;BORDER-RIGHT:black 2px solid">
            <tr style="BORDER-BOTTOM-STYLE:solid; BORDER-RIGHT-STYLE:solid; BORDER-TOP-STYLE:solid; BORDER-LEFT-STYLE:solid">
                <th bgcolor="#999999" width="20%">
                    Form
                </th>
                <th bgcolor="#999999">
                    Description
                </th>
            </tr>
            <td colspan="2">
            <asp:datagrid id=FormGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("FormId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "FormName").ToString() %>'></asp:HyperLink>
 </ItemTemplate>
            </ItemTemplate>
    </asp:TemplateColumn>
        <asp:BoundColumn DataField="Description" ReadOnly="True" HeaderText="Description">
<ItemStyle width="80%" Font-Size="100%" BackColor="#dddddd" bordercolor="white" borderstyle="Solid" borderwidth="2px">
</ItemStyle>
</asp:BoundColumn>
    </Columns>
                    </asp:datagrid>
                </td>
            </table>
		<script type="text/javascript">
function putValue(str, parentForm) {
		parentForm.txtForm.value = str;
}
		</script>
    </form>
</body>
</html>
