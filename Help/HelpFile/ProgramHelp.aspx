<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="ProgramHelp.aspx.cs" Inherits="Ndb8.Help.HelpFile.ProgramHelp" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <title>Program</title>
    <link href="../../stylesheets/default.css" type="text/css" rel="StyleSheet">
    <script type="text/javascript" src="../../scripts/jquery.js"></script>
    <style type="text/css">
        .auto-style1 {
            width: 484px;
        }
    </style>
</head>
    <script language="javascript" src="../scripts/tooltip.js"></script>
    <script type="text/javascript">
    $(document).ready(function () {
        $('.hideTr').hide();
        $('[data-toggle="toggle"]').click(function () {
            if ($(this).parents().next(".hideTr").is(':visible')) {
                $(this).parents().next('.hideTr').hide();
                //$(".plusminus[id='" + $(this).children().children().attr("id")+"']").text('+');
                $(".plusminus" + $(this).children().children().attr("id")).text('+');
                $(this).css('background-color', '#dddddd');
            }
            else {
                $(this).parents().next('.hideTr').show();
                $(".plusminus" + $(this).children().children().attr("id")).html('&nbsp;' + "-");//text("-").append("    ");
                $(this).css('background-color', '#c1eaff ');
            }
        });
    });
    

</script>  
<body style="margin: 5px">
    <form id="frm" method="post" runat="server">
    <table cellspacing="0" cellpadding="0" width="100%" border="0" id="Table1">
        <tr>
            <td>
                <h3>
                    Use "%" to denote wildcard to locate FNS Programs. For example, "SNAP%" will return
                    all SNAP projects. Eligible programs include:</h3>
            </td>
        </tr>
    </table>
    <br>
    <table width="100%" border="0" style="border-right: black 2px solid; border-top: black 2px solid;
        border-left: black 2px solid; border-bottom: black 2px solid">
        <tr style="border-top-style: solid; border-right-style: solid; border-left-style: solid;
            border-bottom-style: solid">
            <th bgcolor="#999999" width="20%">
                Program
            </th>           
            <th bgcolor="#999999">
                Description
            </th>
        </tr>
        <tr  data-toggle="toggle" style="cursor:pointer" bgcolor="#dddddd">  
        <td >  
            <p id="CN" >  
                <b>  
                    <span class="plusminusCN" >+</span>    
                    <span lang="EN-IN">CN</span></b></p>  
        </td>  
        <td>
            <b>
                &nbsp;Child Nutrition Programs (CN, FS)
            </b>
        </td>  
          
    </tr>
        <tbody class="hideTr"> 
            <td colspan="2">
                <asp:datagrid id=CNProgramGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("ProgramId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "ProgramName").ToString() %>'></asp:HyperLink>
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
         </tbody>
        <tr  data-toggle="toggle" style="cursor:pointer" bgcolor="#dddddd">  
        <td >  
            <p id="FD" >  
                <b>  
                    <span class="plusminusFD" >+</span>    
                    <span lang="EN-IN">FD </span></b></p>  
        </td>  
        <td><b>&nbsp;Food Distribution (CSFP, FD, FDPIR, TEFAP) Programs</b></td>
          
    </tr>
        <tbody class="hideTr"> 
            <td colspan="2">
                <asp:datagrid id=FDProgramGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("ProgramId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "ProgramName").ToString() %>'></asp:HyperLink>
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
            </tbody>
<tr  data-toggle="toggle" style="cursor:pointer" bgcolor="#dddddd">  
        <td >  
            <p id="SNAP" >  
                <b>  
                    <span class="plusminusSNAP" >+</span>    
                    <span lang="EN-IN">SNAP </span></b></p>  
        </td>  
        <td>
            <b>
                &nbsp;SNAP Programs
            </b>

        </td>  
          
    </tr>
         <tbody class="hideTr"> 
             <td colspan="2">
                <asp:datagrid id=SNAPProgramGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("ProgramId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "ProgramName").ToString() %>'></asp:HyperLink>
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
             </tbody>
        <tr  data-toggle="toggle" style="cursor:pointer" bgcolor="#dddddd">  
        <td >  
            <p id="WIC" >  
                <b>  
                    <span class="plusminusWIC" >+</span>    
                    <span lang="EN-IN">WIC </span>  
                </b>  
            </p>  
        </td>  
        <td><b>&nbsp;WIC Programs</b></td>  
          
    </tr>
        <tbody class="hideTr">
            <td colspan="2">
                <asp:datagrid id=WICProgramGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("ProgramId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "ProgramName").ToString() %>'></asp:HyperLink>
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
            </tbody>


         <tr  data-toggle="toggle" style="cursor:pointer" bgcolor="#dddddd">  
        <td >  
            <p id="SEBT" >  
                <b>  
                    <span class="plusminusSEBT" >+</span>    
                    <span lang="EN-IN">S-EBT </span>  
                </b>  
            </p>  
        </td>  
        <td><b>&nbsp;S-EBT Programs</b></td>  
          
    </tr>

         <tbody class="hideTr">
            <td colspan="2">
                <asp:datagrid id=SEBTProgramGrid runat="server" ShowHeader="false" autogeneratecolumns="False"  
                    cellpadding="2" BorderColor="white" borderstyle="Solid" borderwidth="2px" backcolor="White" Width="100%" font-size="100%">
                    <ItemStyle BackColor="#dddddd"  bordercolor ="white" borderstyle="Solid" borderwidth="2px" Width="20%" font-size="100%">
</ItemStyle>
                    <Columns>
 
<asp:TemplateColumn ItemStyle-Font-Size="100%">
            <ItemTemplate>
                <ItemTemplate>
    <asp:HyperLink ID="HyperLink1" runat="server"
    NavigateUrl='<%#Eval("ProgramId", "javascript:putValue(\"{0}\",top.document.forms[0])")%>'
    Text='<%# DataBinder.Eval(Container.DataItem, "ProgramName").ToString() %>'></asp:HyperLink>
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
            </tbody>

        </table>


    <script type="text/javascript">
function putValue(str, parentForm) {
		parentForm.txtProgram.value = str;
}
</script>


        </form>
    </body>
</html>
