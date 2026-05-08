<?xml version="1.0"?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" 
      xmlns:msxsl="urn:schemas-microsoft-com:xslt" 
      xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" 
      xmlns:ndb="ndb" 
      xmlns:ms="urn:schemas-microsoft-com:xslt"
      xmlns:dt="urn:schemas-microsoft-com:datatypes"
      version="1.0">
<xsl:output method='html'/>
<xsl:param name="workbook"/>
<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />
<xsl:variable	name = "SubmissionCells"	select = "/Submissions/Submission/SubmissionData/SubmissionCell[@RowNumber != '4a' and @RowNumber != '4b']"> 
</xsl:variable> 

<xsl:template match='/'>

<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>
<meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
<meta name="ProgId" content="Excel.Sheet"/>
<xsl:text disable-output-escaping="yes">
&lt;style>
&lt;!--
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.5in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:500.0pt}
tr
	{mso-height-source:userset;
	height:16.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:8pt;
	font-family:Arial, sans-serif;
	border: 0.5pt solid #c0c0c0; 
	padding-left:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"#,##0_);\(#,##0\)";
	vertical-align:top;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	mso-rotate:0;}
--&gt;
&lt;/style>
</xsl:text>
<xsl:choose>
<xsl:when test="$workbook=1">
<xsl:text disable-output-escaping="yes">
&lt;!--[if gte mso 9]>
&lt;xml&gt;
 &lt;x:WorksheetOptions>
  &lt;x:FitToPage/>
  &lt;x:Print>
   &lt;x:ValidPrinterInfo/>
   &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
   &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
  &lt;/x:Print>
  &lt;x:Selected/>
  &lt;x:DoNotDisplayGridlines/>
 &lt;/x:WorksheetOptions>
&lt;/xml&gt;
&lt;![endif]--&gt;
</xsl:text>
</xsl:when>
<xsl:otherwise>
<xsl:text disable-output-escaping="yes">
&lt;!--[if gte mso 9]>
&lt;xml&gt;
 &lt;x:ExcelWorkbook>
  &lt;x:ExcelWorksheets>
   &lt;x:ExcelWorksheet>
    &lt;x:Name>Page&lt;/x:Name>
     &lt;x:WorksheetOptions>
      &lt;x:FitToPage/>
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
   &lt;/x:ExcelWorksheet>
  &lt;/x:ExcelWorksheets>
 &lt;/x:ExcelWorkbook>
&lt;/xml&gt;
&lt;![endif]--&gt;
</xsl:text>
</xsl:otherwise>
</xsl:choose>
</head>

<body link="blue" vlink="purple">

<table cellspacing="0">
 	<col style="mso-width-source:userset;width:125pt"/>
	<col style="mso-width-source:userset;width:125pt"/>
	<col style="mso-width-source:userset;width:125pt"/>
	<col style="mso-width-source:userset;width:125pt"/>
<tr>
	<td colspan='4' style='border-top:none;border-bottom:none;border-left:none;border-right:none;' height="20">&#160;</td>
</tr>
<tr style='mso-height-source:userset;height:25.0pt;font-weight:bold;'>
	<td colspan="4" style='text-align:center;border-top: 2pt solid;font-size:10pt;border-left:none;border-right:none;border-bottom:none;vertical-align:middle;'> 
     SUMMER CAMPS OF CHILDREN ANNUAL REPORT
	</td>
</tr>
<tr style='mso-height-source:userset;height:55.0pt;'>
	<td colspan="2" style='text-align:left;border-top:1.2pt solid;border-left:none;vertical-align:middle;font-size:9.0pt'>State ID Code&#160;<br/>
	   	<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
	
		<span style='font-weight:bold;font-size:8.0pt'>
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		<xsl:if test="string-length(/Submissions/Submission/DistributionAgency/@AgencyId) &gt; 0" >
		(<xsl:value-of select="/Submissions/Submission/DistributionAgency/@AgencyId"/>)&#160;</xsl:if>
		, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		</span>
		</xsl:if>
	</td>  
	<td colspan="2" style='border-top:1.2pt solid;text-align:left;vertical-align:middle;border-right:none;font-size:9.0pt;'>
		Fiscal Year&#160;<br/>
   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
		<span style='font-size:8.0pt'>
		<b><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></b>
		<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
		,&#160;Revision&#160;<b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		</xsl:if>
		</span>
		</xsl:if>
	</td>
</tr>
<tr style="height:55.0pt"> 
    <td colspan="2" style='vertical-align:bottom;border-left:none;font-size:9.0pt;vertical-align:middle;'>Estimated number of meals served to children during 12<br/> month period of the fiscal year</td>
	<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold;border-right:none;'>
	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
</tr>
<tr style="height:55.0pt">
    <td colspan="2" style='vertical-align:bottom;border-left:none;font-size:9.0pt;vertical-align:middle;'>Estimated average daily meals served 
    <span style='text-decoration:underline;'>times</span> number of <br/>days of operation during 12 month period of the fiscal year</td>
    <td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold;border-right:none;'>
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
</tr>
<tr style="height:25.0pt">
	<td style='font-size:8pt;border-left:none;'>
     SIGN DATE<span style='font-size:8pt;font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/SignDate"/></span>
	</td>
	<td style='font-size:8pt;'>
     STAMP DATE<span style='font-size:8pt;font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/StampDate"/></span>
	</td>
	<td style='font-size:8pt;'>
     LAST UPDATED BY<span style='font-size:8pt;font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span>
	</td>
	<td style='font-size:8pt;border-right:none;'>
     LAST UPDATED ON<span style='font-size:8pt;font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span>
	</td>
</tr>
<tr style="height:10.0pt">
	<td colspan="2" style='border-top:2.0pt solid;font-size:7pt;padding:1pt;border-right:none;border-bottom:none;border-left:none;'>FORM FNS 706-1 (10-87) Summer Camps Report</td>
	<td colspan='2' style='border-top:2.0pt solid;text-align:right;font-size:7pt;padding:1pt;border-right:none;border-bottom:none;border-left:none;'> 
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
	</td>
</tr>
<tr style="height:8.8pt">
	<td style='border:none;font-size:7pt;padding:1pt'>NDB Electronic Version
	</td>
	<td colspan="3" style='text-align:right;border:none;font-size:7pt;padding:1pt'>Page 1 of 1
	</td>
</tr>
</table>
</body>
</html>
</xsl:template>

</xsl:stylesheet>