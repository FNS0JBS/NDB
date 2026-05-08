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
	margin:.5in .0in .25in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:533pt;}
tr
	{mso-height-source:userset;
	height:14.0pt;}
col
	{mso-width-source:userset;
	width:60pt;}
br
	{mso-data-placement:same-cell;}

td
	{font-size:9pt;
	font-family:Arial, sans-serif;
	border:0pt solid;
	padding:2pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"#,##0_);\(#,##0\)";
	vertical-align:top;
	mso-background-source:auto;
	mso-border-source:userset;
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

<table cellspacing="0" width="533pt">
 <col width="67.0pt" style="width:66pt"/>
 <col width="70.5pt" style="width:70pt"/>
 <col width="53.5pt" style="width:52pt"/>
 <col width="121.5pt" style="width:120pt"/>
 <col width="42.5pt" style="width:41pt"/>
 <col width="56.5pt" style="width:55pt"/>
 <col width="51.0pt" style="width:50pt"/>
 <col width="70.5pt" style="width:70pt"/>
  
<tr>
	<td colspan='8' style='text-align:right;height:10pt;vertical-align:bottom;font-size:7pt;padding:0pt;'></td>
</tr>
<tr style='height:14pt'>
  <td colspan="4" style='text-align:center;font-size:7pt;border-top:2pt solid #c0c0c0;border-right:1.2pt solid #c0c0c0;'>U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</td>
  <td colspan="2" style='font-size:7pt;border-top:2pt solid #c0c0c0;border-bottom:none'>FISCAL YEAR</td>
  <td colspan="2" style='font-size:7pt;border-top:2pt solid #c0c0c0;border-left:.5pt solid #c0c0c0;'>STATE AGENCY</td>
</tr>
<tr style='height:14pt'>
  <td colspan="4" rowspan='2' style='font-weight:bold;text-align:center;font-size:11pt;border-bottom:1.2pt solid #c0c0c0;border-right:1.2pt solid #c0c0c0;'>WIC FARMERS' MARKET NUTRITION <br/> PROGRAM REPORT</td>
  <td colspan='2' style='font-size:8pt;border-bottom:0.5pt solid #c0c0c0;border-right:0.5pt solid #c0c0c0;font-weight:bold;'>
  	<xsl:if test="/Submissions/Submission/Geographic/@Level!=''" >
  		FY <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
  	</xsl:if>
  	<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
		, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
	</xsl:if>
  </td>
  <td colspan='2' style='font-size:8pt;border-bottom:1.2pt solid #c0c0c0;font-weight:bold;'>
      	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></td>
</tr>
<tr style='height:28pt;'>
	<td colspan='2' style='font-size:7pt;border:0.5pt solid #c0c0c0;border-bottom:1.2pt solid #c0c0c0;'>7-DIGIT CODE<br/><span style='font-size:8pt;font-weight:bold;'>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
	</span></td>    
    <td colspan='2' style='font-size:7pt;border:0.5pt solid #c0c0c0;border-bottom:1.2pt solid #c0c0c0;border-right:none;'>
    UNIVERSAL IDENTIFIER NUMBER<br/><span style='font-size:8pt;font-weight:bold;'>
      <xsl:value-of select="/Submissions/Submission/Agency/@DUNSNumber"/>
    </span>
  </td>
</tr>


<tr style='height:21pt'>
  <td colspan='8' style='font-weight:bold;text-decoration:underline;vertical-align:bottom'>PROFILE OF RECIPIENTS</td>
</tr>
 <tr style='height:31pt;'>
  <td colspan='8' style='vertical-align:bottom;'>Total number of <b>WIC</b> recipients who received FMNP coupons (Funded by either <b>Federal or non-Federal funds</b>)
  <br/>during the year:</td>
 </tr>
 <tr style='height:25pt'>
  <td colspan='8'>&#160;</td>
 </tr>
 
 <tr>
  <td colspan='2' style='text-align:right;'>1)</td>
  <td colspan='3'>Pregnant Women</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>2)</td>
  <td colspan='3'>Breastfeeding Women</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>3)</td>
  <td colspan='3'>Postpartum Women</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>4)</td>
  <td colspan='3'>Infants</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>5)</td>
  <td colspan='3'>Children</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>6)</td>
  <td colspan='3'>Total <b>WIC</b> Recipients</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>7)</td>
  <td colspan='3'>Households</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
 <tr style='height:52pt'>
  <td colspan='8' style='vertical-align:middle'>Total number of <b>Non-WIC</b> recipients who received FMNP coupons supported by non-Federal funds, if any</td>
 </tr>
 <tr>
  <td colspan='2' style='text-align:right;'>8)</td>
  <td colspan='3'>Children</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>9)</td>
  <td colspan='3'>Elderly</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>10)</td>
  <td colspan='3'>Other</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td colspan='2' style='text-align:right;'>11)</td>
  <td colspan='3' rowspan='2'>Total <b>non-WIC</b> recipients of <br/><b>non-Federal</b> benefits</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr style='height:30pt'>
  <td colspan='8'>&#160;</td>
 </tr>
   <tr>
  <td colspan='2' style='text-align:right;'>12)</td>
  <td colspan='3' rowspan='2'><b>Total number of recipients<br/>(WIC and non-WIC)</b></td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr style='height:30pt'>
  <td colspan='2'>&#160;</td>
  <td colspan='3'>(line 6 plus line 11)</td>
 </tr>
 <tr style='height:25pt'>
  <td colspan='8' style='font-weight:bold;text-decoration:underline'>PROFILE OF VENDORS</td>
 </tr>
  <tr>
  <td style='text-align:right;'>13)</td>
  <td colspan='4'>Number of authorized farmers</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
  <tr>
  <td style='text-align:right;'>14)</td>
  <td colspan='4'>Number of authorized farmers' markets</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
   <tr>
  <td style='text-align:right;'>15)</td>
  <td colspan='4'>Number of authorized farm or roadside stands, if any</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  <td>&#160;</td>
 </tr>
 <tr style='height:56pt'>
  <td colspan='8' style='font-weight:bold;text-decoration:underline;vertical-align:middle'>FMNP ISSUANCE AND REDEMPTION SUMMARY</td>
 </tr>
 <tr>
  <td style='text-align:right;'>16)</td>
  <td colspan='4'>Total value of coupons issued (Federal + non-Federal)</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;mso-number-format:"$#,##0";'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='1']/@Value,'$#,###','number')"/></td>
  <td>&#160;</td>
 </tr>
 <tr>
  <td style='text-align:right;'>17)</td>
  <td colspan='4'>Total value of coupons redeemed (Federal + non-Federal)</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;color:blue;font-weight:bold;mso-number-format:"$#,##0";'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='1']/@Value,'$#,###','number')"/></td>
  <td>&#160;</td>
 </tr>
 <!--
 <tr>
  <td style='text-align:right;'>18)</td>
  <td colspan='4'>Redemption Rate:</td>
  <td colspan='2' style='border:0.5pt solid #c0c0c0;text-align:right;mso-number-format:"#,##0.00";'><xsl:value-of select="format-number(round(/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='1']/@Value*100),'#,###.00','number')"/></td>
  <td>&#160;</td>
 </tr>
 -->
<tr><td colspan='8' style='height:30pt'>&#160;</td></tr>
<tr style='height:35pt'>
  <td colspan='3' style='font-size:8pt;border:0.5pt solid #c0c0c0;border-left:none' >SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL<br/><span style='font-weight:bold;'></span></td>
  <td colspan='3' style='font-size:8pt;border:0.5pt solid #c0c0c0'>NAME OF AUTHORIZED CERTIFY OFFICIAL<br/><span style='font-size:6pt;font-style:italic'>(Please print or type)</span>
	<br/><span style='font-weight:bold;'></span></td>
  <td colspan='2' style='font-size:8pt;border:0.5pt solid #c0c0c0;border-right:none;'>
     DATE:<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></span>
  </td>
 </tr> 
<tr style='height:30pt'>
  <td colspan='3' style='font-size:8pt;border:.5pt solid #c0c0c0;border-bottom:2pt solid #c0c0c0;border-left:none'>
     STAMP/CERTIFY DATE<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/StampDate"/></span>
  </td>
    <td colspan='3' style='font-size:8pt;border:.5pt solid #c0c0c0;border-bottom:2pt solid #c0c0c0;'>
     LAST UPDATED BY<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span>
  </td>
  <td colspan='2' style='font-size:8pt;border:.5pt solid #c0c0c0;border-bottom:2pt solid #c0c0c0;border-right:none'>
     LAST UPDATED ON<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span>
  </td>
 </tr>
 <tr style="height:12pt">
    <td colspan="3" style='border:none;font-size:7pt;padding:.5pt'>FORM FNS-203 (10-03)</td>
    <td  colspan="3" rowspan="2" style='border:none;font-size:7pt;padding:.5pt;text-align:center;vertical-align:middle;font-size:20pt;font-weight:bold;border-right:none;border-left:none;'>
      SBU
    </td>
    <td colspan='2' style='text-align:right;border:none;font-size:7pt;padding:.5pt'>
      Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
  </tr>
  <tr style="height:12pt">
    <td colspan="3" style='border:none;font-size:7pt;padding:.5pt'>NDB Electronic Version</td>
    <td colspan="2" style='text-align:right;border:none;font-size:7pt;padding:.5pt'>Page 1 of 1</td>
  </tr>
 
 
</table>
</body>
</html>
</xsl:template>

</xsl:stylesheet>