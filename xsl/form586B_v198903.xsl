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
<xsl:variable name="Revision" select = "/Submissions/Submission/Revision"> 
</xsl:variable> 
<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />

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
	margin:.75in .0in .5in .0in;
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
	width:515pt}
tr
	{mso-height-source:userset;
	height:10.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:8pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:3pt;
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

<body>
<table width = "526pt" >
	<col style="width:87pt"/>
	<col style="width:100pt"/>
	<col style="width:97pt"/>
	<col style="width:63pt"/>
	<col style="width:37.5pt"/>
	<col style="width:25.5pt"/>
	<col style="width:29.5pt"/>
	<col style="width:33.5pt"/>
	<col style="width:63pt"/>

<tr style='height:11pt'>
	<td colspan='9' style='text-align:right;font-size:7pt;border:none;padding:1pt;'>FORM APPROVED OMB. NO. 0584-0293</td>
</tr>
  <tr style='height:29pt'> 
    <td colspan="2" style='border:none;border-right:.5pt solid;border-top:2pt solid;text-align:center;font-size:7pt;'>U.S. DEPARTMENT OF AGRICULTURE<br/>Food and Consumer Service</td>
    <td colspan="5" rowspan="5" style='border-bottom:1.2pt solid;border-top:2pt solid'>Public reporting burden for this collection of information is estimated to average 75 minutes per response, including 
		the time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing and reviewing the collection of information.
		send comments regarding this burden estimate or any other aspect of this collection of information, including suggestions for reducing the burden, 
		to Department of Agriculture, Clearance Officer, OIRM, Room 404-W, Washington, D.C. 20250; and to the Office of Management and Budget, Paperwork Reduction Project 
		(OMB #0584-0293), Washington, D.C. 20503</td>
	<td colspan="2" rowspan="2" style='border-right:none;border-top:2pt solid;'>LETTER OF CREDIT NUMBER: <br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/></span></td>
  </tr>
  <tr style='height:21pt'> 
	<td colspan="2" rowspan="2" style='border-left:none;border-bottom:none;border-top:none;text-align:center;font-size:10pt;font-weight:bold;'>QUARTERLY REPORT OF MONTHLY<br/>MEAL COUNTS FOR TITLE VI</td>
  </tr>
  <tr style='height:15pt'> 
  	<td colspan="2" rowspan="2" style='border-right:none;'>1. STATE: <br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
  	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
  	</span></td>
  </tr>
  <tr style='height:13pt'> 
	<td colspan="2" rowspan="2" style='border-left:none;border-top:none;border-bottom:1.2pt solid;text-align:center;font-size:9pt;font-weight:bold;'>Nutrition Program for the Elderly</td>
  </tr>
  <tr style='height:35.5pt'> 
    <td colspan="2" style='border-right:none;border-bottom:1.2pt solid;'>2. FISCAL YEAR: <br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span></td>
  </tr>
  <tr style='height:20pt'> 
    <td style='border-left:none;border-bottom:none;'>3. REPORT QUARTER</td>
    <td rowspan="2" style='border-bottom:none;'>4. TYPE OF SUBMISSION</td>
    <td style='border:none;'>&#160;</td>
    <td colspan="6" style='border:none;font-size:9pt;text-align:center;'>MONTHLY DATA - NUMBER OF MEALS SERVED</td>
  </tr>
 <tr style='height:14pt'>
  	<td rowspan="4" style='border-left:none;font-size:7pt;border-top:none;mso-text-control:shrinktofit;'>
	<xsl:choose>
   		<xsl:when test="/Submissions/Submission/Time/ForCYMonth/@CalendarMonth='12'">
			&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_ OCT NOV DEC<br/><br/>&#160;___ JAN FEB MAR<br/><br/>&#160;___ APR MAY JUN<br/><br/>&#160;___ JUL AUG SEP
   		</xsl:when>
		<xsl:when test="/Submissions/Submission/Time/ForCYMonth/@CalendarMonth='3'">
			&#160;___ OCT NOV DEC<br/><br/>&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_ JAN FEB MAR<br/><br/>&#160;___ APR MAY JUN<br/><br/>&#160;___ JUL AUG SEP
		</xsl:when>
		<xsl:when test="/Submissions/Submission/Time/ForCYMonth/@CalendarMonth='6'">
			&#160;___ OCT NOV DEC<br/><br/>&#160;___ JAN FEB MAR<br/><br/>&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_ APR MAY JUN<br/><br/>&#160;___ JUL AUG SEP
		</xsl:when>
		<xsl:when test="/Submissions/Submission/Time/ForCYMonth/@CalendarMonth='9'">
			&#160;___ OCT NOV DEC<br/><br/>&#160;___ JAN FEB MAR<br/><br/>&#160;___ APR MAY JUN<br/><br/>&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_ JUL AUG SEP
		</xsl:when>
   		<xsl:otherwise>
			&#160;___ OCT NOV DEC<br/><br/>&#160;___ JAN FEB MAR<br/><br/>&#160;___ APR MAY JUN<br/><br/>&#160;___ JUL AUG SEP
   		</xsl:otherwise>
	</xsl:choose>
	</td>
    <td style='border:none;'>&#160;</td>
    <td style='text-align:center;'>Month 1</td>
    <td colspan="2" style='text-align:center;'>Month 2</td>
    <td colspan="2" style='text-align:center;'>Month 3</td>
    <td style='text-align:center;border-right:none;'>Total</td>
  </tr>
  <tr style='height:20pt'> 
  	<xsl:choose>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='Agency' and /Submissions/Submission/Time/@Level='Month'">
		<xsl:if test="/Submissions/Submission/Revision = '0'">
			<td rowspan="3" style='font-size:7pt;border-top:none;'>&#160;&#160;&#160;&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_ORIGINAL<br/><br/>&#160;&#160;&#160;&#160;___REVISION</td>
		</xsl:if>
		<xsl:if test="/Submissions/Submission/Revision != '0'">
			<td rowspan="3" style='font-size:7pt;border-top:none;'>&#160;&#160;&#160;&#160;___ORIGINAL<br/><br/>&#160;&#160;&#160;&#160;_<span style='text-decoration:underline;font-weight:bold;'>X</span>_REVISION <span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span></td>
		</xsl:if>
		</xsl:when>
		<xsl:otherwise>
			<td rowspan="3" style='font-size:7pt;border-top:none;'>&#160;&#160;&#160;&#160;___ORIGINAL<br/><br/>&#160;&#160;&#160;&#160;___REVISION</td>
		</xsl:otherwise>
	</xsl:choose>

    <td style='border:none;font-size:9pt;'>5. Congregate Meals</td>
	<td style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
	<td colspan="2" style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
	<td colspan="2" style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
	<td style='border-right:none;vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:20pt'> 
    <td style='border:none;font-size:9pt;'>6. Delivered Meals</td>
    <td style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='vertical_align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td style='border-right:none;vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
  </tr>
    <tr style='height:20pt'> 
    <td style='border:none;font-size:9pt;border-bottom:.5pt solid #c0c0c0;'>7. Total</td>
    <td style='vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td style='border-right:none;vertical_align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:19pt'> 
    <td colspan="3" style='border:none;border-right:.5pt solid;'>8. INDIAN TRIBAL ORGANIZATION</td>
    <td colspan="6" rowspan="2" style='border-right:none;'>9. COMMENTS<br/><xsl:value-of select="/Submissions/Submission/Remarks"/></td>
  </tr>
  <tr style='height:94pt'> 
    <td colspan="3" style='border:none;border-bottom:.5pt solid;font-size:7pt;font-weight:bold;margin-left:1em'>
   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
			<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@Address1) &gt; 0"><br/><xsl:value-of select="/Submissions/Submission/Geographic/Agency/@Address1"/></xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@Address2) &gt; 0"><br/><xsl:value-of select="/Submissions/Submission/Geographic/Agency/@Address2"/></xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@Address3) &gt; 0"><br/><xsl:value-of select="/Submissions/Submission/Geographic/Agency/@Address3"/></xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@Address4) &gt; 0"><br/><xsl:value-of select="/Submissions/Submission/Geographic/Agency/@Address4"/></xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@City) &gt; 0"><br/><xsl:value-of select="/Submissions/Submission/Geographic/Agency/@City"/>,&#160;</xsl:if>
			<xsl:value-of select="/Submissions/Submission/Geographic/Agency/@State"/>&#160; 
			<xsl:value-of select="/Submissions/Submission/Geographic/Agency/@Zip"/>
		</xsl:if>
    </td>
  </tr>
  <tr style='height:34.0pt'> 
    <td colspan="7" style='border-left:none;'>10. SIGNATURE/TITLE OF PROGRAM OFFICIAL</td>
    <td colspan="2" style='border-right:none;'>11. DATE:<br/>&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></span></td>
  </tr>
    <tr style='height:34.0pt'> 
    <td colspan="2" style='border-left:none;border-bottom:2pt solid;'>STAMP DATE<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/StampDate"/></span></td>
    <td colspan="3" style='border-bottom:2pt solid;'>LAST UPDATED BY<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span></td>
    <td colspan="4" style='border-right:none;border-bottom:2pt solid;'>LAST UPDATED ON<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span></td>
  </tr>
  <tr style='height:12.0pt'> 
    <td colspan="5" style='padding:1pt;border:none;font-size:7pt;'>FCS-586B (3-89)</td>
    <td colspan="4" style='padding:1pt;border:none;text-align:right;font-size:7pt;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/></td>
  </tr>
  <tr style='height:12.0pt'> 
    <td colspan="6" style='padding:1pt;border:none;font-size:7pt;'>NDB Electronic Version</td>
    <td colspan="3" style='padding:1pt;border:none;text-align:right;font-size:7pt;'>Page 1 of 1</td>
  </tr>
</table>
</body>
</html>

</xsl:template>
</xsl:stylesheet>
