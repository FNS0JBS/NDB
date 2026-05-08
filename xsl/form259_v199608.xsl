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
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:0pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:536.5pt}
tr
	{mso-height-source:auto;
	height:16.0pt}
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
	mso-number-format:"\#\,\#\#0";
    vertical-align:top;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	mso-rotate:0;}
--&gt;
&lt;/style>
</xsl:text>
<xsl:choose>
<xsl:when test="workbook=1">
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

<col style="mso-width-source:userset;width:48.0012pt"/>
<col style="mso-width-source:userset;width:33.8832pt"/>
<col style="mso-width-source:userset;width:62.1192pt"/>
<col style="mso-width-source:userset;width:19.7652pt"/>
<col style="mso-width-source:userset;width:96.0024pt"/>
<col style="mso-width-source:userset;width:19.7652pt"/>
<col style="mso-width-source:userset;width:96.0024pt"/>
<col style="mso-width-source:userset;width:19.7652pt"/>
<col style="mso-width-source:userset;width:96.0024pt"/>
<col style="mso-width-source:userset;width:36.7068pt"/>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="10" style='PADDING-BOTTOM:0;padding-right:0;vertical-align:bottom;text-align:right;border-top:none;
border-left:none;border-right:none;border-bottom:2.0pt solid;font-weight:bold;font-size:6pt;'>
FORM APPROVED OMB No. 0584-0015
</td>
</tr>

<tr style='mso-height-source:userset;height:13.5pt;'>
<td colspan="10" style='PADDING-BOTTOM:0;vertical-align:bottom;text-align:center;border-top-width:3;
border-left:none;border-right:none;border-bottom:none;font-weight:bold;FONT-SIZE:9pt;'>
U.S. DEPARTMENT OF AGRICULTURE - Food and Consumer Service
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="10" style='vertical-align:middle;text-align:center;
border-left:none;border-bottom:1.2pt solid;border-right:none;border-top:none;FONT-SIZE:12pt;font-weight:bold;'>
FOOD STAMP MAIL ISSUANCE REPORT
</td>
</tr>

<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="5" style='vertical-align:top;text-align:left;padding-top:0pt;
border-left:none;'>
1A. PROJECT AREA
<br/>&#160;&#160;&#160;&#160;&#160;&#160;       <span style='font-weight:bold;'> 
<xsl:value-of select="/Submissions/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='Agency']/Agency/@AgencyId"/>
</span>
</td>
<td colspan="5" style='vertical-align:top;text-align:left;padding-top:0pt;
border-RIGHT:none;'>
1B. OTHER ADMINISTRATIVE SUBDIVISION
</td>
</tr>

<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="5" style='vertical-align:middle;text-align:left;padding-top:0pt;
border-left:none;'>
2.&#160;&#160;   STATE<br/>&#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold;'>
<xsl:value-of select="/Submissions/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Geographic[@Level='Agency']/Agency/@Name"/>
</span>
</td>
<td colspan="5" style='vertical-align:top;text-align:left;padding-top:0pt;
border-RIGHT:none;'>
3.&#160;&#160;   PROJECT CODE<br/>&#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold;'>
<xsl:value-of select="substring(/Submissions/Program/@ProgramId,5,5)"/>

</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="5" style='vertical-align:middle;text-align:left;padding-top:0pt;
border-left:none;border-bottom:none;'>
4.&#160;&#160;   FISCAL YEAR<br/>&#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold;'>
<xsl:value-of select = "(/Submissions/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
</span> 
</td>
<xsl:variable name="test" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value"/>
<xsl:choose>
<xsl:when test="$test=1">
<td colspan="5" style='vertical-align:top;text-align:left;border-RIGHT:none;border-bottom:none;padding-top:0pt;'>
5.&#160;&#160;   METHOD OF MAIL ISSUANCE<br/>
&#160;&#160;&#160;&#160;  <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>  Direct&#160;&#160;&#160;&#160;&#160;&#160;       ___&#160;   Regular&#160;&#160;&#160;&#160;&#160;&#160;       ___&#160;   Both
  </td>
  </xsl:when>
 <xsl:when test="$test=2">
<td colspan="5" style='vertical-align:top;text-align:left;border-RIGHT:none;border-bottom:none;padding-top:0pt;'>
5.&#160;&#160;   METHOD OF MAIL ISSUANCE<br/>
&#160;&#160;&#160;&#160;     ___&#160;   Direct&#160;&#160;&#160;&#160;  <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>  Regular&#160;&#160;&#160;&#160;&#160;&#160;       ___&#160;   Both
  </td>
  </xsl:when>
 <xsl:when test="$test=3">
<td colspan="5" style='vertical-align:top;text-align:left;border-RIGHT:none;border-bottom:none;padding-top:0pt;'>
5.&#160;&#160;   METHOD OF MAIL ISSUANCE<br/>
&#160;&#160;&#160;&#160;     ___&#160;   Direct&#160;&#160;&#160;&#160;&#160;&#160;       ___&#160;   Regular&#160;&#160;&#160;&#160;  <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>  Both
  </td>
  </xsl:when> 
 <xsl:when test="$test=4">
  <td colspan="5" style='vertical-align:top;text-align:left;border-RIGHT:none;border-bottom:none;padding-top:0pt;'>
5.&#160;&#160;   METHOD OF MAIL ISSUANCE<br/>
  &#160;&#160;&#160;&#160;     __&#160;   Direct&#160;&#160;&#160;&#160;&#160;&#160;       __&#160;   Regular&#160;&#160;&#160;&#160;&#160;&#160;       __&#160;   Both 
  </td>
  </xsl:when>
  <xsl:otherwise>
  <td colspan="5" style='vertical-align:top;text-align:left;border-RIGHT:none;border-bottom:none;padding-top:0pt;'>
5.&#160;&#160;   METHOD OF MAIL ISSUANCE<br/>
  &#160;&#160;&#160;&#160;     __&#160;   Direct&#160;&#160;&#160;&#160;&#160;&#160;       __&#160;   Regular&#160;&#160;&#160;&#160;&#160;&#160;       __&#160;   Both 
  </td>
  </xsl:otherwise>
  </xsl:choose>
</tr>

<tr style='mso-height-source:userset;height:34.5pt;'>
<xsl:variable name="test" select="/Submissions/Time/ForCYMonth/@FiscalQuarter"/>
    <xsl:choose>
  <xsl:when test="$test=1">
  <td colspan="5" style='padding-top:0pt;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
6.&#160;&#160;   QUARTER<br/>
&#160;&#160;&#160;&#160;&#160;&#160;  <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>  October to December&#160;&#160;&#160;&#160;&#160;&#160;&#160;         ___&#160;   April to June<br/>&#160;&#160;&#160;&#160;&#160;&#160;      ___&#160;  January to March &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              ___&#160; July to September
</td>
  </xsl:when>
  <xsl:when test="$test='2'">
<td colspan="5" style='padding-top:0pt;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
6.&#160;&#160;   QUARTER<br/>
&#160;&#160;&#160;&#160;&#160;&#160;      ___&#160;  October to December&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           ___&#160;  April to June<br/>&#160;&#160;&#160;&#160;&#160;&#160;      <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>&#160;  January to March&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;             ___&#160;  July to September
</td>
  </xsl:when>
   <xsl:when test="$test='3'">
  <td colspan="3" style='padding-top:0pt;border-right:none;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
6.&#160;&#160;   QUARTER<br/>
&#160;&#160;&#160;&#160;&#160;&#160;  ___&#160;  October to December<br/>&#160;&#160;&#160;&#160;&#160;&#160;      ___&#160;  January to March
</td>
<td colspan="2" style='padding-top:0pt;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
<br/><span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>&#160;  April to June<br/>     ___&#160;  July to September
</td>
  </xsl:when>
  <xsl:when test="$test='4'">
<td colspan="5" style='padding-top:0pt;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
6.&#160;&#160;   QUARTER<br/>
&#160;&#160;&#160;&#160;&#160;&#160;  ___&#160;  October to December&#160;&#160;&#160;&#160;&#160;&#160;&#160;         ___&#160;   April to June<br/>&#160;&#160;&#160;&#160;&#160;&#160;      ___&#160;  January to March &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              <span style='text-decoration:underline;'>&#160;&#160;X&#160;&#160;</span>&#160; July to September
</td>
  </xsl:when>
  
  <xsl:otherwise>
  <td colspan="5" style='padding-top:0pt;border-left:none;border-bottom:none;text-align:left;vertical-align:top;'>
6.&#160;&#160;   QUARTER<br/>
&#160;&#160;&#160;&#160;&#160;&#160;      __&#160;  October to December&#160;&#160;&#160;&#160;&#160;&#160;&#160;         __&#160;  April to June<br/>&#160;&#160;&#160;&#160;&#160;&#160;      __&#160;  January to March &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              __&#160;  July to September
</td>
  </xsl:otherwise>
  </xsl:choose>
  
<td colspan="5" style='vertical-align:top;text-align:LEFT;
border-RIGHT:none;border-BOTTOM:none;padding-top:0pt;'>
7.&#160;&#160;   TYPE OF REPORT<br/>&#160;&#160;&#160;&#160;&#160;&#160;       Revision <span style='font-weight:bold;vertical-align:middle;'><xsl:value-of select="/Submissions/Submission[1]/Revision"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="10" style='vertical-align:middle;text-align:center;padding-top:0pt;
border-left:none;border-right:none;font-weight:bold;FONT-SIZE:10pt;'>
8. MAIL ISSUANCE ACTIVITY
</td>
</tr>

<tr style='mso-height-source:userset;height:12.5pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;border-right:none;border-top:none;border-bottom:none;'>
MONTH 1</td>

<td colspan="2" style='border-left:none;border-top:none;border-BOTTOM:none;border-right:none;
text-align:center;vertical-align:middle;'>
(a)
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-left:none;border-bottom:none;'>
(b)
</td>
<td colspan="3" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
(c)
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
(d)
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:11pt;'>
<td colspan="6" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;border-left:none;border-right:none;
border-top:none;border-bottom:none;text-align:center;'>
MAIL RETURNS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
MAIL RETURNS
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='text-align:center;vertical-align:middle;
border-left:none;border-right:none;border-top:none;'>
TOTAL MAIL ISSUANCE
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right;'>
TOTAL REPLACEMENTS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
REPLACEMENTS MADE
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:left;'>
REPLACEMENTS NOT MADE
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
<!--mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>-->
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:7pt;'>
<td colspan="9" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 1]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:3pt;'>
<td colspan="10" style='border-left:none;border-right:none;border-top:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;border-right:none;border-top:none;border-bottom:none;'>
MONTH 2</td>
<td colspan="3" style='border-left:none;border-top:none;border-BOTTOM:none;border-right:none;
text-align:center;vertical-align:middle;'>
(e)
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-left:none;border-bottom:none;'>
(f)
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
(g)
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
(h)
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:11pt;'>
<td colspan="6" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
MAIL RETURNS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
MAIL RETURNS
</td>
</tr>


<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='text-align:center;vertical-align:middle;
border-left:none;border-right:none;border-top:none;'>
TOTAL MAIL ISSUANCE
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right;'>
TOTAL REPLACEMENTS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
REPLACEMENTS MADE
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:left;'>
REPLACEMENTS NOT MADE
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:7pt;'>
<td colspan="9" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 2]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>
<tr style='mso-height-source:userset;height:3pt;'>
<td colspan="10" style='border-left:none;border-right:none;border-top:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;
border-right:none;border-top:none;border-bottom:none;'>
MONTH 3</td>
<td colspan="3" style='border-left:none;border-top:none;border-BOTTOM:none;
border-right:none;text-align:center;vertical-align:middle;'>
(i)
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-left:none;border-bottom:none;'>
(j)
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
(k)
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
(l)
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:11pt;'>
<td colspan="6" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
MAIL RETURNS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-RIGHT:none;border-top:none;border-bottom:none;border-left:none;'>
MAIL RETURNS
</td>
</tr>

<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='text-align:center;vertical-align:middle;
border-left:none;border-right:none;border-top:none;'>
TOTAL MAIL ISSUANCE
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right;'>
TOTAL REPLACEMENTS
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
REPLACEMENTS MADE
</td>
<td colspan="1" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="2" style='vertical-align:middle;
border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:left;'>
REPLACEMENTS NOT MADE
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='VERTICAL-ALIGN:middle;TEXT-ALIGN:CENTER;border-left:none;
border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:700;mso-number-format:"\0022$\0022\#\,\#\#0_\)\;\[Red\]\\\(\0022$\0022\#\,\#\#0\\\)";'>
$<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:7pt;'>
<td colspan="9" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
NO.<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission[Time/ForCYMonth/@FiscalMonth mod 3 = 0]/SubmissionData/Row[@RowNumber='8_1_2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:3pt;'>
<td colspan="10" style='border-left:none;border-right:none;border-top:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:33pt;'>
<td colspan="10" style='border-left:none;border-right:none;'>
9. COMMENTS<br/>&#160;&#160;&#160;   
<xsl:choose>
		<xsl:when test="contains(normalize-space(/Submissions/Submission[1]/Remarks), '~')">
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission[1]/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission[1]/Remarks), '~')!= ''">
				<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission[1]/Remarks), '~')"/>
				<br/>&#160;&#160;&#160;   
				<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission[1]/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission[1]/Remarks),'~') = ''">
			<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission[1]/Remarks), '~')"/>
			</xsl:if>	
			<xsl:if test="substring-after(normalize-space(/Submissions/Submission[1]/Remarks),'~') = ''">
			<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission[1]/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="normalize-space(/Submissions/Submission[1]/Remarks) = '~'">
			</xsl:if>
		</xsl:when>
		<xsl:otherwise>
		<xsl:value-of select = "normalize-space(/Submissions/Submission[1]/Remarks)"/>
		</xsl:otherwise>
	</xsl:choose></td>
</tr>

<tr style='mso-height-source:userset;height:32pt;'>
<td colspan="10" style='FONT-WEIGHT:BOLD;font-style:italic;padding-top:0;font-family:arial;border-left:none;
border-right:none;'>
10. CERTIFICATION:&#160;  I certify that to the best of my knowledge, the above figures accurately reflect
mail issuances for the quarter, and that losses have been reported to the appropriate officials of the U.S.
Postal Service as prescribed in Section 274 of the Food Stamp Regulations.
</td>
</tr>

<tr style='mso-height-source:userset;height:27pt;'>
<td colspan="2" style='border-left:none;padding-top:0pt;'>
11A. DATE<br/>       
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission[1]/SignDate"/>
</span>
</td>
<td colspan="3" style='border-left:none;padding-top:0pt;'>
11B. TITLE
</td>
<td colspan="5" style='border-left:none;border-right:none;padding-top:0pt;'>
11C. SIGNATURE
</td>
</tr>

<tr style='mso-height-source:userset;height:27pt;'>
<td colspan="2" style='border-left:none;padding-top:0pt;'>
STAMP DATE<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission[1]/StampDate"/>
</span>
</td>
<td colspan="3" style='border-left:none;padding-top:0pt;'>
LAST UPDATED BY<br/>
<span style='font-weight:bold;'>
<xsl:value-of select="(/Submissions/Submission[1]/LastUpdateUser/@UserId)"/>
</span>
</td>
<td colspan="5" style='border-left:none;border-right:none;padding-top:0pt;'>
LAST UPDATED ON<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission[1]/LastUpdateDate"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:79pt;'>
<td colspan="10" style='font-weight:bold;padding-top:0;border-bottom-width:2pt;border-left:none;border-right:none;'>
According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information
unless it displays a valid OMB control number. The valid OMB control number for this information collection is
0584-0015. The time required to complete this information is estimated to average 4 minutes for automated reporting units 
and 28 minutes for manual reporting unit. The burden includes time to accumulate, maintain and tabulate the daily issuance
activity on a monthly basis, and complete and submit the FCS-259  report quarterly. Comments regarding any aspect of this 
collection of information, including suggestions for reducing this burden, should be submitted to the Department of 
Agriculture, Clearance Officer, OIRM, Room 404-W, AG Box 7630, Washington, D.C. 20250.
</td>
</tr>

<tr style='mso-height-source:userset;height:18pt;'>
<td colspan="5" style='vertical-align:middle;text-align:left;font-size:6pt;
border-left:none;border-right:none;border-top:none;border-bottom:none;padding-top:0pt;'>
FORM FCS-259  (8-96) Use Previous Editions Until Exhausted<br/>NDB Electronic Version
</td>
<td colspan="5" style='vertical-align:middle;text-align:right;font-size:6pt;
border-left:none;border-right:none;border-top:none;border-bottom:none;padding-top:0pt;'>
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
<br/>Page 1 of 1
</td>
</tr>

</table>
</body>
</html>
</xsl:template>
</xsl:stylesheet>
