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
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;
	}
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
	border: 0.5pt solid #c0c0c0; 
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

<col style="mso-width-source:userset;width:100pt"/>
<col style="mso-width-source:userset;width:70.5pt"/>
<col style="mso-width-source:userset;width:40pt"/>
<col style="mso-width-source:userset;width:59pt"/>
<col style="mso-width-source:userset;width:48pt"/>
<col style="mso-width-source:userset;width:54pt"/>
<col style="mso-width-source:userset;width:55pt"/>
<col style="mso-width-source:userset;width:10pt"/>
<col style="mso-width-source:userset;width:100pt"/>


<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="9" style='PADDING-BOTTOM:0;font-weight:bold;border-bottom:2.0pt solid;padding-right:0;font-weight:bold;font-size:6pt;vertical-align:bottom;text-align:right;border-top:none;
border-left:none;border-right:none;'>
Form Approved OMB. No. 0584-0358
</td>
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="2"  style='text-align:center;font-size:8.0pt;border-bottom:none;border-left:none;'>
U.S. DEPARTMENT OF AGRICULTURE<br/>Food and Consumer Service
</td>
<td colspan="5" rowspan="4" style='text-align:left;padding-right:0;'>
Public reporting burden for this collection of information is estimated to average 75 minutes per response, including
the time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and
completing and reviewing the collection of information. Send comments regadring this burden estimate or any other aspect
of this collection of information, including suggestions for reducing this burden, to Department of Agriculture, 
Clearance Officer, OIRM, Room 404-W, Washington, D.C. 20250; and to the office of
Management and Budget, Paperwork Reduction Project (OMB #0584-0358), Washington, D.C. 20503.
</td>
<td colspan="2"  rowspan="2" style='font-size:9.0pt;border-right:none;'>
LETTER OF CREDIT<br/>
NUMBER<br/>
<span style='font-weight:bold;font-size:8pt;'>
&#160;&#160;&#160;&#160;   <xsl:value-of select="(/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber)"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:39pt;'>
<td colspan="2" style='font-size:10pt;font-weight:bold;text-align:center;
border-top:none;border-bottom:none;border-left:none;'>
MONTHLY REPORT OF MEAL<BR/>
COUNTS FOR TITLE III
</td>

</tr>

<tr style='mso-height-source:userset;height:45pt;'>
<td colspan="2" style='font-size:10pt;font-weight:bold;text-align:center;
border-top:none;border-bottom:none;border-left:none;height:25.4124pt;'>
Nutrition Program for the Elderly
</td>
<td colspan="1" style='height:25.4124pt;border-right:none;'>
1.
</td>
<td colspan="1" style='height:25.4124pt;border-right:none;border-left:none;'>
STATE
<br/>
<span style='font-weight:bold'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>

</span> 
</td>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="2" style='font-style:italic;text-align:center;
border-top:none;border-left:none;height:33.8832pt;'>
</td>
<td colspan="1" style='border-right:none;'>
2.
</td>
<td colspan="1" style='border-right:none;border-left:none;'>
FISCAL YEAR
<br/>
<span style='text-align:center;font-weight:bold;'>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:33.8832pt;'>
<td colspan="1" style='border-left:none;height:33.8832pt;border-bottom:none;'>
3. REPORT MONTH
</td>
<td colspan="2" style='height:33.8832pt;border-bottom:none;'>
4. TYPE OF SUBMISSION
</td>
<td colspan="6" style='font-size:10pt;height:33.8832pt;border-bottom:none;
border-right:none;'>
NUMBER OF MEALS SERVED DURING THE REPORT MONTH
</td>
</tr>



<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='border-left:none;border-bottom:none;border-top:none;FONT-WEIGHT:BOLD;'>
<xsl:variable name="test" select="substring(/Submissions/Submission/Time/ForCYMonth/@CYMonth,5,2)"/>
  <xsl:choose>
   <xsl:when test="$test=10">
   &#160;&#160;&#160;&#160;    OCTOBER
   </xsl:when>
   <xsl:when test="$test=11">
   &#160;&#160;&#160;&#160;    NOVEMBER
   </xsl:when>
    <xsl:when test="$test=12">
   &#160;&#160;&#160;&#160;    DECEMBER
   </xsl:when>
    <xsl:when test="$test=01">
   &#160;&#160;&#160;&#160;    JANUARY
   </xsl:when>
    <xsl:when test="$test=02">
   &#160;&#160;&#160;&#160;    FEBRUARY
   </xsl:when>
    <xsl:when test="$test=03">
   &#160;&#160;&#160;&#160;    MARCH
   </xsl:when>
    <xsl:when test="$test=04">
   &#160;&#160;&#160;&#160;    APRIL
   </xsl:when>
    <xsl:when test="$test=05">
   &#160;&#160;&#160;&#160;    MAY
   </xsl:when>
    <xsl:when test="$test=06">
   &#160;&#160;&#160;&#160;    JUNE
   </xsl:when>
    <xsl:when test="$test=07">
   &#160;&#160;&#160;&#160;    JULY
   </xsl:when>
    <xsl:when test="$test=08">
   &#160;&#160;&#160;&#160;    AUGUST
   </xsl:when>
    <xsl:when test="$test=09">
   &#160;&#160;&#160;&#160;    SEPTEMBER
   </xsl:when>
   </xsl:choose>
   
   <span style='text-align:center;font-weight:bold;'>
   <xsl:value-of select="(/Submissions/Submission/ForCYMonth/@CalendarYear)"/>
</span>
</td>
<td colspan="2" style='text-align:LEFT;BORDER-BOTTOM:NONE;BORDER-TOP:NONE;height:22.5888pt'>
&#160;&#160;  ___&#160;&#160;&#160;    ORIGINAL
</td>
<td colspan="2" style='font-size:10pt;BORDER-BOTTOM:NONE;BORDER-TOP:NONE;height:22.5888pt'>
5. Congregate Meals
</td>
<td colspan="4" style='height:22.5888pt;text-align:right;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='height:22.5888pt;border-left:none;border-bottom:none;border-top:none;'>
</td>
<td colspan="2" style='text-align:left;BORDER-BOTTOM:NONE;BORDER-TOP:NONE;height:22.5888pt'>
&#160;&#160; 
<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
<span style='text-decoration:underline;FONT-WEIGHT:BOLD;'>&#160;&#160;X&#160;&#160;</span>  
</xsl:if>
<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) = 0">
<span style='text-decoration:underline;FONT-WEIGHT:BOLD;'>&#160;&#160;_&#160;&#160;&#160;</span>  
</xsl:if>
&#160;&#160;  REVISION&#160;  <span style='FONT-WEIGHT:BOLD;'><xsl:value-of select="(/Submissions/Submission/Revision)"/></span>
</td>
<td colspan="2" style='font-size:10pt;BORDER-BOTTOM:NONE;BORDER-TOP:NONE;height:22.5888pt'>
 6. Delivered Meals
</td>
<td colspan="4" style='height:22.5888pt;text-align:right;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22.5888pt;'>
<td colspan="1" style='height:22.5888pt;border-left:none;border-top:none;'>
</td>
<td colspan="2" style='text-align:center;BORDER-TOP:NONE;height:22.5888pt;'>
</td>
<td colspan="2" style='font-size:10pt;BORDER-TOP:NONE;height:22.5888pt;'>
7. Total
</td>
<td colspan="4" style='height:22.5888pt;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:13pt;'>
<td colspan="4" style='border-left:none;border-bottom:none;'>
8. STATE AGENCY
</td>
<td colspan="5" rowspan="1" style='border-right:none;border-bottom:none;'>
9. COMMENTS<br/>&#160;&#160;&#160;&#160;&#160;     <xsl:value-of select = "/Submissions/Submission/Remarks"/>
</td>
</tr>

<!--<tr style='mso-height-source:userset;height:16.9416pt;'>
<td colspan="4" style='text-align:center;border-left:none;border-bottom:none;border-top:none;'>
<xsl:value-of select="(/Submissions/Submission/Agency/@Name)"/>
</td>
</tr>-->

<tr style='mso-height-source:userset;height:80pt;'>
<td colspan="4" style='text-align:left;border-left:none;border-top:none;'><br/>
&#160;&#160;&#160;   
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
<br/>
&#160;&#160;&#160;   
<xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@Address1) &gt; 0">
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/>
</xsl:if>
<br/>
&#160;&#160;&#160;   <xsl:if test="string-length(/Submissions/Submission/Geographic/Agency/@City) &gt; 0">
<xsl:value-of select="(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City)"/>,&#160;</xsl:if>
 <xsl:value-of select="(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State)"/>&#160; 
 <xsl:value-of select="(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip)"/>
</td>
<td colspan="5" style='text-align:left;border-right:none;border-top:none;'>
</td>
</tr>


<tr style='mso-height-source:userset;height:32pt;'>
<td colspan="6" style='border-left:none;'>
10. SIGNATURE/TITLE&#160; OF &#160; PROGRAM OFFICIAL
</td>
<td colspan="3" style='border-right:none;'>
11. DATE
<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
&#160;&#160;&#160;&#160;&#160;     <xsl:value-of select="/Submissions/Submission/SignDate"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:32pt;'>
<td colspan="2" style='border-bottom:2.0pt solid;border-left:none;'>
STAMP DATE<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/StampDate"/>
</span>
</td>
<td colspan="4" style='border-bottom:2.0pt solid;border-right:none;'>
LAST UPDATED BY
<br/>
<span style='font-weight:bold'>
<xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@UserId)"/>
</span>
</td>
<td colspan="3" style='border-bottom:2.0pt solid;border-right:none;'>
LAST UPDATED ON
<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
</span>
</td>

</tr>

<tr style='mso-height-source:userset;height:28Pt;'>
<td colspan="6" style='border-bottom:none;border-left:none;border-right:none;font-size:6pt;'>
FCS - 586A&#160;&#160;  (3-89)&#160;&#160;  Previous editions obsolete<br/>NDB Electronic Version
</td>
<td colspan="3" style='border-bottom:none;border-left:none;border-right:none;text-align:right;font-size:6pt;'>
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
<br/>Page 1 of 1                                               
</td>
</tr>



</table>
</body>
</html>
</xsl:template>
</xsl:stylesheet>


