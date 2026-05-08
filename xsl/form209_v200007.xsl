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
<xsl:variable name = "showColNumber">4</xsl:variable> 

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
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:536.5pt}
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

<col style="mso-width-source:userset;width:112.944pt"/>
<col style="mso-width-source:userset;width:14.118pt"/>
<col style="mso-width-source:userset;width:59.1pt"/>
<col style="mso-width-source:userset;width:70.6pt"/>
<col style="mso-width-source:userset;width:16.9pt"/>
<col style="mso-width-source:userset;width:52.8pt"/>
<col style="mso-width-source:userset;width:64.3pt"/>
<col style="mso-width-source:userset;width:16.9pt"/>
<col style="mso-width-source:userset;width:51.8pt"/>
<col style="mso-width-source:userset;width:77pt"/>
<col style="mso-width-source:userset;width:16.9pt"/>
<col style="mso-width-source:userset;width:52.8pt"/>
<col style="mso-width-source:userset;width:64.3pt"/>

<tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="10" style='border-top:none;border-left:none;border-right:none;FONT-WEIGHT:BOLD;font-size:6pt;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0069</div>
    </td>
  </tr>
  
<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="4" style='font-weight:bold;border-top:2.0pt solid;vertical-align:middle;text-align:center;
border-BOTTOM:none;border-left:none;'>
U.S. DEPARTMENT OF AGRICULTURE
</td>
<td colspan="1" style='border-top:2.0pt solid;vertical-align:middle;text-align:center;border-BOTTOM:none;
border-right:none;padding-top:0;'>
1a.
</td>
<td colspan="2" style='vertical-align:middle;border-top:2.0pt solid;text-align:LEFT;border-BOTTOM:none;
padding-top:0;border-left:none;'>
STATE NAME
</td>
<td colspan="3" style='vertical-align:middle;padding-top:0;border-top:2.0pt solid;text-align:LEFT;border-BOTTOM:none;
border-right:2.0pt solid;'>
2a.&#160; QUARTER COVERED
</td>
</tr>

<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="4" style='vertical-align:top;text-align:center;border-BOTTOM:none;
border-left:none;border-top:none;padding-top:0pt;'>
FOOD AND NUTRITION SERVICE
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;
border-right:none;border-top:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:LEFT;
border-right:none;border-left:none;border-top:none;'>
<span style='font-weight:bold;'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></span>
</td>

<xsl:variable name="test" select="/Submissions/Submission/Time/ForCYMonth/@FiscalQuarter"/>
   <xsl:choose>
   <xsl:when test="$test='1'">
<td colspan="2" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;  <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  FIRST<br/>&#160;&#160;  ___&#160;  SECOND             
</td>
<td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;border-left:none;
border-right:2.0pt solid;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;  ___&#160;  THIRD<br/>&#160;&#160;  ___&#160;  FOURTH
</td>
  </xsl:when>
    
  <xsl:when test="$test='2'">
<td colspan="2" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160; ___&#160;  FIRST<br/>&#160; <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  SECOND     
</td>
<td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:2.0pt solid;border-top:none;PADDING-LEFT:0;border-left:none;'>
  &#160; ___&#160;  THIRD<br/>&#160;  ___&#160;  FOURTH
</td>
  </xsl:when>
  
  <xsl:when test="$test=3">
  <td colspan="2" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  FIRST<br/>&#160;&#160;&#160;&#160;&#160;&#160;       ___&#160;  SECOND          
  </td>
  <td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:2.0pt solid;border-top:none;PADDING-LEFT:0;border-left:none;'>
  &#160;&#160;&#160;&#160;    <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  THIRD<br/>&#160;&#160;&#160;&#160;        ___&#160;  FOURTH
  </td>
  </xsl:when>  
 
  <xsl:when test="$test='4'">
  <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:2.0pt solid;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  FIRST&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                    ___&#160;  THIRD<br/>&#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  SECOND&#160;&#160;&#160;&#160;&#160;&#160;&#160;         <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  FOURTH
  </td>
  </xsl:when>  

  <xsl:otherwise>
  <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:2.0pt solid;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;&#160;&#160;&#160;       __&#160; FIRST&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                   __&#160; THIRD<br/>&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; SECOND&#160;&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; FOURTH
  </td>
  </xsl:otherwise>
  
  </xsl:choose>
</tr>

<tr style='mso-height-source:userset;height:13pt;'>
<td colspan="4" style='font-weight:bold;border-top:none;vertical-align:top;text-align:center;border-bottom:none;
border-left:none;FONT-SIZE:12.5;padding-top:0pt;'>
STATUS OF CLAIMS AGAINST HOUSEHOLDS
</td>
<td colspan="1" style='vertical-align:top;text-align:center;border-bottom:none;
border-right:none;padding-top:0;'>
1b.
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;border-bottom:none;
border-left:none;padding-top:0;'>
STATE CODE
</td>
<td colspan="3" style='vertical-align:top;TEXT-ALIGN:LEFT;border-bottom:none;
border-right:2.0pt solid;padding-top:0;'>
2b.&#160; FISCAL YEAR
 </td>
</tr>


<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="4" style='font-weight:bold;border-top:none;vertical-align:top;text-align:center;border-bottom:1.2pt solid;
border-left:none;'>
</td>
<td colspan="1" style='vertical-align:top;text-align:center;border-bottom:1.2pt solid;
border-right:none;border-top:none;'>
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;border-bottom:1.2pt solid;
border-left:none;border-top:none;mso-number-format:general;'>
<span style='font-weight:bold;text-align:center;border-top:none;mso-number-format:general;'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
&#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
<xsl:if test="string-length(/Submissions/Submission/Program/@ProgramId) &gt; 0">
, <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/></xsl:if>
</span>
</td>
<td colspan="1" style='vertical-align:top;TEXT-ALIGN:left;border-bottom:1.2pt solid;
font-weight:bold;border-right:none;border-top:none;'>
 </td>
<td colspan="2" style='vertical-align:top;border-left:none;TEXT-ALIGN:left;border-bottom:1.2pt solid;
border-top:none;border-right:2.0pt solid;'>
<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) &gt; 0">
<span style='font-weight:bold;text-align:center;'>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
</span>, Revision </xsl:if>
<span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
</td>
</tr>


<tr style='mso-height-source:userset;height:11.75pt;'>
<td colspan="1" style='vertical-align:bottom;text-align:center;
border-left:none;border-bottom:none;padding-bottom:0pt;'>
CLAIMS
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:right;
border-right:none;padding-bottom:0;'>
A.
</td>
<td colspan="2" style='border-left:none;border-bottom:none;padding-bottom:0;vertical-align:bottom;text-align:left;'>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              INTENTIONAL
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;
border-right:none;border-bottom:none;padding-bottom:0;'>
B.
</td>
<td colspan="2" style='padding-bottom:0;border-left:none;border-bottom:none;vertical-align:bottom;text-align:left;'>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              INADVERTENT
</td>
<td colspan="1" style='padding-bottom:0;vertical-align:bottom;TEXT-ALIGN:LEFT;border-right:none;border-bottom:none;'>
C.
</td>
<td colspan="2" style='padding-bottom:0;border-left:none;vertical-align:bottom;TEXT-ALIGN:center;border-right:2.0pt solid;border-bottom:none;'>
STATE AGENCY
</td>

<td colspan="1" style='padding-bottom:0;vertical-align:bottom;TEXT-ALIGN:LEFT;border-right:none;border-bottom:none;'>

</td>
<td colspan="2" style='padding-bottom:0;border-left:none;vertical-align:bottom;TEXT-ALIGN:center;border-right:none;border-bottom:none;'>
TOTAL
</td>

</tr>

<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="1" style='vertical-align:middle;text-align:center;
BORDER-TOP:NONE;border-left:none;border-bottom:none;'>
SUMMARY
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-top:none;text-align:right;
border-right:none;'>
</td>
<td colspan="2" style='padding-top:0;border-left:none;Border-TOP:none;vertical-align:top;text-align:left;'>
&#160;&#160;&#160;&#160;&#160;       PROGRAM VIOLATION
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;
border-right:none;border-top:none;'>
</td>
<td colspan="2" style='padding-top:0pt;vertical-align:top;text-align:left;
border-TOP:none;border-left:none'>
&#160;&#160; HOUSEHOLD ERROR
</td>
<td colspan="1" style='padding-top:0;border-TOP:none;border-right:none;vertical-align:top;text-align:left;'>
</td>
<td colspan="2" style='padding-top:0;border-TOP:none;border-left:none;border-right:2.0pt solid;vertical-align:top;text-align:left;'>
&#160;&#160;&#160;&#160;&#160;         ADMINISTRATIVE ERROR
</td>

<td colspan="1" style='vertical-align:MIDDLE;text-align:center;
border-right:none;border-top:none;'>
</td>
<td colspan="2" style='padding-top:0pt;vertical-align:top;text-align:left;border-right:none;
border-TOP:none;border-left:none'>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;   (NDB GENERATED)
</td>

</tr>

<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="1" style='vertical-align:middle;text-align:center;
BORDER-TOP:NONE;border-right:none;border-left:none;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-top:none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:left;BORDER-LEFT:NONE;'>
&#160; NUMBER
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;'>
AMOUNT
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:middle;text-align:left;'>
NUMBER
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;'>
AMOUNT
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;border-right:none;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:middle;text-align:left;'>
NUMBER
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;'>
AMOUNT
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;border-right:none;border-left:2.0pt solid;'>
</td>

<td colspan="1" style='vertical-align:middle;text-align:center;border-left:none;'>
NUMBER
</td>
<td colspan="1" style='border-right:none;vertical-align:middle;text-align:left;border-right:none;'>
&#160;&#160;&#160;&#160;&#160;&#160; AMOUNT
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
3a. BEGINNING BALANCE
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-top:none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:right;BORDER-LEFT:NONE;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;
border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:center;border-right:none;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:center;border-right:none;'>
</td>

<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3A']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;padding-right:0;
border-left:none;border-bottom:none;'>
 &#160; b. BALANCE ADJUSTMENTS<br/>&#160;&#160;&#160;&#160;       <span style='font-size:7pt'>(+) or (-)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-top:none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;border-bottom:none;text-align:right;BORDER-LEFT:NONE;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>

<!--<xsl:variable name="s1" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='1']/@Value"/>
<xsl:choose>
<xsl:when test="$s1 &lt; 0">
(<xsl:value-of select="format-number($s1 * (-1),'#,##0','number')"/>)
</xsl:when>
<xsl:when test="$s1>=0">
<xsl:value-of select="format-number($s1,'#,##0','number')"/>
</xsl:when>
</xsl:choose>-->
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:center;
border-right:none;'>
</td>
<td colspan="1" style='color:blue;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)";'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)";'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;vertical-align:bottom;border-bottom:none;text-align:right;font-weight:bold;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;border-left:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3B']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>

</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
4. NEWLY ESTABLISHED
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;BORDER-LEFT:NONE;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:MIDDLE;text-align:right;border-right:none;'>
</td>
<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>                                                                                                                         
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>                                                                                                                         
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
5. TRANSFER <span style='font-size:7pt'>(+) or (-)</span><br/>
              &#160;&#160;&#160;&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;text-align:center'>
</td>
<td colspan="1" style='color:blue;font-weight:bold;vertical-align:bottom;border-bottom:none;text-align:right;BORDER-LEFT:NONE;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;font-weight:bold;vertical-align:bottom;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='color:blue;font-weight:bold;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>

</td>
<td colspan="1" style='color:blue;font-weight:bold;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;font-weight:bold;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;font-weight:bold;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;font-weight:bold;vertical-align:bottom;border-left:none;border-bottom:none;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;font-weight:bold;border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
6. REFUNDS (20a + 20b)
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;vertical-align:bottom;text-align:center;BORDER-LEFT:NONE;'>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;background:silver;mso-pattern:auto none;text-align:center;
border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;background:silver;mso-pattern:auto none;text-align:left;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;background:silver;mso-pattern:auto none;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;text-align:center;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
7. TOTAL <span style='font-size:7pt'>(3a+3b+4+5+6)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;BORDER-LEFT:NONE;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>

</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;border-left:none;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
8. CLOSED
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;BORDER-LEFT:NONE;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;vertical-align:bottom;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:BOTTOM;background:silver;mso-pattern:auto none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;background:silver;mso-pattern:auto none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>

</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;border-right:none;vertical-align:BOTTOM;text-align:center;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
9. TERMINATED
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;BORDER-LEFT:NONE;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:right;border-right:none;font-weight:bold;'>
</td>
<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
10. COMPROMISED
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;BORDER-LEFT:NONE;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;
border-right:none;'>
</td>
<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;BORDER-LEFT:NONE;vertical-align:bottom;text-align:right;font-weight:bold;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="1" style='vertical-align:middle;text-align:left;
border-left:none;'>
11a. COLLECTION&#160;   <span style='font-size:7pt'>(18a)</span>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;background:silver;mso-pattern:auto none;text-align:center;BORDER-LEFT:NONE;'>
</td>
<td colspan="1" style='vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;text-align:center;background:silver;mso-pattern:auto none;
border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;text-align:left;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;vertical-align:bottom;text-align:left;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;text-align:center;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
&#160;&#160;&#160;   b. COLLECTION ADJ.<br/>&#160;&#160;&#160;&#160;&#160;&#160;      <span style='font-size:7pt'>(18b+18c)</span>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='background:silver;mso-pattern:auto none;vertical-align:bottom;border-bottom:none;text-align:center;BORDER-LEFT:NONE;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;background:silver;mso-pattern:auto none;border-bottom:none;text-align:center;
border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;background:silver;mso-pattern:auto none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;background:silver;mso-pattern:auto none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;background:silver;mso-pattern:auto none;border-bottom:none;text-align:right;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>

</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
12. TOTAL<br/>
&#160;&#160;&#160;&#160;&#160;&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;BORDER-LEFT:NONE;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>

</td>
<td colspan="1" style='vertical-align:bottom;border-bottom:none;text-align:right;border-left:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
13. ENDING BALANCE<br/>&#160;&#160;&#160;&#160;&#160;&#160;       <span style='font-size:7pt'>(7 LESS 12)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='font-weight:bold;color:blue;vertical-align:bottom;border-bottom:none;text-align:right;BORDER-LEFT:NONE;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='font-weight:bold;color:blue;vertical-align:bottom;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='font-weight:bold;color:blue;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='font-weight:bold;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='font-weight:bold;color:blue;BORDER-LEFT:NONE;border-bottom:none;vertical-align:bottom;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='border-right:2.0pt solid;font-weight:bold;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='6']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='font-weight:bold;color:blue;vertical-align:bottom;border-left:none;text-align:right;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" style='font-weight:bold;color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='8']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:11pt;'>
<td  colspan="1" style='text-align:center;
border-left:none;border-right:none;'>
COLLECTION SUMMARY
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;border-left:none;border-right:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-right:none;border-bottom:none;text-align:center;BORDER-LEFT:NONE;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-right:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-bottom:none;border-left:none;text-align:center;border-right:none;'>
</td>
<td colspan="1" style='BORDER-LEFT:NONE;border-bottom:none;border-right:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-left:none;border-right:none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;border-left:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-right:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;border-left:none;border-left:none;border-right:none;vertical-align:BOTTOM;text-align:center;'>
</td>

<td colspan="1" style='border-right:none;border-left:2.0pt solid;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>
</tr>


<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;vertical-align:MIDDLE;
border-left:none;'>
14. CASH,  CHECK,  M.O.
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;vertical-align:MIDDLE;
border-left:none;'>
15. FOOD STAMPS
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;vertical-align:MIDDLE;
border-left:none;'>
16. RECOUPMENT
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;vertical-align:MIDDLE;border-left:none;'>
17. OFFSET
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;
border-left:none;border-bottom:none;'>
18a. TOTAL&#160;&#160;&#160;   <span style='font-size:7pt'>(14+15+16+17)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18A']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18A']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18A']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18A']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;
border-left:none;border-bottom:none;'>
 &#160;&#160;&#160;      b. CASH ADJ.&#160;&#160;&#160;   <span style='font-size:7pt'>(+) or (-)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18B']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18B']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18B']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18B']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>

</td>
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;padding-top:0pt;
border-left:none;border-bottom:none;'>
  &#160;&#160;&#160;      c. NON - CASH ADJ.<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;         <span style='font-size:7pt'>(+) or (-)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18C']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18C']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18C']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-left:none;vertical-align:bottom;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18C']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>

</td>
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1"  style='text-align:left;padding-right:0;
border-left:none;border-bottom:none;'>
19. TRANSFERS <span style='font-size:7pt'>(+) or (-)</span><br/>
 &#160;&#160;&#160;&#160;&#160;&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>

</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;border-bottom:none;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>

</td>
</tr>


<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;padding-right:0;
border-left:none;'>
20a. CASH REFUNDS
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20A']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20A']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20A']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20A']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td  colspan="1" style='text-align:left;padding-right:0;
border-left:none;'>
&#160;&#160;&#160;   b. NON-CASH REFUNDS
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-left:none;vertical-align:bottom;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-right:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
21.TOTAL<br/>&#160;&#160;&#160;&#160;     <span style='font-size:7pt'>(18a+18b+18c+19-20a-20b)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-bottom:none;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>
</td>

<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-right:none;border-top:none;border-bottom:none;vertical-align:BOTTOM;text-align:right;font-weight:bold;'>

</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-right:none;vertical-align:BOTTOM;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='4']/@Value,'#,##0.00','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:5pt;'>
<td  colspan="1" style='text-align:left;padding-right:0;padding-top:0;
border-left:none;BORDER-RIGHT:NONE;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;border-left:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;
border-right:none;text-align:center;'>
</td>
<td colspan="1" style='border-left:none;border-right:none;vertical-align:bottom;text-align:center;'>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;border-right:none;'>
</td>
<td colspan="1" style='vertical-align:BOTTOM;border-left:none;border-right:none;text-align:center;'>
</td>
<td colspan="2" style='vertical-align:bottom;border-top:none;border-bottom:none;border-left:none;border-right:none;text-align:center;'>
</td>
<td colspan="1" style='border-right:2.0pt solid;vertical-align:BOTTOM;border-bottom:none;border-left:none;border-top:none;text-align:center;'>
</td>
</tr>



<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
22. RETENTION AMOUNT<br/>
 &#160;&#160;&#160;&#160;&#160;&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-right:none;border-top:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;border-left:none;border-top:none;vertical-align:bottom;text-align:left;'>
</td>
<td colspan="1" style='color:blue;vertical-align:BOTTOM;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='2']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="3" style='vertical-align:bottom;border-top:none;border-right:2.0pt solid;border-left:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-left:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;vertical-align:bottom;text-align:right;border-right:none;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='3']/@Value,'#,##0.00','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:5pt;'>
<td  colspan="1" style='text-align:left;padding-right:0;padding-top:0;
border-left:none;BORDER-RIGHT:NONE;'>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;border-left:none;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;border-right:none;text-align:center;'>
</td>
<td colspan="1" style='border-left:none;border-right:none;vertical-align:bottom;text-align:center;'>
</td>
<td colspan="1" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
</td>
<td colspan="5" style='border-left:none;border-right:2.0pt solid;border-top:none;'>
</td>
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;padding-top:0;
border-left:none;border-bottom:none;'>
23. NET CASH COLLECTION<br/>&#160;&#160;&#160;&#160;     <span style='font-size:7pt;'>(14 + 18b - 20a)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='23']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-top:none;text-align:center;'>
</td>
<td colspan="5" rowspan="4" style='border-right:2.0pt solid;padding-top:0;border-bottom:none;'>
29. REMARKS (Attach separate sheet, if necessary)<br/>
<xsl:choose>
		<xsl:when test="contains(normalize-space(/Submissions/Submission/Remarks), '~')">
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission/Remarks), '~')!= ''">
				<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
				<br/>
				<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>	
			<xsl:if test="substring-after(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="normalize-space(/Submissions/Submission/Remarks) = '~'">
			</xsl:if>
		</xsl:when>
		<xsl:otherwise>
		<xsl:value-of select = "normalize-space(/Submissions/Submission/Remarks)"/>
		</xsl:otherwise>
	</xsl:choose></td>
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1"  style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
24. TOTAL SA RETENTION<br/>&#160;&#160;&#160;&#160;&#160;     <span style='font-size:7pt'>(22A + 22B)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-top:none;text-align:center;'>
</td>
<!--<td colspan="5" style='border-left:none;padding-top:0;BORDER-TOP:NONE;border-right:none;border-bottom:none;'>
</td>-->
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
25. LOC ADJ. (+) or (-)<br/>&#160;&#160;&#160;&#160;&#160;     <span style='font-size:7pt'>(23 - 24)</span>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='border-bottom:none;vertical-align:bottom;text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-top:none;text-align:center;'>
</td>
<!--<td colspan="5" style='padding-top:0;border-left:none;BORDER-TOP:NONE;border-right:none;border-bottom:none;'>
</td>-->
</tr>



<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
26. REIMBURSEMENTS DUE<br/>&#160;&#160;&#160;&#160;&#160;     FNS&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-top:none;text-align:center;'>
</td>
<!--<td colspan="5" style='BORDER-TOP:NONE;border-right:none;border-left:none;border-bottom:none;'>
</td>-->
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td  colspan="1" style='text-align:left;vertical-align:middle;
border-left:none;border-bottom:none;'>
27. BILLING ADJUSTMENTS<br/>
 &#160;&#160;&#160;&#160;&#160;&#160;<i>(See Instructions)</i>
</td>
<td colspan="1" style='vertical-align:MIDDLE;border-right:none;border-bottom:none;BORDER-TOP:NONE;text-align:right;'>
</td>
<td colspan="1" style='vertical-align:bottom;border-left:none;border-top:none;border-bottom:none;text-align:center;'>
</td>
<td colspan="1" style='color:blue;border-bottom:none;vertical-align:bottom;text-align:right;font-weight:bold;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-left:none;vertical-align:MIDDLE;border-bottom:none;border-top:none;text-align:center;'>
</td>
<td colspan="5"  style='border-left:none;BORDER-TOP:NONE;border-right:2.0pt solid;border-bottom:none;'>
</td>
</tr>


<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="3"  style='text-align:left;vertical-align:middle;border-left:none;'>
28. TOTAL LETTER OF CREDIT ADJUSTMENTS<br/> &#160;&#160;&#160;&#160;&#160; (25+26-27)
</td>
<td colspan="1"  style='text-align:right;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='1']/@Value,'#,##0.00','number')"/>
</td>
<td colspan="1" style='border-top:none;border-bottom:none;'>
</td>
<td colspan="5" style='border-left:none;BORDER-TOP:NONE;border-right:2.0pt solid;border-bottom:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:13pt;'>
<td colspan="3"  style='text-align:left;vertical-align:middle;border-left:none;'>
APPROVAL
</td>
<td colspan="1"  style='text-align:right;COLOR:BLUE;'>
<xsl:variable name="temp" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='1']/@Value"/>
<xsl:choose>
<xsl:when test="$temp=1">
<xsl:text>Y</xsl:text>
</xsl:when>
<xsl:when test = "$temp = ''">
<xsl:text></xsl:text>
</xsl:when>
<xsl:when test="$temp &lt;= 0">
<xsl:text>N</xsl:text>
</xsl:when>
<xsl:when test="$temp > 1">
<xsl:text>N</xsl:text>
</xsl:when>
</xsl:choose>
</td>
<td colspan="1" style='border-top:none;'>
</td>
<td colspan="5" style='border-left:none;BORDER-TOP:NONE;border-right:2.0pt solid;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:11pt;'>
<td colspan="10"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;border-right:2.0pt solid;'>
I certify that the above information is true and correct to the best of my knowledge.
</td>
</tr>

<tr style='mso-height-source:userset;height:24pt;'>
<td colspan="2"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
30. DATE
<br/>&#160;&#160;&#160;&#160;&#160;      
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/SignDate"/>
</span>
</td>
<td colspan="4"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
31. TITLE
</td>
<td colspan="4"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;border-right:2.0pt solid;'>
32. SIGNATURE
</td>
</tr>

<tr style='mso-height-source:userset;height:24pt;'>
<td colspan="2"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
STAMP DATE
<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/StampDate"/>
</span>
</td>
<td colspan="4"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
LAST UPDATED BY
<br/>
<span style='font-weight:bold;'>
<xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@UserId)"/>
</span>
</td>
<td colspan="4"  style='text-align:left;padding-top:0;
border-left:none;border-right:2.0pt solid;'>
LAST UPDATED ON<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:40pt;'>
<td colspan="1"  style='border-bottom:none;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:2.0pt solid;'>
FORM FNS-209 (07-00)<br/>NDB Electronic Version
</td>
<td colspan="6"  style='border-top:2.0pt solid;font-size:6pt;text-align:left;border-right:none;padding-top:0;border-left:none;border-bottom:none;'>
No further monies or other benefits may be paid out under this program unless this report is completed and filed as required by regulation (7 C.F.R. 273).
</td>
<td colspan="3" style='text-align:right;border-left:none;border-right:none;border-top:2.0pt solid;font-size:6pt;border-bottom:none;'> 
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
<br/>Page 1 of 1<br/>
<span style='text-align:left;vertical-align:top;font-size:20pt;font-weight:bold;'>SBU</span>
</td>
</tr>

</table>
</body>
</html>
</xsl:template>
</xsl:stylesheet>
