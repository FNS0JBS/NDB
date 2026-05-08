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

<!--Row  Number  Counter-->
<xsl:variable name="showRowNumber9b" select="count(/Submissions/Submission/SubmissionData/Row[@RowNumber='9b'])"/>
<xsl:variable name="showRowNumber9a" select="count(/Submissions/Submission/SubmissionData/Row[@RowNumber='9a'])"/>
<xsl:variable name="showRowNumber10" select="count(/Submissions/Submission/SubmissionData/Row[@RowNumber='10'])"/>

<xsl:variable name="showPageNumber9a">
   <xsl:choose>
     <xsl:when test="$showRowNumber9a &lt;= 5"> 1 </xsl:when>
     <xsl:otherwise>
        <xsl:if test="((($showRowNumber9a - 5) mod 10) = 0)">
           <xsl:value-of select="floor(($showRowNumber9a - 5) div 10) + 1" /> 
         </xsl:if>
         <xsl:if test="((($showRowNumber9a - 5) mod 10) > 0)">
           <xsl:value-of select="floor(($showRowNumber9a - 5) div 10) + 2" /> 
         </xsl:if>     
    </xsl:otherwise> 
   </xsl:choose>
 </xsl:variable>
<xsl:variable name="showPageNumber10">
   <xsl:choose>
     <xsl:when test="$showRowNumber10 &lt;= 5"> 1 </xsl:when>
     <xsl:otherwise>
        <xsl:if test="((($showRowNumber10 - 5) mod 10) = 0)">
           <xsl:value-of select="floor(($showRowNumber10 - 5) div 10) + 1" /> 
         </xsl:if>
         <xsl:if test="((($showRowNumber10 - 5) mod 10) > 0)">
           <xsl:value-of select="floor(($showRowNumber10 - 5) div 10) + 2" /> 
         </xsl:if>     
    </xsl:otherwise> 
   </xsl:choose>
 </xsl:variable>
<xsl:variable name="showPageNumber9b">
  <xsl:choose>
   <xsl:when test="$showRowNumber9b &lt;= 5"> 1 </xsl:when>
   <xsl:otherwise>
        <xsl:if test="((($showRowNumber9b - 5) mod 10) = 0)">
           <xsl:value-of select="floor(($showRowNumber9b - 5) div 10) + 1" /> 
         </xsl:if>
         <xsl:if test="((($showRowNumber9b - 5) mod 10) > 0)">
           <xsl:value-of select="floor(($showRowNumber9b - 5) div 10) + 2" /> 
         </xsl:if>     
    </xsl:otherwise> 
  </xsl:choose>
 </xsl:variable>
  
 <xsl:variable name="showPageNumber">
 <xsl:choose>
  <xsl:when test="(($showPageNumber9a >= $showPageNumber10) and ($showPageNumber9a >= $showPageNumber9b))"><xsl:value-of select="$showPageNumber9a"/></xsl:when>
  <xsl:when test="(($showPageNumber10 >= $showPageNumber9a) and ($showPageNumber10 >= $showPageNumber9b))"><xsl:value-of select="$showPageNumber10"/></xsl:when>
  <xsl:when test="(($showPageNumber9b >= $showPageNumber10) and ($showPageNumber9b >= $showPageNumber9a))"><xsl:value-of select="$showPageNumber9b"/></xsl:when>
  </xsl:choose>
 </xsl:variable>

  
 
<!--PrintPageBreak-->
<xsl:template name="printPageBreaks">
	<xsl:param name="currPageNumber"/>
	
	<xsl:if test="$currPageNumber = 1">
		<xsl:text disable-output-escaping="yes">
		    &lt;x:PageBreaks>
		     &lt;x:RowBreaks>
		</xsl:text>
	</xsl:if>
	<xsl:text disable-output-escaping="yes">
	      &lt;x:RowBreak>
	       &lt;x:Row>
	</xsl:text>
	       <xsl:value-of select="40 * $currPageNumber"/>
	<xsl:text disable-output-escaping="yes">
	       &lt;/x:Row>
	      &lt;/x:RowBreak>
	</xsl:text>
	<xsl:if test="$currPageNumber = $showPageNumber - 1">
		<xsl:text disable-output-escaping="yes">
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
		</xsl:text>
	</xsl:if>
	<xsl:if test="$currPageNumber &lt; $showPageNumber - 1">
		<xsl:call-template name="printPageBreaks">
			<xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>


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
	margin:.25in .0in .25in .0in;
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
	      &lt;x:Print>
	       &lt;x:ValidPrinterInfo/>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showPageNumber != 1">
	<xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	
	<xsl:call-template name="printPageBreaks">
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>  
	
	<xsl:text disable-output-escaping="yes">
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:otherwise>
	</xsl:choose>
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
	      &lt;x:Print>
	       &lt;x:ValidPrinterInfo/>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showPageNumber != 1">
	<xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	
	<xsl:call-template name="printPageBreaks">
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>  
	
	<xsl:text disable-output-escaping="yes">
	   &lt;/x:ExcelWorksheet>
	  &lt;/x:ExcelWorksheets>
	 &lt;/x:ExcelWorkbook>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	  		&lt;x:Scale>99&lt;/x:Scale>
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
</xsl:otherwise>
</xsl:choose>
</head>

<!--Debugging code
Row number:   <xsl:value-of select="$showRowNumber9a"/>
<br/>
Page Number:   <xsl:value-of select="$showPageNumber"/>
Row list:<xsl:value-of select="position()"/>
-->

<!--Main Template-->
<body link="blue" vlink="purple">
<table cellspacing="0">
<!--
<col style="mso-width-source:userset;width:187pt"/>
<col style="mso-width-source:userset;width:13pt"/>
<col style="mso-width-source:userset;width:56pt"/>
<col style="mso-width-source:userset;width:5pt"/>
<col style="mso-width-source:userset;width:10pt"/>
<col style="mso-width-source:userset;width:41pt"/>
<col style="mso-width-source:userset;width:50pt"/>
<col style="mso-width-source:userset;width:6pt"/>
<col style="mso-width-source:userset;width:55pt"/>
<col style="mso-width-source:userset;width:2pt"/>
<col style="mso-width-source:userset;width:92pt"/>-->

<col style="mso-width-source:userset;width:192pt"/>
<col style="mso-width-source:userset;width:15pt"/>
<col style="mso-width-source:userset;width:59pt"/>
<col style="mso-width-source:userset;width:5pt"/>
<col style="mso-width-source:userset;width:9pt"/>
<col style="mso-width-source:userset;width:45pt"/>
<col style="mso-width-source:userset;width:53pt"/>
<col style="mso-width-source:userset;width:6pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:7.5pt"/>
<col style="mso-width-source:userset;width:93pt"/>


<xsl:call-template name="printform">
   <xsl:with-param name="currRowNumber" select="1"/>
   <xsl:with-param name="currPageNumber" select="1"/>
</xsl:call-template>
</table>

</body>
</html>
</xsl:template>

<!--PrintFormHead starts here-->

<xsl:template name="printformHead">

<tr style='mso-height-source:userset;height:10pt;'>
<td colspan="11" style='font-weight:bold;border-top:none;padding-bottom:0pt;text-align:right;
border-left:none;border-right:none;border-bottom-width:2pt;font-size:6pt;'>
FORM APPROVED OMB NO. 0584-0339
</td>
</tr>

<tr style='mso-height-source:userset;height:12.5pt;'>
<td colspan="3" style='font-weight:bold;vertical-align:middle;text-align:center;border-BOTTOM:none;
border-left:none;border-top-width:2pt;'>
U.S. DEPARTMENT OF AGRICULTURE
</td>
<td colspan="2" style='text-align:left;border-BOTTOM:none;border-right:none;border-left:none;border-top-width:2pt;'>
1a.
</td>
<td colspan="2" style='vertical-align:middle;text-align:left;border-BOTTOM:none;
border-left:none;border-top-width:2pt;'>
STATE NAME
</td>
<td colspan="4" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;
border-right:none;border-top-width:2pt;'>
2a. QUARTER COVERED</td>
</tr>

<tr style='mso-height-source:userset;height:24.5pt;'>
<td colspan="3" style='vertical-align:top;text-align:center;border-BOTTOM:none;
border-left:none;border-top:none;'>
FOOD AND NUTRITION SERVICE
</td>
<td colspan="2" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;border-right:none;
border-left:none;border-top:none;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;
border-left:none;border-top:none;'>
<span style='font-weight:bold'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
</span>
</td>
<xsl:variable name="test" select="/Submissions/Submission/Time/ForCYMonth/@FiscalQuarter"/>
   <xsl:choose>
   <xsl:when test="$test='1'">
<td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;  <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  FIRST<br/>&#160;&#160;  ___&#160;  SECOND             
</td>
<td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;border-left:none;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;  ___&#160;  THIRD<br/>&#160;&#160;  ___&#160;  FOURTH
</td>
  </xsl:when>
    
  <xsl:when test="$test='2'">
<td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160; ___&#160;  FIRST<br/>&#160; <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  SECOND     
</td>
<td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;border-left:none;'>
  &#160; ___&#160;  THIRD<br/>&#160;  ___&#160;  FOURTH
</td>
  </xsl:when>
  
  <xsl:when test="$test=3">
  <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;     ___&#160;  FIRST<br/>&#160;&#160;&#160;    ___&#160;  SECOND          
  </td>
  <td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;border-left:none;'>
  &#160;&#160;&#160;&#160;&#160;&#160;      <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  THIRD<br/>&#160;&#160;&#160;&#160;&#160;&#160;          ___&#160;  FOURTH
  </td>
  </xsl:when>  
 
  <xsl:when test="$test='4'">
  <td colspan="4" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  FIRST&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                    ___&#160;  THIRD<br/>&#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  SECOND&#160;&#160;&#160;&#160;&#160;&#160;&#160;         <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  FOURTH
  </td>
  </xsl:when>  

  <xsl:otherwise>
  <td colspan="4" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
  &#160;&#160;&#160;&#160;&#160;&#160;       __&#160; FIRST&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                   __&#160; THIRD<br/>&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; SECOND&#160;&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; FOURTH
  </td>
  </xsl:otherwise>
  
  </xsl:choose>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="3" style='font-weight:bold;border-top:none;vertical-align:top;text-align:center;
border-bottom:none;padding-top:0;border-left:none;text-align:center;font-size:15;'>
EMPLOYMENT AND TRAINING&#160;  (E &amp; T)
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;border-right:none;
border-left:none;border-bottom:none;padding-top:0;'>
1b.
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom:none;padding-top:0;'>
 STATE CODE
</td>
<td colspan="4" style='vertical-align:top;TEXT-ALIGN:LEFT;
border-right:none;border-bottom:none;padding-top:0;'>
2b. FEDERAL FISCAL YEAR<br/>
</td>
</tr>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="3" style='vertical-align:top;TEXT-ALIGN:center;
border-bottom-width:1.2pt;border-top:none;border-left:none;font-size:15;font-weight:bold;padding-top:0;'>
PROGRAM REPORT
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;border-right:none;'>
</td>
<td colspan="2" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;mso-number-format:General;'>
<span style='font-weight:bold'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>&#160;&#160;&#160;&#160;    
</span>
</td>
<td colspan="4" style='vertical-align:top;TEXT-ALIGN:LEFT;
border-right:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;'>
&#160;&#160;&#160;&#160;&#160;     
<span style='font-weight:bold'>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
</span><xsl:if test="string-length(/Submissions/Submission/Revision) &gt; 0">
, Revision <span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
</xsl:if>
</td>
</tr>

<tr style='mso-height-source:userset;height:35pt;'>
<td colspan="11" style='TEXT-ALIGN:left;padding-left:0pt;
border-right:none;border-top-width:1.2pt;border-left:none;padding-top:0pt;'>
</td>
</tr>
</xsl:template>

<!--PrintFormHead ends here-->

<!--PrintFormBody starts here-->
<xsl:template name="printformBody">
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="11" style='vertical-align:middle;TEXT-ALIGN:center;
border-right:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
COMPLETE ON FIRST QUARTER REPORT ONLY
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="3" style='vertical-align:top;TEXT-ALIGN:left;padding-left:0pt;
border-top:none;border-left:none;padding-top:0;'>
3a. PERSONS IN WORK REGISTRANT STATUS IN OCTOBER<br/>
&#160;&#160;&#160;&#160;&#160;     
<!--<xsl:variable name="test" select="/Submissions/Submission/ForCYMonth/@FiscalQuarter"/>
<xsl:choose>
<xsl:when test="$test=1">-->
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
<!--</xsl:when>
<xsl:otherwise/>
</xsl:choose>-->
</td>

<td colspan="4" style='vertical-align:top;TEXT-ALIGN:left;padding-left:0pt;
border-top:none;border-left:none;padding-top:0;'>
3b. NUMBER EXEMPTED<br/>
&#160;&#160;&#160;&#160;&#160;     
<!--<xsl:variable name="test1" select="/Submissions/Submission/ForCYMonth/@FiscalQuarter"/>
<xsl:choose>
<xsl:when test="$test1=1">-->
<span style='font-weight:bold;color:blue;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
<!--</xsl:when>
<xsl:otherwise/>
</xsl:choose>-->
</td>
<td colspan="4" style='vertical-align:top;TEXT-ALIGN:left;
border-top:none;border-right:none;border-left:none;padding-top:0;padding-left:0pt;'>
3c. NON-EXEMPT WORK REGISTRANTS
&#160;&#160;&#160;&#160;&#160;     
<!--<xsl:variable name="test1" select="/Submissions/Submission/ForCYMonth/@FiscalQuarter"/>
<xsl:variable name="temp" select="(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value)"/>
<xsl:variable name="temp1" select="(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value)"/>
<xsl:choose>
<xsl:when test="$test1=1">
<xsl:if test="count($temp) = 0">
<xsl:value-of select="format-number((0 - $temp1),'#,##0','number')"/>
</xsl:if>
<xsl:if test="count($temp) > 0 and count($temp1) > 0">
<xsl:value-of select="format-number(($temp - $temp1),'#,##0','number')"/>
</xsl:if>
<xsl:if test="count($temp1) = 0">
<xsl:value-of select="format-number(($temp - 0),'#,##0','number')"/>
</xsl:if>
</xsl:when>
<xsl:otherwise/>
</xsl:choose>-->
<span style='font-weight:bold;color:blue;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
</tr>


<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="11" style='vertical-align:middle;TEXT-ALIGN:center;
border-right:none;border-top:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
COMPLETE EVERY QUARTER
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
</td>
<td colspan="1" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
MONTH 1
</td>
<td colspan="3" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
MONTH 2
</td>
<td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
MONTH 3
</td>
<td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
QUARTERLY<BR/>TOTAL
</td>
<td colspan="1" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;BORDER-RIGHT:NONE;padding-top:0;'>
FISCAL YEAR TOTAL TO DATE
</td>
</tr>

<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;padding-top:0pt;border-top:none;border-left:none;'>
4. NEW WORK REGISTRANTS <span style='font-size:7pt'>(For first quarter, count<br/>&#160;&#160;&#160;   new registrants in November and December only.)</span>
</td>
<td colspan="1"  style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></span>
</td>
</tr>


<tr style='mso-height-source:userset;height:32pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;
border-top:none;border-left:none;padding-top:0pt;'>
5. WORK REGISTRANTS EXEMPTED FROM E&amp;T<br/>&#160;&#160;&#160;   PARTICIPATION <span style='font-size:7pt'>(For first quarter, count exemptions<br/>&#160;&#160;&#160;   granted in November and December only.)</span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:18pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;
border-left:none;'>
6. VOLUNTEERS WHO BEGIN E&amp;T COMPONENT
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;BORDER-RIGHT:NONE;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></span>
</td>
</tr>


<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;
border-top:none;border-left:none;padding-top:0pt;'>
7. E&amp;T MANDATORY PARTICIPANTS WHO BEGIN<br/>&#160;&#160;&#160;   E&amp;T COMPONENT <span style='font-size:7pt'>(Include applicants, if appropriate.)</span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:42pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;border-left:none;padding-top:0pt;'>
8. WORK REGISTRANTS SENT NOTICE OF<br/>&#160;&#160;&#160;   ADVERSE ACTION AND, <span style='font-size:7pt'>IF APPROPRIATE<br/>&#160;&#160;&#160;   APPLICANTS DENIED CERTIFICATION FOR<br/>&#160;&#160;&#160;   FAILURE TO COMPLY WITH E &amp; T</span>
</td>

<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-left:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-left:none;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></span>
</td>
<td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-left:none;BORDER-RIGHT:NONE;'>
<span style=''><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></span>
</td>
</tr>

</xsl:template>
<!--PrintFormBody ends here-->

<!--DYNAMIC-TEMPLATE starts here-->

<xsl:template name="printformDynamicSection">
    <xsl:param name="currRowNumber"/>
    <xsl:param name="currShowRowNumber"/>
    <xsl:param name="currPageNumber"/>
    
<tr style='mso-height-source:userset;height:24pt;'>
<td colspan="11"  style='TEXT-ALIGN:center;font-size:9pt;
border-top:none;border-left:none;border-right:none;font-weight:bold;padding-top:0pt;'>
COMPLETE ON FOURTH QUARTER REPORT ONLY FOR ENTIRE FISCAL YEAR
<br/><span style='padding-top:0pt;font-style:italic;font-size:9pt;font-weight:normal;'>(Attach separate sheet, if needed.)</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="5"  style='TEXT-ALIGN:left;border-left:none;'>
9. WORK REGISTRANTS EXEMPTED BY CATEGORY<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;              (List Exemption Categories)
</td>
<td colspan="6"  style='TEXT-ALIGN:left;border-left:none;border-right:none;'>
10. FOOD STAMP PARTICIPANTS WHO BEGIN EACH COMPONENT<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                                (List Components)
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:CENTER;border-left:none;font-weight:bold;'>
CATEGORICAL EXEMPTIONS
</td>
<td colspan="3"  style='TEXT-ALIGN:CENTER;font-weight:bold;'>
NO. BY TYPE OF EXEMPTION
</td>
<td colspan="4"  style='TEXT-ALIGN:center;vertical-align:middle;font-weight:bold;'>
COMPONENTS
</td>
<td colspan="2"  style='TEXT-ALIGN:center;border-left:none;border-right:none;font-weight:bold;'>
NO. WHO BEGIN EACH COMPONENT
</td>
</tr>

<xsl:variable name="Temp" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a']"/> 
<xsl:variable name="Temp1" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']"/>

<xsl:choose>
<xsl:when test="$showRowNumber9a >= $showRowNumber10">

<xsl:for-each select="$Temp">
<xsl:variable name="rowPosition" select="position()"/>
 <xsl:if test="(($rowPosition &lt;= $showRowNumber9a) and ($rowPosition >= $currRowNumber) and ($rowPosition &lt; ($currRowNumber + $currShowRowNumber)))">
 
    <xsl:variable name="RowNumber" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a']"/>
    <xsl:variable name="LookupId" select="/Submissions/Submission/SubmissionData/Row[@LookupId]"/>       
    <xsl:variable name="RowIdentifier" select="/Submissions/Submission/SubmissionData/Row[@RowIdentifier]"/> 
 <tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2"  style='text-align:left;padding-top:0pt;border-left:none;'>
<xsl:value-of select="./@LookupId"/>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(./Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>

<xsl:if test="$Temp1">
<xsl:variable name="rowPosition1" select="position()"/>

<xsl:choose>
<xsl:when test="(($rowPosition1 &lt;= $showRowNumber10) and ($rowPosition1 >= $currRowNumber) and ($rowPosition1 &lt; ($currRowNumber + $currShowRowNumber)))">
    <xsl:variable name="RowNumber1" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']"/>
    <xsl:variable name="LookupId1" select="/Submissions/Submission/SubmissionData/Row[@LookupId]"/>       
    <xsl:variable name="RowIdentifier1" select="/Submissions/Submission/SubmissionData/Row[@RowIdentifier]"/> 
 
<td colspan="4"  style='TEXT-ALIGN:left;vertical-align:middle;padding-top:0pt;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/@LookupId"/>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;border-left:none;color:blue;font-weight:bold;border-right:none;padding-top:0pt;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<!--</xsl:if>-->
</xsl:when>
<xsl:otherwise>
<td colspan="4"  style='TEXT-ALIGN:left;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;background:silver;mso-pattern:auto none;border-left:none;color:blue;font-weight:bold;border-right:none;padding-top:0pt;'>
</td>
</xsl:otherwise>
</xsl:choose>
</xsl:if>
<xsl:if test="(($showRowNumber10=0))">
<td colspan="4"  style='TEXT-ALIGN:left;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;background:silver;mso-pattern:auto none;border-left:none;color:blue;font-weight:bold;border-right:none;padding-top:0pt;'>
</td>
</xsl:if>
</tr>
</xsl:if>
</xsl:for-each>
</xsl:when>

<xsl:when test="$showRowNumber10 >= $showRowNumber9a">
<xsl:for-each select="$Temp1">
<xsl:variable name="rowPosition1" select="position()"/>

<xsl:if test="$showRowNumber9a=0">
<xsl:if test="(($rowPosition1 &lt;= $showRowNumber10) and ($rowPosition1 >= $currRowNumber) and ($rowPosition1 &lt; ($currRowNumber + $currShowRowNumber)))">
 <tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
    <xsl:variable name="RowNumber1" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']"/>
    <xsl:variable name="LookupId1" select="/Submissions/Submission/SubmissionData/Row[@LookupId]"/>       
    <xsl:variable name="RowIdentifier1" select="/Submissions/Submission/SubmissionData/Row[@RowIdentifier]"/> 
<td colspan="4"  style='TEXT-ALIGN:left;vertical-align:middle;padding-top:0pt;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/@LookupId"/>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;border-left:none;color:blue;font-weight:bold;border-right:none;padding-top:0pt;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>
</xsl:if>
</xsl:if>

<xsl:if test="$Temp">
<xsl:variable name="rowPosition" select="position()"/>
 
 <xsl:if test="((($rowPosition &lt;= $showRowNumber9a) and ($rowPosition >= $currRowNumber) and ($rowPosition &lt; ($currRowNumber + $currShowRowNumber))) or (($rowPosition1 &lt;= $showRowNumber10) and ($rowPosition1 >= $currRowNumber) and ($rowPosition1 &lt; ($currRowNumber + $currShowRowNumber))))">
 <tr style='mso-height-source:userset;height:12pt;'>
    <xsl:variable name="RowNumber" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a']"/>
    <xsl:variable name="LookupId" select="/Submissions/Submission/SubmissionData/Row[@LookupId]"/>       
    <xsl:variable name="RowIdentifier" select="/Submissions/Submission/SubmissionData/Row[@RowIdentifier]"/> 

<td colspan="2"  style='text-align:left;padding-top:0pt;border-left:none;border-right:none;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a'][$rowPosition]/@LookupId"/>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9a'][$rowPosition]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>


<xsl:if test="$Temp1">

<xsl:if test="(($rowPosition1 &lt;= $showRowNumber10) and ($rowPosition1 >= $currRowNumber) and ($rowPosition1 &lt; ($currRowNumber + $currShowRowNumber)))">

    <xsl:variable name="RowNumber1" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']"/>
    <xsl:variable name="LookupId1" select="/Submissions/Submission/SubmissionData/Row[@LookupId]"/>       
    <xsl:variable name="RowIdentifier1" select="/Submissions/Submission/SubmissionData/Row[@RowIdentifier]"/> 
<td colspan="4"  style='TEXT-ALIGN:left;padding-top:0pt;vertical-align:middle;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/@LookupId"/>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;border-left:none;color:blue;font-weight:bold;border-right:none;padding-top:0pt;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10'][$rowPosition1]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</xsl:if>
</xsl:if>
</tr>
</xsl:if>
</xsl:if>
</xsl:for-each>

</xsl:when>
</xsl:choose>

<!--<xsl:value-of select="$showRowNumber9b"/>-->
<xsl:choose>
<xsl:when test="$showRowNumber9a >= $showRowNumber10">
<xsl:call-template name="printformBlankRows">
  <xsl:with-param name="blankRowNumber" select="$currRowNumber + $currShowRowNumber - 1 - $showRowNumber9a"/>
</xsl:call-template>
</xsl:when>
<xsl:when test="$showRowNumber10 >= $showRowNumber9a">
<xsl:call-template name="printformBlankRows">
  <xsl:with-param name="blankRowNumber" select="$currRowNumber + $currShowRowNumber - 1 - $showRowNumber10"/>
</xsl:call-template>
</xsl:when>
</xsl:choose>



<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;border-left:none;'>
<span style='font-weight:bold;TEXT-ALIGN:right'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;        Total Categorical Exemptions  =></span>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;vertical-align:middle;'>
<xsl:if test="$currPageNumber = $showPageNumber9a">
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9aT']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</xsl:if>
</td>
<td colspan="4"  style='TEXT-ALIGN:left;vertical-align:middle;font-weight:bold;'>
Total Who Begin All Components  =>
</td>
<td colspan="2"  style='TEXT-ALIGN:right;border-left:none;border-right:none;vertical-align:middle;'>
<xsl:if test="$currPageNumber = $showPageNumber10">
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10T']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</xsl:if>
</td>
</tr>




<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="2"  style='vertical-align:middle;font-weight:bold;border-top:none;border-bottom:none;TEXT-ALIGN:center;border-left:none;border-right:none;'>
INDIVIDUAL EXEMPTIONS</td>
<td colspan="3"  style='TEXT-ALIGN:CENTER;border-top:none;border-bottom:none;border-left:none;'>
</td>
<td colspan="6"  style='TEXT-ALIGN:CENTER;background:silver;mso-pattern:auto none;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
</td>
</tr>

<!--New-->
<xsl:if test="$showRowNumber9b=0">
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
<td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
<td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
</tr>
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
<td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
<td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
</tr>
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
<td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
<td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
</tr>

<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
<td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
<td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
</tr>

<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2" style='border-right:none;border-left:none;'></td>
<td colspan="3" style='border-left:none;'></td>
<td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
<td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
</tr>
</xsl:if>



<xsl:for-each select = "/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']"> 
<xsl:variable name="rowPosition2" select="position()"/>
 <xsl:if test="($rowPosition2 &lt;= $showRowNumber9b) and ($rowPosition2 >= $currRowNumber) and ($rowPosition2 &lt; ($currRowNumber + $currShowRowNumber))">
    <xsl:variable name="RowNumber" select="./@RowNumber"/>
    <xsl:variable name="LookupId" select="./@LookupId"/>       
    <xsl:variable name="RowIdentifier" select="./@RowIdentifier"/> 
    
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="2"  style='text-align:left;padding-top:0pt;border-left:none;border-right:none;'>
<xsl:value-of select="./@LookupId"/>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(./Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4"  style='background:silver;mso-pattern:auto none;TEXT-ALIGN:left;border-right:none;vertical-align:middle;'>
</td>
<td colspan="2"  style='background:silver;mso-pattern:auto none;TEXT-ALIGN:center;border-left:none;border-right:none;'>
</td>
</tr>
</xsl:if>
</xsl:for-each>
<xsl:if test="$showRowNumber9b">
<xsl:call-template name="printformBlankRows">
  <xsl:with-param name="blankRowNumber" select="$currRowNumber + $currShowRowNumber - 1 - $showRowNumber9b"/>
</xsl:call-template>
</xsl:if>


<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;border-left:none;'>
<span style='font-weight:bold;TEXT-ALIGN:right'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;        Total Individual Exemptions  =></span>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;vertical-align:middle;'>
<xsl:if test="$currPageNumber = $showPageNumber9b">
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9bT']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</xsl:if>
</td>
<td colspan="4"  style='background:silver;mso-pattern:auto none;TEXT-ALIGN:left;border-right:none;vertical-align:middle;'>
</td>
<td colspan="2"  style='background:silver;mso-pattern:auto none;TEXT-ALIGN:center;border-left:none;border-right:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;border-left:none;'>
<span style='font-weight:bold;TEXT-ALIGN:right'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                    Total All Exemptions  =></span>
</td>
<td colspan="3"  style='TEXT-ALIGN:right;vertical-align:middle;'>
<xsl:choose>
<xsl:when test="$showPageNumber9a  &gt;= $showPageNumber9b">
 <xsl:if test="$currPageNumber = $showPageNumber9a">
 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9T']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
 </xsl:if>
</xsl:when>
<xsl:when test="$showPageNumber9b &gt;= $showPageNumber9a">
<xsl:if test="$currPageNumber = $showPageNumber9b">
  <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9T']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</xsl:if>
</xsl:when>
</xsl:choose>
<!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9T']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>-->
</td>
<td colspan="4"  style='background:silver;mso-pattern:auto none;border-right:none;vertical-align:middle;'>
</td>
<td colspan="2"  style='background:silver;mso-pattern:auto none;border-right:none;vertical-align:middle;'>
</td>
</tr>

</xsl:template>

<!--PrintformDYNAMICSection Ends-->

<!--         PrintForm Blank Rows         -->
<xsl:template name="printformBlankRows">
   <xsl:param name="blankRowNumber"/>
   <!--<xsl:if test="$blankRowNumber > 0">
      <tr style='mso-height-source:userset;height:12pt;'>
           <td colspan="5"  style='text-align:center;border-top:none;border-left:none;border-right:none;'> </td>    
           <td colspan="6"  style='TEXT-ALIGN:CENTER;border-top:none;border-right:none;'></td>
      </tr>
  <xsl:call-template name="printformBlankRows">
   <xsl:with-param name="blankRowNumber" select="$blankRowNumber - 1"/>
  </xsl:call-template>     
 </xsl:if>-->
 <xsl:choose>
 <xsl:when test="(($showRowNumber9a >= $showRowNumber10) or ($showRowNumber10 >= $showRowNumber9a))">
 <xsl:if test="$blankRowNumber > 0">
 <tr style='mso-height-source:userset;height:12pt;'>
           <!--<td colspan="5"  style='text-align:center;border-top:none;border-left:none;border-right:none;'> </td>    
           <td colspan="6"  style='TEXT-ALIGN:CENTER;border-top:none;border-right:none;'></td>-->
           <td colspan="2" style='border-right:none;border-left:none;'></td>
           <td colspan="3" style='border-left:none;'></td>
           <td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
           <td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
   </tr>
  <xsl:call-template name="printformBlankRows">
   <xsl:with-param name="blankRowNumber" select="$blankRowNumber - 1"/>
  </xsl:call-template>     
 </xsl:if>
 </xsl:when>
 
   
 <xsl:when test="$showRowNumber9b">
 <xsl:if test="$blankRowNumber > 0">
 <tr style='mso-height-source:userset;height:12pt;'>
           <!--<td colspan="5"  style='text-align:center;border-top:none;border-left:none;border-right:none;'> </td>    
           <td colspan="6"  style='TEXT-ALIGN:CENTER;border-top:none;border-right:none;'></td>-->
           <td colspan="2" style='border-right:none;border-left:none;'></td>
           <td colspan="3" style='border-left:none;'></td>
           <td colspan="4" style='border-right:none;border-left:none;background:silver;mso-pattern:auto none;'></td>
           <td colspan="2" style='border-left:none;border-right:none;background:silver;mso-pattern:auto none;'></td>
   </tr>
   
  <xsl:call-template name="printformBlankRows">
   <xsl:with-param name="blankRowNumber" select="$blankRowNumber - 1"/>
  </xsl:call-template>     
 </xsl:if>
 </xsl:when>
</xsl:choose>
  
 
</xsl:template>

<!--FOOTER-TEMPLATE starts here-->
<xsl:template name="printformFoot">
  <xsl:param name="currPageNumber"/>

<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="11"  style='TEXT-ALIGN:center;vertical-align:bottom;font-size:9pt;
border-top:none;border-left:none;border-right:none;padding-top:0pt'>
I certify that this report is correct and complete to the best of my knowledge.
</td>
</tr>

<tr style='mso-height-source:userset;height:35pt;'>
<td colspan="11"  style='TEXT-ALIGN:LEFT;vertical-align:TOP;
border-top:none;border-left:none;border-right:none;padding-top:0pt'>
11. REMARKS<br/>&#160;&#160;&#160;&#160;&#160;      
<xsl:choose>
		<xsl:when test="contains(normalize-space(/Submissions/Submission/Remarks), '~')">
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission/Remarks), '~')!= ''">
				<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
				<br/>&#160;&#160;&#160;&#160;&#160;      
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

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="1"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
12. SIGNATURE
</td>
<td colspan="5"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
13. TITLE
</td>
<td colspan="3"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
14. DATE<br/>
&#160;&#160;&#160;&#160;&#160;      <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/SignDate"/>
</span>
</td>
<td colspan="2"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;border-right:none;padding-top:0pt;'>
15. PHONE NUMBER
</td>
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="1"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
STAMP DATE<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/StampDate"/>
</span>
</td>
<td colspan="5"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
LAST UPDATED BY<br/>
<span style='font-weight:bold;'>
<xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@UserId)"/>
</span>
</td>
<td colspan="5"  style='text-align:left;padding-top:0;
border-left:none;border-right:none;'>
LAST UPDATED ON<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
</span>
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="1"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:1.5pt solid;'>
FORM FNS - 583 (7-92) Previous editions obsolete<br/>NDB Electronic Version
</td>
<td colspan="8"  style='border-bottom:none;padding-top:0pt;text-align:LEFT;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:none;border-top:1.5pt solid;'>
No further monies or other benefits may be paid out under this program unless this report is completed and filed as required by regulation (7 CFR 273.7)
</td>
<td colspan="2"  style='padding-top:0pt;text-align:right;
border-left:none;border-right:none;border-top:1.5pt solid;font-size:6pt;border-bottom:none;'>
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
<br/>Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$showPageNumber"/>
</td>
</tr>
</xsl:template>

<xsl:template name="printform">
<xsl:param name="currRowNumber"/>
<xsl:param name="currPageNumber"/>
<xsl:if test="$currPageNumber &lt;= $showPageNumber">
 <xsl:call-template name="printformHead"/>
  <xsl:choose>
   <xsl:when test="$currPageNumber=1">
     <xsl:call-template name="printformBody"/>
     <xsl:call-template name="printformDynamicSection">
       <xsl:with-param name="currRowNumber" select="$currRowNumber"/>
       <xsl:with-param name="currShowRowNumber" select="5"/>
       <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
     </xsl:call-template>    
   </xsl:when>
   <xsl:otherwise>
      <xsl:call-template name="printformDynamicSection">
       <xsl:with-param name="currRowNumber" select="$currRowNumber"/>
       <xsl:with-param name="currShowRowNumber" select="10"/>
       <xsl:with-param name="currPageNumber" select="$currPageNumber"/>   
       </xsl:call-template>
   </xsl:otherwise>
  </xsl:choose>
  
  <xsl:call-template name="printformFoot">
      <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
  </xsl:call-template>
  
  
  
  <xsl:if test="$currPageNumber!=$showPageNumber">
      <PageBreaks/>
      <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
      </tr> 
      <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
      </tr> 
      <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
      </tr> 
      <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
      </tr> 
  </xsl:if>
  
  <xsl:choose>
     <xsl:when test="$currPageNumber=1">
        <xsl:call-template name="printform">
          <xsl:with-param name="currPageNumber" select="$currPageNumber+1"/>
          <xsl:with-param name="currRowNumber" select="$currRowNumber+5"/>
        </xsl:call-template> 
      </xsl:when>
      <xsl:otherwise>
         <xsl:call-template name="printform">
           <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
           <xsl:with-param name="currRowNumber" select="$currRowNumber + 10"/>         
         </xsl:call-template>
       </xsl:otherwise>       
  </xsl:choose>
</xsl:if>

</xsl:template>
</xsl:stylesheet>