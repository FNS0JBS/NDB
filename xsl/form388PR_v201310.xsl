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
	margin:.5in .25in .5in .25in;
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
	width:717.2pt}
tr
	{mso-height-source:userset;
	height:24.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:9pt;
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
<col style="mso-width-source:userset;width:168.6pt"/>
<col style="mso-width-source:userset;width:122.0pt"/>
<col style="mso-width-source:userset;width:129.6pt"/>
<col style="mso-width-source:userset;width:71.7pt"/>
<col style="mso-width-source:userset;width:73.1pt"/>
<col style="mso-width-source:userset;width:152.2pt"/>

  <tr style='mso-height-source:userset;height:10pt;font-weight:bold;'> 
    <td colspan="6" style='font-size:8.0pt;vertical-align:top;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">    </div> 
    </td>
  </tr>
  <tr style='mso-height-source:userset;'> 
    <td colspan="6" style='vertical-align:bottom;border-top: 2pt solid;text-align:center;border-bottom:none;border-right:none;border-left:none;height:31.5pt;'>
    U.S. DEPARTMENT OF AGRICULTURE <br/> 
    Food and Nutrition Service
    </td>   
  </tr>
  <tr style='mso-height-source:userset;height:16pt;'> 
    <td colspan="6" style='vertical-align:top;font-weight:bold;font-size:12.0pt;text-align:center;border-right:none;border-bottom:none;border-top:none;border-left:none;'>
      STATE ISSUANCE AND PARTICIPATION ESTIMATES
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15.75pt;'> 
    <td colspan="6" style='vertical-align:middle;border-top:none;border-left:none;border-right:none;text-align:center;'>DUE DATE: By the 19th of each month to the appropriate FNS Regional Office and send electronically to the FNS Regional Office</td>   
  </tr>
	<tr style='mso-height-source:userset;height:24pt;'>
		<td colspan="2" style='vertical-align:middle;border-top:none;border-left:none;border-top: 1.2pt solid;'>
			
		</td>
	<td style='font-weight:bold;font-size:9.0pt;text-align:center;width:103pt;vertical-align:middle;border-top: 1.2pt solid;'>CURRENT MONTH</td>
    <td colspan="2" style='font-weight:bold;font-size:9.0pt;text-align:center;width:113pt;vertical-align:middle;border-top: 1.2pt solid;'>PREVIOUS MONTH</td>
    <td style='font-weight:bold;font-size:9.0pt;text-align:center;width:123pt;vertical-align:middle;border-right:none;border-top: 1.2pt solid;'>SECOND <br/>PRECEDING MONTH</td>
	</tr>
  <tr> 
    <td rowspan="2" colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;font-weight:bold;border-bottom:none;border-left:none;'>
        1. STATE AND CODE 
        <span style='text-decoration:underline;'>
		   <xsl:choose>
			   
		      <xsl:when test="/Submissions/Submission/Geographic/@Level = 'Agency'">
		        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/> (<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>) 
		        <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>, Revision <xsl:value-of select="/Submissions/Submission/Revision"/>
		        &#160;&#160;&#160;&#160;&#160;&#160;
		      </xsl:when>
		      <xsl:otherwise>
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
				&#160;&#160;
		        <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
		        &#160;&#160;&#160;&#160;&#160;&#160;
		      </xsl:otherwise>
		   </xsl:choose>
        </span>
    </td>
    <td style='border-top: 1.2pt solid;border-bottom:none;text-align:center;'>MONTH/YEAR</td>
    <td colspan="2" style='border-top: 1.2pt solid;border-bottom:none;text-align:center;'>MONTH/YEAR</td>
    <td style='border-top: 1.2pt solid;border-bottom:none;border-right:none;text-align:center;'>MONTH/YEAR</td>
  </tr>
  <tr>
	  <!--<td style='border-top: 1.2pt solid;vertical-align:middle;font-weight:bold;border-top:none;border-left:none;'>-->
		  <!--<xsl:choose>
		  
		  <xsl:when test="/Submissions/Submission/Geographic/@Level = 'Agency'">
		        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/> (<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>) 
		        <xsl:value-of select="substring(/Submissions/Submission/Program/@ProgramId,6,5)"/>&#160;&#160;&#160;&#160;&#160;&#160;
		      </xsl:when>
		  <xsl:otherwise>
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
				&#160;&#160;
		        <xsl:value-of select="substring(/Submissions/Submission/Program/@ProgramId,6,5)"/>
		        &#160;&#160;&#160;&#160;&#160;&#160;
		      </xsl:otherwise>
		  </xsl:choose>-->
	  <!--</td>-->
    <td style='mso-number-format:"\@";text-align:center;border-top:none;'>
 <xsl:if test="string-length(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth) &gt; 0">
    <b><xsl:value-of select="number(substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,5,2))"/>/<xsl:value-of select="substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,1,4)"/></b>
 </xsl:if>    
    </td>
    <td colspan="2" style='mso-number-format:"\@";text-align:center;border-top:none;'>
  <xsl:if test="string-length(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth) &gt; 0">
	    <b>
			<xsl:call-template name="printPreviousMonth">
		    	<xsl:with-param name="year" select="number(substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,1,4))"/>
		    	<xsl:with-param name="month" select="number(substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,5,2))"/>
		    </xsl:call-template>
    	</b>
  </xsl:if>
    </td>
    <td style='mso-number-format:"\@";text-align:center;border-top:none;border-right:none;'>
   <xsl:if test="string-length(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth) &gt; 0">
	    <b>
			<xsl:call-template name="printSecondPrecedingMonth">
		    	<xsl:with-param name="year" select="number(substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,1,4))"/>
		    	<xsl:with-param name="month" select="number(substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,5,2))"/>
		    </xsl:call-template>
    	</b>
   </xsl:if> 	
    </td>
  </tr>
  <tr> 
    <td colspan="2" style='vertical-align:middle;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
      2. ISSUANCE (DOLLARS)   _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _
      <span style='text-decoration:underline;text-align:right;'></span>
    </td>
    <td>ORIGINAL ESTIMATE</td>
    <td colspan="2" >REVISED ESTIMATE</td>
    <td style='border-right:none;'>ACTUAL/FINAL</td>
  </tr>
  <tr>
	  <td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
		  Regular Ongoing Food Benefit (75%)
	  </td>
    <td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
 <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='1']/@Value) &gt; 0">
		$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
 </xsl:if>		
	</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
 <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='2']/@Value) &gt; 0">
		$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
 </xsl:if>
	</td>
	<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-right:none;'>
  <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='3']/@Value) &gt; 0">
		$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
  </xsl:if>
	</td>
  </tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Regular Ongoing Cash Benefit (25%)
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='1']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='2']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;border-right:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='3']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Disaster
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='1']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='2']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;border-right:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='3']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Disaster Supplement
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='1']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='2']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;border-right:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='3']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Adjustment
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='1']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='2']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;border-right:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='3']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Total Issuance
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='1']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='2']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";border-top:none;border-right:none;'>
			<xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='3']/@Value) &gt; 0">
				$<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2_6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
			</xsl:if>
		</td>
	</tr>
  <tr> 
    <td colspan="2" style='vertical-align:middle;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
      3. NUMBER OF PARTICIPATING PEOPLE _ _ _ _ _ _ _ _ _ _ _ _ _ _ _
    </td>
    <td >ORIGINAL ESTIMATE</td>
    <td colspan="2" >REVISED ESTIMATE</td>
    <td style='border-right:none;'>ACTUAL/FINAL</td>
  </tr>
  <tr>
	  <td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
		  Regular Ongoing
	  </td>
    <td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
	</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Disaster
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Disaster Supplement
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Adjustment
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-bottom:none;border-top:none;border-left:none;'>
			Total People
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3_5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	
  <tr>
	  
    <td colspan="5" style='border-top:none;border-bottom:none;border-top:none;border-left:none;'>(a) NON ASSISTANCE (SEE SPECIAL INSTRUCTIONS FOR MARCH AND 
      SEPTEMBER REPORTING OF THIS ITEM)</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
  <tr> 
    <td colspan="5" style='border-top:none;border-bottom:none;border-top:none;border-left:none;'>(b) PUBLIC ASSISTANCE (SEE SPECIAL INSTRUCTIONS FOR MARCH 
      AND SEPTEMBER REPORTING OF THIS ITEM)</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
  <tr> 
    <td colspan="2" style='vertical-align:middle;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
      4. NUMBER OF PARTICIPATING HOUSEHOLDS  _ _ _ _ _ _ _ _ _ _ _
    </td>
    <td >ORIGINAL ESTIMATE</td>
    <td colspan="2" >REVISED ESTIMATE</td>
    <td style='border-right:none;'>ACTUAL/FINAL</td>
  </tr>
  <tr>
	  <td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
		  Regular Ongoing
	  </td>
    <td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
	</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			Disaster
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			Disaster Supplement
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			Adjustment
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			Total Households
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4_5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
  <tr>
	  
    <td colspan="5" style='border-top:none;border-bottom:none;border-top:none;border-left:none;'>(a) NON ASSISTANCE (SEE SPECIAL INSTRUCTIONS FOR MARCH AND 
      SEPTEMBER REPORTING OF THIS ITEM)</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
  <tr>
	  
    <td colspan="5" style='border-top:none;border-left:none;border-bottom:none;'>(b) PUBLIC ASSISTANCE (SEE SPECIAL INSTRUCTIONS FOR MARCH 
      AND SEPTEMBER REPORTING OF THIS ITEM)</td>
    <td style='color:blue;font-weight:bold;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
	</td>
  </tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
      5. ELDERLY - 20% _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _ _
    </td>
		<td >ORIGINAL ESTIMATE</td>
		<td colspan="2" >REVISED ESTIMATE</td>
		<td style='border-right:none;'>ACTUAL/FINAL</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			20% Issuance Total
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
	<tr>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-weight:bold;border-top:none;border-bottom:none;border-top:none;border-left:none;'>
			Number of People Receiving 20%
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
		</td>
		<td colspan="2" style='color:blue;font-weight:bold;text-align:right;border-top:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
		</td>
		<td style='color:blue;font-weight:bold;text-align:right;border-top:none;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5_2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
		</td>
	</tr>
  <tr style='mso-height-source:userset;height:60.0pt;font-weight:bold;'> 
    <td colspan="6" style='border-left:none;border-right:none;'>6. REMARKS <br/>
      (Please include details explaining any significant increases / decreases in issuance - ex: carry over dollars.)<br/>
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
	</xsl:choose>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="1" style='font-weight:bold;border-left:none;'>DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
    <td colspan="3" style='font-weight:bold;'>NAME OF AUTHORIZED OFFICIAL</td>
    <td colspan="2" style='font-weight:bold;border-right:none;'>TITLE OF AUTHORIZED OFFICIAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="1" style='border-bottom: 2pt solid;font-weight:bold;border-left:none;'>STAMP/CERTIFY DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="3" style='border-bottom: 2pt solid;font-weight:bold;'>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@Name"/>
    	 </span>
    </td>
    <td colspan="2" style='border-bottom: 2pt solid;font-weight:bold;border-right:none;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="2" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:8pt;border:none;'>
      FORM FNS-388 (PR) (10-13) Previous editions are obsolete <br></br>
      NDB Electronic Version
    </td>
    <td colspan="2" style='font-weight:bold;vertical-align:middle;border-BOTTOM:none;height:40.0pt;
border-left:none;border-right:none;border-top:none;text-align:center'>
      <span style='vertical-align:top;font-size:20pt;font-weight:bold;'>SBU</span>
    </td>
    <td colspan="2" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:8pt;text-align:right;border:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> <br></br>
    Page 1 of 1 <br></br>
    <span style='font-size:6pt;'>Original - FNS REGIONAL OFFICE</span>  
    </td>
  </tr>
 <!-- <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="3" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border:none;'>FPRS Electronic Version</td>
    <td colspan="2"></td> 
    <td colspan="3" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border:none;'>Page 1 of 1</td>
  </tr>
 <tr style='mso-height-source:userset;height:30pt;'>
    <td colspan="3" style='font-weight:bold;vertical-align:middle;border-BOTTOM:none;
border-left:none;border-right:none;border-top:none;text-align:right'>
      <span style='text-align:center;vertical-align:top;font-size:20pt;font-weight:bold;'>SBU</span>
    </td>
    <td colspan="3" style='vertical-align:middle;border-BOTTOM:none;
border-left:none;border-right:none;border-top:none;text-align:right'>
      <span style='font-size:6pt;'>Original - FNS REGIONAL OFFICE</span>
    </td>
  </tr>-->
</table>
</body>
</html>

</xsl:template>
<xsl:template name="printPreviousMonth">
	<xsl:param name="year"/>
	<xsl:param name="month"/>
	<xsl:choose>
		<xsl:when test="$month = 1">
			12/<xsl:value-of select="$year - 1"/>
		</xsl:when>
		<xsl:otherwise>
			<xsl:value-of select="$month - 1"/>/<xsl:value-of select="$year"/>
		</xsl:otherwise>
	</xsl:choose>
</xsl:template>

<xsl:template name="printSecondPrecedingMonth">
	<xsl:param name="year"/>
	<xsl:param name="month"/>
	<xsl:choose>
		<xsl:when test="$month=2">
			12/<xsl:value-of select="$year - 1"/>
		</xsl:when>
		<xsl:when test="$month=1">
			11/<xsl:value-of select="$year - 1"/>
		</xsl:when>
		<xsl:otherwise>
			<xsl:value-of select="$month - 2"/>/<xsl:value-of select="$year"/>
		</xsl:otherwise>
	</xsl:choose>
</xsl:template>

</xsl:stylesheet>