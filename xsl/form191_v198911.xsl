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
<xsl:variable name = "showColNumber">4</xsl:variable> 
<xsl:variable name = "ProgramId"><xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/></xsl:variable> 
<xsl:variable name = "ZipLength"><xsl:value-of select="string-length(/Submissions/Submission/Agency/@Zip)"/></xsl:variable> 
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
	margin:.5in .0in .25in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:Portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:481.0pt}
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
<col style="mso-width-source:userset;width:88.0pt"/>
<col style="mso-width-source:userset;width:48.0pt"/>
<col style="mso-width-source:userset;width:82.0pt"/>
<col style="mso-width-source:userset;width:52.6pt"/>
<col style="mso-width-source:userset;width:52.6pt"/>
<col style="mso-width-source:userset;width:52.6pt"/>
<col style="mso-width-source:userset;width:52.6pt"/>
<col style="mso-width-source:userset;width:52.6pt"/>

<tr style='mso-height-source:userset;height:8.5pt;'> 
	<td colspan="4" style='font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:2.0pt solid'> 
	</td>
	<td colspan="4" style='font-size:6.5pt;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:2.0pt solid;'> 
		<div align="right">FORM APPROVED OMB NO. 584-0025</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
	<td colspan="6" style='border-bottom:none;border-left:none;font-size:7.5pt'> 
		<div align="center">U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</div>
	</td>
	<td colspan="2" style='border-bottom:none;border-left:none;border-right:none;'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
    <td colspan="6" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;font-size:10.0pt;'> 
      <div align="center">RACIAL/ETHNIC GROUP PARTICIPATION</div>
     </td>
    <td colspan="2" style='border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
	<td colspan="6" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;font-size:10.0pt;'> 
    <div align="center">(WIC AND COMMODITY SUPPLEMENTAL FOOD PROGRAMS)</div>
    </td>
	<td colspan="2" style='border-bottom:none;border-top:none;border-left:none;border-right:none;'>
	<xsl:choose> 
		<xsl:when test="$ProgramId='WIC'">
			&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>WIC&#160;&#160;&#160;&#160;&#160;&#160;
			<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>CSFP
		</xsl:when>
		<xsl:when test="$ProgramId='CSFP'">
			&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>WIC&#160;&#160;&#160;&#160;&#160;&#160;
			<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>CSFP
		</xsl:when>
	</xsl:choose>
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.3pt;'> 
	<td colspan="6" style='border-bottom:none;border-top:none;border-left:none;font-size:8.0pt;'> 
    <div align="center">FNS INSTRUCTION 113 - 2</div>
    </td>
   <td colspan="2" style='border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:25.8pt;'> 
	<td colspan="6" style='border-bottom:none;border-top:none;border-left:none;'> 
	No further monies or other benefits may be paid out under this program
    unless this report is completed<br/>and filed as required by existing regulation.  
	</td>
	<td colspan="2" style='border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:25.0pt;'>
	<td colspan="2" style='font-size:9.0pt;border-top:1.2pt solid;border-left:none;border-bottom:none;'> 
		1.&#160;STATE<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>&#160;&#160;&#160;&#160;    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
		</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-top:1.2pt solid;border-bottom:none;border-right:none;'> 
		2.&#160;LOCAL AGENCY CODE<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>&#160;&#160;&#160;&#160;&#160;
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-top:1.2pt solid;border-right:none;border-bottom:none;border-left:none;'> 
		NO. OF CLINICS<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=2]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
		</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="8" style='font-size:9.0pt;border-bottom:none;border-left:none;border-right:none'> 
		3.&#160;REPORTING LOCAL AGENCY
	</td>
</tr>  	
<xsl:if test="string-length(/Submissions/Submission/Agency/@Address3) = 0" > 	
<tr style='mso-height-source:userset;height:58.0pt;'>
	<td colspan="2" style='border-left:none;border-right:none;border-top:none;'></td>
	<td colspan="6" style='border-left:none;border-right:none;border-top:none;font-weight:bold'> 
		&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		<br/>
		&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@Address1) > 0" ><xsl:value-of select="/Submissions/Submission/Agency/@Address1"/></xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Agency/@Address2) > 0" >
			<br/>&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address2"/>
		</xsl:if>
		<br/>
		<xsl:choose>
			<xsl:when test="$ZipLength > 5"> 
			&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@City) > 0" >
			<xsl:value-of select="/Submissions/Submission/Agency/@City"/></xsl:if>&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@State) > 0" >
			<xsl:value-of select="/Submissions/Submission/Agency/@State"/>,&#160; </xsl:if> 
			<xsl:if test="string-length(/Submissions/Submission/Agency/@Zip) > 0" >
			<xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 1, 5)"/>-</xsl:if><xsl:if test="string-length(/Submissions/Submission/Agency/@Zip) > 0" >
			<xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 6, 4)"/></xsl:if><br/>
			</xsl:when>
			<xsl:otherwise>
			&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@City) > 0" ><xsl:value-of select="/Submissions/Submission/Agency/@City"/>&#160;</xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Agency/@State) > 0" >
			<xsl:value-of select="/Submissions/Submission/Agency/@State"/>, </xsl:if><xsl:if test="string-length(/Submissions/Submission/Agency/@Zip) > 0" ><xsl:value-of select="/Submissions/Submission/Agency/@Zip"/></xsl:if><br/>
			</xsl:otherwise>
		</xsl:choose>		
		&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@PhoneNumber) > 0" ><xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 1,3)"/>-</xsl:if><xsl:if test="string-length(/Submissions/Submission/Agency/@PhoneNumber) > 0" >
		<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 4,3)"/>-</xsl:if><xsl:if test="string-length(/Submissions/Submission/Agency/@PhoneNumber) > 0" ><xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 7,4)"/></xsl:if>
	</td>
</tr>
</xsl:if> 
<xsl:if test="string-length(/Submissions/Submission/Agency/@Address3) > 0" > 	
<tr style='mso-height-source:userset;height:75.0pt;'>
	<td colspan="2" style='border-left:none;border-right:none;border-top:none;'></td>
	<td colspan="6" style='border-left:none;border-right:none;border-top:none;font-weight:bold'> 
		&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		<br/>
		&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address1"/><br/>
		&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address2"/><br/>
		&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address3"/>
		<xsl:if test="string-length(/Submissions/Submission/Agency/@Address4) > 0" >
		<br/>&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address4"/>
		</xsl:if>
		<br/>
		<xsl:choose>
			<xsl:when test="$ZipLength > 5"> 
			&#160;<xsl:value-of select="/Submissions/Submission/Agency/@City"/>&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>, <xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 1, 5)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 6, 4)"/><br/>
			</xsl:when>
			<xsl:otherwise>
			&#160;<xsl:value-of select="/Submissions/Submission/Agency/@City"/>&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Agency/@Zip"/><br/>
			</xsl:otherwise>
		</xsl:choose>		
		&#160;<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 1,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 4,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 7,4)"/>
	</td>
</tr>
</xsl:if> 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="3" style='font-size:9.0pt;border-left:none;border-right:none;vertical-align:middle;'> 
		4.&#160;REPORTING YEAR: April&#160;
		<span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>&#160;&#160;
		<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
		&#160;&#160;</span>,
		&#160;<span style='font-weight:bold;font-size:8.0pt'>Revision&#160;<xsl:value-of select="/Submissions/Submission/Revision"/></span>
	</td>
	<td colspan="5" style='font-size:8.0pt;font-weight:bold;border-right:none;text-align:center;vertical-align:middle;'> 
		ACTUAL NUMBER OF PARTICIPANTS FOR THE MONTH OF APRIL
	</td>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="3" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		<div align="left">5.&#160;PARTICIPATION BY RACIAL/ETHNIC GROUP</div>
	</td>
	<td style='font-size:7.0pt;vertical-align:middle;'> 
		<div align="center">(A)&#160;WOMEN</div>
	</td>
    <td style='font-size:7.0pt;vertical-align:middle;'> 
    <div align="center">(B)&#160;INFANTS</div>
	</td>   
    <td style='font-size:7.0pt;vertical-align:middle;'> 
		<div align="center">(C)&#160;CHILDREN</div>
	</td>   
	<td style='font-size:7.0pt;vertical-align:middle;'> 
		<div align="center">(D)&#160;ELDERLY</div>
	</td>
	<td style='font-size:7.0pt;border-right:none;vertical-align:middle;'> 
    <div align="center">(E)&#160;TOTAL</div>
	</td>
</tr>  			 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="3" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;a. Black, not of Hispanic origin .............................
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5A'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;vertical-align:middle;'>
	<td colspan="3" style='font-size:9.0pt;border-left:none;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;b. Hispanic ............................................................
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5B'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;vertical-align:middle;'>
	<td colspan="3" style='font-size:9.0pt;border-left:none;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;c. Asians or Pacific Islander ..................................
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5C'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:16.1pt;vertical-align:middle;'>
	<td colspan="3" style='font-size:9.0pt;border-right:none;border-left:none;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;d. American Indian or Alaskan Native ................
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5D'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;vertical-align:middle;'>
	<td colspan="3" style='font-size:9.0pt;border-right:none;border-left:none;'> 
		<div align="left">&#160;&#160;&#160;&#160;&#160;&#160;e. White, not of Hispanic origin .............................</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5E'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;vertical-align:middle;'>
	<td colspan="3" style='font-size:9.0pt;border-right:none;border-left:none;'> 
		<div align="left">&#160;&#160;&#160;&#160;&#160;&#160;f. TOTALS</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5F'"/>
	</xsl:call-template>
</tr>    
<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2"  style='font-size:9.0pt;border-left:none'> 
		DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt'> 
		TITLE
	</td>
	<td colspan="3" style='font-size:9.0pt;border-right:none'> 
		SIGNATURE
	</td>
</tr>    	
<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none'> 
		STAMP DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none;font-size:8.0pt'> 
		LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-right:none;border-bottom:2.0pt solid;'> 
		LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>    		
<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="left">FORM FNS-191 (11-89) Previous editions are obsolete.</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="right"> </div>
	</td>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="right">
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
 		</div>
	</td>
</tr>  	
<tr style='mso-height-source:userset;height:8.8pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="left">NDB Electronic Version</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right"> </div>
	</td>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right">Page 1 of 1</div>
	</td>
</tr>  	

</table>		
</body>
</html>
</xsl:template>
<xsl:template name="PrintRow">
<xsl:param name="currRowNumber"/>
	<xsl:choose>
	<xsl:when test="$currRowNumber !='5F'">
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>
    </xsl:otherwise>
    </xsl:choose>
    <td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>
</xsl:template>
</xsl:stylesheet>