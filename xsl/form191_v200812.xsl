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
	margin:.5in .75in .25in .75in;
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
<col style="mso-width-source:userset;width:52.6pt"/>

<tr style='mso-height-source:userset;height:9.0pt;'> 
	
	<td colspan="9" style='font-size:6.5pt;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:none;'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:9.0pt;'>
  
  <td colspan="9" style='font-size:6.5pt;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:2.0pt solid;'>
  </td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
	<td colspan="9" style='font-size:8.0pt;font-weight:bold;border-bottom:none;border-left:none;border-right:none;'> 
		<div align="center">U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
    <td colspan="9" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;border-right:none;font-size:10.0pt;'> 
      <div align="center">RACIAL/ETHNIC GROUP PARTICIPATION</div>
     </td>
</tr>
<tr style='mso-height-source:userset;height:15.1pt;'> 
	<td colspan="9" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;border-right:none;font-size:10.0pt;'> 
    <div align="center">COMMODITY SUPPLEMENTAL FOOD PROGRAM</div>
    </td>
</tr>
<tr style='mso-height-source:userset;height:12.3pt;'> 
    <td colspan="2" style='border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
	</td>
	<td colspan="4" style='border-bottom:none;border-top:none;border-left:none;border-right:none;font-size:8.0pt;'> 
    <div align="center"><i>FNS INSTRUCTION 113 - 1</i></div>
    </td>
</tr>
<!--<tr style='mso-height-source:userset;height:25.8pt;'> 
	<td colspan="8" style='font-size:9.0pt;border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
    No further monies or other benefits may be paid out under this program
    unless this report is completed and filed as required by existing regulation.  
   </td>
</tr>-->
<tr style='mso-height-source:userset;height:25.0pt;'>
	<td colspan="2" style='font-size:9.0pt;border-top:1.2pt solid;border-left:none;border-bottom:none;'> 
		1.&#160;STATE<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></span>
	</td>
  <td colspan="2" style='font-size:9.0pt;border-top:1.2pt solid;border-left:none;border-bottom:none;'>
    2.&#160;STATE#<br/>
    <span style='font-weight:bold;font-size:8.0pt;'>
      &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="substring(/Submissions/Submission/Agency/@AgencyId,1,7)"/>
    </span>
  </td>
	<td colspan="2" style='font-size:9.0pt;border-top:1.2pt solid;border-bottom:none;border-right:none;'> 
		&#160;L/A#<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-top:1.2pt solid;border-right:none;border-bottom:none;'> 
		NO. OF SITES<br/>
		<span style='font-weight:bold;font-size:8.0pt;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=2]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
		</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="9" style='font-size:9.0pt;border-bottom:none;border-left:none;border-right:none'> 
		3.&#160;REPORTING
	</td>
</tr>

  <xsl:if test="string-length(/Submissions/Submission/Agency/@Address3) = 0" > 	
<tr style='mso-height-source:userset;height:58.0pt;'>
	<td colspan="2" style='border-left:none;border-right:none;border-top:none;'></td>
	<td colspan="2" style='border-left:none;border-right:none;border-top:none;text-align:right;'>
    LOCAL AGENCY NAME<br/>
    ADDRESS<br/>
		<xsl:if test="string-length(/Submissions/Submission/Agency/@Address2) > 0" >
			<br/>
		</xsl:if>		
		CITY<br/>
    STATE<br/>
    TELEPHONE NUMBER<br/>
	</td>
  <td colspan="5" style='border-left:none;border-right:none;border-top:none;'>
    &#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
    <br/>
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address1"/>
    &#160;&#160;<xsl:if test="string-length(/Submissions/Submission/Agency/@Address2) > 0" >
      <br/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address2"/>      
    </xsl:if>
    <br/>
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@City"/><br/></b>
    <xsl:choose>
      <xsl:when test="$ZipLength > 5">        
        &#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@State"/></b>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ZIP CODE&#160;&#160;<b><xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 1, 5)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 6, 4)"/></b><br/>
      </xsl:when>
      <xsl:otherwise>
        &#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@State"/></b>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ZIP CODE&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@Zip"/></b><br/>
      </xsl:otherwise>
    </xsl:choose>
    &#160;&#160;<b><xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 1,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 4,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 7,4)"/></b>    
  </td>
</tr>
</xsl:if> 
<xsl:if test="string-length(/Submissions/Submission/Agency/@Address3) > 0" > 	
<tr style='mso-height-source:userset;height:100.0pt;'>
	<td colspan="2" style='border-left:none;border-right:none;border-top:none;'></td>
  <td colspan="2" style='border-left:none;border-right:none;border-top:none;text-align:right;'>
    LOCAL AGENCY NAME<br/>
    ADDRESS <br/><br/><br/>
    <xsl:if test="string-length(/Submissions/Submission/Agency/@Address4) > 0" >
      <br/>
    </xsl:if>
    CITY<br/>
    STATE<br/>
    TELEPHONE NUMBER<br/>
  </td>
	<td colspan="5" style='border-left:none;border-right:none;border-top:none;'>
    &#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@Name"/><br/>
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address1"/><br/>
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address2"/><br/>
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address3"/>
		<xsl:if test="string-length(/Submissions/Submission/Agency/@Address4) > 0" >
		<br/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Address4"/>
		</xsl:if>
		<br/>		
    &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@City"/><br/></b>
    <xsl:choose>
        <xsl:when test="$ZipLength > 5">
          &#160;&#160;<b>
          <xsl:value-of select="/Submissions/Submission/Agency/@State"/></b>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ZIP CODE&#160;&#160;<b><xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 1, 5)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@Zip, 6, 4)"/></b><br/>
        </xsl:when>
        <xsl:otherwise>
          &#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@State"/></b>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ZIP CODE&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Agency/@Zip"/></b><br/>
        </xsl:otherwise>
      </xsl:choose>
      &#160;&#160;<b><xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 1,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 4,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber, 7,4)"/></b>
    </td>
</tr>
</xsl:if>
  <tr style='mso-height-source:userset;height:22.1pt;'>
    <td colspan="9" style='font-size:9.0pt;border-left:none;border-right:none;vertical-align:middle;'>
      4.&#160;REPORTING YEAR: APRIL&#160;
      <span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/>&#160;&#160;
      </span>,
      &#160;<span style='font-weight:bold;font-size:8.0pt'>
        Revision&#160;<xsl:value-of select="/Submissions/Submission/Revision"/>
      </span>
    </td>
  </tr>
  <tr>
    
	<td colspan="5" style='font-size:8.0pt;border-left:none;border-bottom:none;border-right:none;text-align:left;vertical-align:middle;'>
    <u>PARTICIPANTS FOR THE MONTH OF APRIL</u>
	</td>
    <td colspan="2" style='font-size:8.0pt;font-weight:bold;border-bottom:none;border-right:none;border-left:none;text-align:center;vertical-align:middle;'>
      <u>COLUMN A</u>
    </td>
    <td colspan="2" style='font-size:8.0pt;font-weight:bold;border-bottom:none;border-right:none;border-left:none;text-align:center;vertical-align:middle;'>
      <u>COLUMN B</u>
    </td>
</tr>  
<tr style='mso-height-source:userset;height:38.1pt;'>
	<td colspan="5" style='font-size:9.0pt;border-left:none;border-bottom:none;border-right:none;border-top:none;vertical-align:middle;'> 
		
	</td>
	<td colspan="2" style='font-size:7.0pt;text-align:center;vertical-align:middle;border-left:none;border-bottom:none;border-right:none;border-top:none'> 
		TOTAL NUMBER OF PARTICIPANTS BY RACE 
	</td>
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;border-left:none;border-bottom:none;border-right:none;border-top:none'> 
    <div align="center">NUMBER OF HISPANIC OR LATINO PARTICIPANTS
     REPORTED IN COLUMN A BY RACE</div>
	</td>   
</tr>  			 
<tr style='mso-height-source:userset;height:16.1pt;'>
  <td rowspan="5" colspan="1" style='font-size:8.0pt;border-left:none;border-bottom:none;border-right:none;border-top:none;vertical-align:top;'>
    PARTICIPANTS WHO MARKED <u>ONLY ONE RACE</u>
  </td>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		5. AMERICAN INDIAN OR ALASKA NATIVE
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'5'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		6. ASIAN
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'6'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		7. BLACK OR AFRICAN AMERICAN
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'7'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:21.5pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		8. NATIVE HAWAIIAN OR OTHER PACIFIC ISLANDER
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'8'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-top:none;vertical-align:middle;'> 
		<div align="left">9. WHITE</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'9'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:21pt;'>
	<td rowspan="4" colspan="1" style='font-size:8.0pt;border-left:none;border-right:none;vertical-align:top;'> 
		<div align="left">PARTICIPANTS WHO MARKED <u>TWO RACES</u></div>
	</td>
  <td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;vertical-align:middle;'>
    10. AMERICAN INDIAN OR ALASKA NATIVE AND WHITE
  </td>
  <xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'10'"/>
  </xsl:call-template>
</tr>  			 
<!--<tr style='mso-height-source:userset;height:16.1pt;'>
	
</tr>-->  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		11. ASIAN AND WHITE
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'11'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;'> 
		12. BLACK OR AFRICAN AMERICAN AND WHITE
  </td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'12'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:26.1pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none;border-top:none;vertical-align:middle;'> 
		13. AMERICAN INDIAN OR ALASKA NATIVE AND BLACK OR AFRICAN AMERICAN
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'13'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:21pt;'>
  <td style='font-size:8.0pt;border-right:none;border-left:none;border-bottom:none;border-right:none;vertical-align:middle;'></td>
	<td colspan="4" style='font-size:8.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		<div align="left">14. BALANCE REPORTING MORE THAN ONE RACE</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'14'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:16.1pt;'>
  <td style='font-size:8.0pt;border-right:none;border-left:none;border-top:none;vertical-align:middle;'></td>
	<td colspan="4" style='font-size:8.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		<div align="left">15. TOTAL (ADD ITEMS 5 THRU 14)</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'15'"/>
	</xsl:call-template>
</tr>
<!--<tr style='mso-height-source:userset;height:28.0pt;'> 
    <td colspan="8" style='border-left:none;border-right:none;font-style:italic;'>
     NOTE:&#160;&#160;&#160; Total number of participants by race in item 15 column A  should agree with the participants reported on the respective monthly
     report (April) submitted for the Commodity Supplemental Food Program (Form FNS-153).    
    </td>
  </tr>-->
 <tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="9" style='font-size:8.0pt;border-right:none;border-left:none;'> 
      16. REMARKS <br/><xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td> 
  </tr>     

<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2"  style='font-size:9.0pt;border-left:none'> 
		DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span>
	</td>
	<td colspan="4" style='font-size:9.0pt'> 
		TITLE
	</td>
	<td colspan="3" style='font-size:9.0pt;border-right:none'> 
		SIGNATURE
	</td>
</tr>    	
<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none'> 
		STAMP/CERTIFY DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="4" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none;font-size:8.0pt'> 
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
<tr style='mso-height-source:userset;height:4.0pt;'>
  <td colspan="9" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
    
  </td>
</tr>
<tr style='mso-height-source:userset;height:27.0pt;'>
	<td colspan="3"  style='font-size:7.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="left">FORM FNS-191 (12/08) <i>Previous Editions are Obsolete</i><br/>
      NDB Electronic Version
    </div>
	</td>
	<td colspan="2"  style='font-size:22.0pt;font-weight:bold;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="center"> SBU </div>
	</td>
	<td colspan="4"  style='font-size:6.0pt;text-align:center;vertical-align:middle;'>
    No further monies or other benefits may be paid out under this program<br/>unless this report is completed and filed in accordance with Title VI of <br/>
    the Civil Rights Act of 1964 and USDA implementing regulations.    
	</td>
</tr>  	
<!--<tr style='mso-height-source:userset;height:8.8pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="left">FPRS Electronic Version</div>
	</td>
	--><!--<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right"> </div>
	</td>--><!--
	--><!--<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right">Page 1 of 1</div>
	</td>--><!--
</tr>-->  	

</table>		
</body>
</html>
</xsl:template>
<xsl:template name="PrintRow">
<xsl:param name="currRowNumber"/>
	<xsl:choose>
	<xsl:when test="$currRowNumber !='15'">
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	
    </xsl:when>
    <xsl:otherwise>
    <td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	    </xsl:otherwise>
    </xsl:choose>
   </xsl:template>
</xsl:stylesheet>

  