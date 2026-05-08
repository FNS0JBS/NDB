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
<xsl:variable name = "showColNumber">20</xsl:variable> 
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
	{margin:.75in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:landscape;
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
	height:12.2pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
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
<col style="mso-width-source:userset;width:88.7pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.5pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>
<col style="mso-width-source:userset;width:28.0pt"/>
<col style="mso-width-source:userset;width:29.1pt"/>
<col style="mso-width-source:userset;width:28.1pt"/>
<col style="mso-width-source:userset;width:29.0pt"/>
<col style="mso-width-source:userset;width:57.1pt"/>
<col style="mso-width-source:userset;width:57.1pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>
<col style="mso-width-source:userset;width:8.0pt"/>
<col style="mso-width-source:userset;width:49.1pt"/>


  <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="21" style='border: 2pt solid;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:22.0pt;'> 
    <td colspan="5" style='font-weight:bold;font-size:10pt;vertical-align:middle;vertical-align:bottom;border-left:none;border-bottom:none;'>
    FINANCIAL STATUS REPORT
    </td>
    <td colspan="8" style='border-bottom:none;'>
    1. FEDERAL AGENCY &amp; ORGANIZATIONAL ELEMENT TO WHICH REPORT<br/>&#160;&#160;&#160;&#160;IS SUBMITTED
    </td>
    <td colspan="4" style='border-bottom:none;'>
    2. FEDERAL GRANT OR OTHER<br/>&#160;&#160;&#160;&#160;IDENTIFYING NUMBER
    </td>
	<td colspan="4" style='border-bottom:none;border-right:none;'>
    2a. FISCAL YEAR
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2.0pt;'> 
    <td colspan="5" style='border-top:none;border-left:none;'>
	
    </td>
    <td colspan="8" style='border-top:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;FOOD and NUTRITION SERVICE, USDA
    </td>
    <td colspan="4" style='border-top:none;font-weight:bold;'>
		&#160;&#160;&#160;&#160;12-35-<xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/>
    </td>
	<td colspan="4" style='border-top:none;border-right:none;font-weight:bold;'>
			<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
&#160;&#160;&#160;&#160;&#160;&#160;&#160;FY&#160;<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
			</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Revision) > 0">
			,&#160;Revision&#160;&#160;<xsl:value-of select="/Submissions/Submission/Revision"/>
		</xsl:if>
    </td>
  </tr>

 
   <tr style='mso-height-source:userset;height:22.0pt;'> 
    <td colspan="5" style='border-left:none;border-bottom:none;border-top:1.2pt solid;'>
	3. RECIPENT ORGANIZATION (Name and complete <br/>&#160;&#160;&#160;&#160;address, including ZIP code.)
    </td>
    <td colspan="5" style='border-bottom:none;border-top:1.2pt solid;'>
	4. EMPLOYER IDENTIFICATION <br/>&#160;&#160;&#160;&#160;NUMBER
    </td>
    <td colspan="3" style='border-bottom:none;border-top:1.2pt solid;'>
    5. RECIPIENT ACCOUNT NUMBER <br/>&#160;&#160;&#160;&#160;OR IDENTIFIYING NUMBER
    </td>
    <td colspan="4" style='border-bottom:none;border-top:1.2pt solid;'>
    6. FINAL REPORT
    </td>
	<td colspan="4" style='border-bottom:none;border-right:none;border-top:1.2pt solid;'>
	7. BASIS
    </td>
  </tr> 

   <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="5" rowspan="3" style='vertical-align:middle;border-left:none;border-top:none;font-weight:bold;font-size:6pt;'>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
								<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
								<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0">
			&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0">
			&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address4) > 0">
			&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
		</xsl:if>

		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/><xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >, <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/> 
		</xsl:if>    </td>
    <td colspan="5" style='border-top:none;'>
    </td>
    <td colspan="3" style='border-top:none;'>
    </td>
    <td colspan="2" style='border-top:none;border-right:none;'>
    &#160;&#160;&#160;&#160;
    <span style='text-decoration:underline;font-weight:bold;'>
        <xsl:choose>
		<xsl:when test= "/Submissions/Submission/IsFinal=1">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
    &#160;&#160;YES
    </td>
    <td colspan="2" style='border-top:none;border-left:none;'>
        <span style='text-decoration:underline;font-weight:bold;'>
        <xsl:choose>
		<xsl:when test= "/Submissions/Submission/IsFinal!=1">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>

	&#160;&#160;NO
    </td>
    <td colspan="2" style='border-top:none;border-right:none;'>
    &#160;&#160;&#160;&#160;
        <span style='text-decoration:underline;font-weight:bold;'>
        <xsl:choose>
		<xsl:when test= "/Submissions/Submission/IsFinal=5">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
&#160;CASH
    </td>
    <td colspan="2" style='border-top:none;border-left:none;border-right:none;'>
	    <span style='text-decoration:underline;font-weight:bold;'>
        <xsl:choose>
		<xsl:when test= "/Submissions/Submission/SubmissionType/@SubmissionTypeId='75D'">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
&#160;ACCRUAL
    </td>
   </tr> 
   
<tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="8" style='border-bottom:none;'>
    8. PROJECT/GRANT PERIOD
    </td>
    <td colspan="8" style='border-bottom:none;border-right:none;'>
	9. PERIOD COVERD BY THIS REPORT
    </td>
</tr> 


<tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="8" style='mso-number-format:"\@";vertical-align:middle;text-align:center;border-top:none;'>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
			GY <b><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></b>
		</xsl:if>
    </td>
    <td colspan="8" style='mso-number-format:"\@";vertical-align:middle;text-align:center;border-right:none;border-top:none;'>
    	<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
				Quarter <b>
				<xsl:choose>
					<xsl:when test="(/Submissions/Submission/Time/OnCYMonth/@FiscalYear) > (/Submissions/Submission/Time/ForCYMonth/@FiscalYear)">
						<xsl:value-of select="(/Submissions/Submission/Time/OnCYMonth/@FiscalQuarter)+(/Submissions/Submission/Time/ForCYMonth/@FiscalQuarter)"/>
					</xsl:when>
					<xsl:otherwise>
						<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalQuarter"/>
					</xsl:otherwise>
			</xsl:choose>
				</b>, GY <b><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></b>,
   				<xsl:if test="string-length(/Submissions/Submission/SubmissionType/@Description) > 0" >
		   				<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>,
				</xsl:if>
				Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		</xsl:if>
    </td>
  </tr>




<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="5" style='border-bottom:none;border-left:none;'>10. STATUS OF FUNDS
    </td>
    <td colspan="4" style='border-bottom:none;text-align:center;'>WIC ADMIN COSTS
    </td>
    <td colspan="4" style='border-bottom:none;text-align:center;'>
    </td>
    <td colspan="2" style='border-bottom:none;text-align:center;border-right:none;'>CSFP
    </td>
    <td colspan="2" style='border-bottom:none;text-align:center;border-left:none;'>
    </td>    
    <td colspan="4" style='border-bottom:none;text-align:center;border-left:none;border-right:none;'>
    </td>
</tr> 

<tr style='mso-height-source:userset;height:9.5pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;01</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;02</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;03</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;04</td>
    <td colspan="1" style='border-bottom:none;text-align:center'>&#160;05</td>
    <td colspan="1" style='border-bottom:none;text-align:center'>&#160;06</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;07</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;08</td>
    <td colspan="2" style='border-bottom:none;text-align:center'>&#160;09</td>
    <td colspan="2" style='border-bottom:none;border-right:none;text-align:center'>10</td>
</tr>

<tr style='mso-height-source:userset;height:9.5pt;'> 
    <td colspan="3" style='border-left:none;border-top:none;border-bottom:none;text-align:center;'>
    PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>WIC FOOD</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>NURTRITION</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>OTHER</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>CSFP</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>OFFSETS AND</td>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;text-align:center'>TOTAL</td>
</tr>

<tr style='mso-height-source:userset;height:9.5pt;'> 
    <td colspan="3" style='border-left:none;border-top:none;'></td>
    <td colspan="2" style='border-top:none;text-align:center'></td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>EDUCATION</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>ADMIN. COSTS</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>STATE COSTS</td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'></td>
    <td colspan="2" style='border-top:none;border-bottom:none;text-align:center'>ADJUSTMENTS</td>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;text-align:center'></td>
</tr>


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'a. Net outlays previously reported'"/>
        	<xsl:with-param name="Id" select="'A'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'b. Total outlays this report period'"/>
        	<xsl:with-param name="Id" select="'B'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'c. Less: Program income credits'"/>
        	<xsl:with-param name="Id" select="'C'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'d. Net outlays this report period'"/>
        	<xsl:with-param name="subTitle2" select="'(line b minus line c)'"/>
        	<xsl:with-param name="Id" select="'D'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'e. Net outlays to date'"/>
			<xsl:with-param name="subTitle2" select="'(line a plus line d)'"/>
        	<xsl:with-param name="Id" select="'E'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'f. &#160;Less: None-Federal share of outlays'"/>
        	<xsl:with-param name="Id" select="'F'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'g. Total Federal share of outlays'"/>
			<xsl:with-param name="subTitle2" select="'(line e minus line f)'"/>
        	<xsl:with-param name="Id" select="'G'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'h. Total unliquidated obligations'"/>
        	<xsl:with-param name="Id" select="'H'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'i. Less: Non-Federal share of unliquidated '"/>
			<xsl:with-param name="subTitle2" select="'obligations shown on line h'"/>
        	<xsl:with-param name="Id" select="'I'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'j. Federal share of unliquidated obligations'"/>
        	<xsl:with-param name="Id" select="'J'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'k. Total Federal share of outlays and '"/>
        	<xsl:with-param name="subTitle2" select="'unliquidated obligations'"/>
        	<xsl:with-param name="Id" select="'K'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'l. Total cumulative amount of Federal '"/>
        	<xsl:with-param name="subTitle2" select="'funds authorized'"/>
        	<xsl:with-param name="Id" select="'L'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'m. Unobligated balance of Federal funds'"/>
        	<xsl:with-param name="Id" select="'M'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


<tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1"  rowspan = "4" style='border-left:none;vertical-align:middle'>11. INDIRECT <br/>&#160;&#160;&#160;&#160;&#160;&#160;EXPENSE</td>
    <td colspan="4" style='border-bottom:none;border-right:none;'>a. TYPE OF RATE </td>
    <td colspan="6" style='border-bottom:none;border-left:none;font-style:italic'>(Place "X" in appropriate box)</td>
    <td colspan="2" style='border-bottom:none;'>13. CERTIFICATION</td>
    <td colspan="4" rowspan="2" style='border-bottom:none;'>SIGNATURE OF AUTHORIZED<br/>CERTIFYING OFFICIAL</td>
    <td colspan="4" style='border-bottom:none;border-right:none;'>DATE REPORT SUBMITTED</td>
 </tr>

<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="10" style='border-top:none;'>___  PROVISIONAL&#160;&#160;&#160;&#160;&#160;&#160;___  PREDETERMINED
    &#160;&#160;&#160;&#160;&#160;&#160;___  FINAL&#160;&#160;&#160;&#160;&#160;&#160;___ FIXED</td>
    <td colspan="2" rowspan = "5" style='border-top:none;vertical-align:middle;'>I certify to the best of my knowledge
    and belief that this report is correct and complete and that all outlays and unliquidated obligations are for the purposes set forth in the award documents.</td>
    <td colspan="4" style='border-bottom:none;border-top:none;border-right:none;'></td>
 </tr>

<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="2" style='border-bottom:none;border-right:none;'>b. RATE </td>
    <td colspan="2" style='border-bottom:none;'>c. BASE</td>
    <td colspan="3" style='border-bottom:none;'>d. TOTAL AMOUNT</td>
    <td colspan="3" style='border-bottom:none;'>e. FEDERAL SHARE</td>
    <td colspan="4" style='border-bottom:none;border-top:none;'></td>
   <td colspan="4" style='mso-number-format:"\@";border-top:none;border-bottom:none;border-right:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/>
	</td>

 </tr>


<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="2" style='border-top:none;border-right:none;'></td>
    <td colspan="2" style='border-top:none;'></td>
    <td colspan="3" style='border-top:none;'></td>
    <td colspan="3" style='border-top:none;'></td>
    <td colspan="2" style='border-right:none;'>NAME</td>
    <td colspan="2" style='border-left:none;'>TITLE</td>
    <td colspan="4" style='border-right:none;'>TELEPHONE NO.</td>
 </tr>

<tr style='mso-height-source:userset;height:22.0pt;'> 
    <td colspan="11" style='border-bottom:none;border-left:none;'>
    12. REMARKS: (Attach any explanation deemed necessary or inofrmation required by Federal sponsoring aganecy
    <br/>&#160;&#160;&#160;&#160;&#160;&#160;in compliance with governing legislation.)
    </td>
    <td colspan="2" rowspan = "2" style='border-right:none;'></td>
    <td colspan="2" rowspan = "2" style='border-left:none;'></td>
    <td colspan="4" rowspan = "2" style='border-right:none;mso-number-format:"\@";'>
		<span style='font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber"/>
    	</span>
    </td>
 </tr>
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="11" style='mso-number-format:"\@";border-top:none;border-left:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="Submission/Remarks"/>
    </td>
 </tr>
 
 
  <tr style='mso-height-source:userset;height:25.3pt;'> 
    <td colspan="4" style='border-left:none;'>STAMP DATE
    	<br/>		
    	<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>    
    </td>
    <td colspan="13" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="4" style='border-right:none;'>LAST UPDATED ON
    	<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="4" style='border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>STANDARD FORM 269 (7-76) WIC/CSFP</td>
    <td colspan="13" style='border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>
No further monies or other benefits may be paid out under this program unless this report is completed and filed as required by existing regulation (34 C.F.R 256) </td>
    <td colspan="4" style='border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
        </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="4" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="13" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
NOTE: When reordering this form, specify "FORM SF-269" WIC/CSFP. Exception to SF-269 approved by NARS (9-80)</td>
    <td colspan="4" style='vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>



  
</table>

</body>
</html>
</xsl:template>



<xsl:template name="printOneRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="subTitle2"/>
	<xsl:param name="Id"/>
	<xsl:param name="flag"/>
	
<tr style='mso-height-source:userset;height:20.0pt;'> 
	<td colspan="3" style="border-right:none;border-top:none;border-left:none;">
		<xsl:value-of select="$subTitle"/>
		<xsl:if test="string-length($subTitle2) > 0 ">
		 <br/>&#160;&#160;&#160;&#160;<xsl:value-of select="$subTitle2"/>
		 </xsl:if>
	</td>

    <xsl:choose>
		<xsl:when test=	"$flag=1">
			<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
			</td>
  		</xsl:when>
		<xsl:otherwise>
			<td colspan="2" style='text-align:right;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
			</td>
		</xsl:otherwise>
	</xsl:choose>
  <td colspan="2" style='text-align:right'></td>

    <xsl:choose>
		<xsl:when test=	"$flag=1">
			<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
			</td>
		</xsl:when>
		<xsl:otherwise>
			<td colspan="2" style='text-align:right;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
			</td>
		</xsl:otherwise>
	</xsl:choose>
    <td colspan="2" style='text-align:right'></td>
    <td colspan="1" style='text-align:right'></td>
    <td colspan="1" style='text-align:right'></td>
    <td colspan="2" style='text-align:right'></td>
    <td colspan="2" style='text-align:right'></td>
    <td colspan="2" style='text-align:right'></td>
    <td colspan="2" style='border-right:none;text-align:right'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>

</xsl:template>


</xsl:stylesheet>