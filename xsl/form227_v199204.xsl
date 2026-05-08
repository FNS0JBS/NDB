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
	{margin:.75in .0in .25in .0in;
	mso-horizontal-page-align: center;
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
	width:537.0pt}
tr
	{mso-height-source:userset;
	height:10.2pt}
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:Scale>94&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
         &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>60&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:Scale>94&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
         &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>60&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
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
	<col style="mso-width-source:userset;width:69.7pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:22.5pt"/>
	<col style="mso-width-source:userset;width:28.0pt"/>	
	<col style="mso-width-source:userset;width:36.5pt"/>
	<col style="mso-width-source:userset;width:14.0pt"/>
	<col style="mso-width-source:userset;width:50.5pt"/>
	<col style="mso-width-source:userset;width:63.3pt"/>

<xsl:call-template name="printPageOne">
</xsl:call-template>
<PageBreak/>
<xsl:call-template name="printPageTwo">
</xsl:call-template>
</table>
</body>
</html>
</xsl:template>


<xsl:template name="printPageOne">

  <tr style='mso-height-source:userset;height:8.8pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0427</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.0pt;'> 
    <td colspan="12" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">WIC PROGRAM ANNUAL CLOSEOUT REPORT</div>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="12" style='border-top: 1.2pt solid;border-left:none;border-right:none;vertical-align:middle;'> 
		Public reporting burden for this collection of information is estimated to average 5.2 hours (or minutes) per response, including the time for
		reviewing instructions, searching existing data resources, gathering and maintaining the data needed, and completing and reviewing the collection 
		of information.  Send comments regarding this burden estimate or any other aspect of this collection of information, including suggestions for 
		reducing this burden, to the Department of Agriculture, Clearance Officer, OIRM, Room404-W, Washington, D.C. 20250; and to the office of Information
		and Regulatory Affairs, Office of Management and Budget, Washington, D.C. 20503.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">PART A - HEADING</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none'>1. LOC NUMBER    </td>
    <td colspan="7" style='border-bottom:none;'>2. STATE AGENCY NAME AND ADDRESS </td>
    <td colspan="2" style='border-right:none;border-bottom:none'>3. REPORT YEAR    </td>
  </tr>
   <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="3" style='border-left:none;border-top:none'>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/>
	</td>
    <td colspan="7" rowspan="5" style='border-top:none;vertical-align:middle;font-weight:bold;'>
		&#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
		</xsl:if>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/> 
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/> 
		</xsl:if>
	</td>
    <td colspan="2" style='border-right:none;border-top:none;border-bottom:none'>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>4. STATE 7-DIGIT AGENCY CODE#</td>
    <td colspan="2" rowspan ="4" style='border-top:none;border-right:none;'>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
&#160;&#160;&#160;&#160;FY&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span>
			</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Revision) > 0">
			,Revision&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</xsl:if>
    		
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="3" style='border-left:none;border-top:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>5. BASIS</td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="3" style='border-left:none;border-top:none;'>
    &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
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
    &#160;&#160;CASH&#160;&#160;&#160;&#160;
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
    &#160;&#160;ACCRUAL
</td>
  </tr>
  
    <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">PART B - ANALYSIS OF REPORT YEAR PROGRAM ACTIVITY</div>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:10.2pt;text-align:center;font-weight:bold;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'></td>
    <td colspan="5" style='border-right:none;'>COST CATEGORY</td>
  </tr>
 <tr style='mso-height-source:userset;height:10.2pt;text-align:center;font-weight:bold;'> 
    <td colspan="7" style='border-left:none;border-top:none;border-bottom:none'>TRANSACTION</td>
    <td colspan="2" style='border-bottom:none;'>(A)</td>
    <td colspan="2" style='border-bottom:none;'>(B)</td>
    <td colspan="1" style='border-bottom:none;border-right:None'>(C)</td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;text-align:center;font-weight:bold;'> 
    <td colspan="7" style='border-left:none;border-top:none;'></td>
    <td colspan="2" style='border-top:none;'>FOOD</td>
    <td colspan="2" style='border-top:none;'>NSA</td>
    <td colspan="1" style='border-top:none;border-right:None'>TOTAL</td>
  </tr>
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'6. FORMULA GRANT'"/>
        	<xsl:with-param name="Id" select="'6'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

  
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>7. PRIOR YEAR SPENDING OPTIONS:</td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;border-right:none'></td>
  </tr>
  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;a. SPENDFORWARD FROM PRIOR YEAR'"/>
        	<xsl:with-param name="Id" select="'7A'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

  
<tr style='mso-height-source:userset;height:10.2pt;'> 
	<td colspan="7" style='border-left:none;'>&#160;&#160;&#160;&#160;b. BACKSPEND TO PRIOR YEAR</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>

	<td colspan="2" style='text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'></td>
	<td colspan="1" style='text-align:right;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>


  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'8. SUBTOTAL (6 PLUS 7)'"/>
        	<xsl:with-param name="Id" select="'8'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'9. GROSS OUTLAYS AND UNLIQUIDATED OBLIGATIONS FOR REPORT YEAR PRGM COST'"/>
        	<xsl:with-param name="Id" select="'9'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  
 

 <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>10. OUTLAYS AND UNLIQUIDATED OBLIGATIONS SUPPORTED BY:</td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;border-right:none'></td>
  </tr>
  
<tr style='mso-height-source:userset;height:10.2pt;'> 
	<td colspan="7" style='border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;a. REBATES</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;'></td>
	<td colspan="1" style='text-align:right;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. PROGRAM INCOME'"/>
        	<xsl:with-param name="Id" select="'10B'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  
  
  
 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. VENDOR/PARTICIPANT COLLECTIONS'"/>
        	<xsl:with-param name="Id" select="'10C'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;d. SUBTOTAL (SUM OF a THRU c)'"/>
        	<xsl:with-param name="Id" select="'10D'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'11. FEDERAL PROGRAM COSTS (9 MINUS 10(d))'"/>
        	<xsl:with-param name="Id" select="'11'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'12. BALANCE BEFORE CONVERSION (8 MINUS 11)'"/>
        	<xsl:with-param name="Id" select="'12'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>13. CONVERSION:</td>
    <td colspan="2" style='border-bottom:none;'>
    </td>
    <td colspan="2" style='border-bottom:none;'>
    </td>
    <td colspan="1" style='border-bottom:none;border-right:none;'>
    </td>
  </tr>
  
  

  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-top:none'>&#160;&#160;&#160;&#160;&#160;&#160;a. FOOD TO NSA</td>
    <td colspan="2" style='border-top:none;text-align:right;font-weight:bold;color:blue;'>
		<xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value &lt; 0">
			<xsl:text >(</xsl:text><xsl:value-of select="format-number(0- (/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value),'#,##0','number')"/> 
		<xsl:text >)</xsl:text>
		</xsl:if>
    </td>
    <td colspan="2" style='border-top:none;text-align:right;font-weight:bold;color:blue'>
		<xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value &lt; 0">
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
		</xsl:if>
    </td>
    <td colspan="1" style='border-top:none;border-right:none;text-align:right;'>
    	<xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value &lt; 0">
		0				
		</xsl:if>
    </td>
  </tr>
  
    <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;b. NSA TO FOOD</td>
    <td colspan="2" style='border-top:none;text-align:right;font-weight:bold;color:blue'>
		<xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value &lt; 0">
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
		</xsl:if>
    </td>
    <td colspan="2" style='border-top:none;text-align:right;font-weight:bold;color:blue'>
		<xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value &lt; 0">
			<xsl:text >(</xsl:text><xsl:value-of select="format-number((0-/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value),'#,##0','number')"/> 
		<xsl:text >)</xsl:text>
		</xsl:if>
    </td>
    <td colspan="1" style='border-right:none;text-align:right;'>    	
    <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value &lt; 0">
		0				
		</xsl:if>

    </td>
  </tr>


 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'14. BALANCE AFTER CONVERSION (12 PLUS 13)'"/>
        	<xsl:with-param name="Id" select="'14'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>15. CURRENT YEAR SPENDING OPTIONS:</td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;border-right:none'></td>
  </tr>
  
  
   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;a. SPENDFORWARD TO FOLLOWING YEAR'"/>
        	<xsl:with-param name="Id" select="'15A'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

<tr style='mso-height-source:userset;height:10.2pt;'> 
	<td colspan="7" style='border-left:none;'>&#160;&#160;&#160;&#160;b. BACKSPEND FROM FOLLOWING YEAR</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;'></td>
	<td colspan="1" style='text-align:right;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>
  

 <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'16. RESULTS OF REPORT YEAR PROGRAM OPERATIONS (14 PLUS 15)'"/>
        	<xsl:with-param name="Id" select="'16'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

 <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">PART C - STATUS OF GRANT AWARD</div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>17. MODIFICATIONS TO FORMULA GRANT:</td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;border-right:none'></td>
  </tr>
  
   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;a. CASH TRANSFERS IN (OUT)'"/>
        	<xsl:with-param name="Id" select="'17A'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;b. INITIAL RECOVERY'"/>
        	<xsl:with-param name="Id" select="'17B'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

 
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;c. TOTAL MODIFICATIONS (a PLUS b)'"/>
        	<xsl:with-param name="Id" select="'17C'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'18. MODIFIED FORMULA GRANT (6 PLUS 17(c))'"/>
        	<xsl:with-param name="Id" select="'18'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'19. MODIFIED FORMULA GRANT ADJ. FOR CONVERSIONS (13 PLUS 18)'"/>
        	<xsl:with-param name="Id" select="'19'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  


 <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="7" style='border-left:none;border-bottom:none'>20. FEDERAL OUTLAYS AGAINST THE FORMULA GRANT:</td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="2" style='border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;border-right:none'></td>
  </tr>
  
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;a. FOR REPORT YEAR COSTS'"/>
        	<xsl:with-param name="Id" select="'20A'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  


<tr style='mso-height-source:userset;height:10.2pt;'> 
	<td colspan="7" style='border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;b. FOR COSTS OF PRIOR YEAR (BACK SPENT)</td>
	<td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>

	<td colspan="2" style='text-align:right;font-weight:bold;background:silver;mso-pattern:auto none;'></td>
	<td colspan="1" style='text-align:right;font-weight:bold;border-right:none;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>
  
   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. FOR COSTS OF FOLLOWING YEAR (SPENT FORWARD)'"/>
        	<xsl:with-param name="Id" select="'20C'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  
 

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;d. TOTAL FEDERAL OUTLAYS (SUM OF a THRU c)'"/>
        	<xsl:with-param name="Id" select="'20D'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'21. FEDERAL UNLIQUIDATED OBLIGATIONS AGAINST THE FORMULA GRANT'"/>
        	<xsl:with-param name="Id" select="'21'"/>  
        	<xsl:with-param name="flag" select="1"/>
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'22. FEDERAL OUTLAYS AND UNLIQUIDATED OBLIGATIONS (20(d) PLUS 21)'"/>
        	<xsl:with-param name="Id" select="'22'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'23. FEDERAL FUNDS TO BE RECOVERED (RESTORED) (19 MINUS 22)'"/>
        	<xsl:with-param name="Id" select="'23'"/>  
        	<xsl:with-param name="flag" select="0"/>
  </xsl:call-template>  

  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">PART D - OTHER</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="12" style='border-left:none;border-right:none;border-bottom:none;'>REMARKS:</td>
  </tr>
  <tr style='mso-height-source:userset;height:30pt;'> 
    <td colspan="12" style='mso-number-format:"\@";border-left:none;border-right:none;border-top:none;border-bottom:none;vertical-align:middle; font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>


  <tr style='mso-height-source:userset;height:25pt;'> 
    <td colspan="4" style='text-align:left;border-left:none;border-bottom:none;'>CERTIFICATION:</td>
    <td colspan="8" style='border-right:none;'>TYPED NAME AND TITLE OF CERTIFYING OFFICIAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'> 
    <td rowspan ="2" colspan="4" style='text-align:left;border-left:none;border-top:none;'>
    I CERTIFY TO THE BEST OF MY KNOWLEDGE AND BELIEF THAT THIS REPORT IS CORRECT AND THAT ALL OUTLAYS AND
    UNLIQUIDATED OBLIGATIONS ARE FOR THE PURPOSES SET FORTH IN THE AWARD DOCUMENT.
    </td>
    <td colspan="8" style='border-right:none;'>SIGNATURE</td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'> 
    <td colspan="5" style='text-align:left;'>TELEPHONE NUMBER    <br/>	<span style='font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber"/>
    		</span>
</td>
    <td colspan="3" style='border-right:none;'>DATE
    	<br/>	<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    </td>
  </tr>
  	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td colspan="4" style='border-left:none;'>STAMP DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    	 </td>
		<td colspan="5" style=''>LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    		</span>
    	 </td>
		<td colspan="3" style='border-right:none;'>LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    		</span>
		</td>
	</tr>
  <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="7" style='border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-227 (4-92) Previous editions obsolete</td>
    <td colspan="5" style='border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="7" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="5" style='vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 2</td>
  </tr>
  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="12" style='border:none;'></td> 
  </tr>

</xsl:template>




<xsl:template name="printOneRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
	<xsl:param name="flag"/>

  <tr style='mso-height-source:userset;height:10.2pt;'> 
	<td colspan="7" style='border-left:none;'>
	<xsl:value-of select="$subTitle"/></td>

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
    <td colspan="1" style='border-right:none;text-align:right'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
</tr>
</xsl:template>


<xsl:template name="printPageTwo">
	<tr style='mso-height-source:userset;height:18.4pt;'> 
		<td colspan="12" style='font-size:6pt;border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-weight:bold;vertical-align:bottom;'> 
		FORM APPROVED OMB NO. 0584-0427
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:13.3pt;'> 
		<td colspan="12" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;'> 
		U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service 
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:20.2pt;'>
		<td colspan="12" style='border-left:none;border-right:none;border-bottom:none;border-top:none;font-size:10pt;text-align:center;vertical-align:top;font-weight:bold;'>
		ADDENDUM TO WIC PROGRAM ANNUAL CLOSEOUT REPORT - NSA EXPENDITURES
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:39.5pt;'> 
		<td colspan="12" style='text-align:justify;border-top: 1.2pt solid;font-weight:bold;border-right:none;border-left:none;vertical-align:top;'> 
		Public reporting burden for this collection of information is estimated to average .50 hours per response, including the time for reviewing
		instructions, searching existing data resources, gathering and maintaining the data needed, and completing and reviewing the collection of information.
		Send comments regarding this burden estimate or any other aspect of this collection of information, including suggestions for reducing this burden,
		to the Department of Agriculture, Clearance Officer, OIRM, P.O. Box 7630, Washington, D.C. 20250.
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:26.4pt;'> 
		<td rowspan="2" colspan="4" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>1.&#160;STATE AGENCY NAME<br/><br/>
		<span style='font-weight:bold;'>&#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></span>
		</td>
		<td rowspan="1" colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>2.&#160;7&#160;-&#160;DIGIT CODE<br/>
		<span style='font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/></span>
		</td>
		<td rowspan="2" colspan="2" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'>3.&#160;PERIOD COVERED<br/><br/>
		&#160;&#160;&#160;&#160;FY&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span>, Revision&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:26.4pt;'> 
		 <td rowspan="1" colspan="6" style='text-align:left;border-left:none;border-bottom:none;vertical-align:top;'>4.&#160;FISCAL YEAR<br/>
		 <span style='font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span>
		 </td>
 	</tr>
	<tr style='mso-height-source:userset;height:20.1pt;'>
		<td colspan="5" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>STATE LEVEL EXPENDITURES</td>
		<td colspan="7" style='text-align:center;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>LOCAL LEVEL EXPENDITURES</td>
	</tr>
	<tr style='mso-height-source:userset;height:49.6pt;'>
		<td colspan="1" style='text-align:center;border-bottom:none;border-left:none;vertical-align:middle;font-weight:bold;'>5.&#160;FUNCTIONS/<br/>&#160;&#160;&#160;&#160;ACTIVITIES</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>01<br/>&#160;GENERAL <br/>ADMIN </td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>02<br/>&#160;CLIENT <br/>SERVICES</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>03<br/>&#160;NUTRITION EDUCATION</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>04<br/>&#160;BREAST <br/>FEEDING</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>05<br/>&#160;GENERAL <br/>ADMIN</td>
		<td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>06<br/>&#160;CLIENT <br/>SERVICES</td>
		<td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>07<br/>&#160;NUTRITION EDUCATION</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>08<br/>&#160;BREAST <br/>FEEDING</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>09<br/>&#160;<br/>TOTAL</td>
	</tr>	
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-bottom:none;border-left:none;vertical-align:middle;'>a.&#160;TOTAL FEDERAL<br/>&#160;&#160;&#160;&#160;OUTLAYS</td>
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'27'"/>
    		</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-left:none;vertical-align:middle;'>b.&#160;TOTAL STATE<br/> &#160;&#160;&#160;&#160;OUTLAYS<br/>&#160;&#160;&#160;
		<span style='font-weight:normal;'>(OPTIONAL)</span></td>
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'28'"/>
    		</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;'>6.&#160;INDIRECT EXPENSE</td>
		<td colspan="4" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;'>b.&#160;Rate</td>
		<td colspan="5" style='border-bottom:none;border-right:none;vertical-align:top;text-align:left;'>Signature of Certifying Official</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;a. Type of Rate</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:bottom;text-align:right;font-weight:bold;color:blue;mso-number-format:"#,##0.00%"'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/SubmissionCell[@RowNumber='6b']/@CellValue, '#,##0.00%', 'number')"/>
		</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Place an "X" on appropriate line)</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="4" style='border-bottom:none;border-left:none;border-right:none;'>c.&#160;Base SE</td>
		<td colspan="5" style='border-bottom:none;border-right:none;'>Name and Title</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;PROVISIONAL</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/SubmissionCell[@RowNumber='6c']/@CellValue, '#,##0', 'number')"/>
		</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:top;font-weight:bold;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:top;'>&#160;</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:20.5pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:middle;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;PREDETERMINED</td>
		<td colspan="4" style='border-bottom:none;border-left:none;vertical-align:top;border-right:none;'>d.&#160;Amount</td>
		<td colspan="3" style='border-bottom:none;vertical-align:top;'>Date Report Submitted</td>
		<td colspan="2" style='border-bottom:none;border-right:none;vertical-align:top;'>Telephone Number    <br/>	<span style='font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber"/>
    		</span>
<br/>
		(Include Area Code)</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>&#160;</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-weight:bold;text-align:right;vertical-align:middle;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/SubmissionCell[@RowNumber='6d']/@CellValue, '#,##0', 'number')"/>
		</td>
		<td colspan="3" style='border-top:none;border-bottom:none;font-weight:bold;vertical-align:middle;mso-number-format:"\@";'>
			 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;FIXED</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'></td>
		<td colspan="3" style='border-top:none;border-bottom:none;'>&#160;</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:45.9pt;'>
		<td colspan="12" style='border-bottom:none;border-left:none;border-right:none;'>REMARKS:
			<span style='font-weight:bold;'><xsl:value-of select='/Submissions/Submission/Remarks'/></span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td colspan="3" style='border-left:none;'>STAMP DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    	 </td>
		<td colspan="4" style=''>LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    		</span>
    	 </td>
		<td colspan="5" style='border-right:none;'>LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    		</span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:bottom;'> 
		<td colspan="7" style='font-size:6pt;border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-227A (4-92) Previous editions obsolete</td>
		<td colspan="5" style='font-size:6pt;border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
		<td colspan="7" style='font-size:6pt;border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
		<td colspan="5" style='font-size:6pt;border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 2 of 2</td>
  </tr>
</xsl:template>

<!--			 printFormSectionIRow 						-->
	<xsl:template name="printFormSectionIRow">
	<xsl:param name="currRowNumber"/>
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
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
    </td>
     <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;border-right:none;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='9']/@Value,'#,##0','number')"/>
    </td>
	</xsl:template>

</xsl:stylesheet>