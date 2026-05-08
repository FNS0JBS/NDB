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
	margin:.5in .5in .25in .5in;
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
	width:573.0pt}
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
<col style="mso-width-source:userset;width:94.0pt"/>
<col style="mso-width-source:userset;width:94.0pt"/>
<col style="mso-width-source:userset;width:40.0pt"/>
<col style="mso-width-source:userset;width:35.0pt"/>
<col style="mso-width-source:userset;width:15.0pt"/>
<col style="mso-width-source:userset;width:40.0pt"/>
<col style="mso-width-source:userset;width:50.0pt"/>
<col style="mso-width-source:userset;width:10.0pt"/>
<col style="mso-width-source:userset;width:35.0pt"/>
<col style="mso-width-source:userset;width:45.0pt"/>
<col style="mso-width-source:userset;width:35.0pt"/>
<col style="mso-width-source:userset;width:80.0pt"/>

  <tr style='mso-height-source:userset;height:20.0pt;'> 
    <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <!--<div align="right">OMB APPROVED NO. 0584-0541 <br>Expiration Date: 03/31/2013</br>-->
      <div align="right">
    </div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="12" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">SENIOR FARMERS' MARKET NUTRITION PROGRAM (SFMNP)</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:10pt;border-left:none;border-right:none;border-top:none;'> 
      <div align="center">ANNUAL FINANCIAL AND PROGRAM DATA REPORT</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:50.0pt;'> 
    <td colspan="12" style='border-top: 1.2pt solid;border-left:none;border-right:none;'> 
      According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of
      information unless it displays a valid OMB control number. The valid OMB control number for this
      information collection is 0584-0541. The time required to complete this information collection is
      estimated to average 2 hours per response, including the time to review instructions, search existing
      data resources, gather the data needed, and complete and review the information collection.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART A - HEADING</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:35pt;'> 
    <td colspan="3" style='border-left:none;'>1. FEDERAL AGENCY AND ORGANIZATIONAL ELEMENT <br/>
    &#160;&#160;&#160;&#160;TO WHICH REPORT IS SUBMITTED <br/>
    <b>&#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA </b> 
    </td>
    <td colspan="5" style=''>2. STATE 7-DIGIT AGENCY CODE<br/><br/>
    	<span style='mso-number-format:general;text-align:left;font-weight:bold;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    	</span>
    </td>
    <td colspan="4" style='border-right:none;'>3.  DUNS UNIVERSAL ID NUMBER<br/><br/>
    	<span style='mso-number-format:general;text-align:left;font-weight:bold;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/>
    	</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>4. STATE AGENCY NAME AND ADDRESS 
    	
    </td>
    <td colspan="6" style='border-bottom:none;'>5. BASIS </td>
    <td colspan="3" style='border-right:none;border-bottom:none;'>6. REPORT YEAR    </td>
  </tr>
  <tr style='mso-height-source:userset;height:32pt;'> 
    <td colspan="3" style='font-weight:bold;border-left:none;border-top:none;'>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    &#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
    </td>
    <td colspan="3" style='text-align:center;border-top:none;border-right:none;'>___ CASH </td>
    <td colspan="3" style='border-top:none;border-left:none;'>___ ACCRUAL </td>
    <td colspan="3" style='border-right:none;border-top:none;'>
    	  &#160;&#160;&#160;&#160;FY <b><xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,1,4)"/></b>,
    	 Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b> <br/>
        &#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART B - ANALYSIS OF REPORT YEAR PROGRAM ACTIVITY</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="7" style='text-align:center;font-weight:bold;border-right:none;'>COST CATEGORY</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.3pt;'> 
    <td colspan="5" style='text-align:center;border-left:none;border-top:none;font-weight:bold;'>TRANSACTION</td>
    <td colspan="2" style='text-align:center;font-weight:bold;'>(A)<br/>FOOD</td>
    <td colspan="3" style='text-align:center;font-weight:bold;'>(B)<br/>ADMIN.</td>
    <td colspan="2" style='text-align:center;font-weight:bold;border-right:none;'>(C)<br/>TOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>7. FEDERAL GRANT</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>8. GROSS OUTLAYS AND UNLIQUIDATED OBLIGATIONS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>9. PROGRAM INCOME</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>10. NET OUTLAYS AND UNLIQUIDATED OBLIGATIONS (8 MINUS 9)</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>11. FEDERAL PROGRAM OUTLAYS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>12. FEDERAL UNLIQUIDATED OBLIGATIONS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>13. FEDERAL PROGRAM OUTLAYS AND UNLIQUIDATED OBLIGATIONS<br/>(11 PLUS 12)</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>14. FEDERAL FUNDS TO BE RECOVERED (7 MINUS 13)</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART C - PROGRAM DATA</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="2" style='text-align:center;font-weight:bold;border-left:none;'>Profile of Participants</td>
    <td colspan="10" style='text-align:center;font-weight:bold;border-right:none;'>Profile of Farmers/Authorized Outlets</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="1" style='border-left:none;'>15. 60 or Older</td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="8" style=''>19. Number of authorized farmers</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="1" style='border-left:none;'>16. Less than 60</td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="8" style=''>20. Number of authorized/participating farmers' markets</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="1" style='border-left:none;'>17. Non-Federal</td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="8" style=''>21. Number of authorized roadside stands</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="1" style='border-left:none;'>18. Total Participants</td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="8" style=''>22. Number of authorized CSAs</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="1" style='border-left:none;'></td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
    </td>
    <td colspan="8" style=''>23.Total number of markets, roadside stands, CSAs (20+21+22)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='23']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="12" style='text-align:center;font-weight:bold;border-left:none;border-right:none;'>Bulk Purchases</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="7" style='border-left:none;'>24. Food funds used for bulk purchases during Fiscal Year's months of operation</td>
    <td colspan="5" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">COUPON ISSUANCE AND REDEMPTION SUMMARY</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='text-align:center;border-left:none;border-top:none;border-right:none;font-weight:bold;'></td>
    <td colspan="2" style='text-align:center;font-weight:bold;border-left:none;border-right:none;'>Federal</td>
    <td colspan="3" style='text-align:center;font-weight:bold;border-left:none;border-right:none;'>Non-Federal</td>
    <td colspan="2" style='text-align:center;font-weight:bold;border-left:none;border-right:none;'>Total</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>25. Total value of coupons issued</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>26. Total value of coupons redeemed</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="12" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART D - OTHER</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:60.0pt;'> 
    <td colspan="12" style='border-left:none;border-right:none;'> 
    REMARKS <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="4" style='text-align:left;border-left:none;border-bottom:none;'></td>
    <td colspan="8" style='border-right:none;'>TYPED NAME AND TITLE OF CERTIFYING OFFICIAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td rowspan ="2" colspan="4" style='text-align:left;border-left:none;border-top:none;'>
    I CERTIFY TO THE BEST OF MY KNOWLEDGE AND BELIEF THAT THIS REPORT IS CORRECT. AND THAT ALL OUTLAYS AND
    UNLIQUIDATED OBLIGATIONS ARE FOR THE PURPOSES SET FORTH IN THE AWARD DOCUMENT.
    </td>
    <td colspan="8" style='border-right:none;'>SIGNATURE</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="6" style='text-align:left;'>TELEPHONE NUMBER</td>
    <td colspan="2" style='border-right:none;'>DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="4" style='border-left:none;'>STAMP/CERTIFY DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="6" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="2" style='border-right:none;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="4" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-683A (08/2007)</td>
    <td colspan="4" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'></td>
    <td colspan="4" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="4" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="4" rowspan="2" style='width:10px;font-size:16.0pt;font-weight:bold;border: 0pt solid;border-right:none;border-top:none;border-bottom:none;border-left:none'>
      <div align="left"> SBU </div>
    </td>
    <td colspan="4" style='vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
 
</table>

</body>
</html>

</xsl:template>

</xsl:stylesheet>