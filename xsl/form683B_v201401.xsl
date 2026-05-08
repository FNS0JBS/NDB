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
<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' pattern-separator = ';'/>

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
	{margin:.25in .25in .25in .25in;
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
	width:524.2pt}
tr
	{mso-height-source:userset;
	height:14.2pt}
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:Scale>90&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>

    &lt;x:PageBreaks>
     &lt;x:RowBreaks>      
      &lt;x:RowBreak>
       &lt;x:Row>47&lt;/x:Row>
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
<col style="mso-width-source:userset;width:76.5pt"/>
<col style="mso-width-source:userset;width:113.3pt"/>
<col style="mso-width-source:userset;width:34.0pt"/>
<col style="mso-width-source:userset;width:36.8pt"/>
<col style="mso-width-source:userset;width:14.2pt"/>
<col style="mso-width-source:userset;width:48.2pt"/>
<col style="mso-width-source:userset;width:34.0pt"/>
<col style="mso-width-source:userset;width:31.2pt"/>
<col style="mso-width-source:userset;width:31.2pt"/>
<col style="mso-width-source:userset;width:19.8pt"/>
<col style="mso-width-source:userset;width:85.0pt"/>

  <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="11" style='vertical-align:justify;font-size:9pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'> 
      <div align="right">OMB APPROVED NO. 0584-0447</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;font-weight:bold;'>
    <td colspan="11" style='vertical-align:justify;font-size:8pt;border-top:none;border-left:none;border-right:none;'>
      <div align="right">Expiration Date: 06/30/2017</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="11" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">WIC FARMERS' MARKET NUTRITION PROGRAM (FMNP)</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.0pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:10pt;border-left:none;border-right:none;border-top:none;'> 
      <div align="center">ANNUAL FINANCIAL AND PROGRAM DATA REPORT</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:45.0pt;font-weight:bold;'> 
    <td colspan="11" style='border-top: 1.2pt solid;border-left:none;border-right:none;'> 
      According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless
      it displays a valid OMB control number. The valid OMB control number for this information collection is 0584-0447. The
      time required to complete this information collection is estimated to average 3.5 hours per response, including the time to
      review instructions, search existing data resources, gather the data needed, and complete and review the information
      collection.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART A - HEADING</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:35pt;'> 
    <td colspan="3" style='border-left:none;'>1. FEDERAL AGENCY AND ORGANIZATIONAL ELEMENT <br/>
    &#160;&#160;&#160;&#160;TO WHICH REPORT IS SUBMITTED <br/>
    <b>&#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA </b> 
    </td>
    <td colspan="5" style='border-right:none;'>2. STATE 7-DIGIT AGENCY CODE<br/><br/>
    	<span style='mso-number-format:general;text-align:left;font-weight:bold;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    	</span>
    </td>
    <td colspan="3" style='border-right:none;'>
      3. UNIVERSAL IDENTIFIER NUMBER<br/><br/>
      <span style='mso-number-format:general;text-align:left;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@DUNSNumber"/>
      </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>4. STATE AGENCY NAME AND ADDRESS 
    	
    </td>
    <td colspan="4" style='border-bottom:none;'>5. BASIS:</td>
    <td colspan="4" style='border-right:none;border-bottom:none;'>6. REPORT YEAR    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="3" rowspan="3" style='font-weight:bold;border-left:none;border-top:none;'>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
      &#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;'> </td>
    <td colspan="4" style='border-top:none;border-right:none;border-bottom:none;'>
      Revision <b>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </b>, &#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
      </b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="2" rowspan="2" style='text-align:center;border-top:none;border-right:none;'>
      ___ CASH </td>
    <td colspan="2" rowspan="2" style='border-top:none;border-left:none;'>
      ___ ACCRUAL </td>
    <td colspan="3"  style='border-right:none;border-top:none;border-bottom:none;'>
      From
    </td>
    <td colspan="1"  style='border-right:none;border-left:none;border-top:none;border-bottom:none;'>
      To
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="3"  style='text-align:center;border-right:none;border-top:none;border-bottom:none;'>
      <b>
        = CONCATENATE("10/",<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear - 1"/>)
      </b>
    </td>
    <td colspan="1"  style='text-align:center;border-right:none;border-top:none;border-bottom:none;'>
      <b>
      = CONCATENATE("09/",<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>)
      </b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART B - ANALYSIS OF REPORT YEAR PROGRAM ACTIVITY</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="6" style='text-align:center;font-weight:bold;border-right:none;'>COST CATEGORY</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.3pt;'> 
    <td colspan="5" style='text-align:center;border-left:none;border-top:none;font-weight:bold;'>TRANSACTION</td>
    <td colspan="2" style='text-align:center;font-weight:bold;'>
      FOOD<br/>(A)</td>
    <td colspan="3" style='text-align:center;font-weight:bold;'>
      ADMIN.<br/>(B)</td>
    <td colspan="1" style='text-align:center;font-weight:bold;border-right:none;'>
      TOTAL<br/>(C)</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>7. FORMULA GRANT</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>8. BACKSPEND TO PRIOR YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;mso-number-format:"\#\,\#\#0_\)\;\\\(\#\,\#\#0\\\)";'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;mso-number-format:"\#\,\#\#0_\)\;\\\(\#\,\#\#0\\\)";'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;mso-number-format:"\#\,\#\#0_\)\;\\\(\#\,\#\#0\\\)";'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>9. SUBTOTAL (7 PLUS 8)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>10. GROSS OUTLAYS AND UNLIQUIDATED OBLIGATIONS FOR <br/>&#160;&#160;&#160; REPORT YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>11. PROGRAM INCOME</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>12. NET OUTLAYS AND UNLIQUIDATED OBLIGATIONS (10 MINUS 11)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>13. RECIPIENT'S SHARE OF NET OUTLAYS AND UNLIQUIDATED <br/> &#160;&#160;&#160;&#160;&#160; OBLIGATIONS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>14. FEDERAL PROGRAM OUTLAYS AND UNLIQUIDATED <br/>&#160;&#160;&#160;&#160;&#160; OBLIGATIONS (12 MINUS 13)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>15. BALANCE (9 MINUS 14)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>16. BACKSPEND FROM FOLLOWING YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>17. RESULTS OF REPORT YEAR PROGRAM OPERATIONS <br/>&#160;&#160;&#160;&#160; (15 PLUS 16)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART C - STATUS OF GRANT AWARD</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>18. FEDERAL OUTLAYS AGAINST THE FORMULA GRANT:<br/> &#160;&#160;&#160;&#160;a. FOR REPORT YEAR OUTLAYS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;b. FOR OUTLAYS OF PRIOR YEAR (BACKSPENT)</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;c. TOTAL FEDERAL OUTLAYS (18a PLUS 18b)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18c']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18c']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18c']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>19. FEDERAL UNLIQUIDATED OBLIGATIONS AGAINST THE <br/>&#160;&#160;&#160;&#160;&#160; FORMULA GRANT</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'> 
    <td colspan="5" style='border-left:none;'>20. FEDERAL OUTLAYS AND UNLIQUIDATED OBLIGATIONS <br/>&#160;&#160;&#160;&#160; (18c PLUS 19)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="5" style='border-left:none;'>21. FEDERAL FUNDS TO BE RECOVERED (7 MINUS 20)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td rowspan="4" colspan="1" style='vertical-align:middle;border-left:none;'>22. INDIRECT<br/>&#160;&#160;&#160;&#160;&#160; EXPENSE</td>
    <td colspan="10" style='border-right:none;border-bottom:none;'>a. TYPE OF RATE <i>(Place "X" in appropriate box)</i></td>
  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='text-align:center;border-top:none;border-right:none;'>
		<xsl:choose>
		<xsl:when test= "/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value=1">
			<span style='text-decoration:underline;font-weight:bold;'><xsl:text >&#160;&#160;X&#160;&#160;&#160;</xsl:text></span>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >___&#160;</xsl:text>
		</xsl:otherwise>
		</xsl:choose>Provisional
    </td>
    
    <td colspan="4" style='text-align:center;border-top:none;border-left:none;border-right:none;'><xsl:choose>
		<xsl:when test= "/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value=2">
			<span style='text-decoration:underline;font-weight:bold;'><xsl:text >&#160;&#160;X&#160;&#160;&#160;</xsl:text></span>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >___&#160;</xsl:text>
		</xsl:otherwise>
		</xsl:choose>Predetermined</td>
    <td colspan="2" style='text-align:center;border-top:none;border-left:none;border-right:none;'><xsl:choose>
		<xsl:when test= "/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value=3">
			<span style='text-decoration:underline;font-weight:bold;'><xsl:text >&#160;&#160;X&#160;&#160;&#160;</xsl:text></span>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >___&#160;</xsl:text>
		</xsl:otherwise>
		</xsl:choose>Final</td>
    <td colspan="3" style='text-align:center;border-top:none;border-left:none;border-right:none;'><xsl:choose>
		<xsl:when test= "/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value=4">
			<span style='text-decoration:underline;font-weight:bold;'><xsl:text >&#160;&#160;X&#160;&#160;&#160;</xsl:text></span>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >___&#160;</xsl:text>
		</xsl:otherwise>
		</xsl:choose>Fixed</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='text-align:left;border-bottom:none;'>b. RATE </td>
    <td colspan="4" style='text-align:left;border-bottom:none;'>c. BASE </td>
    <td colspan="4" style='text-align:left;border-bottom:none;'>d. TOTAL AMOUNT</td>
    <td colspan="1" style='text-align:left;border-bottom:none;border-right:none;'>e. FEDERAL SHARE</td>
  </tr>
   <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;border-right:none;mso-number-format:"0.######"'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='2']/@Value,'0.######','number')"/></td>
    <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='3']/@Value,'###,##0.00','number')"/></td>
    <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;border-right:none;mso-number-format:"0.######"'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='4']/@Value,'0.######','number')"/></td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='5']/@Value,'###,##0.00','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'>
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'>
      <div align="center">PART D - PROGRAM DATA</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:28pt;font-weight:bold;'>
    <td colspan="4" style='font-size:9pt;'>
      WIC RECIPIENTS SUPPORTED WITH FEDERAL AND<br/>
      NON-FEDERAL FUNDS
    </td>
    <td colspan="7" style='font-size:9pt;border-right:none;'>
      NON-WIC RECIPIENTS SUPPORTED BY NON-FEDERAL<br/>
      FUNDS
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      23. PREGNANT WOMEN
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='23']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      30. CHILDREN
    </td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      24. BREASTFEEDING WOMEN
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      31. ELDERLY
    </td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      25. POSTPARTUM WOMEN
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      32. OTHER
    </td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      26. INFANTS
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      33. TOTAL NON-WIC RECIPIENTS
    </td>
    <td colspan="1" style='text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      27. CHILDREN
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" rowspan="3" style='vertical-align:middle;font-size:8pt;border-left:none;border-bottom:none;'>
      34. TOTAL OF WIC AND NON-WIC<br/>&#160;&#160;&#160;&#160;&#160;&#160;RECIPIENT (LINE 28 PLUS LINE 33)
    </td>
    <td colspan="1" rowspan="3" style='text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;border-bottom:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      28. TOTAL WIC RECIPIENTS (Line 23 THRU Line 27)
    </td>
    <td colspan="2" style='text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      29. HOUSEHOLDS
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="3" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-right:none;'>Form FNS-683 (01/14) Previous Editions are Obsolete</td>
    <td colspan="3" style='border: 2pt solid;vertical-align:middle;text-align:center;font-size:20pt;font-weight:bold;border-left:none;border-right:none;'>SBU</td>
    <td colspan="5" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-right:none;'>Electronic Form Version Designed in Adobe 10 Version</td>
  </tr>
  <tr style='mso-height-source:userset;height:5.0pt;'></tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'>
    <td colspan="4" style='font-size:9pt;'>
      PROFILE OF VENDORS
    </td>
    <td colspan="7" style='font-size:9pt;border-right:none;'>
      FMNP ISSUANCE AND REDEMPTION SUMMARY
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      35. NUMBER OF AUTHORIZED FARMERS
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      40. TOTAL VALUE OF COUPONS ISSUED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(FEDERAL + NON-FEDERAL)
    </td>
    <td colspan="1" style='text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='40']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      36. NUMBER OF AUTHORIZED FARMERS'<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;MARKETS
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='36']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      41. NUMBER OF COUPONS REDEEMED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(FEDERAL)
    </td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='41']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      37. NUMBER OF AUTHORIZED FARM OR<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;ROADSIDE STANDS, IF ANY
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='37']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      42. NUMBER OF COUPONS REDEEMED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(NON-FEDERAL)
    </td>
    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='42']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      38. NUMBER OF COUPONS ISSUED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(FEDERAL)
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='38']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="6" rowspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      43. TOTAL VALUE OF COUPONS REDEEMED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(FEDERAL + NON- FEDERAL)
    </td>
    <td colspan="1" rowspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='43']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25pt;'>
    <td colspan="2" style='vertical-align:middle;font-size:8pt;border-left:none;'>
      39. NUMBER OF COUPONS ISSUED<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;(NON-FEDERAL)
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;font-size:8pt;border-left:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='39']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART E - OTHER</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:35pt;'> 
    <td colspan="11" style='border-left:none;border-right:none;'> 
    REMARKS <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="4" style='text-align:left;border-left:none;border-bottom:none;'>CERTIFICATION:</td>
    <td colspan="7" style='border-right:none;'>TYPED NAME AND TITLE OF CERTIFYING OFFICIAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td rowspan ="2" colspan="4" style='text-align:left;border-left:none;border-top:none;'>
    I CERTIFY TO THE BEST OF MY KNOWLEDGE AND BELIEF THAT THIS REPORT IS CORRECT. AND THAT ALL OUTLAYS AND
    UNLIQUIDATED OBLIGATIONS ARE FOR THE PURPOSES SET FORTH IN THE AWARD DOCUMENT.
    </td>
    <td colspan="7" style='border-right:none;'>SIGNATURE</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="5" style='text-align:left;'>TELEPHONE NUMBER</td>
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
    <td colspan="5" style=''>LAST UPDATED BY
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
    <td colspan="11" style='border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
  </tr>
  
  
</table>

</body>
</html>

</xsl:template>
  
</xsl:stylesheet>
