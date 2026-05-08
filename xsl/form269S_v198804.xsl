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
	margin:.5in .0in .25in .0in;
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
<col style="mso-width-source:userset;width:62.3pt"/>
<col style="mso-width-source:userset;width:97.9pt"/>
<col style="mso-width-source:userset;width:21.7pt"/>
<col style="mso-width-source:userset;width:21.7pt"/>
<col style="mso-width-source:userset;width:80.9pt"/>
<col style="mso-width-source:userset;width:18.9pt"/>
<col style="mso-width-source:userset;width:48.8pt"/>
<col style="mso-width-source:userset;width:18.9pt"/>
<col style="mso-width-source:userset;width:35.2pt"/>
<col style="mso-width-source:userset;width:10.8pt"/>
<col style="mso-width-source:userset;width:38.0pt"/>
<col style="mso-width-source:userset;width:16.3pt"/>
<col style="mso-width-source:userset;width:24.4pt"/>
<col style="mso-width-source:userset;width:40.7pt"/>

  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'> 
    <td colspan="14" style='border-top: 2pt solid;font-size:10pt;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">FINANCIAL STATUS REPORT</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="14" style='vertical-align:top;text-align:center;border-top:none;border-left:none;border-right:none;'> 
      <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/> -- 
      <span style='font-style:italic'>(Short Form)</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-bottom:none;border-left:none;'>1. Federal Agency and Organizational Element</td>
    <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;'>2. Federal Grant or Other Identifying Number Assigned</td>
    <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="4" style='vertical-align:middle;text-align:left;border-top:none;border-bottom:none;border-left:none;'>&#160;&#160;&#160;&#160;to Which Report is Submitted</td>
    <td colspan="5" style='border-bottom:none;vertical-align:bottom;border-top:none;border-bottom:none;'>&#160;&#160;&#160;&#160;By Federal Agency</td>
    <td colspan="5" style='border-bottom:none;vertical-align:bottom;border-top:none;border-bottom:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:28.3pt;'> 
    <td colspan="4" style='font-weight:bold;vertical-align:middle;text-align:left;border-top:none;border-left:none;'>
		&#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA
	</td>
    <td colspan="5" style='vertical-align:bottom;border-top:none;'>&#160;</td>
    <td colspan="5" style='vertical-align:top;font-weight:bold;border-top:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:48.2pt;'> 
    <td colspan="14" style='border-left:none;border-right:none;'>3. Recipient Organization (Name and complete address, including ZIP code)  <br/>
    	<b>
    &#160;&#160;&#160;&#160;&#160;
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    <br/>
    &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
    &#160;&#160;&#160;&#160;
    <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''"><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, 
    </xsl:if>
    <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''">
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, </xsl:if>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
    	</b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'> 
    <td colspan="2" style='vertical-align:top;border-left:none;'>4. Employer Identification Number
    <br/><br/>
    &#160;&#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/></b></td>
    <td colspan="5" style='text-align:left;vertical-align:top;'>5. Recipient Account Number or Identifying Number <br/><br/>
    &#160;&#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/></b>
    </td>
    <td colspan="4" style='text-align:left;vertical-align:top;'>6. Final Report <br/><br/>
    <xsl:choose>
	<xsl:when test="/Submissions/Submission/IsFinal=1"> <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> YES &#160; &#160; &#160; ___ NO
	</xsl:when>
	<xsl:when test="/Submissions/Submission/IsFinal=0">___ YES &#160; &#160; &#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
	</xsl:when>
	<xsl:otherwise>
	___ YES &#160; &#160; &#160; ___  NO
	</xsl:otherwise>
	</xsl:choose>
    </td>
    <td colspan="3" style='vertical-align:top;border-right:none;'>7. Basis <br/><br/>
    	 __ Cash &#160; __ Accrual
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.3pt;'> 
    <td colspan="2" style='vertical-align:bottom;border-bottom:none;border-right:none;border-left:none;'>8. Funding/Grant Period</td>
    <td colspan="3" style='vertical-align:bottom;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;border-bottom:none;border-right:none;'>9. Period Covered by this Report</td>
    <td colspan="4" style='vertical-align:bottom;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
  </tr>
   <tr style='mso-height-source:userset;height:22.7pt;'> 
      
     <td colspan="5" style='border-bottom:none;border-top:none;border-right:none;border-left:none;'>
<xsl:if test= "string-length(/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear) > 0">
   &#160;&#160;&#160;FY <b><xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/></b>
</xsl:if>   
    </td>
           
<td colspan="9" style='border-bottom:none;border-top:none;border-right:none;'>
   &#160;&#160;&#160;
    <xsl:if test= "string-length(/Submissions/Submission/Time[@Level !='Year']/OnCYMonth/@FiscalQuarter) > 0">
    Quarter 	<b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
     </b>,
	</xsl:if>
  <xsl:if test= "string-length(/Submissions/Submission/Time[@Level]/OnCYMonth/@FiscalYear) > 0">
   FY    <b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/OnCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>
     </b>
 </xsl:if>
 <xsl:if test= "string-length(/Submissions/Submission/SubmissionType/@Description) > 0">, 
 <b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>, 
 </xsl:if><xsl:if test= "string-length(/Submissions/Submission/Revision) > 0">
 Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b> 
</xsl:if>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:36.8pt;'> 
    <td colspan="5" style='vertical-align:top;border-left:none;'>10. Transactions:</td>
    <td colspan="3" style='vertical-align:top;text-align:center;'>I<br/>
	    <xsl:choose>
	    <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
	    	First<br/>Year
	    </xsl:when>
	    <xsl:otherwise>
	    	Previously<br/>Reported
	    </xsl:otherwise>
	    </xsl:choose>
    </td>
    <td colspan="3" style='vertical-align:top;text-align:center;'>II<br/>
	    <xsl:choose>
	    <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
	    	Second<br/>Year
	    </xsl:when>
	    <xsl:otherwise>
	    	This<br/>Period
	    </xsl:otherwise>
	    </xsl:choose>
    </td>
    <td colspan="3" style='vertical-align:top;text-align:center;border-right:none;'>III<br/>Cumulative</td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>a. Total outlays</td>
	    <xsl:choose>
	    <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
		    <td colspan="3" style='vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
	    </xsl:when>
	    <xsl:otherwise>
		    <td colspan="3" style='vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
	    </xsl:otherwise>
	    </xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>b. Recipient share of outlays</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>c. Federal share of outlays</td>
	    <xsl:choose>
	    <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
		    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
	    </xsl:when>
	    <xsl:otherwise>
		    <td colspan="3" style='vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
		    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
	    </xsl:otherwise>
	    </xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>d. Total unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10D']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>e. Recipient share of unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10E']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>f. Federal share of unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10F']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>g. Total Federal share <span style='font-style:italic'>(Sum of lines c and f)</span></td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10G']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>h. Total Federal funds authorized for this funding period</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10H']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="5" style='vertical-align:middle;border-left:none;'>i. Unobligated balance of Federal funds <span style='font-style:italic'>(Line h minus line g)</span></td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10I']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:11.3pt;'> 
    <td rowspan ="3" colspan="1" style='vertical-align:middle;border-left:none;'>11. Indirect <br/>&#160;&#160;&#160;&#160; Expense</td>
    <td colspan="13" style='text-align:left;border-bottom:none;border-right:none;'>a. Type of Rate (Place "X" in appropriate box)</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.7pt;'> 
    <td colspan="3" style='text-align:center;border-top:none;border-right:none;border-left:none;'>___ Provisional</td>
    <td colspan="2" style='text-align:right;border-top:none;border-right:none;border-left:none;'>___ Predetermined</td>
    <td colspan="4" style='text-align:center;border-top:none;border-right:none;border-left:none;'>___ Final</td>
    <td colspan="4" style='text-align:center;border-top:none;border-left:none;border-right:none;'>___ Fixed</td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="2" style='text-align:left;border-left:none;'>b. Rate</td>
    <td colspan="3" style='text-align:left;'>c. Base</td>
    <td colspan="4" style='text-align:left;'>d. Total Amount</td>
    <td colspan="4" style='text-align:left;border-right:none;'>e. Federal Share</td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td colspan="14" style='font-style:italic;border-left:none;border-right:none;border-bottom:none;'>12. Remarks: <i>Attach any explanations deemed necessary or information 
    required by Federal sponsoring agency in compliance with governing <br/>&#160;&#160;&#160;&#160; legislation.</i></td>
  </tr>
  <tr style='mso-height-source:userset;height:34pt;'> 
    <td colspan="14" style='font-weight:bold;border-left:none;border-right:none;border-top:none;'>&#160;&#160;&#160;&#160;&#160;&#160;
    	<xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td colspan="1" style='text-align:left;border-right:none;border-left:none;'>13. Certification:</td>
    <td colspan="13" style='font-weight:bold;border-left:none;border-right:none;'>I certify to the best of my knowledge and belief that this report is correct
    and complete and that all outlays and unliquidated obligations are for the purposes set forth in the award documents.</td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'> 
    <td colspan="8" style='text-align:left;border-left:none;'>Typed or Printed Name and Title</td>
    <td colspan="6" style='text-align:left;border-right:none;'>Telephone (Area code, number and extension)</td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'> 
    <td colspan="8" style='text-align:left;border-left:none;'>Signature of Authorized Certifying Official</td>
    <td colspan="6" style='text-align:left;border-right:none;'>Date Report Submitted
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'> 
    <td colspan="3" style='border-bottom: 2pt solid;border-left:none;'>STAMP DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="5" style='border-bottom: 2pt solid;'>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@Name"/>
    	 </span>
    </td>
    <td colspan="6" style='border-bottom: 2pt solid;border-right:none;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:18.0pt;'> 
    <td colspan="4" style='border-width:0pt;padding:0pt;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:left;'>NSN 7540-01-218-4387</td>
    <td colspan="1" style='border-width:0pt;padding:0pt;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;'>269-201</td>
    <td colspan="9" style='border-width:0pt;padding:0pt;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;'>Standard Form 269A (REV 4-88)<br/> 
    Prescribed by OMB Circulars A-102 and A-110</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.0pt;'> 
    <td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-top:none;border-bottom:none;border-right:none;'>Standard Form 269A (REV 4-88)</td>
    <td colspan="9" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-top:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;'> 
    <td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="9" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
</table>

</body>
</html>

</xsl:template>

</xsl:stylesheet>