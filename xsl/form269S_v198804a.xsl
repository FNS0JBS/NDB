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
	width:561pt}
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
	      &lt;x:Print>
	       &lt;x:ValidPrinterInfo/>
          &lt;x:Scale>88&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>

     &lt;x:PageBreaks>
        &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>32&lt;/x:Row>
      &lt;/x:RowBreak>    
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>

	   &lt;/x:ExcelWorksheet>
	  &lt;/x:ExcelWorksheets>
	 &lt;/x:ExcelWorkbook>

&lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$2:$T$32,Page!$A$34:$T$77&lt;/x:Formula>
 &lt;/x:ExcelName>

	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
</xsl:otherwise>
</xsl:choose>

</head>

<body link="blue" vlink="purple">
<table cellspacing="0">
  <col style="mso-width-source:userset;width:49.5pt"/>
  <col style="mso-width-source:userset;width:12.8pt"/>
  <col style="mso-width-source:userset;width:36.7pt"/>
  <col style="mso-width-source:userset;width:13.5pt"/>
  <col style="mso-width-source:userset;width:62.3pt"/>
  <col style="mso-width-source:userset;width:21.7pt"/>
  <col style="mso-width-source:userset;width:21.7pt"/>
  <col style="mso-width-source:userset;width:30.8pt"/>
  <col style="mso-width-source:userset;width:48.5pt"/>
  <col style="mso-width-source:userset;width:18.9pt"/>
  <col style="mso-width-source:userset;width:55.6pt"/>
  <col style="mso-width-source:userset;width:19.5pt"/>
  <col style="mso-width-source:userset;width:19.5pt"/>
  <col style="mso-width-source:userset;width:10.8pt"/>
  <col style="mso-width-source:userset;width:10.8pt"/>
  <col style="mso-width-source:userset;width:29.4pt"/>
  <col style="mso-width-source:userset;width:14.0pt"/>
  <col style="mso-width-source:userset;width:16.0pt"/>
  <col style="mso-width-source:userset;width:28.5pt"/>
  <col style="mso-width-source:userset;width:40.5pt"/>

  <!--start 269S-->
  <tr style='mso-height-source:userset;height:42.6pt;font-weight:bold;'>
    <td colspan="20" style='text-align:center;vertical-align:middle;font-size:11pt;background:silver;mso-pattern:auto none;'>
      --Page 1--<br/>
      -SF-269A – Financial Status Report-
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14.2pt;font-weight:bold;'>
    <td colspan="20" style='border-top: 2pt solid;font-size:10pt;border-left:none;border-right:none;border-bottom:none;'>
      <div align="center">FINANCIAL STATUS REPORT</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="20" style='vertical-align:top;text-align:center;border-top:none;border-left:none;border-right:none;'>
      <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/> --
      <span style='font-style:italic'>(Short Form)</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'>
    <td colspan="7" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-bottom:none;border-left:none;'>1. Federal Agency and Organizational Element</td>
    <td colspan="7" style='border-top: 1.2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;'>2. Federal Grant or Other Identifying Number Assigned</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'>
    <td colspan="7" style='vertical-align:middle;text-align:left;border-top:none;border-bottom:none;border-left:none;'>&#160;&#160;&#160;&#160;to Which Report is Submitted</td>
    <td colspan="7" style='border-bottom:none;vertical-align:bottom;border-top:none;border-bottom:none;'>&#160;&#160;&#160;&#160;By Federal Agency</td>
    <td colspan="6" style='border-bottom:none;vertical-align:bottom;border-top:none;border-bottom:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:28.3pt;'>
    <td colspan="7" style='font-weight:bold;vertical-align:middle;text-align:left;border-top:none;border-left:none;'>
      &#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA
    </td>
    <td colspan="7" style='vertical-align:bottom;border-top:none;'>&#160;</td>
    <td colspan="6" style='vertical-align:top;font-weight:bold;border-top:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:48.2pt;'>
    <td colspan="20" style='border-left:none;border-right:none;'>
      3. Recipient Organization (Name and complete address, including ZIP code)  <br/>
      <b>
        &#160;&#160;&#160;&#160;&#160;
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
        <br/>
        &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
        &#160;&#160;&#160;&#160;
        <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''">
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,
        </xsl:if>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
      </b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'>
    <td colspan="5" style='vertical-align:top;border-left:none;'>
      4. Agency DUNS Number<br/><br/>
      &#160;&#160;&#160;&#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/>
      </b>
    </td>
    <td colspan="6" style='text-align:left;vertical-align:top;'>
      5. Recipient Account Number or Identifying Number <br/><br/>
      &#160;&#160;&#160;&#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
      </b>
    </td>
    <td colspan="6" style='text-align:left;vertical-align:top;'>
      6. Final Report <br/><br/>
      <xsl:if test="/Submissions/Submission/IsFinal=1">
        <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> YES &#160; &#160; &#160; ___ NO
      </xsl:if>
      <xsl:if test="/Submissions/Submission/IsFinal=0">
        ___ YES &#160; &#160; &#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
      </xsl:if>
    </td>
    <td colspan="3" style='vertical-align:top;border-right:none;'>
      7. Basis <br/><br/>
      __ Cash &#160; __ Accrual
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.3pt;'>
    <td colspan="5" style='vertical-align:bottom;border-bottom:none;border-right:none;border-left:none;'>8. Funding/Grant Period</td>
    <td colspan="4" style='vertical-align:bottom;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="6" style='vertical-align:bottom;border-bottom:none;border-right:none;'>9. Report Time</td>
    <td colspan="5" style='vertical-align:bottom;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.7pt;'>

    <td colspan="9" style='border-bottom:none;border-top:none;border-right:none;none;border-left:none;'>
      &#160;&#160;&#160;FY <b>
        <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
      </b>
    </td>

    <td colspan="11" style='border-bottom:none;border-top:none;border-right:none;'>
      &#160;&#160;&#160;Quarter <b>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalQuarter"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
      </b>, FY <b>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalYear"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>
      </b>,
      <b>
        <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
      </b>,
      Revision <b>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </b>
      of <b>
        <xsl:value-of select="/Submissions/Submission/TotalRevision"/>
      </b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:36.8pt;'>
    <td colspan="9" style='vertical-align:top;border-left:none;'>10. Transactions:</td>
    <td colspan="3" style='vertical-align:top;text-align:center;'>
      I<br/>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
          First<br/>Year
        </xsl:when>
        <xsl:otherwise>
          Previously<br/>Reported
        </xsl:otherwise>
      </xsl:choose>
    </td>
    <td colspan="5" style='vertical-align:top;text-align:center;'>
      II<br/>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
          Second<br/>Year
        </xsl:when>
        <xsl:otherwise>
          This<br/>Period
        </xsl:otherwise>
      </xsl:choose>
    </td>
    <td colspan="3" style='vertical-align:top;text-align:center;border-right:none;'>
      III<br/>Cumulative
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>a. Total outlays</td>
    <xsl:choose>
      <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
        <td colspan="3" style='vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="5" style='vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:otherwise>
        <td colspan="3" style='vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="5" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10A']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </td>
      </xsl:otherwise>
    </xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>b. Recipient share of outlays</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="5" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>c. Federal share of outlays</td>
    <xsl:choose>
      <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
        <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="5" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:otherwise>
        <td colspan="3" style='vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="5" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </td>
      </xsl:otherwise>
    </xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>d. Total unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10D']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>e. Recipient share of unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10E']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>f. Federal share of unliquidated obligations</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10F']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>
      g. Total Federal share <span style='font-style:italic'>(Sum of lines c and f)</span>
    </td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10G']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>h. Total Federal funds authorized for this funding period</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='color:blue;font-weight:bold;vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10H']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="9" style='vertical-align:middle;border-left:none;'>
      i. Unobligated balance of Federal funds <span style='font-style:italic'>(Line h minus line g)</span>
    </td>
    <td colspan="3" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="5" style='vertical-align:middle;text-align:right;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="3" style='vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10I']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
    <td rowspan ="3" colspan="2" style='vertical-align:middle;border-left:none;'>
      11. Indirect <br/>&#160;&#160;&#160;&#160; Expense
    </td>
    <td colspan="18" style='text-align:left;border-bottom:none;border-right:none;'>a. Type of Rate (Place "X" in appropriate box)</td>
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>

    <td colspan="5" style='
    border-right:none'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 1">
          <div align="left">
            &#160;&#160;&#160;&#160;
            &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
            &#160; <span style='text-decoration:underline;font-weight:bold;'>
              &#160;X&#160;
            </span>
            Provisional&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
            &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
          </div>
        </xsl:when>
        <xsl:otherwise>
          <div align="left">
            &#160; &#160;&#160;
            ___&#160;&#160;Provisional&#160;&#160;
          </div>
        </xsl:otherwise>
      </xsl:choose>
    </td>

    <td colspan="3" style='
    border-left:none;border-right:none'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 2">
          <div align="left">
            &#160; <span style='text-decoration:underline;font-weight:bold;'>
              &#160;X&#160;
            </span>
            Predetermined&#160;&#160;
          </div>
        </xsl:when>
        <xsl:otherwise>
          <div align="left">
            &#160; &#160;&#160;
            ___&#160;&#160;Predetermined&#160;&#160;
          </div>
        </xsl:otherwise>
      </xsl:choose>
    </td>


    <td colspan="5" style='
    border-left:none;border-right:none'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 3">
          <div align="left">
            &#160;
            &#160; <span style='text-decoration:underline;font-weight:bold;'>
              &#160;X&#160;
            </span>
            Final&#160;&#160;
          </div>
        </xsl:when>
        <xsl:otherwise>
          <div align="left">
            &#160; &#160;&#160;
            ___&#160;&#160;Final&#160;&#160;
          </div>
        </xsl:otherwise>
      </xsl:choose>
    </td>

    <td colspan="5" style='
    border-left:none;border-right:none'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 4">
          <div align="left">
            &#160;
            &#160; <span style='text-decoration:underline;font-weight:bold;'>
              &#160;X&#160;
            </span>
            Fixed&#160;&#160;
          </div>
        </xsl:when>
        <xsl:otherwise>
          <div align="left">
            &#160; &#160;&#160;
            ___&#160;&#160;Fixed&#160;&#160;
          </div>
        </xsl:otherwise>
      </xsl:choose>
    </td>


    <!--  
    <td colspan="3" style='text-align:center;border-top:none;border-right:none;border-left:none;'>___ Provisional</td>
    <td colspan="2" style='text-align:right;border-top:none;border-right:none;border-left:none;'>___ Predetermined</td>
    <td colspan="4" style='text-align:center;border-top:none;border-right:none;border-left:none;'>___ Final</td>
    <td colspan="4" style='text-align:center;border-top:none;border-left:none;border-right:none;'>___ Fixed</td>
-->
  </tr>
  <tr style='mso-height-source:userset;height:24.1pt;'>
    <td colspan="4" style='text-align:left;border-left:none;'>
      b. Rate
      <br/>&#160; &#160;&#160;&#160; &#160;&#160;&#160; &#160;&#160;
      <span style='color:blue;font-weight:bold;vertical-align:middle;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'0.######','number')"/>
      </span>
    </td>
    <td colspan="4" style='text-align:left;'>
      c. Base
      <br/>&#160; &#160;&#160;&#160; &#160;&#160;&#160; &#160;&#160;
      <span style='color:blue;font-weight:bold;vertical-align:middle;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='3']/@Value,'###,##0.00','number')"/>
      </span>

    </td>
    <td colspan="5" style='text-align:left;'>
      d. Total Amount
      <br/>&#160; &#160;&#160;&#160; &#160;&#160;&#160; &#160;&#160;
      <span style='color:blue;font-weight:bold;vertical-align:middle;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='4']/@Value,'0.######','number')"/>
      </span>

    </td>
    <td colspan="5" style='text-align:left;border-right:none;'>
      e. Federal Share
      <br/>&#160; &#160;&#160;&#160; &#160;&#160;&#160; &#160;&#160;
      <span style='color:blue;font-weight:bold;vertical-align:middle;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='5']/@Value,'###,##0.00','number')"/>
      </span>

    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'>
    <td colspan="20" style='font-style:italic;border-left:none;border-right:none;border-bottom:none;'>
      12. Remarks: <i>
        Attach any explanations deemed necessary or information
        required by Federal sponsoring agency in compliance with governing <br/>&#160;&#160;&#160;&#160; legislation.
      </i>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:34pt;'>
    <td colspan="20" style='font-weight:bold;border-left:none;border-right:none;border-top:none;'>
      &#160;&#160;&#160;&#160;&#160;&#160;
      <xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'>
    <td colspan="2" style='text-align:left;border-right:none;border-left:none;'>13. Certification:</td>
    <td colspan="18" style='font-weight:bold;border-left:none;border-right:none;'>
      I certify to the best of my knowledge and belief that this report is correct
      and complete and that all outlays and unliquidated obligations are for the purposes set forth in the award documents.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'>
    <td colspan="12" style='text-align:left;border-left:none;'>Typed or Printed Name and Title</td>
    <td colspan="8" style='text-align:left;border-right:none;'>Telephone (Area code, number and extension)</td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'>
    <td colspan="12" style='text-align:left;border-left:none;'>Signature of Authorized Certifying Official</td>
    <td colspan="8" style='text-align:left;border-right:none;'>
      Date Report Submitted
      <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/SignDate"/>
      </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'>
    <td colspan="6" style='border-bottom: 2pt solid;border-left:none;'>
      STAMP/CERTIFY DATE
      <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/StampDate"/>
      </span>
    </td>
    <td colspan="6" style='border-bottom: 2pt solid;'>
      LAST UPDATED BY
      <br/><span style='text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
      </span>
    </td>
    <td colspan="8" style='border-bottom: 2pt solid;border-right:none;'>
      LAST UPDATED ON
      <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
      </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:18.0pt;'>
    <td colspan="7" style='border-width:0pt;padding:0pt;vertical-align:bottom;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:left;'>NSN 7540-01-218-4387</td>
    <td colspan="2" style='border-width:0pt;padding:0pt;vertical-align:bottom;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;'>269-201</td>
    <td colspan="11" style='border-width:0pt;padding:0pt;vertical-align:bottom;font-size:6pt;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;'>
      Standard Form 269A (REV 4-88)<br/>
      Prescribed by OMB Circulars A-102 and A-110
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.0pt;'>
    <td colspan="9" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-top:none;border-bottom:none;border-right:none;'>Standard Form 269A (REV 4-88)</td>
    <td colspan="11" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-top:none;border-bottom:none;border-right:none;'>
      Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>

    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;'>
    <td colspan="9" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="11" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>

  <!--start 425-->
  <tr style='mso-height-source:userset;height:42.6pt;font-weight:bold;'>
    <td colspan="20" style='text-align:center;vertical-align:middle;font-size:11pt;background:silver;mso-pattern:auto none;'>
      --Page 2--<br/>
      -SF-425 –Federal Financial Report-
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
    <td colspan="20" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">FEDERAL FINANCIAL REPORT</div>
    </td>
  </tr>

<tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='vertical-align:top;text-align:center;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
      <div align="center">
        <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
      </div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="20" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">(Follow form instructions)</div>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="6" style='border-bottom:none;'>
      1. Federal Agency and Organizational Element
    </td>
    <td colspan="12" style='border-bottom:none;border-right:none;'>
      2. Federal Grant or Other Identifying Number Assigned by Federal Agency
    </td>
    <td colspan="1" style='border-left:none;border-right:none;border-bottom:none;text-align:center;'>
      Page
    </td>
    <td colspan="1" style='border-left:none;border-bottom:none;text-align:center;'>
      of
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="6" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;to Which Report is Submitted<br/>
    </td>
    <td colspan="12" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;
    </td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center;'>
      1
    </td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:right;'>
      1&#160;&#160;&#160;&#160;
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="6" style='border-top:none;border-bottom:none;font-weight:bold;vertical-align:middle;text-align:left;'>
      &#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA
    </td>
    <td colspan="12" style='border-top:none;border-bottom:none;'>

    </td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:center;'>

    </td>
    <td colspan="1" style='border-top:none;border-bottom:none;text-align:right;'>
      <br/>
      pages
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:50pt;'>
    <td colspan="20" style='border-bottom:none;'>
      3. Recipient Organization (Name and complete address including Zip code)<br/>
      <b>
        &#160;&#160;&#160;&#160;
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
        <br/>
        &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
        &#160;&#160;&#160;&#160;
        <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''">
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,
        </xsl:if>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
      </b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:60pt;'>
    <td colspan="3" style='border-bottom:none;'>
      4a. DUNS Number<br/><br/>
      &#160;&#160;&#160;&#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/>
      </b>

    </td>
    <td colspan="3" style='border-bottom:none;'>
      4b. EIN
    </td>
    <td colspan="6" style='border-bottom:none;'>
      5. Recipient Account Number or Identifying Number<br/>
      &#160;&#160;&#160;&#160;<br/><br/>
      &#160;&#160;&#160;&#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
      </b>

    </td>
    <td colspan="4" style='border-bottom:none;'>
      6. Report Type<br/>
     <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Quarterly'">
        <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Quarterly<br/>
        __ Semi-Annual<br/>
        __ Annual<br/>
        __ Final
      </xsl:if>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Annual'">
        __ Quarterly<br/>
        __ Semi-Annual<br/>
        <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Annual<br/>
        __ Final
      </xsl:if>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Final'">
        __ Quarterly<br/>
        __ Semi-Annual<br/>
        __ Annual<br/>
        <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Final
      </xsl:if>
    </td>
    <td colspan="4" style='border-bottom:none;'>
      7. Basis of Accounting<br/><br/><br/><br/>
      __ Cash __ Accrual
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="11" style='border-bottom:none;'>
      8. Project/Grant Period
    </td>
    <td colspan="9" style='border-bottom:none;'>
      9. Reporting Period End Date
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="11" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;FY <b>
        <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
      </b>
    </td>
    <td colspan="9" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;Quarter <b>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalQuarter"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
      </b>, FY <b>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalYear"/>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>
      </b>,
      <b>
        <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
      </b>,<br/>
      &#160;&#160;&#160;&#160;Revision <b>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </b>
      of <b>
        <xsl:value-of select="/Submissions/Submission/TotalRevision"/>
      </b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      10. <b>Transactions</b>
    </td>
    <td colspan="7" style='border-bottom:none;text-align:center;'>
      Cumulative
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      <i>(Use lines a-c for single or multiple grant reporting)</i>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      &#160;&#160;<b>Federal Cash :</b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;a. Cash Receipts
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;b. Cash Disbursements
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;c. Cash on Hand (line a minus b)
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      <i>(Use lines d-o for single grant reporting)</i>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      &#160;&#160;<b>Federal Expenditures and Unobligated Balance:</b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;d. Total Federal funds authorized
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10H']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;e. Federal share of expenditures
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </xsl:when>
        <xsl:otherwise>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10C']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </xsl:otherwise>
      </xsl:choose>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;f. Federal share of unliquidated obligations
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10F']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;g. Total Federal share (sum of lines e and f)
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10G']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;h. Unobligated balance of Federal funds (line d minus g)
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10I']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      &#160;&#160;<b>Recipient Share:</b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;i. Total recipient share required
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;j. Recipient share of expenditures
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10B']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;k. Remaining recipient share to be provided (line i minus j)
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="20" style='border-bottom:none;'>
      &#160;&#160;<b>Program Income:</b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;l. Total Federal program income earned
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;m. Program income expended in accordance with the deduction alternative
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;n. Program income expended in accordance with the addition alternative
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='border-bottom:none;'>
      &#160;&#160;&#160;&#160;o. Unexpended program income (line l minus line m or line n)
    </td>
    <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="1" style='border-bottom:none;'>
    </td>
    <td colspan="3" style='border-bottom:none;'>
      a. Type
    </td>
    <td colspan="2" style='border-bottom:none;'>
      b. Rate
    </td>
    <td colspan="2" style='border-bottom:none;'>
      c.Period From
    </td>
    <td colspan="1" style='border-bottom:none;'>
      Period To
    </td>
    <td colspan="2" style='border-bottom:none;'>
      d. Base
    </td>
    <td colspan="5" style='border-bottom:none;'>
      e. Amount Charged
    </td>
    <td colspan="4" style='border-bottom:none;'>
      f. Federal Share
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="1" rowspan="2" style='border-bottom:none;border-top:none;'>
      11. Indirect<br/>
      Expense
    </td>
    <td colspan="3" style='border-bottom:none;color:blue;font-weight:bold;'>
        
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 1">
          Provisional
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 2">
          Predetermined
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 3">
          Final
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value = 4">
          Fixed
        </xsl:when>
        <xsl:otherwise>
        </xsl:otherwise>
      </xsl:choose>

    </td>

    <td colspan="2" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'0.######','number')"/>
    </td>

    <td colspan="2" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='3']/@TextValue"/>
      </span>
    </td>
    <td colspan="1" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='4']/@TextValue"/>
      </span>
    </td>

    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='3']/@Value,'###,##0.00','number')"/>
    </td>
    <td colspan="5" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='4']/@Value,'0.######','number')"/>
    </td>
    <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='5']/@Value,'###,##0.00','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>

    <td colspan="3" style='border-bottom:none;color:blue;font-weight:bold;'>
    </td>

    <td colspan="2" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
    </td>

    <td colspan="2" style='border-bottom:none;'>
    </td>
    <td colspan="1" style='border-bottom:none;'>
    </td>

    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
    <td colspan="5" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
    </td>
    <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="8" style='border-bottom:none;background:silver;mso-pattern:auto none;'>
    </td>
    <td colspan="1" style='border-bottom:none;'>
      g. Totals:
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;'>
    </td>
    <td colspan="5" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
    </td>
    <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:42pt;'>
    <td colspan="20" style='border-bottom:none;'>
      12. <i>Remarks: Attach any explanations deemed necessary or information required by Federal sponsoring agency in compliance with governing legislation:</i>
      <br/>
      <span style='font-weight:bold;color:blue'>
        &#160;
        <xsl:value-of select="/Submissions/Submission/Remarks"/>
      </span>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="20" style='border-bottom:none;'>
      <b>
        13. Certification: By signing this report, I certify that it is true, complete, and accurate to the best of my knowledge. I am aware that
        any false, fictitious, or fraudulent information may subject me to criminal, civil, or administrative penalities. (U.S. Code, Title 18, Section 1001)
      </b>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="11" rowspan="2" style='border-bottom:none;'>
      a. Typed or Printed Name and Title of Authorized Certifying Official
    </td>
    <td colspan="9" style='border-bottom:none;'>
      c. Telephone (Area code, number and extension)
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="9" style='border-bottom:none;'>
      d. Email address
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="11" style='border-bottom:none;'>
      b. Signature of Authorized Certifying Official
    </td>
    <td colspan="9" style='border-bottom:none;'>
      e. Date Report Submitted (Month, Day, Year)
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="4" style=''>
      STAMP/CERTIFY DATE
      <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/StampDate"/>
      </span>
    </td>
    <td colspan="4" style=''>
      LAST UPDATED BY
      <br/><span style='text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
      </span>
    </td>
    <td colspan="3" style='border-right:none;'>
      LAST UPDATED ON
      <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
      </span>
    </td>
    <td colspan="9" style='background:silver;mso-pattern:auto none;'>
      14. Agency use only:
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='border: 1pt solid;vertical-align:bottom;font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-right:none;'>
      Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
    <td colspan="8" style='border: 1pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>Standard Form 425</td>

  </tr>
  <tr style='mso-height-source:userset;height:18pt;'>
    <td colspan="12" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="8" style='vertical-align:top;font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:42pt;'>
    <td colspan="20" style='font-size:6pt;'>
      <b>Paperwork Burden Statement</b><br/>
      According to the Paperwork Reduction Act, as amended, no persons are required to
      respond to a collection of information unless it displays a valid OMB Control Number. The valid OMB control
      number for this information collection is 0348-0061. Public reporting burden for this collection of
      information is estimated to average 1.5 hours per response, including time for reviewing instructions,
      searching existing data sources, gathering and maintaining the data needed, and completing and reviewing
      the collection of information. Send comments regarding the burden estimate or any other aspect of this
      collection of information, including suggestions for reducing this burden, to the Office of Management and
      Budget, Paperwork Reduction Project ( 0348-0060), Washington, DC 20503.
    </td>
  </tr>
  
  
</table>

</body>
</html>

</xsl:template>

</xsl:stylesheet>