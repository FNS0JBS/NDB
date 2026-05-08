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
	margin:.75in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:685.4pt}
tr
	{mso-height-source:userset;
	height:28.3pt}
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
<col style="mso-width-source:userset;width:14.2pt"/>
<col style="mso-width-source:userset;width:84.9pt"/>
<col style="mso-width-source:userset;width:17.0pt"/>
<col style="mso-width-source:userset;width:82.1pt"/>
<col style="mso-width-source:userset;width:22.7pt"/>
<col style="mso-width-source:userset;width:25.4pt"/>
<col style="mso-width-source:userset;width:51.0pt"/>
<col style="mso-width-source:userset;width:22.7pt"/>
<col style="mso-width-source:userset;width:76.4pt"/>
<col style="mso-width-source:userset;width:22.7pt"/>
<col style="mso-width-source:userset;width:76.4pt"/>
<col style="mso-width-source:userset;width:22.7pt"/>
<col style="mso-width-source:userset;width:104.8pt"/>

  <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">APPROVED OMB NO. 0584-0347</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:28.2pt;'> 
    <td colspan="7" style='border-top: 2pt solid;text-align:center;border-left:none;border-bottom:none;'> 
      U.S. DEPARTMENT OF AGRICULTURE <br/> FOOD AND NUTRITION SERVICE
    </td>
    <td rowspan="2" colspan="7" style='border-top: 2pt solid;font-size:7pt;text-align:justify;vertical-align:justify;border-right:none;font-weight:bold;'> 
      Public reporting burden for this collection of information is estimated to average 10.71 hours 
      per response, including time for reviewing instructions, searching existing data sources, 
      gathering and maintaining the data needed, and completing and reviewing the collection of 
      information. Send comments regarding this burden estimate or any other aspect of this
      collection of information, including suggestions for reducing this burden, to Dept. of Agriculture,
      Clearance Officer, OIRM, Room 404, Washington, D.C. 20250; and to the Office of
      Management and Budget, Paperwork Reduction Project (OMB #0584-0347). Washington,
      D.C. 20503.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:35.2pt;'> 
    <td colspan="7" style='font-size:10pt;vertical-align:middle;text-align:center;font-weight:bold;border-left:none;border-bottom:none;border-top:none;'> 
      WIC QUARTERLY PARTICIPATION REPORT
    </td>
  </tr>
  <tr> 
    <td colspan="7" style='font-style:italic;text-align:center;border-left:none;border-top:none;'> 
      &#160;
    </td>
    <td colspan="5" style='vertical-align:top' > STATE AGENCY <br/>
    	<b>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId) > 0">
			(<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>)
		</xsl:if>
    	</b>
    </td>
    <td colspan="2" style='border-right:none;text-align:left;vertical-align:top'> LETTER OF CREDIT NO. 
    <br/><b>12-35-<xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/></b>
 </td>
    
    
    
  </tr>
  <tr> 
    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'> 
      REPORT MONTH:
    </td>
    <xsl:choose>
    	<xsl:when test="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,5,2)='11'">
		    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>
		    <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>  November 19<span style='text-decoration:underline;font-weight:bold;'>&#160;<xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,3,2)"/>&#160;</span></td>
		    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ February 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-left:none;border-right:none;'>___ May 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;border-left:none;border-right:none;'>___ August 19___
		        &#160;&#160;&#160;&#160; Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		    </td>
    	</xsl:when>
    	<xsl:when test="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,5,2)='02'">
		    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ November 19___</td>
		    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>
		    <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>  February 19<span style='text-decoration:underline;font-weight:bold;'>&#160;<xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,3,2)"/>&#160;</span></td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-left:none;border-right:none;'>___ May 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;border-left:none;border-right:none;'>___ August 19___
		        &#160;&#160;&#160;&#160; Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		    </td>
    	</xsl:when>
    	<xsl:when test="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,5,2)='05'">
		    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ November 19___</td>
		    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ February 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-left:none;border-right:none;'>
		    <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>  May 19<span style='text-decoration:underline;font-weight:bold;'>&#160;<xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,3,2)"/>&#160;</span></td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;border-left:none;border-right:none;'>___ August 19___
		        &#160;&#160;&#160;&#160; Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		    </td>
    	</xsl:when>
    	<xsl:when test="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,5,2)='08'">
		    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ November 19___</td>
		    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ February 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-left:none;border-right:none;'>___ May 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;border-left:none;border-right:none;'>
		    <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>  August 19<span style='text-decoration:underline;font-weight:bold;'>&#160;<xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,3,2)"/>&#160;</span>
		        &#160;&#160;&#160;&#160; Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		    </td>
    	</xsl:when>

    	<xsl:otherwise>
		    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ November 19___</td>
		    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:middle;text-align:center;border-left:none;border-right:none;'>___ February 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;text-align:left;border-left:none;border-right:none;'>___ May 19___</td>
		    <td colspan="2" style='border-top: 1.2pt solid;vertical-align:middle;border-left:none;border-right:none;'>___ August 19___
		        &#160;&#160;&#160;&#160; Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
		    </td>
    	</xsl:otherwise>
    </xsl:choose>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;vertical-align:bottom;border-bottom:none;border-left:none;'>PRIORITY</td>
    <td colspan="13" style='vertical-align:middle;font-size:10pt;font-weight:bold;text-align:center;border-right:none;'>PARTICIPANT CATEGORY</td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-top:none;border-left:none;'>GROUP</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>PREGNANT WOMEN</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>BREASTFEEDING WOMEN</td>
    <td colspan="3" style='vertical-align:middle;text-align:center;font-weight:bold;'>POSTPARTUM <br/> WOMEN</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>INFANTS</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>CHILDREN</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;border-right:none;'>TOTALS</td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>I</td>
    <td colspan="1" style='text-align:center;border-right:none;'>1</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>5</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>18</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>29</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>II</td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>6</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>19</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>30</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>III</td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>11</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>24</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>31</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>IV</td>
    <td colspan="1" style='text-align:center;border-right:none;'>2</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>7</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>12</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>20</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>32</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>V</td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>13</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>25</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>33</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>VI</td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>14</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>34</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>VII</td>
    <td colspan="1" style='text-align:center;border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;background:silver;mso-pattern:auto none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>8</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>15</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>21</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>26</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>35</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>UNKNOWN</td>
    <td colspan="1" style='text-align:center;border-right:none;'>3</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>9</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>16</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>22</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>27</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;color:blue;font-weight:bold;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>36</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="1" style='text-align:center;border-left:none;'>TOTALS</td>
    <td colspan="1" style='text-align:center;border-right:none;'>4</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>10</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>17</td>
    <td colspan="2" style='vertical-align:bottom;text-align:right;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>23</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>28</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:center;border-right:none;'>37</td>
    <td colspan="1" style='vertical-align:bottom;text-align:right;border-left:none;border-right:none;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr> 
    <td colspan="10" style='border-left:none;'>REMARKS</td>
    <td colspan="4" style='border-right:none;'>SIGNATURE</td>
  </tr>
  <tr> 
    <td colspan="3" style='border-left:none;'>STAMP DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="3" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="4" style=''>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
    <td colspan="2" style=''>TITLE</td>
    <td colspan="2" style='border-right:none;'>DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;padding:0pt;'> 
    <td colspan="9" style='vertical-align:bottom;border-top: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-654 (12-89) Previous editions obsolete</td>
    <td colspan="5" style='vertical-align:bottom;border-top: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;'> 
    <td colspan="9" style='vertical-align:top;border-left:none;font-size:6pt;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="5" style='vertical-align:top;text-align:right;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
</table>

</body>
</html>

</xsl:template>
</xsl:stylesheet>