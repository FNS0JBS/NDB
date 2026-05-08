<?xml version="1.0" ?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" xmlns:msxsl="urn:schemas-microsoft-com:xslt" xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" xmlns:ndb="ndb" xmlns:ms="urn:schemas-microsoft-com:xslt" xmlns:dt="urn:schemas-microsoft-com:datatypes" version="1.0">
  <xsl:output method='html' />
  <xsl:param name="workbook"/>
  <xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />
  <!--<xsl:variable name="totalPage">
    <xsl:value-of select="ceiling((count(Submissions/Submission/SubmissionData/Row)-16) div 23)+1" />    
  </xsl:variable>-->
  <xsl:variable name="totalRow">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
  </xsl:variable>  
  <xsl:variable name="HtmlPage1Rows">16</xsl:variable>  
  <xsl:variable name="HtmlPage2Rows">22</xsl:variable>
  <xsl:variable name="HtmlPage1HeaderRows">19</xsl:variable>
  <xsl:variable name="HtmlPage2HeaderRows">13</xsl:variable>
  <xsl:variable name="totalPage">
    <xsl:choose>
      <xsl:when test="$totalRow &gt; $HtmlPage1Rows">
        <xsl:value-of select="ceiling(($totalRow - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="1" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="Month1">
    <xsl:choose>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 1">
        October
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 2">
        January
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 3">
        April
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 4">
        July
      </xsl:when>
      <xsl:otherwise>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="Month2">
    <xsl:choose>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 1">
        November
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 2">
        February
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 3">
        May
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 4">
        August
      </xsl:when>
      <xsl:otherwise>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="Month3">
    <xsl:choose>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 1">
        December
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 2">
        March
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 3">
        June
      </xsl:when>
      <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 4">
        September
      </xsl:when>
      <xsl:otherwise>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  
  <xsl:template name="ExcelPageBreaks">
    <xsl:param name="currPageNumber" />

    <xsl:if test="$currPageNumber = 1">
      <xsl:text disable-output-escaping="yes">
		&lt;x:PageBreaks>
		    &lt;x:RowBreaks>
		</xsl:text>
    </xsl:if>
    <xsl:text disable-output-escaping="yes">
	    &lt;x:RowBreak>
	    &lt;x:Row>
	</xsl:text>
    <xsl:choose>
      <xsl:when test="$currPageNumber = 1">
        <xsl:value-of select="$HtmlPage1Rows + $HtmlPage1HeaderRows" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="($HtmlPage2Rows + $HtmlPage2HeaderRows) * ($currPageNumber - 1) + $HtmlPage1Rows + $HtmlPage1HeaderRows" />
      </xsl:otherwise>
    </xsl:choose>
    <xsl:text disable-output-escaping="yes">
	    &lt;/x:Row>
	    &lt;/x:RowBreak>
	</xsl:text>
    <xsl:if test="$currPageNumber = $totalPage - 1 ">
      <xsl:text disable-output-escaping="yes">
	    &lt;/x:RowBreaks>
	&lt;/x:PageBreaks>
	</xsl:text>
    </xsl:if>
    <xsl:if test="$currPageNumber &lt; $totalPage - 1">
      <xsl:call-template name="ExcelPageBreaks">
        <xsl:with-param name="currPageNumber" select="$currPageNumber + 1" />
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <xsl:template match='/'>
    <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
      <head>
        <meta http-equiv="Content-Type" content="text/html; charset=windows-1252" />
        <meta name="ProgId" content="Excel.Sheet" />
        <xsl:text disable-output-escaping="yes">
&lt;style>
&lt;!--
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.5in .0in .5in .0in;
	mso-horizontal-page-align:center;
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
	width:712.2pt}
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
	border:0.5pt solid #c0c0c0;
	padding:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	<!--mso-number-format:"\#\,\#\#0";-->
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
       &lt;x:Scale>92&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
						</xsl:text>
            <xsl:call-template name="ExcelPageBreaks">
              <xsl:with-param name="currPageNumber" select="1" />
            </xsl:call-template>
            <xsl:text disable-output-escaping="yes">
   &lt;/x:ExcelWorksheet>
  &lt;/x:ExcelWorksheets>
 &lt;/x:ExcelWorkbook>
&lt;/xml&gt;
&lt;![endif]--&gt;
</xsl:text>
</xsl:otherwise>
</xsl:choose>
</head>

  <body>
    <table width="812.2pt">
      <!--EWu;increase width-->
      <!--<col style="mso-width-source:userset;width:18.0pt" />-->
      <col style="mso-width-source:userset;width:22.0pt" />
      
      <col style="mso-width-source:userset;width:52.0pt" />
      <col style="mso-width-source:userset;width:80.0pt" />
      <col style="mso-width-source:userset;width:60.0pt" />
      <col style="mso-width-source:userset;width:45.0pt" />
      <col style="mso-width-source:userset;width:37.0pt" />
      <col style="mso-width-source:userset;width:120.0pt" />
      <col style="mso-width-source:userset;width:120.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />
      <col style="mso-width-source:userset;width:40.0pt" />

      <xsl:call-template name="pageheader" />
      <xsl:call-template name="columnHeader" />
      <xsl:call-template name="printRow" />
      <xsl:if test="$totalRow = 0 ">
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2"/>
      </xsl:if>
    </table>
  </body>
</html>
</xsl:template>

  <xsl:template name="pagebreak">
    <PageBreaks />
    <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'>
      <td colspan="14" style='border:none;'></td>
    </tr>
    <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'>
      <td colspan="14" style='border:none;'></td>
    </tr>
  </xsl:template>

<xsl:template name="pageheader">

  <tr style='mso-height-source:userset;height:11.25pt;'>
    <td colspan="14" style='text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.25pt;'>
    <td colspan="14" style='text-align:right;font-size:8pt;border-left:none;border-right:none;border-top:none;'>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:16.5pt;font-weight:bold;'>
    <td colspan="14" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">Quarterly Report for SFA Certification</div>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <td colspan="2" style='border-left:none;border-bottom:none;width:14.0pt;'>1. STATE</td>       
    <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
    <td colspan="2" style='border-bottom:none'>3. AGENCY CODE </td>
    <td colspan="4" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
    <td colspan="5" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;width:14.0pt;'>
      &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>&#160;<xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
    </td>
    <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
      &#160;&#160;<xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
    </td>
    <td colspan="2" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
      &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    </td>
    <td colspan="4" rowspan = "4" style='border-top:none;vertical-align:bottom;font-weight:bold; font-size:7pt;'>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
      <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
      </xsl:if>
      <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
      </xsl:if>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
      <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
        , <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/>
      </xsl:if>
    </td>
    <td colspan="5" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>
      &#160;&#160;<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/>,
      &#160;FY&#160;<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>, 
      &#160;Quarter&#160;<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalQuarter"/>,
      &#160;Revision&#160;<xsl:value-of select="/Submissions/Submission/Revision"/>      
    </td>

  </tr>


  <tr style='mso-height-source:userset;height:12.0pt;'>
   
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>

  </tr>

  <tr>

  </tr>
  <tr style='mso-height-source:userset;height:18.0pt;'>
    <td colspan ="14" style='border-left:none;border-right:none'></td>
  </tr>
  

</xsl:template>

  <xsl:template name="columnHeader">
    <tr style='mso-height-source:userset;height:0.1pt;'>
      <td colspan="14" style='border-bottom:none;border-top:none'></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:30.0pt;'>
      <td colspan="1" style='text-align:left;border-bottom:none;mso-pattern:auto none;width:3.0pt'></td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
       State 
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        SFA ID
      </td>
      <td colspan="5" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        SFA Name
      </td>
      <td colspan="2" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Certified (Y/N/O)<br/><xsl:value-of select="$Month1"></xsl:value-of>           
      </td>
      <td colspan="2" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Certified (Y/N/O)<br/><xsl:value-of select="$Month2"></xsl:value-of>
      </td>
      <td colspan="2" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Certified (Y/N/O)<br/><xsl:value-of select="$Month3"></xsl:value-of>
      </td>
      
    </tr>
  </xsl:template>

  <xsl:template name="printRow">
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
      <xsl:variable name="currPageNumber">
        <xsl:choose>
          <xsl:when test="position() &gt; $HtmlPage1Rows">
            <xsl:value-of select="ceiling((position() - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" />
          </xsl:when>
          <xsl:otherwise>
            <xsl:value-of select="1" />
          </xsl:otherwise>
        </xsl:choose>
      </xsl:variable>
      
      
      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 1">
        <xsl:call-template name="pageheader" />
        <xsl:call-template name="columnHeader" />
      </xsl:if>
    

      <tr style='mso-height-source:userset;height:18.0pt;'>
        <td colspan="1" style='vertical-align:bottom;'>
          <xsl:value-of select="@SortOrder" />
        </td>        
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <!--EWu;-->
        <!--<td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>-->
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="5" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="2" style='text-align:center;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="2" style='text-align:center;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
        <td colspan="2" style='text-align:center;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>
      </tr>

      <!--<xsl:call-template name="printItemCertifiedTotal"/>
      <xsl:call-template name="printItemUncertifiedTotal"/>
      <xsl:call-template name="printItemOtherTotal"/>-->
      
      <xsl:if test="position() = $HtmlPage1Rows ">
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">
          <xsl:with-param name="currPageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak"/>
      </xsl:if>
      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() > $HtmlPage1Rows">
        <xsl:call-template name="footer2">
          <xsl:with-param name="currPageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak"/>
      </xsl:if>
      <xsl:if test="(position()+3  = $totalRow)">
        <xsl:call-template name="printItemCertifiedTotal"/>
        <xsl:call-template name="printItemUncertifiedTotal"/>
        <xsl:call-template name="printItemOtherTotal"/>
        <xsl:choose>
          <xsl:when test="$totalRow &lt; $HtmlPage1Rows">
            <xsl:call-template name="footer1" />
            <xsl:call-template name="footer2">
              <xsl:with-param name="currPageNumber" select="$currPageNumber" />
            </xsl:call-template>
          </xsl:when>
          <xsl:otherwise>
            <xsl:call-template name="footer2">
              <xsl:with-param name="currPageNumber" select="$currPageNumber" />
            </xsl:call-template>
          </xsl:otherwise>
        </xsl:choose>
      </xsl:if>  
     
      
    </xsl:for-each>
  </xsl:template>
  
  <!-- Template for Total for certified -->
  <xsl:template name="printItemCertifiedTotal">
    <tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
      <td colspan="8" style='text-align:left;vertical-align:bottom;'>Total for Certified (Y) per month</td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='4']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='4']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='4']/@Value"/>
        </span>
      </td>     
    </tr>
  </xsl:template>

  <!-- Template for Total for Uncertified -->
  <xsl:template name="printItemUncertifiedTotal">
    <tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
      <td colspan="8" style='text-align:left;vertical-align:bottom;'>Total for Uncertified (N) per month</td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='5']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='5']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='5']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <!-- Template for Total for Other -->
  <xsl:template name="printItemOtherTotal">
    <tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
      <td colspan="8" style='text-align:left;vertical-align:bottom;'>Total for Other (O) per month</td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='6']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='6']/@Value"/>
        </span>
      </td>
      <td colspan="2" style='text-align:right;vertical-align:bottom;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='6']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>
  
  <xsl:template name="footer1">
    <tr style='mso-height-source:userset;height:0.1pt;'>
      <td colspan="14" style='border-left:none;border-right:none;font-style:italic;'>

      </td>
    </tr>

    <tr style='mso-height-source:userset;height:84.0pt;'>
      <td colspan="14" style='border-left:none;border-right:none;'>
        REMARKS<br/>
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

    <tr style='mso-height-source:userset;height:28.0pt;'>
      <td colspan="3" style='border-left:none;'>
        DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td></td>
      <td colspan="5" style=''>TITLE</td>
      <td colspan="2"></td>
      <td colspan="3" style='border-right:none;'>SIGNATURE</td>
    </tr>

    <tr style='mso-height-source:userset;height:28.3pt;'>
      <td colspan="3" style='border-left:none;border-bottom: 2pt solid;'>
        STAMP/CERTIFY DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td></td>
      <td colspan="5" style=''>
        LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="2"></td>
      <td colspan="3" style='border-right:none;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="footer2">
    <xsl:param name="currPageNumber" />
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="3" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM QTR-SFA-CERT (10-12)</td>
      <td colspan="8" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
      <td colspan="3" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="3" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
      <td colspan="8" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
      <td colspan="3" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        <!--Page <xsl:value-of select="ceiling(($currRowNumber) div 6)" />  of <xsl:value-of select="$totalPage" />-->
        Page <xsl:value-of select="$currPageNumber" />  of <xsl:value-of select="$totalPage" />
      </td>
    </tr>
  </xsl:template>

</xsl:stylesheet> 