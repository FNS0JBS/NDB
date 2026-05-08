<?xml version="1.0" ?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" xmlns:msxsl="urn:schemas-microsoft-com:xslt" xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" xmlns:ndb="ndb" xmlns:ms="urn:schemas-microsoft-com:xslt" xmlns:dt="urn:schemas-microsoft-com:datatypes" version="1.0">
  <xsl:output method='html' />
  <xsl:param name="workbook"/>
  <xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />
  <xsl:variable name="totalPage">
    <xsl:value-of select="ceiling((count(Submissions/Submission/SubmissionData/Row)-4) div 6)+1" />
  </xsl:variable>
  <xsl:variable name="totalRow">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
  </xsl:variable>  
  <xsl:variable name="HtmlPage1Rows">4</xsl:variable>
  <xsl:variable name="HtmlPage2Rows">6</xsl:variable>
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
  <xsl:value-of select="19 * $currPageNumber" />
  <xsl:text disable-output-escaping="yes">
	       &lt;/x:Row>
	      &lt;/x:RowBreak>
	</xsl:text>
  <xsl:if test="$currPageNumber = $totalPage - 1">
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
      <col style="mso-width-source:userset;width:18.0pt" />
      <col style="mso-width-source:userset;width:52.0pt" />
      <col style="mso-width-source:userset;width:80.0pt" />
      <col style="mso-width-source:userset;width:60.0pt" />
      <col style="mso-width-source:userset;width:45.0pt" />
      <col style="mso-width-source:userset;width:37.0pt" />
      <col style="mso-width-source:userset;width:32.0pt" />
      <col style="mso-width-source:userset;width:50.0pt" />
      <col style="mso-width-source:userset;width:62.0pt" />
      <col style="mso-width-source:userset;width:65.0pt" />
      <col style="mso-width-source:userset;width:62.0pt" />
      <col style="mso-width-source:userset;width:62.0pt" />
      <col style="mso-width-source:userset;width:62.0pt" />
      <col style="mso-width-source:userset;width:62.0pt" />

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

  <tr style='mso-height-source:userset;height:16.5pt;font-weight:bold;'>
    <td colspan="14" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">Breastfeeding Data by Local Agencies</div>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <td colspan="2" style='border-left:none;border-bottom:none;width:14.0pt;'>1. STATE</td>       
    <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
    <td colspan="2" style='border-bottom:none'>3. AGENCY CODE </td>
    <td colspan="6" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
    <td colspan="3" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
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
    <td colspan="6" rowspan = "4" style='border-top:none;vertical-align:bottom;font-weight:bold; font-size:7pt;'>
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
    <td colspan="3" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>
      &#160;&#160;&#160;&#160;July&#160;
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
      </span>, Revision&#160;<span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </span>
    </td>

  </tr>


  <tr style='mso-height-source:userset;height:12.0pt;'>

  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>

  </tr>

  <tr>

  </tr>
  
  

</xsl:template>

  <xsl:template name="columnHeader">
    <tr style='mso-height-source:userset;height:0.1pt;'>
      <td colspan="14" style='border-bottom:none;border-top:none'></td>
    </tr>
    <tr style='mso-height-source:userset;height:24.5pt;'>
      <td colspan="14" style='vertical-align:middle;text-align:center;border-left:none;border-right:none;'>
        Breastfeeding Data by Local Agencies
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:36.0pt;'>
      <td colspan="1" style='text-align:left;border-bottom:none;mso-pattern:auto none;width:3.0pt'></td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        LA Code 
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        LA Name
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Address
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        City
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Zip Code
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Plus 4
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Women Pregnant
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Women Fully Breastfeeding
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Women Partially Breastfeeding
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Women Postpartum
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Infants Fully Breastfed
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Infants Partially Breastfed
      </td>
      <td colspan="1" style='text-align:center;border-bottom:none;vertical-align:middle;text-align:center;font-weight:bold;'>
        Infants Fully Formula-Fed
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printRow">
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 1">
        <xsl:call-template name="pageheader" />
        <xsl:call-template name="columnHeader" />
      </xsl:if>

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

      <tr style='mso-height-source:userset;height:75.0pt;'>
        <td colspan="1" style='vertical-align:bottom;'>
          <xsl:value-of select="@SortOrder" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          &#160;<xsl:value-of select="@LookupId" />          
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="@Description1" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="@Address" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="@City" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="@ZipCode" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="@ZipCodePlus" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=1]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=2]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=3]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=4]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=5]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=6]/@Value,'#,##0','number')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=7]/@Value,'#,##0','number')" />
        </td>
      </tr>
      
      <xsl:if test="$totalRow > $HtmlPage1Rows and position() = $HtmlPage1Rows ">
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">          
          <!--<xsl:with-param name="currRowNumber" select="position()" />-->
          <xsl:with-param name="PageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak" />
      </xsl:if>

      <xsl:if test="$HtmlPage1Rows > $totalRow and position() = $totalRow" >
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">
          <!--<xsl:with-param name="currRowNumber" select="position()" />-->
          <xsl:with-param name="PageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak" />
      </xsl:if>

      <xsl:if test="$HtmlPage1Rows = $totalRow and position() = $totalRow" >
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">
          <!--<xsl:with-param name="currRowNumber" select="position()" />-->
          <xsl:with-param name="PageNumber" select="$currPageNumber" />
        </xsl:call-template>

      </xsl:if>
      
      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() > $HtmlPage1Rows">
        <xsl:call-template name="footer2">
          <!--<xsl:with-param name="currRowNumber" select="position()" />-->
          <xsl:with-param name="PageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak" />
      </xsl:if>

      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows > 0 and position() = $totalRow">
        <xsl:call-template name="footer2">
          <!--<xsl:with-param name="currRowNumber" select="position()" />-->
          <xsl:with-param name="PageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak" />
      </xsl:if>
      
    </xsl:for-each>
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
    <xsl:param name="PageNumber" />
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="3" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM BFDLA (07-11) </td>
      <td colspan="9" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="3" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
      <td colspan="9" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        <!--Page <xsl:value-of select="ceiling(($currRowNumber) div 6)" />  of <xsl:value-of select="$totalPage" />-->
        Page <xsl:value-of select="$PageNumber" />  of <xsl:value-of select="$totalPage" />
      </td>
    </tr>
  </xsl:template>

</xsl:stylesheet> 