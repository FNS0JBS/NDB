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

  <!--++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++-->

  <xsl:variable name="totalRow">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
  </xsl:variable>

  <xsl:variable name="HtmlPage1Rows">8</xsl:variable>
  <xsl:variable name="HtmlPage2Rows">20</xsl:variable>
  <xsl:variable name="HtmlPage1HeaderRows">11</xsl:variable>
  <xsl:variable name="HtmlPage2HeaderRows">11</xsl:variable>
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

  <xsl:variable name="Footer1Rows">4</xsl:variable>
  <xsl:variable name="Footer2Rows">2</xsl:variable>
  <!--++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++-->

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
        <!--<xsl:value-of select="$HtmlPage1Rows + $HtmlPage1HeaderRows" />-->
        <!--This was original code-->
        <xsl:value-of select="$HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer1Rows + $Footer2Rows" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="  ( $HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer1Rows + $Footer2Rows) + ($HtmlPage2HeaderRows + $HtmlPage2Rows  +$Footer2Rows) * ($currPageNumber - 1) " />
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

  <!--+++++++++++++++++++++++++++++++++++++++++++++++-->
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
	margin:.75in .7in .75in .7in;
	mso-horizontal-page-align:center;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:650.88pt}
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
	<!--mso-number-format:"#,##0_);\(#,##0\)";-->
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
      &lt;x:Scale>80&lt;/x:Scale>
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
       &lt;x:Scale>80&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
	          </xsl:text>
            <!--<xsl:call-template name="ExcelPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1" /> Raj6.22
                </xsl:call-template>-->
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

      <body link="blue" vlink="purple">
        <table width="650.88" cellspacing="0">
          <col style="mso-width-source:userset;width:150.000pt"/>
          <col style="mso-width-source:userset;width:150.000pt"/>
          <col style="mso-width-source:userset;width:50.000pt"/>
          <col style="mso-width-source:userset;width:50.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:65.000pt"/>

          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>
          <col style="mso-width-source:userset;width:45.000pt"/>

          <xsl:call-template name="pageheader" />
          <!--Raj_6.22-->
          <!--<xsl:call-template name="columnHeader" />
            <xsl:call-template name="printRow" />
            
            <xsl:if test="$totalRow = 0 ">
              <xsl:call-template name="footer1" />
              <xsl:call-template name="footer2"/>
            </xsl:if>

            <tr style="page-break‐after: always" >
              <td colspan="12">                    
              </td>
            </tr>-->
          <xsl:call-template name="columnHeader" />
          <xsl:call-template name="displayRawData"/>
          <xsl:call-template name="footer2"/>
          <!--Raj_6.22-->
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pageheader">

    <tr style='mso-height-source:userset;height:11.277pt;'>
      <!--<td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <small>TEST ONLY - OMB APPROVED NO. 0584-0026</small>
      </td>-->
    </tr>
    <tr style='mso-height-source:userset;height:11.277pt;'>
      <!--<td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        TEST ONLY - Expiration Date: 04/30/2016
      </td>-->
    </tr>

    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" style='border-left:none;border-bottom:none;'>1. STATE</td>
      <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
      <td colspan="3" style='border-bottom:none'>3. AGENCY CODE </td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
      <td colspan="2" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
    </tr>

    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>&#160;<xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
      </td>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
      </td>
      <td colspan="3" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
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
      <td colspan="2" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>
        School Year <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear -1"/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
      </td>

    </tr>

    <tr style='mso-height-source:userset;height:11.976pt;'>
    </tr>
    <tr style='mso-height-source:userset;height:11.976pt;'>
    </tr>
    <tr style='mso-height-source:userset;height:16.067pt;'>
    </tr>
    <tr style='mso-height-source:userset;height:17.964pt;'>
      <td colspan ="11" style='border-left:none;border-right:none'></td>
    </tr>

  </xsl:template>

  <xsl:template name="columnHeader">
    <tr style='mso-height-source:userset;height:0.1pt;'>
      <td colspan="11" style='border-bottom:none;border-top:none'></td>
    </tr>

    <tr style='mso-height-source:userset;height:20.00pt;'>
      <td colspan="5"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A1. General SFA Information</td>
      <td colspan="21" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2. Certification and Benefit Issuance Review Method</td>
      <td colspan="6"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A3. Fiscal Action</td>
      <td colspan="5"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A4. Resource Management</td>
    </tr>

    <tr style='mso-height-source:userset;height:92.00pt;'>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A1-1. SFA ID</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A1-2. SFA Name</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A1-3. Review Period (Month)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A1-4. Review Period (Year)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A1-5. Total # Schools offering SBP</td>
      <td colspan="3" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-1. Sampling Methodology (Select [1] one)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A2-2. Total # of Students Reviewed (i.e. Sample Size #)</td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-3. SFA Count of Reviewed Students (#)</td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-4. SA Count of Reviewed Students (#)</td>
      <td colspan="5" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-5. Application Errors by Type (#)</td>
      <td colspan="4" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-6. Total # of Applications Miscategorized</td>
      <td colspan="4" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A2-7. Total # of Benefit Issuance Errors</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-1. NSLP Total Overclaim/Underclaim ($ -/+)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-2. SBP Total Overclaim/Underclaim ($ -/+)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-3. Afterschool Snacks Total Overclaim/Underclaim ($ -/+)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-4. Was Overclaim Disregarded (Select [1] if Yes)</td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-5. Were Funds Withheld or Recovered (Select [1] if Yes) </td>
      <td colspan="1" rowspan="2" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;mso-rotate:90;'>A3-6. Underclaim paid to SFA ($)</td>
      <td colspan="5" rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>A4-1. Risk Flag(s) Triggered (Select [1] all that apply)</td>
    </tr>

    <tr style='mso-height-source:userset;height:92.00pt;'>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-1A.  100%</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-1B. 95% Confidence Level /Electronic System</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-1C. 99% Confidence Level / Manual System</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-3A. Free</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-3B. Reduced price</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-4A. Free</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-4B. Reduced price</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-5A. Child or Household Name</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-5B. Case Number</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-5C. Income Amount or Source</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-5D. Social Security # (last 4 digits)</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-5E. Adult Signature</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-6A. Free -> Reduced Price</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-6B. Free -> Paid</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-6C. Reduced price -> Paid</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-6D. Reduced price -> Free</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-7A. Free -> Reduced Price</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-7B. Free -> Paid</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-7C. Reduced price -> Paid</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A2-7D. Reduced price -> Free</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A4-1A. SFA Enrollment</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A4-1B. NonProfit School Food Service Account</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A4-1C. Paid Lunch Equity</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A4-1D. Revenue from NonProgram Foods</td>
      <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>A4-1E. Indirect Costs</td>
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

      <tr style='mso-height-source:userset;height:17.964pt;'>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=10]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=11]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=12]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=13]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <!--RChandrawat:this td used to have a number formatting property 'mso-number-format:"\@";', just like SFA id td (columnOrder3), I removed this to display this column value as numbers, and NOT string-->
          <xsl:value-of select="format-number(Column[@ColumnOrder=14]/@TextValue,'0')" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=15]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=16]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=17]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=18]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=19]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=20]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=21]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=22]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=23]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=24]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=25]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=26]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=27]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=28]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=29]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=30]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=31]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=32]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=33]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=34]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=35]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=36]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=37]/@TextValue" />
        </td>
      </tr>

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

      <xsl:if test="(position()+2  = $totalRow)">

        <!--<xsl:call-template name="printTotalSFA"/>
        <xsl:call-template name="printTotals"/>-->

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

  <xsl:template name="footer1">
    <tr style='mso-height-source:userset;height:0.0pt;'>
      <td colspan="11" style='border-left:none;border-right:none;font-style:italic;'>

      </td>
    </tr>

    <tr style='mso-height-source:userset;height:114.00pt;'>
      <!--Raj-12/18/2013->Original height was : 166.210, Mai wanted 114pts, i.e. 190 pixels-->
      <td colspan="11" style='border-left:none;border-right:none;'>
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

    <tr style='mso-height-source:userset;height:28.043pt;'>
      <td colspan="2" style='border-left:none;'>
        DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td ></td>
      <td colspan="3" style=''></td>
      <td colspan="2"></td>
      <td colspan="2" style='border-right:none;'>SIGNATURE</td>
      <td colspan="1" style='border-left:none;border-right:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:28.343pt;'>
      <td colspan="2" style='border-left:none;border-bottom: 2pt solid;'>
        STAMP/CERTIFY DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td></td>
      <td colspan="3" style=''></td>
      <td colspan="2"></td>
      <td colspan="2" style='border-right:none;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
      <td style='border-left:none;border-right:none;'></td>
    </tr>
  </xsl:template>

  <xsl:template name="footer2">
    <!--<xsl:param name="currPageNumber" /> Raj_6.22-->

    <tr style='mso-height-source:userset;height:10.179pt;'>
      <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29-->
      <td colspan="3" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-640(01-18) SHEET A </td>
      <td colspan="5" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
      <td colspan="1"  style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'></td>
    </tr>

    <!--<tr style='mso-height-source:userset;height:10.179pt;'>
      <td colspan="2" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>FPRS Electronic Version</td>
      <td colspan="6" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>       
        Page <xsl:value-of select="$currPageNumber" />  of <xsl:value-of select="$totalPage" />
      </td>
      <td colspan="1" style='border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
    </tr>-->
  </xsl:template>

  <xsl:template name="pagebreak">
    <PageBreaks />
  </xsl:template>

  <!-- Template for Total SFAs-->
  <xsl:template name="printTotalSFA">
    <tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
      <td colspan="1" style='text-align:left;vertical-align:bottom;'>Total SFAs</td>
      <!--<td colspan="1" style='text-align:left;vertical-align:bottom;'></td>-->
      <td colspan="1" style='text-align:left;vertical-align:bottom;'>
        <span >
          <!--old style used was: style='font-weight:bold;'-->
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <!-- Template for Totals-->
  <xsl:template name="printTotals">
    <tr style='mso-height-source:userset;height:15.0pt;'>
      <td colspan="1" style='vertical-align:bottom;text-align:left;border-bottom:none;'>
        Totals
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='10']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='11']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='12']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='13']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='14']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='15']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='16']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='17']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='18']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='19']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='20']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='21']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='22']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='23']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='24']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='25']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='26']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='27']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='28']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='29']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='30']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='31']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='32']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='33']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='34']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='35']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='36']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>


  <xsl:template name="displayRawData">

    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
      <tr style='mso-height-source:userset;height:17.964pt;'>
        <td colspan="1" style='text-align:left; vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=1]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left; vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left; vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left; vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left; vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left; vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=10]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=11]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=12]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=13]/@TextValue" />
        </td>
        <!--RChandrawat:this td used to have a numbeformatting property 'mso-number-format:"\@";', just like SFA id td (columnOrder3), I removed this to display this column value as numbers, and NOT string-->
        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(Column[@ColumnOrder=14]/@TextValue,'0')" />
        </td>-->
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=14]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=15]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=16]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=17]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=18]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=19]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=20]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=21]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=22]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=23]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=24]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=25]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=26]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=27]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=28]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=29]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=30]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=31]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=32]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=33]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=34]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=35]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=36]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=37]/@TextValue" />
        </td>

        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=37]/@TextValue" />
        </td>-->
      </tr>
    </xsl:for-each>
  </xsl:template>

</xsl:stylesheet>