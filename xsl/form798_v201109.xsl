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
	{margin:.5in .0in .25in .0in;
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
	width:724.3pt}
tr
	{mso-height-source:userset;
	height:11pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:6pt;
	font-family:Arial, sans-serif,Calibri;
	border: 0.5pt solid #c0c0c0; 
	padding-left:1pt;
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
     &lt;x:Scale>95&lt;/x:Scale>
   &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
   &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
  &lt;/x:Print>
  &lt;x:Selected/>
  &lt;x:DoNotDisplayGridlines/>
 &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>53&lt;/x:Row>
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
             &lt;x:Scale>95&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>53&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>97&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
 &lt;x:ExcelName>
 &lt;/x:ExcelName>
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
          <col style="mso-width-source:userset;width:105.1pt"/>
          <col style="mso-width-source:userset;width:46.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:48.3pt"/>
          <col style="mso-width-source:userset;width:49.6pt"/>


          <tr style='mso-height-source:userset;height:21.0pt;'>
            <td colspan="14" style='vertical-align:top;border-top:none;border-left:none;border-right:none;text-align:right;'>
              <span style='font-size:9pt;font-family:Calibri'></span><br/>
              <span style='font-weight:bold;font-size:6pt;font-family:Arial'></span>             
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:11.0pt;'>
            <td colspan="14" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;text-align:center;'>
              U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:16.0pt;font-weight:bold;'>
            <td colspan="14" style='font-size:10pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'>
              WIC FINANCIAL MANAGEMENT AND PARTICIPATION REPORT
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.0pt;'>
            <td colspan="14" style='border-left:none;border-right:none;font-weight:bold;'>
              Public reporting burden for this collection of information is estimated to average 3.2367 hours per 
              response, including the time for reviewing instructions, searching existing data sources, gathering 
              and maintaining the data needed, and completing and reviewing the collection of information. An 
              agency may not conduct or sponsor, and a person is not required to respond to, a collection of 
              information unless it displays a currently valid OMB control number. Send comments regarding this 
              burden estimate or any other aspect of this collection of information, including suggestions for 
              reducing the burden, to: U.S. Department of Agriculture, Food and Nutrition Services, Office of 
              Research, Nutrition and Analysis, Alexandria, VA 22302 (0584-0045). Do not return the completed 
              form to this address.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:11pt;'>

            <td colspan="2" style='border-left:none;border-bottom:none;'>STATE</td>
            <td colspan="3" style='border-bottom:none;'>LOC</td>
            <td colspan="3" style='border-bottom:none;'>FISCAL YEAR</td>
            <td colspan="3" style='border-bottom:none;'>REPORT MONTH/CALENDAR YEAR</td>
            <td colspan="3" style='border-right:none;border-bottom:none;'>DATE SUBMITTED</td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="2" style='border-left:none;border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;'>
              <xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
                FY&#160;<span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
                </span>
              </xsl:if>
              <!--<xsl:if test="string-length(/Submissions/Submission/Revision) > 0">
			,&#160;Revision&#160;<span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</xsl:if>-->
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;'>
              <span style='font-weight:bold'>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
              </span>
              <xsl:if test="string-length(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter) > 0">
                <span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
                </span>
                &#160;<span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/@Level"/>
                </span>
                &#160;<span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
                </span>
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CYMonth) > 0">
                <span style='font-weight:bold'>
                  <xsl:value-of select="substring(/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CYMonth,5,6)"/>/<xsl:value-of select="substring(/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear,1,4)"/>
                </span>
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/Revision) > 0">
                ,&#160;Revision&#160;<span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/Revision"/>
                </span>
              </xsl:if>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-right:none;border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/SignDate"/>
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="2" style='border-left:none;border-bottom:none;'>SEVEN DIGIT CODE</td>
            <td colspan="3" style='border-bottom:none;'>DATA SIGNED</td>
            <td colspan="3" style='border-bottom:none;'>DATE RECEIVED IN R/O</td>
            <td colspan="3" style='border-bottom:none;'>LATEST REPORT MONTH AND REVISION</td>
            <td colspan="3" style='border-right:none;border-bottom:none;'>
              <span style='text-decoration:underline;font-weight:bold;'>
                <xsl:choose>
                  <xsl:when test="(/Submissions/Submission/SubmissionType/@SubmissionTypeId = 'INITIAL')">
                    <xsl:text>&#160;X</xsl:text>
                  </xsl:when>
                  <xsl:otherwise>
                    <xsl:text>__</xsl:text>
                  </xsl:otherwise>
                </xsl:choose>
              </span>
              &#160;&#160;&#160;MONTHLY REPORT
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="2" style='mso-number-format:"\@";border-left:none;border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/SignDate"/>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/StampDate"/>
            </td>
            <td colspan="3" style='mso-number-format:"\@";border-top:none;'>
              <xsl:if test="string-length(/Submissions/Submission/LatestReport/@CYMonth) > 0">
                <span style='font-weight:bold'>
                  <xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,5,6)"/>/<xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,1,4)"/>
                </span>,&#160;Revision&#160;<span style='font-weight:bold'>
                  <xsl:value-of select="/Submissions/Submission/LatestReport/@Revision"/>
                </span>
              </xsl:if>
            </td>
            <td colspan="3" style='border-right:none;border-top:none;'>
              <span style='text-decoration:underline;font-weight:bold;'>
                <xsl:choose>
                  <xsl:when test="(/Submissions/Submission/SubmissionType/@SubmissionTypeId = 'CLOSE')">
                    <xsl:text>&#160;X</xsl:text>
                  </xsl:when>
                  <xsl:otherwise>
                    <xsl:text>__</xsl:text>
                  </xsl:otherwise>
                </xsl:choose>
              </span>
              &#160;&#160;&#160;ANNUAL CLOSEOUT REPORT
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="14" style='border-left:none;border-right:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              <span style='font-weight:bold;'>Food Obligation Estimates</span>
            </td>
            <td colspan="1" style='text-align:right;'>October</td>
            <td colspan="1" style='text-align:right;'>November</td>
            <td colspan="1" style='text-align:right;'>December</td>
            <td colspan="1" style='text-align:right;'>January</td>
            <td colspan="1" style='text-align:right;'>February</td>
            <td colspan="1" style='text-align:right;'>March</td>
            <td colspan="1" style='text-align:right;'>April</td>
            <td colspan="1" style='text-align:right;'>May</td>
            <td colspan="1" style='text-align:right;'>June</td>
            <td colspan="1" style='text-align:right;'>July</td>
            <td colspan="1" style='text-align:right;'>August</td>
            <td colspan="1" style='text-align:right;'>September</td>
            <td colspan="1" style='border-right:none;text-align:right;'>YTD Total</td>
          </tr>


          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'1. Adjusted Gross Obligations'"/>
            <xsl:with-param name="Id" select="1"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'2. Estimated Rebates'"/>
            <xsl:with-param name="Id" select="2"/>
          </xsl:call-template>

          <xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'3. Net Federal Obligations'"/>
            <xsl:with-param name="Id" select="3"/>
          </xsl:call-template>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="14" style='border-left:none;border-right:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              <span style='font-weight:bold;'>Actual Food Outlays</span>
            </td>
            <td colspan="1" style='text-align:right;'>October</td>
            <td colspan="1" style='text-align:right;'>November</td>
            <td colspan="1" style='text-align:right;'>December</td>
            <td colspan="1" style='text-align:right;'>January</td>
            <td colspan="1" style='text-align:right;'>February</td>
            <td colspan="1" style='text-align:right;'>March</td>
            <td colspan="1" style='text-align:right;'>April</td>
            <td colspan="1" style='text-align:right;'>May</td>
            <td colspan="1" style='text-align:right;'>June</td>
            <td colspan="1" style='text-align:right;'>July</td>
            <td colspan="1" style='text-align:right;'>August</td>
            <td colspan="1" style='text-align:right;'>September</td>
            <td colspan="1" style='border-right:none;text-align:right;'>YTD Total</td>
          </tr>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'4. Gross Outlays'"/>
            <xsl:with-param name="Id" select="4"/>
          </xsl:call-template>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">5. Unliquidated Obligations</span>
            </td>
            <td colspan="11" style='text-align:right;background:silver;mso-pattern:auto none;'></td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5' ]/Column[@ColumnOrder='12']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>



          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'6. Gross Outlays &amp; Unliq'"/>
            <xsl:with-param name="Id" select="6"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'7. Rebates Received'"/>
            <xsl:with-param name="Id" select="7"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'8. Program Income'"/>
            <xsl:with-param name="Id" select="8"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'9. Postpymt Vendor Collections'"/>
            <xsl:with-param name="Id" select="9"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'10. Participant Collections'"/>
            <xsl:with-param name="Id" select="10"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'11. Other Credits'"/>
            <xsl:with-param name="Id" select="11"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'12. Net Federal Outlays &amp; Unliq'"/>
            <xsl:with-param name="Id" select="12"/>
          </xsl:call-template>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>&#160;&#160;13. Month Closed Out (Y/N)</td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='4']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='4']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='5']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='5']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='6']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='6']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='7']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='7']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='8']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='8']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='9']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='9']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='10']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='10']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='11']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='11']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='12']/@Value = 1">
                  <xsl:text>Y</xsl:text>
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='12']/@Value = -1">
                  <xsl:text>N</xsl:text>
                </xsl:when>
              </xsl:choose>
            </td>
            <td colspan="1" style='text-align:right;font-weight:bold;border-right:none;'>
            </td>
          </tr>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'14. Annual Net Federal Cost'"/>
            <xsl:with-param name="Id" select="14"/>
          </xsl:call-template>


          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="14" style='border-left:none;border-right:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              <span style='font-weight:bold;'>Federal Participation</span>
            </td>
            <td colspan="1" style='text-align:right;'>October</td>
            <td colspan="1" style='text-align:right;'>November</td>
            <td colspan="1" style='text-align:right;'>December</td>
            <td colspan="1" style='text-align:right;'>January</td>
            <td colspan="1" style='text-align:right;'>February</td>
            <td colspan="1" style='text-align:right;'>March</td>
            <td colspan="1" style='text-align:right;'>April</td>
            <td colspan="1" style='text-align:right;'>May</td>
            <td colspan="1" style='text-align:right;'>June</td>
            <td colspan="1" style='text-align:right;'>July</td>
            <td colspan="1" style='text-align:right;'>August</td>
            <td colspan="1" style='text-align:right;'>September</td>
            <td colspan="1" style='border-right:none;text-align:right;'>YTD Total</td>
          </tr>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'15. a. Women Pregnant'"/>
            <xsl:with-param name="Id" select="'15A'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. Women Fully Breastfeeding'"/>
            <xsl:with-param name="Id" select="'15B'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. Women Partially Breastfeeding'"/>
            <xsl:with-param name="Id" select="'15C'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;d. Women Postpartum'"/>
            <xsl:with-param name="Id" select="'15D'"/>
          </xsl:call-template>

          <xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;e. Total Women'"/>
            <xsl:with-param name="Id" select="'15E'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'16.a. Infants Fully Breastfed'"/>
            <xsl:with-param name="Id" select="'16A'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. Infants Partially Breastfed'"/>
            <xsl:with-param name="Id" select="'16B'"/>
          </xsl:call-template>

          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. Infants Fully Formula-fed'"/>
            <xsl:with-param name="Id" select="'16C'"/>
          </xsl:call-template>

          <xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;d. Total Infants'"/>
            <xsl:with-param name="Id" select="'16D'"/>
          </xsl:call-template>
          
          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'17. Children'"/>
            <xsl:with-param name="Id" select="17"/>
          </xsl:call-template>
          <xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'18. Total'"/>
            <xsl:with-param name="Id" select="'18e'"/>
          </xsl:call-template>


          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="14" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;font-weight:bold;'>Year-to-Date NSA Costs</td>
            <!--<td colspan="1" style='border-right:none;text-align:right;'>YTD TOTAL</td>
            <td colspan="12" style="border-top:none;border-bottom:none;border-left:none;border-right:none;"></td>-->
            <td colspan="1" style='text-align:right;'>October</td>
            <td colspan="1" style='text-align:right;'>November</td>
            <td colspan="1" style='text-align:right;'>December</td>
            <td colspan="1" style='text-align:right;'>January</td>
            <td colspan="1" style='text-align:right;'>February</td>
            <td colspan="1" style='text-align:right;'>March</td>
            <td colspan="1" style='text-align:right;'>April</td>
            <td colspan="1" style='text-align:right;'>May</td>
            <td colspan="1" style='text-align:right;'>June</td>
            <td colspan="1" style='text-align:right;'>July</td>
            <td colspan="1" style='text-align:right;'>August</td>
            <td colspan="1" style='text-align:right;'>September</td>
            <td colspan="1" style='border-right:none;text-align:right;'>YTD Total</td>
          </tr>


          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'19. Gross Outlays'"/>
            <xsl:with-param name="Id" select="19"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>

          <!--<xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'20. Unliquidated Obligations'"/>
            <xsl:with-param name="Id" select="20"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>-->

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">20. Unliquidated Obligations</span>
            </td>
            <td colspan="12" style='text-align:right;background:silver;mso-pattern:auto none;'></td>            
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>
          
          <!-- Commented for CR 14372 Release 5.28 -->
          <!--<xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'21. Gross Outlays &amp; Unliq'"/>
            <xsl:with-param name="Id" select="21"/>
            <xsl:with-param name="flag" select="1"/>
          </xsl:call-template>-->

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">21. Gross Outlays &amp; Unliq</span>
            </td>
            <td colspan="12" style='text-align:right;background:silver;mso-pattern:auto none;'></td>
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <!-- CR 14372 Ends here -->
          
          
          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'22. Program Income'"/>
            <xsl:with-param name="Id" select="22"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>
          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'23. Postpymt Vendor Collections'"/>
            <xsl:with-param name="Id" select="23"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>
          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'24. Participant Collections'"/>
            <xsl:with-param name="Id" select="24"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>
          <xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'25. Other Credits'"/>
            <xsl:with-param name="Id" select="25"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>
          <!-- Commented for CR 14372 Release 5.28 -->
          <!--<xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'26. Net Federal Outlays &amp; Unliq'"/>
            <xsl:with-param name="Id" select="26"/>
            <xsl:with-param name="flag" select="1"/>
          </xsl:call-template>-->
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">26. Net Federal Outlays &amp; Unliq</span>
            </td>
            <td colspan="12" style='text-align:right;background:silver;mso-pattern:auto none;'></td>
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <!-- CR 14372 Ends Here -->
          <!--<xsl:call-template name="printOneRow">
            <xsl:with-param name="subTitle" select="'27. Est. Future Month(s) Oblig'"/>
            <xsl:with-param name="Id" select="27"/>
            <xsl:with-param name="flag" select="0"/>
          </xsl:call-template>-->
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">27. Est. Future Month(s) Oblig</span>
            </td>
            <td colspan="12" style='text-align:right;background:silver;mso-pattern:auto none;'></td>
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <!-- Commented for CR 14372 Release 5.28 -->
          <!--<xsl:call-template name="printBlackRow">
            <xsl:with-param name="subTitle" select="'28. Annual Net Federal Cost'"/>
            <xsl:with-param name="Id" select="28"/>
            <xsl:with-param name="flag" select="1"/>
          </xsl:call-template>-->
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="1" style='border-left:none;border-right:none;'>
              &#160;&#160;<span style="font-size:6pt">28. Annual Net Federal Cost</span>
            </td>
            <td colspan="12" style='text-align:right;background:silver;mso-pattern:auto none;'></td>
            <td colspan="1" style='border-right:none;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28' ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <!-- CR 14372 Ends Here -->
          

          <tr style='mso-height-source:userset;height:8.8pt;'>
            <td colspan="11" style='border: 2pt solid;vertical-align:justify;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-798 (9-11)</td>
            <td colspan="3" style='border: 2pt solid;vertical-align:justify;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:8.8pt;'>
            <td colspan="11" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
            <td colspan="3" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 3</td>
          </tr>
          <!-- 
  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="14" style='border:none;'></td> 
  </tr>
  -->
          <tr style='mso-height-source:userset;height:14.0pt;'>
            <td colspan="8" style='vertical-align:top;font-size:9pt;font-family:Calibri;border: 2.0pt solid;border-top:none;border-left:none;border-right:none;text-align:right;'>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:16.0pt;font-weight:bold;'>
            <td colspan="8" style='font-size:10pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'>
              WIC FINANCIAL MANAGEMENT AND PARTICIPATION REPORT
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:9pt;'>
            <td colspan="2" rowspan="3" style='border-left:none;border-right:none;vertical-align:middle;'>
              <span style="font-weight:bold">TRANSACTION</span>
            </td>
            <td colspan="6" style='text-align:center;border-right:none;'>COST CATEGORY</td>
          </tr>

          <tr>
            <td colspan="2" style='text-align:center;border-right:none;border-bottom:none;'>(A)</td>
            <td colspan="2" style='text-align:center;border-right:none;border-bottom:none;'>(B)</td>
            <td colspan="2" style='text-align:center;border-right:none;border-bottom:none;'>(C)</td>
          </tr>

          <tr>
            <td colspan="2" style='text-align:center;border-right:none;border-top:none;'>FOOD</td>
            <td colspan="2" style='text-align:center;border-right:none;border-top:none;'>NSA</td>
            <td colspan="2" style='text-align:center;border-right:none;border-top:none;'>TOTAL</td>
          </tr>


          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'29. Formula Grant'"/>
            <xsl:with-param name="Id" select="29"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'30. Prior Year Spending Options'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>
          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160; a. Spendforward from Prior Year'"/>
            <xsl:with-param name="Id" select="'30a'"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>
          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160; b. Backspend to Prior Year'"/>
            <xsl:with-param name="Id" select="'30b'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'31. Subtotal (29 plus 30)'"/>
            <xsl:with-param name="Id" select="31"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'32. Annual Net Federal Cost'"/>
            <xsl:with-param name="Id" select="32"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'33. Balance Before Application of Prepayment'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>
          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;Vendor Collections (31 minus 32)'"/>
            <xsl:with-param name="Id" select="33"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'34. Prepayment Vendor Collections Applied to NSA'"/>
            <xsl:with-param name="Id" select="34"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'35. Balance Before Conversion (33 plus 34)'"/>
            <xsl:with-param name="Id" select="35"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'36. Conversion'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;a. Food to NSA'"/>
            <xsl:with-param name="Id" select="'36a'"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. NSA to Food'"/>
            <xsl:with-param name="Id" select="'36b'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'37. Balance After Conversion (35 plus 36)'"/>
            <xsl:with-param name="Id" select="'37'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'38. Current Year Spending Options'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;a. Spendforward to Following Year'"/>
            <xsl:with-param name="Id" select="'38a'"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>
          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. Backspend from Following Year'"/>
            <xsl:with-param name="Id" select="'38b'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>


          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'39. Results of Report Year Program'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>
          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160; Operations (37 plus 38)'"/>
            <xsl:with-param name="Id" select="39"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <tr>
            <td colspan="2" style="border-right:none;border-bottom:none;border-left:none;">40. Preliminary Recoveries/Cash Transfers</td>
            <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;"></td>
            <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;"></td>
            <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;"></td>
          </tr>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;a. Preliminary Recoveries'"/>
            <xsl:with-param name="Id" select="'40a'"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. Cash Transfers in (out)'"/>
            <xsl:with-param name="Id" select="'40b'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. Total Recoveries/Cash Transfers'"/>
            <xsl:with-param name="Id" select="'40c'"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'41. Federal Funds to be Recovered (Restored)'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <xsl:call-template name="printBlack3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;(39 plus 40c)'"/>
            <xsl:with-param name="Id" select="'41'"/>
            <xsl:with-param name="top" select="1"/>
          </xsl:call-template>

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="8" style='border-left:none;border-right:none;font-weight:bold; vertical-align:middle;'>Explanatory Notes:</td>
          </tr>
          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'42. Funds Spent for Breast Pumps'"/>
            <xsl:with-param name="Id" select="42"/>
            <xsl:with-param name="top" select="0"/>
          </xsl:call-template>

          <!--<xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'43. Portion of Spendforward to Following Year'"/>
            <xsl:with-param name="Id" select="0"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;Attributable to Vendor/Participant Collections'"/>
            <xsl:with-param name="Id" select="'43'"/>
            <xsl:with-param name="top" select="2"/>
          </xsl:call-template>-->

          <xsl:call-template name="print3ColRow">
            <xsl:with-param name="subTitle" select="'43. Average Migrant Participation (July - June)'"/>
            <xsl:with-param name="Id" select="'43'"/>
            <xsl:with-param name="top" select="3"/>
          </xsl:call-template>

          <tr style='mso-height-source:userset;height:8pt;'>
            <td colspan="8" style='border-left:none;border-right:none;border-bottom:none;font-weight:bold'>Remarks:</td>
          </tr>

          <tr style='mso-height-source:userset;height:40pt;'>
            <td colspan="8" style='mso-number-format:"\@";border-left:none;border-right:none;border-top:none;border-bottom:none;vertical-align:middle; font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/Remarks"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="2" rowspan="6" style='border-left:none;'>
              Certification <br/><br/>
              <span style="font-size:7pt;">
                I certify to the best of my knowledge and belief that this report is correct and that all outlays
                and unliquidated obligations are for the purposes set forth in the award document.
              </span>
            </td>
            <td colspan="6" style="border-right:none;border-bottom:none;">Typed Name and Title of Certifying Officer</td>
          </tr>

          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="6" style="border-right:none;border-top:none;"></td>
          </tr>

          <tr>
            <td colspan="6" style="border-right:none;border-bottom:none;">Signature</td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="6" style="border-right:none;border-top:none;"></td>
          </tr>

          <tr>
            <td colspan="6" style="border-right:none;border-bottom:none;">Telephone Number</td>
          </tr>
          <tr style='mso-height-source:userset;height:11pt;'>
            <td colspan="6" style="border-right:none;border-top:none;"></td>
          </tr>


          <tr style='mso-height-source:userset;height:25pt;'>
            <td colspan="2" style='border-left:none;border-bottom: 2pt solid;'>
              STAMP/CERTIFY DATE<br/>
              <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/StampDate"/>
              </span>
            </td>
            <td colspan="4" style=''>
              LAST UPDATED BY
              <br/><span style='text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@Name"/>
              </span>
            </td>
            <td colspan="2" style='border-right:none;'>
              LAST UPDATED ON
              <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
              </span>
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:8.8pt;'>
            <td colspan="4" style='border: 2pt solid;vertical-align:justify;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-798 (9-11) </td>
            <td colspan="4" style='border: 2pt solid;vertical-align:justify;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:8.8pt;'>
            <td colspan="4" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
            <td colspan="4" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 2 of 3</td>
          </tr>


          <tr style='mso-height-source:userset;height:22.0pt;'>
            <td colspan="12" style='vertical-align:top;border-top:none;border-left:none;border-right:none;text-align:right;'>
              <span style='font-size:9pt;font-family:Calibri'></span>
              <br/>
              <span style='font-weight:bold;font-size:6pt;font-family:Arial'></span>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:13.3pt;'>
            <td colspan="12" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;'>
              U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:20.2pt;'>
            <td colspan="12" style='border-left:none;border-right:none;border-bottom:none;border-top:none;font-size:10pt;text-align:center;vertical-align:top;font-weight:bold;'>
              ADDENDUM TO WIC FINANCIAL MANAGEMENT AND PARTICIPATION REPORT - NSA EXPENDITURES
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:41.0pt;'>
            <td colspan="12" style='text-align:justify;font-weight:bold;border-top: 1.2pt solid;border-right:none;border-left:none;vertical-align:top;'>
              Public reporting burden for this collection of information is estimated to average 1.7 hours per 
              response, including the time for reviewing instructions, searching existing data sources, gathering 
              and maintaining the data needed, and completing and reviewing the collection of information. An 
              agency may not conduct or sponsor, and a person is not required to respond to, a collection of 
              information unless it displays a currently valid OMB control number. Send comments regarding this 
              burden estimate or any other aspect of this collection of information, including suggestions for 
              reducing the burden to: U.S. Department of Agriculture, Food and Nutrition Services, Office of 
              Research, Nutrition and Analysis, Alexandria, VA 22302 (0584-0045). Do not return the completed 
              form to this address.
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:26.4pt;'>
            <td rowspan="2" colspan="4" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>
              1.&#160;STATE AGENCY NAME<br/><br/>
              <span style='font-weight:bold;'>
                &#160;&#160;&#160;&#160;
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
              </span>
            </td>
            <td rowspan="1" colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>
              2.&#160;7&#160;-&#160;DIGIT CODE<br/>
              <span style='font-weight:bold;'>
                &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
              </span>
            </td>
            <td rowspan="2" colspan="2" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'>
              3.&#160;PERIOD COVERED<br/><br/>
              &#160;&#160;&#160;&#160;FY&#160;<span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
              </span>, Revision&#160;<span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Revision"/>
              </span>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:26.4pt;'>
            <td rowspan="1" colspan="6" style='text-align:left;border-left:none;border-bottom:none;vertical-align:top;'>
              4.&#160;FISCAL YEAR<br/>
              <span style='font-weight:bold;'>
                &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
              </span>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:20.1pt;'>
            <td colspan="6" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>STATE LEVEL EXPENDITURES</td>
            <td colspan="6" style='text-align:center;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>LOCAL LEVEL EXPENDITURES</td>
          </tr>

          <tr style='mso-height-source:userset;height:49.6pt;'>
            <td colspan="2" style='text-align:center;border-bottom:none;border-left:none;vertical-align:middle;font-weight:bold;'>
              5.&#160;FUNCTIONS/<br/>&#160;&#160;&#160;&#160;ACTIVITIES
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              01<br/>&#160;PROGRAM <br/>MGMT
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              02<br/>&#160;CLIENT <br/>SERVICES
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              03<br/>&#160;NUTRITION EDUCATION
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              04<br/>&#160;BREAST <br/>FEEDING
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              05<br/>&#160;PROGRAM <br/>MGMT
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              06<br/>&#160;CLIENT <br/>SERVICES
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              07<br/>&#160;NUTRITION EDUCATION
            </td>
            <td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              08<br/>&#160;BREAST <br/>FEEDING
            </td>
            <td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
              09<br/>&#160;<br/>TOTAL
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:32.1pt;'>
            <td colspan="2" style='text-align:left;border-bottom:none;border-left:none;vertical-align:middle;'>
              a.&#160;TOTAL FEDERAL<br/>&#160;&#160;&#160;&#160;OUTLAYS
            </td>
            <xsl:call-template name="printFormSectionIRow">
              <xsl:with-param name="currRowNumber" select="'56'"/>
            </xsl:call-template>
          </tr>
          <tr style='mso-height-source:userset;height:32.1pt;'>
            <td colspan="2" style='text-align:left;border-left:none;vertical-align:middle;'>
              b.&#160;TOTAL STATE<br/> &#160;&#160;&#160;&#160;OUTLAYS<br/>&#160;&#160;&#160;
              <span style='font-weight:normal;'>(OPTIONAL)</span>
            </td>
            <xsl:call-template name="printFormSectionIRow">
              <xsl:with-param name="currRowNumber" select="'57'"/>
            </xsl:call-template>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <td colspan="3" style='border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:left;background:silver;mso-pattern:auto none;'>6.&#160;INDIRECT EXPENSE AMOUNT</td>
            <!--<td colspan="4" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;'>b.&#160;Rate</td>-->
            <td style='border-bottom:none;border-left:none;vertical-align:top;border-right:none;font-weight:bold;color:blue;'></td>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='58']/Column[@ColumnOrder=1]/@Value, '#,##0.000000', 'number')"/>
            <td colspan="3" style='border-bottom:none;border-left:none;vertical-align:top;border-right:none;'></td>
           

            <td colspan="5" style='border-bottom:none;border-right:none;vertical-align:top;text-align:left;'>Signature of Certifying Official</td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <!--<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;a. Type of Rate</td>-->
            <td colspan="7" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:bottom;text-align:right;font-weight:bold;color:blue;mso-number-format:"#,##0.000000";'>
              <!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=2]/@Value, '#,##0.000000', 'number')"/>-->
            </td>


            <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>&#160;</td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <!--<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Place an "X" on appropriate line)</td>-->
            <td colspan="7" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
            <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <td colspan="7" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
            <!--<td colspan="4" style='border-bottom:none;border-left:none;border-right:none;'>c.&#160;Base SE</td>-->
            <td colspan="5" style='border-bottom:none;border-right:none;'>Name and Title</td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <!--<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Place an "X" on appropriate line)</td>-->
            <td colspan="7" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
            <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
          </tr>
          <!--<tr style='mso-height-source:userset;height:11.3pt;'>
            --><!--<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>
              &#160;&#160;&#160;&#160;&#160;
              <span style='text-decoration:underline;font-weight:bold;'>
                <xsl:choose>
                  <xsl:when test="(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=1]/@Value = 1)">
                    <xsl:text>_X_</xsl:text>
                  </xsl:when>
                  <xsl:otherwise>
                    <xsl:text>___</xsl:text>
                  </xsl:otherwise>
                </xsl:choose>
              </span>
              &#160;&#160;&#160;&#160;PROVISIONAL
            </td>
            <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:right;font-weight:bold;color:blue;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=3]/@Value, '#,##0', 'number')"/>
            </td>--><!--


            <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:top;font-weight:bold;'>&#160;</td>
          </tr>-->
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;'>&#160;</td>
            <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
            <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
          </tr>
          <tr style='mso-height-source:userset;height:20.5pt;'>
            <!--<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:middle;'>
              &#160;&#160;&#160;&#160;&#160;
              <span style='text-decoration:underline;font-weight:bold;'>
                <xsl:choose>
                  <xsl:when test="(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=1]/@Value = 2)">
                    <xsl:text>_X_</xsl:text>
                  </xsl:when>
                  <xsl:otherwise>
                    <xsl:text>___</xsl:text>
                  </xsl:otherwise>
                </xsl:choose>
              </span>
              &#160;&#160;&#160;&#160;PREDETERMINED
            </td>-->
            <!--<td colspan="7" style='border-bottom:none;border-left:none;vertical-align:top;border-right:none;'>d.&#160;Amount</td>-->
            <td colspan="7" style='border-bottom:none;vertical-align:top;border-right:none;border-left:none;border-top:none;border-bottom:none;'></td>
            <td colspan="2" style='border-bottom:none;vertical-align:top;'>Date Report Submitted</td>
            <td colspan="3" style='border-bottom:none;border-right:none;vertical-align:top;'>
              Telephone Number<br/>
              (Include Area Code)
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;border-right:none;font-weight:bold;'>&#160;</td>
            <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-weight:bold;text-align:right;vertical-align:middle;color:blue;mso-number-format:"#,##0.000000";'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=4]/@Value, '#,##0.000000', 'number')"/>
            </td>
            <td colspan="2" style='border-top:none;border-bottom:none;font-weight:bold;vertical-align:middle;mso-number-format:"\@";'>
              <xsl:value-of select="/Submissions/Submission/SignDate"/>
            </td>
            <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:left;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber"/>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:11.3pt;'>
            <!--<td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>
              &#160;&#160;&#160;&#160;&#160;
              <span style='text-decoration:underline;font-weight:bold;'>
                <xsl:choose>
                  <xsl:when test="(/Submissions/Submission/SubmissionData/Row[@RowOrder='55']/Column[@ColumnOrder=1]/@Value = 3)">
                    <xsl:text>_X_</xsl:text>
                  </xsl:when>
                  <xsl:otherwise>
                    <xsl:text>___</xsl:text>
                  </xsl:otherwise>
                </xsl:choose>
              </span>
              &#160;&#160;&#160;&#160;FIXED
            </td>-->
            <td colspan="7" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'></td>
            <td colspan="2" style='border-top:none;border-bottom:none;'>&#160;</td>
            <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
          </tr>
          <tr style='mso-height-source:userset;height:45.9pt;'>
            <td colspan="12" style='border-bottom:none;border-left:none;border-right:none;'>
              REMARKS:
              <span style='font-weight:bold;'>
                <xsl:value-of select='/Submissions/Submission/Remarks'/>
              </span>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:24.3pt;'>
            <td colspan="3" style='border-left:none;'>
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
            <td colspan="5" style='border-right:none;'>
              LAST UPDATED ON
              <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
              </span>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:bottom;'>
            <td colspan="7" style='font-size:6pt;border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-798A (9-11)</td>
            <td colspan="5" style='font-size:6pt;border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:justify;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'>
            <td colspan="7" style='font-size:6pt;border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
            <td colspan="5" style='font-size:6pt;border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 3 of 3</td>
          </tr>

        </table>

      </body>
    </html>

  </xsl:template>



  <xsl:template name="printOneRow">
    <xsl:param name="subTitle"/>
    <xsl:param name="Id"/>

    <tr style='mso-height-source:userset;height:11pt;'>
      <td colspan="1" style='border-left:none;border-right:none;'>
        &#160;
        <span style="font-size:6pt">
          <xsl:value-of select="$subTitle"/>
        </span>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='9']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='10']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='11']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='12']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;border-right:none;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
      </td>
    </tr>
  </xsl:template>


  <xsl:template name="printBlackRow">
    <xsl:param name="subTitle"/>
    <xsl:param name="Id"/>

    <tr style='mso-height-source:userset;height:11pt;'>
      <td colspan="1" style='border-left:none;border-right:none;'>
        &#160;
        <span style="font-size:6pt">
          <xsl:value-of select="$subTitle"/>
        </span>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='9']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='10']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='11']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='12']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="1" style='text-align:right;border-right:none;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
      </td>
    </tr>
  </xsl:template>


  <xsl:template name="printShortRow">
    <xsl:param name="subTitle"/>
    <xsl:param name="Id"/>
    <xsl:param name="flag"/>
    <tr style='mso-height-source:userset;height:11pt;'>
      <td colspan="1" style='border-left:none;border-right:none;'>
        <span style="font-size:6pt;">
          <xsl:value-of select="$subTitle"/>
        </span>
      </td>
      <td colspan="1">
        <xsl:attribute name="style">
          <xsl:choose>
            <xsl:when test="$flag=1">
              border-right:none;text-align:right;
            </xsl:when>
            <xsl:otherwise>
              border-right:none;text-align:right;font-weight:bold;color:blue;
            </xsl:otherwise>
          </xsl:choose>
        </xsl:attribute>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
      </td>
    </tr>
  </xsl:template>





  <xsl:template name="print3ColRow">
    <xsl:param name="subTitle"/>
    <xsl:param name="Id"/>
    <xsl:param name="top"/>

    <tr style='mso-height-source:userset;height:11pt;'>
      <xsl:choose>
        <xsl:when test=	"$top=0">
          <td colspan="2" style="border-right:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;font-weight:bold;color:blue;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;font-weight:bold;color:blue;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:when>
        <xsl:when test=	"$top=1">
          <td colspan="2" style="border-right:none;border-top:none;border-bottom:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;font-weight:bold;color:blue;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;font-weight:bold;color:blue;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:when>
        <xsl:when test="$top=3">
          <td colspan="2" style="border-right:none;border-top:none;border-bottom:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;background:silver;mso-pattern:auto none;">
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;background:silver;mso-pattern:auto none;">
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="2" style="border-right:none;border-top:none;border-bottom:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;background:silver;mso-pattern:auto none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;font-weight:bold;color:blue;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>
  </xsl:template>

  <xsl:template name="printBlack3ColRow">
    <xsl:param name="subTitle"/>
    <xsl:param name="Id"/>
    <xsl:param name="top"/>

    <tr style='mso-height-source:userset;height:11pt;'>
      <xsl:choose>
        <xsl:when test=	"$top=0">
          <td colspan="2" style="border-right:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:when>
        <xsl:when test=	"$top=1">
          <td colspan="2" style="border-right:none;border-top:none;border-bottom:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="2" style="border-right:none;border-top:none;border-bottom:none;border-left:none;">
            <xsl:value-of select="$subTitle" />
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;background:silver;mso-pattern:auto none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style="text-align:right;border-right:none;border-top:none;border-bottom:none;">
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>
  </xsl:template>

  <!--			 printFormSectionIRow 						-->
  <xsl:template name="printFormSectionIRow">
    <xsl:param name="currRowNumber"/>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
      <xsl:attribute name="style">
        <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2">
      <xsl:attribute name="style">
        <xsl:value-of select="'text-align:right;border-right:none;vertical-align:middle;'" />
      </xsl:attribute>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=9]/@Value,'#,##0','number')"/>
    </td>
  </xsl:template>

</xsl:stylesheet>