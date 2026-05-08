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
	mso-horizontal-page-align:center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:0.5pt;
	border-collapse:collapse;
	table-layout:fixed;
	width:535pt}
tr
	{mso-height-source:userset;
	height:13.8pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:0.5pt;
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
	     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>58&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>112&lt;/x:Row>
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
       &lt;x:Scale>82&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>58&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>112&lt;/x:Row>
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
        <table width="537pt">
          <col style="width:17pt"/>
          <col style="width:90pt"/>
          <col style="width:55pt"/>
          <col style="width:77pt"/>
          <col style="width:77pt"/>
          <col style="width:77pt"/>
          <col style="width:38.5pt"/>
          <col style="width:38.5pt"/>
          <col style="width:38.5pt"/>
          <col style="width:38.5pt"/>
          <xsl:call-template name="header"/>
          <xsl:call-template name="body"/>
        
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pagebreak">
    <PageBreaks/>
    <tr style='mso-height-source:userset;height:0.1pt;page-break-after: always; '>
      <td colspan="10" style='border:none;'></td>
    </tr>
  </xsl:template>

  <xsl:template name="header">
    <tr style='mso-height-source:userset;height:20pt;'>
      <td colspan="10" style="text-align:right;border:none;font-weight:bold;">
        
      </td>
    </tr>
    <tr style='height:3pt;'>
      <td colspan="6" style='font-size:8pt;text-align:center;border:none;border-top:2pt solid;height:29pt'>
        <span style='font-weight:bold;'>U.S. DEPARTMENT OF AGRICULTURE</span><br/>FOOD AND NUTRITION SERVICE
      </td>
      <td colspan="4" align="left" valign="top" style='border-right:none;border-top:2pt solid;'>
        1. STATE AND STATE CODE<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
          <xsl:choose>
            <xsl:when test="/Submissions/Submission/Geographic/@Level='Agency'">
              ,&#160;
            </xsl:when>
            <xsl:otherwise>
              &#160;
            </xsl:otherwise>
          </xsl:choose>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
        </span>
      </td>
    </tr>
    <tr>
      <td colspan="6" style='border-left:none;font-size:11pt;text-align:center;border-bottom:none;
    border-top:none;vertical-align:middle;height:17pt'></td>
      <td colspan="4" valign="top" style='border-right:none;'>
        2. LETTER OF CREDIT NO.<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/>
        </span>
      </td>
    </tr>
    <tr>
      <td colspan="6" style='border-left:none;font-size:11pt;text-align:center;border-bottom:none;
    border-top:none;vertical-align:bottom;height:17pt'>
        PROGRAM AND BUDGET SUMMARY STATEMENT
      </td>
      <td colspan="4" valign="top" style='border-right:none;'>
        3. UNIVERSAL IDENTIFIER NUMBER<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'></span>
      </td>
    </tr>

    <tr>
      <td colspan="6" rowspan='5' valign="center" style="text-align:center;border:none;border-bottom:1.2pt solid;font-weight:bold;font-size:8pt;vertical-align:middle;">PART A - BUDGET PROJECTION</td>
      <td colspan="4" valign="top" style='border-right:none;border-bottom:none;'>4. FEDERAL FISCAL YEAR</td>
    </tr>
    <tr>
      <td colspan="4" style='border:none;border-left:.5pt solid;height:11pt;'>
        &#160;&#160;&#160;&#160;
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/Geographic/@Level='Agency'">
            FY
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Geographic/@Level='State'">
            FY
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Geographic/@Level='Region'">
            FY
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Geographic/@Level='US'">
            FY
          </xsl:when>
          <xsl:otherwise>
            &#160;
          </xsl:otherwise>
        </xsl:choose>
        <b>
          <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
        </b>
        <xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
          , Revision <b>
            <xsl:value-of select="//Revision"/>
          </b>
        </xsl:if>
        <xsl:if test="string-length(/Submissions/Submission/Program/@ProgramId) &gt; 0" >
          , 
            <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
          
        </xsl:if>
      </td>
    </tr>
    <tr>
      <td colspan="2" valign="top" style='border-right:none;border-bottom:none;'>4A. FROM</td>
      <td colspan="2" valign="top" style='border-right:none;border-bottom:none;'>4B. TO</td>
    </tr>
    <tr>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:none;border-top:none;'>MONTH</td>
      <td colspan="1" valign="top" style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>YEAR</td>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:none;border-top:none;'>MONTH</td>
      <td colspan="1" valign="top" style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>YEAR</td>
    </tr>
    <tr>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:1.2pt solid;border-top:none;'>
        <b>10</b>
      </td>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:1.2pt solid;border-top:none;'>
        <b>
          =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear - 1"/>")
        </b>
      </td>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:1.2pt solid;border-top:none;'>
        <b>09</b>
      </td>
      <td colspan="1" valign="top" style='text-align:center;border-right:none;border-bottom:1.2pt solid;border-top:none;'>
        <b>
          =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>")
        </b>
      </td>
    </tr>
    <tr>
      <td rowspan="2" style='border:none'></td>
      <td rowspan="2" colspan="2" style='text-align:center;font-size:8pt;vertical-align:middle;font-weight:bold;'>FUNCTION</td>
      <td colspan="5" style='text-align:center;font-size:8pt;font-weight:bold;'>FEDERAL FISCAL QUARTER ENDING</td>
      <td rowspan="2" colspan="2" style='border-right:none;text-align:center;font-size:8pt;vertical-align:middle;font-weight:bold;'>PROJECTION TOTALS</td>
    </tr>
    <tr>
      <td style='font-size:8pt;text-align:center;vertical-align=bottom;font-weight:bold;'>DECEMBER</td>
      <td style='font-size:8pt;text-align:center;vertical-align=bottom;font-weight:bold;'>MARCH</td>
      <td style='font-size:8pt;text-align:center;vertical-align=bottom;font-weight:bold;'>JUNE</td>
      <td colspan="2" style='font-size:8pt;text-align:center;vertical-align=bottom;font-weight:bold;'>SEPTEMBER</td>
    </tr>
  </xsl:template>

  <xsl:template name="body">
    <xsl:call-template name="printFormRow">
      <xsl:with-param name="currRowNumber" select="1"/>
    </xsl:call-template>
  </xsl:template>


  <xsl:template name="printFormRow">
    <xsl:param name="currRowNumber"/>
    <xsl:if test ="$currRowNumber &lt; 41">
      <xsl:if test ="$currRowNumber=41">
        <xsl:call-template name="pagebreak"/>
        <!--<xsl:call-template name="header"/>-->
      </xsl:if>

      <xsl:if test ="$currRowNumber mod 4 = 1">
        <tr>
          <xsl:if test ="$currRowNumber=1">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("01")</td>
            <td rowspan='4' style='vertical-align:middle;'>OPERATING COST</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=5">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("02")</td>
            <td rowspan='4' style='vertical-align:middle;'>EBT ISSUANCE</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=9">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("03")</td>
            <td rowspan='4' style='vertical-align:middle;'>ADP OPERATIONS</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=13">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("04")</td>
            <td rowspan='4' style='vertical-align:middle;'>
              NUTRITION EDUCATION
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=17">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("05")</td>
            <td rowspan='4' style='vertical-align:middle;'>
              TOTAL ADMINISTRATION
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=21">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("06")</td>
            <td rowspan='4' style='vertical-align:middle;'>
              BENEFITS TO ELDERLY
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=25">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("07")</td>
            <td rowspan='4' style='vertical-align:middle;'>BENEFITS TO<br/> PARTICIPANTS</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=29">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("08")</td>
            <td rowspan='4' style='vertical-align:middle;'>CARRY OVER TO NEXT <br/>FFY</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=33">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>=T("09")</td>
            <td rowspan='4' style='vertical-align:middle;'>
              TOTAL BENEFITS
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=37">
            <td style='border-top:none;border-left:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>10</td>
            <td rowspan='4' style='vertical-align:middle;'>TOTAL (5+9)</td>
          </xsl:if>
          <!--Page 1 row content + Footer part additional row added 2 -->

          <!--<xsl:if test ="$currRowNumber=41">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>11</td>
            <td rowspan='4' style='vertical-align:middle;'>E &#38; T 100% GRANT</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=45">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>12</td>
            <td rowspan='4' style='vertical-align:middle;'>E &#38; T 50% MATCHING</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=49">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>13</td>
            <td rowspan='4' style='vertical-align:middle;'>E &#38; T DEPENDENT CARE</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=53">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>14</td>
            <td rowspan='4' style='vertical-align:middle;'>
              E &#38; T TRANSPORTATION<br/>AND OTHER
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=57">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>15</td>
            <td rowspan='4' style='vertical-align:middle;'>OPTIONAL WORKFARE</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=61">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>16</td>
            <td rowspan='4' style='vertical-align:middle;'>OUTREACH</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=65">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>17</td>
            <td rowspan='4' style='vertical-align:middle;'>NUTRITION EDUCATION</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=73">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>19</td>
            <td rowspan='4' style='vertical-align:middle;'>SAVE</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=77">
            <td style='border-left:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>20</td>
            <td rowspan='4' style='vertical-align:middle;'>PAGE 2 SUBTOTAL</td>
          </xsl:if>
          --><!--Page 2 row content + Footer part additional row added 2 --><!--
          <xsl:if test ="$currRowNumber=81">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>21</td>
            <td rowspan='4' style='vertical-align:middle;'>
              50% FUNDING ADP<br/>DEVELOPMENT
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=85">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>22</td>
            <td rowspan='4' style='vertical-align:middle;'>
              63% FUNDING ADP<br/>DEVELOPMENT
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=89">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>23</td>
            <td rowspan='4' style='vertical-align:middle;'>
              75% FUNDING ADP<br/>DEVELOPMENT
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=93">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>24</td>
            <td rowspan='4' style='vertical-align:middle;'>EBT ISSUANCE</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=97">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>25</td>
            <td rowspan='4' style='vertical-align:middle;'>ISSUANCE INDIRECT</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=101">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>26</td>
            <td rowspan='4' style='vertical-align:middle;'>EBT STARTUP</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=105">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>27</td>
            <td rowspan='4' style='vertical-align:middle;'>
              UNSPECIFIED PORTION<br/>OF OTHER
            </td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=109">
            <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>28</td>
            <td rowspan='4' style='vertical-align:middle;'>E&amp;T ABAWD GRANT</td>
          </xsl:if>
          <xsl:if test ="$currRowNumber=117">
            <td style='border-top:none;border-left:none;text-align:center;vertical-align:middle;font-weight:bold;' rowspan='4'>30</td>
            <td rowspan='4' style='vertical-align:middle;'>PAGE 3 SUBTOTAL</td>
          </xsl:if>-->
          <td style='border-bottom:.5pt dotted'>Requested</td>
          <xsl:choose>
            <xsl:when test="ceiling($currRowNumber div 4) = 9 or ceiling($currRowNumber div 4) = 10 or ceiling($currRowNumber div 4) = 20 or ceiling($currRowNumber div 4) = 30">
              <td style='border-bottom:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:when>
            <xsl:otherwise>
              <td style='border-bottom:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:otherwise>
          </xsl:choose>
          <td colspan="2" style='border-bottom:.5pt dotted;border-right:none;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
          </td>
        </tr>
      </xsl:if>

      <xsl:if test ="$currRowNumber mod 4 = 2">
        <tr>
          <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;'>Approved</td>
          <xsl:choose>
            <xsl:when test="ceiling($currRowNumber div 4) = 9 or ceiling($currRowNumber div 4) = 10 or ceiling($currRowNumber div 4) = 20 or ceiling($currRowNumber div 4) = 30">
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:when>
            <xsl:otherwise>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:otherwise>
          </xsl:choose>
          <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;border-right:none;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
          </td>
        </tr>
      </xsl:if>

      <xsl:if test ="$currRowNumber mod 4 = 3">
        <tr>
          <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;'>Pending</td>
          <xsl:choose>
            <xsl:when test="ceiling($currRowNumber div 4) = 9 or ceiling($currRowNumber div 4) = 10 or ceiling($currRowNumber div 4) = 20 or ceiling($currRowNumber div 4) = 30">
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:when>
            <xsl:otherwise>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
              </td>
              <td style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
              </td>
              <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;text-align:right;font-weight:bold;color:blue;'>
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
              </td>
            </xsl:otherwise>
          </xsl:choose>
          <td colspan="2" style='border-bottom:.5pt dotted;border-top:.5pt dotted;border-right:none;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
          </td>
        </tr>
      </xsl:if>

      <xsl:if test ="$currRowNumber mod 4 = 0">
        <tr>
          <td style='border-top:.5pt dotted;'>Difference</td>
          <td style='border-top:.5pt dotted;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
          </td>
          <td style='border-top:.5pt dotted;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
          </td>
          <td style='border-top:.5pt dotted;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style='border-top:.5pt dotted;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2" style='border-top:.5pt dotted;border-right:none;text-align:right;'>
            <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
          </td>
        </tr>
      </xsl:if>

      <!--<xsl:if test ="$currRowNumber=40 or $currRowNumber=80 or $currRowNumber=120">
      <xsl:call-template name="footer"/>
      <tr style='height:24pt;'>
        <td colspan="4" style='border:none;'>FPRS Electronic Version</td>
        <td  colspan="2"  style='vertical-align:middle;font-size:20pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
          SBU
        </td>
        <td colspan="4" style='border:none;text-align:right;'>
          Page <xsl:value-of select="$currRowNumber div 40"/> of 3
        </td>
      </tr>
    </xsl:if>-->


      <xsl:if test ="$currRowNumber=40">
        <xsl:call-template name="footer"/>
        <tr style='height:24pt;'>
          <td colspan="4" style='border:none;'>NDB Electronic Version</td>
          <td  colspan="2"  style='vertical-align:middle;font-size:20pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
            SBU
          </td>
          <td colspan="4" style='border:none;text-align:right;'>
            <!--Page <xsl:value-of select="$currRowNumber div 40"/> of 3-->
          </td>
        </tr>
        <!--<xsl:call-template name="note"/>-->
      </xsl:if>
      <!--<xsl:if test ="$currRowNumber=80 or $currRowNumber=120">
        <xsl:call-template name="footer"/>
        <tr style='height:24pt;'>
          <td colspan="4" style='border:none;'>FPRS Electronic Version</td>
          <td  colspan="2"  style='vertical-align:middle;font-size:20pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;border-right:none;'>

          </td>
          <td colspan="4" style='border:none;text-align:right;'>
            Page <xsl:value-of select="$currRowNumber div 40"/> of 1
          </td>

        </tr>
      </xsl:if>-->

      <!--<xsl:if test ="$currRowNumber=68">
        <tr style='height:40pt'>
          <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;'>18</td>
          <td style='vertical-align:middle;'>REINVESTMENT</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='background:silver;mso-pattern:auto none;'>&#160;</td>
          <td style='border-right:none;background:silver;mso-pattern:auto none;'>&#160;</td>
        </tr>
        <xsl:call-template name="printFormRow">
          <xsl:with-param name="currRowNumber" select="$currRowNumber + 5"/>
        </xsl:call-template>
      </xsl:if>-->
      <!--<xsl:if test ="$currRowNumber=112">
        <tr style='height:54.75pt'>
          <td style='border:none;text-align:center;vertical-align:middle;font-weight:bold;'>29</td>
          <td colspan='2'>&#160;</td>
          <td colspan='7' style='border-right:none;'>&#160;</td>
        </tr>
        <xsl:call-template name="printFormRow">
          <xsl:with-param name="currRowNumber" select="$currRowNumber + 5"/>
        </xsl:call-template>
      </xsl:if>-->
      <xsl:if test ="$currRowNumber != 68 and $currRowNumber != 112">
        <xsl:call-template name="printFormRow">
          <xsl:with-param name="currRowNumber" select="$currRowNumber + 1"/>
        </xsl:call-template>
      </xsl:if>
    </xsl:if>
  </xsl:template>

  <xsl:template name="footer">
    <tr valign="top">
      <td colspan="10" style='border-left:none;border-right:none;height:15pt;border-top:none;height:49.5pt'>
        5. REMARKS<br/>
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
    <tr >
      <td colspan="4" style='border-left:none;height:22pt'>6. SIGNATURE OF AUTHORIZED OFFICIAL</td>
      <td colspan="4">7. NAME AND TITLE</td>
      <td colspan="2" style='border-right:none;'>
        8. DATE<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
    </tr>
    <tr>
      <td colspan="3" style='border-left:none;height:22pt;border-bottom:2pt solid;'>
        STAMP/CERTIFY DATE<br/><span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="2" style='border-bottom:2pt solid;'>
        LAST UPDATED BY<br/><span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="5" style='border-right:none;border-bottom:2pt solid;'>
        LAST UPDATED ON<br/><span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
    <tr style='height:9pt;'>
      <td colspan="6" style='border:none;'>
        FORM FNS-366A (PR) (07-14)&#160;&#160;&#160;&#160; <i>Previous editions are obsolete</i>
      </td>
      <td colspan="4" style='border:none;text-align:right;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
    </tr>


  </xsl:template>

  

</xsl:stylesheet>
