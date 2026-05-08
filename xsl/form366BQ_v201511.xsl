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
	margin:.5in .4in .25in .5in;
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
	}
tr
	{mso-height-source:userset;
	height:15.0pt}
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

      <body>
        <table width = "713pt" >
          <col style="width:151pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>
          <col style="width:67pt"/>

          <!--CR 30334 Release 6.18 : RChandrawat on 2016/06/29-->
          <tr style='height:10pt'>
            <td colspan='9' style='text-align:right;font-size:7pt;border:none;padding:1pt;'>
              <!--FORM APPROVED OMB NO. 0584-0083-->
            </td>
          </tr>
          <tr style='height:10pt'>
            <td colspan='9' style='text-align:right;font-size:7pt;border:none;padding:1pt;'>
              <!--Expiration Date: 12/31/2016-->
            </td>
          </tr>
          <tr style='height:19pt'>
            <td colspan="4" style='border:none;border-right:1.2pt solid;border-top:2pt solid;border-left:1.2pt solid;text-align:center;font-size:8pt;'>U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</td>
            <td colspan="5" style='border-right:1.2pt solid;border-top:2pt solid;'>
              A. STATE: <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>&#160;&#160;<xsl:value-of select="//Agency/@Name"/>,&#160;<xsl:value-of select="//Program/@ProgramId"/>
              </span>
            </td>
          </tr>
          <tr style='height:15pt'>
            <td colspan="4" rowspan="4" style='border:none;border-bottom:1.2pt solid;border-right:1.2pt solid;border-left:1.2pt solid;text-align:center;font-size:11pt;font-weight:bold;'>
              PROGRAM AND BUDGET SUMMARY STATEMENT<br/>PART B - PROGRAM ACTIVITY STATEMENT
            </td>
            <td colspan="5" style='border-right:1.2pt solid;border-bottom:none;'>
              B. REPORT PERIOD
            </td>
          </tr>
          <tr style='height:15pt'>
            <td colspan="5" style='border-right:1.2pt solid;border-top:none;border-bottom:none;'>
              &#160;&#160;&#160;&#160;&#160;FY <b>
                <xsl:value-of select="/Submissions/Submission/OnCYMonth/@FiscalYear"/>
              </b>, Quarter <b>
                <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalQuarter"/>
              </b>, Revision <b>
                <xsl:value-of select="//Revision"/>
              </b>
            </td>
          </tr>
          <tr style='height:15pt'>
            <td colspan="1" style='border-right:none;border-bottom:none;border-top:none;text-align:center;'>
              <b>
                <xsl:for-each select="/Submissions/Submission/Time[1]/ForCYMonth">
                  <xsl:if test = "@FiscalQuarter = 1">
                    10
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 2">
                    1
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 3">
                    4
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 4">
                    7
                  </xsl:if>
                </xsl:for-each>
              </b>
            </td>
            <td colspan="1" style='border-right:none;border-bottom:none;border-top:none;text-align:center;'>
              <b>
                <xsl:for-each select="/Submissions/Submission/Time[1]/ForCYMonth">
                  <xsl:if test = "@FiscalQuarter = 1">
                    =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear - 1"/>")
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter > 1">
                    =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>")
                  </xsl:if>
                </xsl:for-each>
              </b>
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:none;border-top:none;text-align:center;'>
              TO
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:none;border-top:none;text-align:center;'>
              <b>
                <xsl:for-each select="/Submissions/Submission/Time[1]/ForCYMonth">
                  <xsl:if test = "@FiscalQuarter = 1">
                    12
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 2">
                    3
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 3">
                    6
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter = 4">
                    9
                  </xsl:if>
                </xsl:for-each>
              </b>
            </td>
            <td colspan="1" style='border-right:1.2pt solid;border-bottom:none;border-top:none;text-align:center;'>
              <b>
                <xsl:for-each select="/Submissions/Submission/Time[1]/ForCYMonth">
                  <xsl:if test = "@FiscalQuarter = 1">
                    =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear - 1"/>")
                  </xsl:if>
                  <xsl:if test = "@FiscalQuarter > 1">
                    =T("<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>")
                  </xsl:if>
                </xsl:for-each>
              </b>
            </td>
          </tr>
          <tr style='height:15pt'>
            <td colspan="1" style='border-right:none;border-bottom:1.2pt solid;text-align:center;'>
              Month
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:1.2pt solid;text-align:center;'>
              Year
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:1.2pt solid;border-top:none;text-align:center;'>
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:1.2pt solid;text-align:center;'>
              Month
            </td>
            <td colspan="1" style='border-left:none;border-right:1.2pt solid;border-bottom:1.2pt solid;text-align:center;'>
              Year
            </td>
          </tr>

          <tr style='height:12pt'></tr>
          <tr style='height:55pt'>
            <td style='vertical-align:middle;text-align:center;font-size:9pt;'>CERTIFICATIONS</td>
            <td style='vertical-align:middle;text-align:center;'>(A) APPROVALS</td>
            <td style='vertical-align:middle;text-align:center;'>(B) DENIALS</td>
            <td style='vertical-align:middle;text-align:center;'>(C) TOTAL <br/>APPROVED AND <br/>DENIED<br/></td>
            <td style='vertical-align:middle;text-align:center;'>APPROVED <br/>OVERDUE <br/>APPLICATIONS,<br/>(D) 1-30 DAYS</td>
            <td style='vertical-align:middle;text-align:center;'>APPROVED <br/>OVERDUE <br/>APPLICATIONS,<br/>(E) 31-60 DAYS</td>
            <td style='vertical-align:middle;text-align:center;'>APPROVED <br/>OVERDUE <br/>APPLICATIONS,<br/>(F) 61-90 DAYS</td>
            <td style='vertical-align:middle;text-align:center;'>APPROVED <br/>OVERDUE <br/>APPLICATIONS,<br/>(G) 91+ DAYS</td>
          </tr>

          <tr style='height:22pt'>
            <td style='vertical-align:middle;'>3. INITIAL APPLICATIONS</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:22pt'>
            <td style='vertical-align:middle;'>4. RECERTIFICATIONS</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:22pt'>
            <td style='vertical-align:middle;'>5. TOTAL</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:22pt'>
            <td style='vertical-align:middle;'>6. EXPEDITED SERVICE</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:center;background:silver;mso-pattern:auto none;'>&#160;</td>
            <td style='vertical-align:middle;text-align:center;background:silver;mso-pattern:auto none;'>&#160;</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:12pt'></tr>
          <tr style='height:28pt'>
            <td style='vertical-align:middle;text-align:center;font-size:9pt;'>FAIR HEARINGS</td>
            <td style='vertical-align:middle;text-align:center;'>(A) HEARINGS REQUESTED</td>
            <td style='vertical-align:middle;text-align:center;'>(B) HEARINGS HELD</td>
            <td style='vertical-align:middle;text-align:center;'>(C) DECISIONS UPHELD</td>
            <td style='vertical-align:middle;text-align:center;'>(D) DECISIONS REVERSED</td>
            <td style='vertical-align:middle;text-align:center;'>(E) DECISIONS OVERDUE</td>
            <td style='vertical-align:middle;text-align:center;'>(F) WITHDRAWN REQUESTS</td>
          </tr>
          <tr style='height:24pt'>
            <td style='vertical-align:middle;'>7. ACTIVITY</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:12pt'></tr>
          <tr style='height:75.5pt'>
            <td style='vertical-align:middle;font-size:9pt;'>FRAUD INVESTIGATIONS</td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,<br/>(A) EVIDENCE <br/>FOUND TO <br/>REDUCE OR <br/>DENY BENEFITS
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,<br/>(B) NO EVIDENCE<br/>FOUND TO <br/>REDUCE OR <br/>DENY BENEFITS
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,<br/>(C) RESULTED IN <br/>REFERRAL FOR <br/>ADH OR <br/>PROSECUTION
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,<br/>(D) AVERAGE # <br/>OF DAYS PER <br/>CONCLUDED <br/>INVESTIGATION
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,<br/>(E) OPEN <br/>INVESTIGATIONS
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(F) RESULTED IN <br/>REFERRAL FOR <br/>ADH OR <br/>PROSECUTION
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(G) RESULTED IN <br/>NO REFERRAL <br/>FOR ADH OR <br/>PROSECUTION
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(H) AVERAGE # <br/>OF DAYS PER <br/>CONCLUDED <br/>INVESTIGATION
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(I) OPEN <br/>INVESTIGATIONS
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              COMBINED,<br/>(J) INVESTIGATOR <br/>HOURS
            </td>
          </tr>
         
          <tr style='height:24pt'>
            <td style='vertical-align:middle;'>8. CASES/DAYS/HOURS</td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=9]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder=10]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          
          <tr style='height:12pt'></tr>
          <tr style='height:75.5pt'>
            <td style='vertical-align:middle;font-size:9pt;'>ADMINISTRATIVE <br/>DISQUALIFICATION <br/>HEARINGS</td>
            <td style='vertical-align:middle;text-align:center;'>ELIGIBILITY <br/>FRAUD,<br/>(A) ADH <br/>CONCLUDED, <br/>INDIVIDUAL <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>ELIGIBILITY <br/>FRAUD,<br/>(B) WAIVER <br/>SIGNED, <br/>INDIVIDUAL <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>ELIGIBILITY <br/>FRAUD,<br/>(C) ADH <br/>CONCLUDED, <br/>INDIVIDUAL NOT <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>ELIGIBILITY <br/>FRAUD,<br/>(D) AMOUNT <br/>SUBJECT TO <br/>CLAIM</td>
            <td style='vertical-align:middle;text-align:center;'>TRAFFICKING,<br/>(E) ADH <br/>CONCLUDED, <br/>INDIVIDUAL <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>TRAFFICKING,<br/>(F) WAIVER <br/>SIGNED, <br/>INDIVIDUAL <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>TRAFFICKING,<br/>(G) ADH <br/>CONCLUDED, <br/>INDIVIDUAL NOT <br/>DISQUALIFIED</td>
            <td style='vertical-align:middle;text-align:center;'>TRAFFICKING,<br/>(H) <br/>AMOUNT <br/>SUBJECT TO <br/>CLAIM</td>
            <td style='vertical-align:middle;text-align:center;'>COMBINED,<br/>REFERRED <br/>INDIVIDUALS <br/>AWAITING <br/>SCHEDULING,<br/>(I) 91-180 DAYS</td>
            <td style='vertical-align:middle;text-align:center;'>COMBINED,<br/>REFERRED <br/>INDIVIDUALS <br/>AWAITING <br/>SCHEDULING,<br/>(J) 181+ DAYS</td>
            <td style='vertical-align:middle;text-align:center;'>COMBINED,<br/>(K) DECISION <br/>NOTICES <br/>OVERDUE</td>
          </tr>
          <tr style='height:24pt'>
            <td style='vertical-align:middle;'>
              9. INDIVIDUALS/$/NOTICES
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=9]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=10]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder=11]/@Value,'#,##0','number')"/>
            </td>
          </tr>
          <tr style='height:12pt'></tr>
          <tr style='height:75.5pt'>
            <td style='vertical-align:middle;font-size:9pt;'>
              PROSECUTIONS
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,(A) <br/>PROSECUTION <br/>CONCLUDED, <br/>INDIVIDUAL <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,(B) <br/>DCA SIGNED, <br/>INDIVIDUAL <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,(C) <br/>PROSECUTION <br/>CONCLUDED, <br/>INDIVIDUAL NOT <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              ELIGIBILITY <br/>FRAUD,(D) <br/>AMOUNT <br/>SUBJECT TO <br/>CLAIM
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(E)<br/> PROSECUTION <br/>CONCLUDED, <br/>INDIVIDUAL <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(F) <br/>DCA SIGNED, <br/>INDIVIDUAL <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(G) <br/>PROSECUTION <br/>CONCLUDED, <br/>INDIVIDUAL NOT <br/>DISQUALIFIED
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              TRAFFICKING,<br/>(H) <br/>AMOUNT <br/>SUBJECT TO <br/>CLAIM
            </td>
            <td style='vertical-align:middle;text-align:center;'>
              COMBINED, (I)<br/>AVERAGE # OF <br/>DAYS PER<br/>CONCLUDED <br/>PROSECUTION
            </td>
          </tr>
          <tr style='height:24pt'>
            <td style='vertical-align:middle;'>
              10. INDIVIDUALS/$/DAYS
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
            </td>
            <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder=9]/@Value,'#,##0','number')"/>
            </td>
            
          </tr>
          <tr style='height:12pt'></tr>
          <tr style='height:25.25pt'>
            <td>
              DATE <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SignDate"/>
              </span>
            </td>
            <td colspan="4">
              SIGNATURE <span style='font-weight:bold;'></span>
            </td>
            <td colspan="4">
              TITLE <span style='font-weight:bold;'></span>
            </td>
          </tr>
          <tr style='height:25.25pt'>
            <td colspan="1" style='border-bottom:2pt solid;'>
              STAMP/CERTIFY DATE <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/StampDate"/>
              </span>
            </td>
            <td colspan="4" style='border-bottom:2pt solid;'>
              LAST UPDATED BY <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
              </span>
            </td>
            <td colspan="4" style='border-bottom:2pt solid;'>
              LAST UPDATED ON <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
              </span>
            </td>
          </tr>
          <tr style='height:12.0pt'>
            <td colspan="5" style='padding:1pt;border:none'>Form FNS-366B (Quarterly) (11-15) Previous Editions Obsolete</td>
            <td colspan="4" style='padding:1pt;border:none;text-align:right'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
            </td>
          </tr>
          <tr style='height:11.0pt'>
            <td colspan="6" style='padding:1pt;border:none'>NDB Electronic Version</td>
            <td colspan="3" style='padding:1pt;border:none;text-align:right'>Page 1 of 1</td>
          </tr>
        </table>
      </body>
    </html>

  </xsl:template>
</xsl:stylesheet>
