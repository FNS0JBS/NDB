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

  <xsl:variable name="totalNBSPLength">20</xsl:variable>
  <xsl:variable name="totalCampaign">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@RowOrder='1'])" />
  </xsl:variable>

  <xsl:template name="header">
    <tr style='mso-height-source:userset;'>
      <td colspan="17" style='font-family:TimesNewRoman;font-size:11pt;vertical-align:justify;border-top:none;border-left:none;border-right:none;border-bottom:none;'>
        <div align="right">
        </div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="17" style='font-family:TimesNewRoman;font-size:11pt;vertical-align:justify;border-top:none;border-left:none;border-right:none;border-bottom:none;'>
        <div align="right">
        </div>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="footer">
    <tr style='mso-height-source:userset;height:36.0pt;'>
      <td colspan="17" style='font-family:TimesNewRoman;font-size:12pt;vertical-align:bottom;border-top:none;border-left:none;border-right:none;border-bottom:none;'>
        <div align="left">FNS-759 (12-08) Previous Editions Obsolete. Electronic Form Designed in Word 2003</div>
      </td>
    </tr>
  </xsl:template>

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
	{mso-header-data:"&amp;R &amp;\0022 Times New Roman\,Regular\0022 &amp;10  \000A &amp;\0022 Arial\,Regular \0022 &amp;8 ";				
	mso-footer-data:"&amp;L &amp;\0022 Times New Roman\,Regular\0022 &amp;10 FNS-759 (12-08) Previous Editions Obsolete. \000A &amp;\0022 &amp;L &amp;\0022 &amp;10 NDB Electronic Version\000A &amp;\0022 Times New Roman\,Regular\0022 &amp;R &amp; &amp;P of &amp;N";
	margin:.75in .25in .75in .25in;
	mso-horizontal-page-align:center;
	mso-header-margin:.25in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:512pt}
tr
	{mso-height-source:userset;
	height:14.2pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:11pt;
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
      &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>20&lt;/x:Row>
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
          &lt;x:Scale>85&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
   &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      
      &lt;x:RowBreak>
       &lt;x:Row>19&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>41&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>61&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>88&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>113&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>134&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>157&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>181&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>198&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>223&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>238&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>266&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>297&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>324&lt;/x:Row>
      &lt;/x:RowBreak>
      <!--&lt;x:RowBreak>
       &lt;x:Row>325&lt;/x:Row>
      &lt;/x:RowBreak>-->
      &lt;x:RowBreak>
       &lt;x:Row>356&lt;/x:Row>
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
          <col style="mso-width-source:userset;width:16pt"/>
          <col style="mso-width-source:userset;width:16pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:26pt"/>
          <col style="mso-width-source:userset;width:38pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>
          <col style="mso-width-source:userset;width:32pt"/>

          <tr style='mso-height-source:userset;height:117.0pt;font-weight:bold;'>
            <td colspan="17" style='color:#999999;font-family:TimesNewRoman;vertical-align:middle;font-size:16pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <div align="center">
                Supplemental Nutrition Assistance Program Education (SNAP-Ed)<br/>EARS Reporting Form
              </div>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:79.5pt;'>
            <td colspan="17" style='font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              OMB BURDEN STATEMENT:  According to the Paperwork Reduction Act of 1995, an agency may not conduct or
              sponsor, and a person is not required to respond to a collection of information unless it displays a
              valid OMB control number.  The valid OMB control number for this information collection is 0584-0542.
              The time to complete this information collection is estimated to average 54 hours per response,
              including the time for reviewing instructions, searching existing data sources, gathering and
              maintaining the data needed, and completing and reviewing the collection of information.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:36.5pt;font-weight:bold;'>
            <td colspan="3" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              State:
            </td>
            <td colspan="6" style='vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;font-weight:bold;'>
              <u>
                &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
              </u>
            </td>
            <td colspan="4" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Federal Fiscal Year:
            </td>
            <td colspan="4" style='vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;font-weight:bold;'>
              <u>
                &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
              </u>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:39.5pt;font-weight:bold;'>
            <td colspan="8" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Number of Implementing Agencies*:
            </td>
            <td colspan="9" style='text-align:left;vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;font-weight:bold;'>
              <xsl:if test="/Submissions/Submission/SubmissionId &gt;0">
                <u>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;1&#160;&#160;&#160;&#160;&#160;&#160;&#160;</u>
              </xsl:if>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24.75pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Name of Each Implementing Agency*
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="17" style='font-weight:bold;font-size:10pt;text-align:left;'>
              &#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="17" style='font-weight:bold;font-size:10pt;text-align:left;'>
              &#160;&#160;
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="17" style='font-weight:bold;font-size:10pt;text-align:left;'>
              &#160;&#160;
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="17" style='font-weight:bold;font-size:10pt;text-align:left;'>
              &#160;&#160;
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="17" style='font-weight:bold;font-size:10pt;text-align:left;'>
              &#160;&#160;
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:54.75pt;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              * An implementing agency is defined as an organization that has a contract/formal agreement with
              the State Supplemental Nutrition Assistance Program (SNAP) to develop and deliver nutrition education activities in the
              state.  Attach additional pages if necessary.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:40.5pt;font-weight:bold;'>
            <td colspan="17" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>DIRECT EDUCATION:</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:90.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Items #1-6 ask for information about participants and activities associated with direct SNAP Education (SNAP-Ed).
              <b>
                <u>Direct Education</u>
              </b> is defined as interventions where a participant is actively
              engaged in the learning process with an educator and/or interactive media.  Direct education provides
              an opportunity to obtain information about individual participants.  For an activity to qualify as
              direct education, information on the number of individuals, SNAP participation status,
              age, gender, and race/ethnicity must be collected.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 1:</u>
              </i>
              <i>
                An implementing agency conducts a series of nutrition sessions designed
                to increase fruit and vegetable intake. The educators collect enrollment data including name, age,
                race, ethnic group, SNAP participation and gender.
              </i>
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 2:</u>
              </i>
              <i>
                The implementing agency provides nutrition education via kiosks at
                several locations. Participant using the kiosks provides identifying information including their
                SNAP status, ethnicity, age and gender by entering this data or by using codes that can
                be linked to this information by the implementing agency.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Situations that would not count as "direct education" include cases where an individual obtains
              nutrition education or materials or listens to a session but no demographic information is captured
              about the individual.  This would count as indirect education.
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:20.25pt;font-weight:bold;'>
            <td colspan="17"  style='font-size:16pt;text-align:center;vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              SBU
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:5.0pt;'></tr>
          <tr style='mso-height-source:userset;height:24.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Direct Education: SNAP-Ed Participants and Contacts
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              1a. Direct Education: SNAP-Ed PARTICIPANTS by Age and SNAP Status
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:75.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Reporting an unduplicated count of direct education participants means providing the number of
              different individuals who receive any SNAP-Ed direct education.  Each individual counts as one
              participant, regardless of the number of times he or she has participated in direct education
              activities.   You are encouraged to provide actual unduplicated counts but if you are unable, you
              should estimate the number of individuals served.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:45.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='font-family:Arial;font-size:11pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Question 1a, indicate below if you are providing actual unduplicated counts or an estimate of
              SNAP-Ed direct education participants.

            </td>
          </tr>

          <xsl:variable name="test1a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='151']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test1a=1">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test1a=2">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              C
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              D
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;border-left:2.0pt;background:silver;mso-pattern:auto none;'>
              E
            </td>

          </tr>
          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Less than 5 Years
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;height:42.6pt;'>
              5-17 Years<br/><br/>
              Grades K-12
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              18-59 Years
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              60 Years or More
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;border-left:2.0pt;'>
              All Ages Combined
            </td>

          </tr>
          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Number of SNAP Recipients in SNAP-Ed
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='161']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='161']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='161']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='161']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='161']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              2
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Number of All Other Participants in SNAP-Ed
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='162']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='162']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='162']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='162']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='162']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              3
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Total Number of SNAP-Ed Participants
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='163']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='163']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='163']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='163']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='163']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>


          <tr style='mso-height-source:userset;height:26.25pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              If you reported an estimate in Question 1a, please describe in 100 words or less the methods used
              to estimate the number of participants.
            </td>
          </tr>

          <!--<tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>-->

          <tr style='mso-height-source:userset;height:105.0pt;'>
            <td colspan="17" style=''>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='171']/Column[@ColumnOrder='1']/@TextValue"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:27pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              1b. Direct Education:  SNAP-Ed CONTACTS by Age and SNAP Status

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:43.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              A "SNAP-Ed contact" is defined as an interaction in which a SNAP-Ed participant participates in a direct
              education activity.  Each SNAP-Ed participant may have one or more SNAP-Ed contacts.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42.75pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='font-family:Arial;font-size:11pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Question 1b, indicate below if you are providing actual
              counts or an estimate of SNAP-Ed direct education contacts.

            </td>
          </tr>

          <xsl:variable name="test1b" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='191']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test1b=1">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test1b=2">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              C
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              D
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;border-left:2.0pt;background:silver;mso-pattern:auto none;'>
              E
            </td>

          </tr>
          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Less than 5 Years
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;height:42.6pt;'>
              5-17 Years<br/><br/>
              Grades K-12
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              18-59 Years
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              60 Years or More
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;border-left:2.0pt;'>
              All Ages Combined
            </td>

          </tr>
          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Contacts with SNAP Recipients in SNAP-Ed
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              2
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Contacts with All Other Persons in SNAP-Ed
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1102']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1102']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1102']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1102']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1102']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              3
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Total Contacts of SNAP-Ed Participants
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1103']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1103']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1103']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1103']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;border-left:2.0pt;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1103']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              If you reported an estimate in Question 1b, please describe in 100 words or less the methods used
              to estimate the number of contacts.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:105.0pt;'>
            <td colspan="17" style=''>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1111']/Column[@ColumnOrder='1']/@TextValue"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 1a and 1b

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:40.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol;'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Row 1: Enter <b>
                the total number of participants (1a) and
                contacts (1b) who are SNAP recipients
              </b> by each age range and for all ages combined (Row 1; Columns A-E).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol;'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Row 2: Enter the <b>
                total participants (1a) and contacts (1b)
                for all other (non- SNAP) persons
              </b> by each age range and for all ages combined
              (Row 2; Columns A-E).  This includes persons who are eligible non-participants with respect to the
              SNAP combined with persons who are not eligible for the SNAP.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:45.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol;'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Row 3:  Enter the <b>
                total participants (1a) and contacts (1b)
                for SNAP-Ed by age category
              </b> (Row 3; Columns A-E).  Each number in Row 3 should equal the sum of Rows 1
              and 2 in that column.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Special Circumstances
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○&#160;&#160;&#160;&#160;If necessary, determine SNAP status among children (columns A and B) who receive SNAP-Ed services
              in school and child care settings by multiplying the number of children participating in SNAP-Ed at each
              school or child care facility by the percent of students enrolled in the <b>FREE</b> school lunch program.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:70.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example:</u>
                An elementary school program has 100 children participating in</i> SNAP-Ed <i>and the
                school's free lunch participation rate is 60%. In the "5-17 Years (grade K-12)" column, report 60
                students under "Number of SNAP Participants in </i>SNAP-Ed<i>" and 40 students under "Number of All Other
                Participants in</i> SNAP-Ed<i>" for a total of 100 students.</i>              
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○&#160;&#160;&#160;&#160;Teen-age SNAP-Ed participants should be counted by their age for Question 1 even if
              they are parents.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:40.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example:</u>
              </i>
              <i>
                If the teen parent is 16 years old, they should be counted under Column B, 5-17
                Years (Grades K-12).  If the teen is 19 years old, they should be counted under Column C 18-59 Years.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:34.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              2a. Direct Education:  SNAP-Ed PARTICIPANTS by Gender

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:44.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='font-family:Arial;font-size:11pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Question 2a, indicate below if you are providing an
              unduplicated count or an estimate of SNAP-Ed direct education participants.

            </td>
          </tr>

          <xsl:variable name="test2a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1131']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test2a=1">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test2a=2">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;height:13.5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Female
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Male
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;'>
              Number of SNAP-Ed Participants
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1141']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1141']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:21.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              If you reported an estimate in Question 2a, please describe in 25 words or less the methods used to estimate
              the number of participants.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:80.0pt;'>
            <td colspan="17" style=''>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1151']/Column[@ColumnOrder='1']/@TextValue"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:29.25pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              2b. Direct Education: SNAP-Ed CONTACTS by Gender

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='font-family:Arial;font-size:11pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Question 2b, indicate below if you are providing actual counts
              or an estimate of SNAP-Ed direct education contacts.

            </td>
          </tr>

          <xsl:variable name="test2b" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1171']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test2b=1">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test2b=2">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Contacts
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Contacts
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Female
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Male
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;'>
              Number of SNAP-Ed Contacts
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1181']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1181']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              If you reported an estimate in Question 2b, please describe in 25 words or less the methods used to estimate
              the number of contacts.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:80.0pt;'>
            <td colspan="17" style=''>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1191']/Column[@ColumnOrder='1']/@TextValue"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:19.5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:34.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 2a and b

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Enter the DIRECT EDUCATION participants (2a) and contacts (2b) by gender in Row 1; Columns A and B of Table
              2a and 2b.   The total of A and B in Table 2a should equal the total number of SNAP-Ed participants in Question
              1a, Row 3, Column E.  The total of A and B in Table 2b should equal the total number of SNAP-Ed contacts in
              Question 1b, Row 3, Column E.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:46.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;vertical-align:middle;'>
              3.  Direct Education:   Race and Ethnicity
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:39.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:symbol;'>·</span>
            </td>
            <td colspan="16" style='font-family:Arial;font-size:11pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Question 3, indicate below if you are providing actual
              unduplicated counts or an estimate of SNAP-Ed direct education participants.

            </td>
          </tr>

          <xsl:variable name="test3" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1211']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test3=1">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test3=2">
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Actual Counts of Participants (unduplicated)
                </td>
              </tr>
              <tr style='mso-height-source:userset;height:20.0pt;'>
                <td colspan="3" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span>
                </td>
                <td colspan="14" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Estimated Counts of Participants
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              C
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42.6pt;'>
            <td colspan="3" style='font-size:10pt;'>
            </td>
            <td colspan="4" style='font-size:10pt;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;vertical-align:middle'>
              Number of Hispanic or Latino SNAP-Ed Participants by Race
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;vertical-align:middle'>
              Number of Non-Hispanic/Latino SNAP-Ed Participants by Race
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;vertical-align:middle'>
              Total by Race
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td rowspan="5" colspan="3" style='font-weight:bold;font-size:10pt;'>
              Individuals Reporting <u>ONLY ONE</u> RACE
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              1. American Indian or Alaska Native
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1231']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1231']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1231']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:16.5pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              2. Asian
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1232']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1232']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1232']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              3. Black or African American
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1233']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1233']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1233']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              4. Native Hawaiian or Other Pacific Islander
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1234']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1234']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1234']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18.0pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              5. White
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1235']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1235']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1235']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td rowspan="5" colspan="3" style='font-weight:bold;font-size:10pt;'>
              Individuals Reporting <u>MULTIPLE RACES</u>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              6. American Indian or Alaska Native and White
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1241']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1241']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1241']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17.5pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              7. Asian and White
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1242']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1242']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1242']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              8. Black or African American and White
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1243']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1243']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1243']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42.6pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              9. American Indian or Alaska Native and Black or African American
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1244']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1244']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1244']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              10. All Others Reporting More than One Race
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1245']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1245']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1245']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;'>
              11.  TOTAL by ethnicity
            </td>
            <td colspan="4" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1251']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1251']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1251']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17.25pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 3

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:25.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For purposes of this form, "Hispanic or Latino" is an ethnic
              group, not a race.

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:95.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column A: Report the number of Hispanic or Latino SNAP-Ed participants for each racial category listed in
              Rows1-11. Specifically, in Rows 1-5, report the number of SNAP-Ed participants who are of Hispanic or Latino
              ethnicity and report only one race.  In Rows 6-10, report the number of SNAP-Ed participants who are of
              Hispanic or Latino ethnicity and report two or more races.  Use Row 10 for all SNAP-Ed participants who are of
              Hispanic or Latino ethnicity and describe themselves with a racial combination not included in Rows 6-9.
              For Row 11, enter the sum of Rows 1-10 under Column A.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:102.75pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column B:  Report the number of SNAP-Ed participants who are
              not of Hispanic or Latino ethnicity for each racial category listed in Rows 1-10.  Specifically, in Rows 1-5,
              report the number of SNAP-Ed participants who are not of Hispanic or Latino ethnicity and report only one race.
              In Rows 6-10, report the number of SNAP-Ed participants who are not of Hispanic or Latino ethnicity and report two
              or more races.  Use Row 10 for all SNAP-Ed participants who are not Hispanic or Latino ethnicity and describe
              themselves with a racial combination not included in Rows 6-9.  In Row 11, enter the sum of Rows 1-10 under
              Column B.
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:42.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column C: Add the number of SNAP-Ed participants reported in
              Column A and Column B for each row.  For Column C, Row 11, add the numbers reported in Column C.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 1:</u>
              </i>
              <i>
                A SNAP-Ed participant who reports they are Hispanic and Black is counted in Column A,
                Row 3.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:47.25pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 2:</u>
              </i>
              <i>
                A SNAP-Ed participant who reports being White, Asian, and Black but not Hispanic is
                counted in Column B, Row 10.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              4.  Direct Education: Number of SNAP-Ed Delivery Sites by Type of Setting
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:56.8pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Type of Setting
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Number of Different Sites/ Locations
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Type of Setting
            </td>
            <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Number of Different Sites/ Locations
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Adult Education &amp; Job Training Sites
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1271']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Libraries
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12713']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Adult Rehabilitation Centers
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1272']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Churches
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12714']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Worksites
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1273']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Public/Community Health Centers
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12715']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Community Centers
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1274']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Public Schools
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12716']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Elderly Service Centers
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1275']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Head Start Programs
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12717']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Emergency Food Assistance Sites
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1276']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <!--<td colspan="6" style='font-weight:bold;font-size:10pt;'>
    Other Youth Education Sites (includes Parks and Recreation)
    </td>-->
            <td colspan="6" >
              <span style='font-weight:bold;font-size:10pt;'>Other Youth Education Sites </span>
              <span style='font-size:10pt;'> (includes Parks and Recreation)</span>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12718']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Extension Offices
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1277']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Shelters
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12719']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Farmers Markets
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1278']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              WIC Programs
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12720']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              SNAP Offices
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1279']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Other (please specify):
              <span style='color:blue;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12721']/Column[@ColumnOrder='2']/@TextValue"/>
              </span>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12721']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Food Stores
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12710']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Other (please specify):
              <span style='color:blue;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12722']/Column[@ColumnOrder='2']/@TextValue"/>
              </span>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12722']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Public Housing
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12711']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Other (please specify):
              <span style='color:blue;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12723']/Column[@ColumnOrder='2']/@TextValue"/>
              </span>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12723']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Individual Homes
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12712']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="6" style='font-weight:bold;font-size:10pt;'>
              Other (please specify):
              <span style='color:blue;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12724']/Column[@ColumnOrder='2']/@TextValue"/>
              </span>
            </td>
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12724']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:31.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 4
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For each type of DIRECT EDUCATION setting used, enter the number of different sites/locations used within the
              State.  Record each site only ONCE on this form.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:36.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 1:</u>
              </i>
              <i>
                SNAP-Ed is provided to residents of a shelter that is located in a local church.
                Record this site under "Church".
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:54.75pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 2:</u>
			  </i>
				<i>
                SNAP-Ed is provided to participants in Head Start which is operating in the local
                elementary school which also has SNAP-Ed activities with the elementary school students.  Record this site only
                once under "Public School".
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:41.25pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              If you provide interactive multimedia education, please
              report locations where kiosks/computers are available.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:61.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 3:</u>
			  </i>
				<i>
                SNAP-Ed is provided through interactive multimedia via kiosks in 15 food stores and 10
                worksites that have no other SNAP-Ed activities.  These kiosks should be added to the numbers of sites reported
                under the food stores and worksite categories in Question 4.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:31.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              5. Direct Education Programming Format
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="7" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              C
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42.6pt;'>
            <td  style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Format
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Number delivered
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Time range per session (in minutes)
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              % delivered by interactive multimedia
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Single session
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1421']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <xsl:variable name="min1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1421']/Column[@ColumnOrder='2']/@Value"/>
            <xsl:variable name="max1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1421']/Column[@ColumnOrder='3']/@Value"/>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number($min1*10,'#,##0','number')"/>&#160;-&#160;<xsl:value-of select="format-number($max1*10,'#,##0','number')"/>&#160;minutes
              </xsl:if>
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1421']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>&#160;%
              </xsl:if>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              2
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Series – 2 to 4 sessions
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1422']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <xsl:variable name="min1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1422']/Column[@ColumnOrder='2']/@Value"/>
            <xsl:variable name="max1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1422']/Column[@ColumnOrder='3']/@Value"/>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number($min1*10,'#,##0','number')"/>&#160;-&#160;<xsl:value-of select="format-number($max1*10,'#,##0','number')"/>&#160;minutes
              </xsl:if>
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1422']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>&#160;%
              </xsl:if>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              3
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Series – 5 to 9 sessions
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1423']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <xsl:variable name="min1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1423']/Column[@ColumnOrder='2']/@Value"/>
            <xsl:variable name="max1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1423']/Column[@ColumnOrder='3']/@Value"/>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number($min1*10,'#,##0','number')"/>&#160;-&#160;<xsl:value-of select="format-number($max1*10,'#,##0','number')"/>&#160;minutes
              </xsl:if>
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1423']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>&#160;%
              </xsl:if>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td  style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              4
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;'>
              Series – 10 or more sessions
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1424']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <xsl:variable name="min1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1424']/Column[@ColumnOrder='2']/@Value"/>
            <xsl:variable name="max1" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1424']/Column[@ColumnOrder='3']/@Value"/>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number($min1*10,'#,##0','number')"/>&#160;-&#160;<xsl:value-of select="format-number($max1*10,'#,##0','number')"/>&#160;minutes
              </xsl:if>
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:if test="$min1 &gt; 0 and $max1 &gt; 0">
                <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1424']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>&#160;%
              </xsl:if>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24.75pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 5
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:34.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Rows 1-4, Column A, enter the number of single sessions, the number of 2-4 session series, the number of 5-9 session series, and the number of series with
              10 or more sessions delivered.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:25.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Rows 1-4, Column B, enter the time range per session
              in minutes.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:49.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Rows 1-4, Column C, enter the percent of Column A
              delivered by interactive multimedia lessons/modules.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:43.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 1:</u>
              </i>
              <i>
                A state reports that 40 single sessions were delivered ranging in time from 45-60
                minutes and that 10% were delivered by interactive multimedia.  Row 1 of the form would show:
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="7" style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              A
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              B
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              C
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42.6pt;'>
            <td  style='font-size:10pt;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="7" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Format
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Number delivered
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Time range per session (in minutes)
            </td>
            <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
              % delivered by interactive multimedia
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14.2pt;'>
            <td  style='font-size:10pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>
              1
            </td>
            <td colspan="7" style='font-size:10pt;'>
              Single session
            </td>
            <td colspan="3" style='font-size:10pt;text-align:center;'>
              40
            </td>
            <td colspan="3" style='font-size:10pt;text-align:center;'>
              45-60 minutes
            </td>
            <td colspan="3" style='font-size:10pt;text-align:center;'>
              10&#160;%
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:34.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              6. Primary Content of Direct Education
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <xsl:variable name="code6" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1451']/Column[@ColumnOrder='1']/@TextValue"/>
          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="5" style='font-size:10pt;'>
              CODE:&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;color:blue;'>
                <xsl:value-of select="substring($code6,1,1)"/>
              </span>
            </td>
            <td colspan="4" style='font-size:10pt;'>
              CODE:&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;color:blue;'>
                <xsl:value-of select="substring($code6,3,1)"/>
              </span>
            </td>
            <td colspan="4" style='font-size:10pt;'>
              CODE:&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;color:blue;'>
                <xsl:value-of select="substring($code6,5,1)"/>
              </span>
            </td>
            <td colspan="4" style='font-size:10pt;'>
              CODE:&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;color:blue;'>
                <xsl:value-of select="substring($code6,7,1)"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:38.25pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              INSTRUCTIONS for Question 6
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Identify <u>up to</u> four educational topic areas of emphasis from the
              list below.  These four topic areas should reflect those areas given most emphasis (e.g. taught most frequently)
              in your State.  Record only one code per box.  <b>DO NOT REPORT SNAP OUTREACH IN THIS TABLE.</b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              A.   FAT FREE &amp; LOW FAT MILK OR EQUIV (&amp; ALTERNATE CALCIUM SOURCES)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              B.  FATS AND OILS
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              C.  FIBER-RICH FOODS
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              D.  FOOD SHOPPING/PREPARATION
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              E.  FRUITS &amp; VEGETABLES
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              F. LEAN MEAT AND BEANS
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              G. LIMIT ADDED SUGARS OR CALORIC SWEETENERS
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              H. MYPLATE – HEALTHY EATING PLAN
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              I. PHYSICAL ACTIVITY
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              J. PROMOTE HEALTHY WEIGHT
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              K. SODIUM &amp; POTASSIUM
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              L. WHOLE GRAINS
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              M. FOOD SAFETY
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <xsl:variable name="specifiedValue6" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1452']/Column[@ColumnOrder='1']/@TextValue"/>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              N. OTHER (specify):&#160;&#160;
              <span style='font-weight:bold;font-size:12pt;text-decoration:underline;color:blue;'>
                <xsl:value-of select="$specifiedValue6"/>
                <xsl:if test="string-length($specifiedValue6) &lt; $totalNBSPLength">
                  <xsl:call-template name="nbsp">
                    <xsl:with-param name="totalLength" select="$totalNBSPLength - string-length($specifiedValue6)"/>
                  </xsl:call-template>
                </xsl:if>
              </span>
              (possible for electronic form)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <xsl:variable name="specifiedValue6" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1453']/Column[@ColumnOrder='1']/@TextValue"/>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              O. OTHER (specify):&#160;&#160;
              <span style='font-weight:bold;font-size:12pt;text-decoration:underline;color:blue;'>
                <xsl:value-of select="$specifiedValue6"/>
                <xsl:if test="string-length($specifiedValue6) &lt; $totalNBSPLength">
                  <xsl:call-template name="nbsp">
                    <xsl:with-param name="totalLength" select="$totalNBSPLength - string-length($specifiedValue6)"/>
                  </xsl:call-template>
                </xsl:if>

              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <xsl:variable name="specifiedValue6" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1454']/Column[@ColumnOrder='1']/@TextValue"/>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              P. OTHER (specify):&#160;&#160;
              <span style='font-weight:bold;font-size:12pt;text-decoration:underline;color:blue;'>
                <xsl:value-of select="$specifiedValue6"/>
                <xsl:if test="string-length($specifiedValue6) &lt; $totalNBSPLength">
                  <xsl:call-template name="nbsp">
                    <xsl:with-param name="totalLength" select="$totalNBSPLength - string-length($specifiedValue6)"/>
                  </xsl:call-template>
                </xsl:if>

              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <xsl:variable name="specifiedValue6" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1455']/Column[@ColumnOrder='1']/@TextValue"/>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Q. OTHER (specify):&#160;&#160;
              <span style='font-weight:bold;font-size:12pt;text-decoration:underline;color:blue;'>
                <xsl:value-of select="$specifiedValue6"/>
                <xsl:if test="string-length($specifiedValue6) &lt; $totalNBSPLength">
                  <xsl:call-template name="nbsp">
                    <xsl:with-param name="totalLength" select="$totalNBSPLength - string-length($specifiedValue6)"/>
                  </xsl:call-template>
                </xsl:if>

              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:61.5pt;font-weight:bold;'>
            <td colspan="17" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>SOCIAL MARKETING INITIATIVES:</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:76.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Item #7 asks for information about SNAP-Ed social marketing initiatives.  <b>
                <u>Social Marketing</u>
              </b> is defined as a
              consumer-focused, research-based process to plan, implement and evaluate interventions that are designed to
              influence the voluntary behavior of a large number of people in the target audience (adapted from Alan
              Andreasen 1995 and Social Marketing Division of Society for Nutrition Education).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:44.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For an activity to qualify as a social marketing campaign, the initiative being reported must have included
              all of the following steps:
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Identified a specific segment of the SNAP/low
              income population to target.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Identified the specific nutrition needs of the
              target audience, associated target behavior(s), and the target audience’s reasons for and against
              changing behavior.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:44.5pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Interacted with the target audience to see if the
              message, materials, and delivery channel are understood and meaningful (would lead to behavior change).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:83.50pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              States that conduct social marketing campaigns that include both direct and indirect education activities
              may elect to report these under these categories.  However, if direct and indirect education activities
              are reported in the “direct education” section or the “indirect education” section, they should not be
              reported in the social marketing section because that would result in a duplicate count.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17.25pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              7. Description of ALL Social Marketing Campaigns
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Attach an additional form to record data, if there are more than five campaigns.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>
          <xsl:call-template name="campaignHeaderAG"/>

          <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder &lt; 6]">
            <xsl:sort select="@SortOrder + 10000"/>
            <xsl:call-template name="printCampaignAG">
              <xsl:with-param name="mySortOrder" select="@SortOrder"/>
            </xsl:call-template>
          </xsl:for-each>

          <xsl:if test="$totalCampaign &lt; 5">
            <xsl:call-template name="emptyCampaignAG">
              <xsl:with-param name="totalEmptyLength" select="5-$totalCampaign"/>
            </xsl:call-template>
          </xsl:if>




          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:61.5pt;font-weight:bold;'>
            <td colspan="17" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 7
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For each social marketing campaign being planned, under development or operating:
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column A: Enter the name of all FNS approved
              social marketing campaigns.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:31.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column B: Enter the current campaign year for
              this annual reporting cycle. Be sure to include planning and development phases.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;'>
            <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>Example:</i>
              <i>If this is the third year of a five year campaign, record 3 in Column B.</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:29.25pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column C: Enter <b>one or more</b> of the following codes
              that describe major phases of campaign activities:
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              P=Planning (includes market and formative research)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              D=Developing (includes campaign/materials design and consumer testing)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              I=Implementing
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.75'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              E=Tracking and Evaluation
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50.25pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column D: Enter <b>all</b> of the appropriate codes describing
              the <u>priority population</u> (target audience) that this campaign reached during this fiscal year:
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>

            <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○ Ethnicity:
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              F=Hispanic or Latino
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              G=Not-Hispanic or Latino
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>

            <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○ Race:
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              A=American Indian or Native Alaska
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              B=Asian
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              C=Black or African American
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              D=Native Hawaiian or Other Pacific Islander
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:31.5pt;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              E=White
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>

            <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○ Gender:
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              H=Female
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:33.75pt;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              I=Male
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>

            <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○ Age:
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              J=All ages
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              K=Less than 5 years of age
            </td>
          </tr>
          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              L=5 to 17 years of age
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              M=18 to 59 years of age
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
            </td>
            <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              N=60 years of age or older
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:48.0pt;'>
            <td colspan="17" style='text-align:left;vertical-align:middle;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For Columns E, F and G, enter the number of people reached, as estimated from demographic or marketing data or other sources.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column E: Enter the <u>estimated number of SNAP recipients</u> reached this reporting year through this campaign
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column F: Enter the <u>
                estimated number of low-income
                persons
              </u> (EXCLUDING SNAP recipients) reached through this campaign this reporting year.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:48.75pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column G: Enter the <u>
                total estimated number of
                people
              </u> (low-income, SNAP recipients AND all others) reached this reporting year.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:72.75pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 1:</u>
              </i>
              <i>
                The radio station that broadcasts social marketing nutrition messages has
                provided demographic statistics to the implementing partner showing the income range of their listening
                audience.  The data show that roughly 20% of the audience or 400 people would not qualify for SNAP benefits.
                The estimated count of 400 people should be counted under column G in Item 7 of the form.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:116.25pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example 2:</u>
              </i>
              <i>
                Nutrition education is conducted at a local grocery store in a low-income
                neighborhood and 200 people attend.  Census track data is examined and shows that 55% of the population
                served by the store has income below 130% of the poverty level and 30% has income  between 130% and 185%
                of the poverty level with the remaining 15% having income over 185% of the poverty level.  In Column E,
                110 (55% of 200 participants) should be included, 60 should be included in Column F (30% of 200) and 200
                should be reported in Column G.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              7. Continued-Description of ALL Social Marketing Campaigns
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <xsl:call-template name='campaignHeaderHL'/>

          <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder &lt; 6]">
            <xsl:sort select="@SortOrder + 10000"/>
            <xsl:call-template name="printCampaignHL">
              <xsl:with-param name="mySortOrder" select="@SortOrder"/>
            </xsl:call-template>
          </xsl:for-each>

          <xsl:if test="$totalCampaign &lt; 5">
            <xsl:call-template name="emptyCampaignHL">
              <xsl:with-param name="totalEmptyLength" select="5-$totalCampaign"/>
            </xsl:call-template>
          </xsl:if>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:36.0pt;font-weight:bold;'>
            <td colspan="17" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 7
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column H: Enter <b>one or more codes</b> describing each
              campaign’s <u>level(s) of intervention</u>:
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              A=Individual
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              B=Interpersonal (groups)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              C=Institution/Organization
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              D=Community
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              E=All Levels
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:29.25pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              F=Other – please specify
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column I: Enter <b>up to three codes</b> for each
              campaign’s <u>priority education topics/messages</u>.  Use the codes listed in the Instructions for Item # 6.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.25pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column J: Enter <b>all of the codes</b> corresponding to
              <u>the intervention channels</u> used in each campaign:
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              A=Nutrition Education Radio Public Service Announcement (PSA)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              B=Nutrition Education TV Public Service Announcement (PSA)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              C=Nutrition Education articles
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              D=Billboards, bus wraps, or other signage
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              E=Participation in community events/fairs
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              F=Sponsor community events/fairs
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              G=Fact sheets/pamphlets/newsletters
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              H=Posters
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              I=Calendars
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              J=Promotional materials w/ nutrition messages (pens, pencils, wallet reference
              cards, magnets, cups, etc)
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              K=Website
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              L=Electronic (email) materials/info distribution
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              M=Videos/CD-Rom
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              N=Retail/point-of-purchase activities
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.75pt;'>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>
            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              O=Other – please specify
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:35.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column K: Enter the <b>
                total expenditure (include all
                State and Federal SNAP-Ed and any other sources of funds)
              </b> for the campaign this reporting year.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:16.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Column L: Enter the <b>Federal SNAP-Ed expenditures</b> for
              the campaign this reporting year.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:53.25pt;font-weight:bold;'>
            <td colspan="17" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>INDIRECT EDUCATION:</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:80.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Item #8 asks for information about SNAP indirect education.  <b>
                <u>Indirect Education</u>
              </b> is defined as the
              distribution of information and resources, including any mass communications, public events and materials
              distribution that DO NOT meet the definitions of Direct Education or Social Marketing Campaigns.  Mass
              communication, public events and material distribution efforts that don’t meet the definition of social
              marketing should be reported here.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              8a. Types of Materials Distributed
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none;'>
            </td>
            <td colspan="8" style='font-size:10pt;text-align:right;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              Check if applicable
            </td>
            <td colspan="2" style='font-size:10pt;border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Fact sheets/ pamphlets/newsletters
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='351']/Column[@ColumnOrder='1']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Posters
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='351']/Column[@ColumnOrder='2']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Calendars
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='352']/Column[@ColumnOrder='1']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-size:10pt;text-align:right;height:28.4pt;'>
              <b>Promotional Materials w/ nutrition messages</b><br/>
              (pens/pencils/wallet reference cards/magnets/cups/etc)
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='352']/Column[@ColumnOrder='2']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Website
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='353']/Column[@ColumnOrder='1']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Electronic (Email) materials/info distribution
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='353']/Column[@ColumnOrder='2']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Videos/CD Rom
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='354']/Column[@ColumnOrder='1']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="3" style='font-size:10pt;border:none'>
            </td>
            <td colspan="8" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Other
            </td>
            <td colspan="4" style='font-weight:bold;text-align:center;vertical-align:bottom;'>
              <xsl:variable name="check8a" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='354']/Column[@ColumnOrder='2']/@Value"/>
              <xsl:if test="$check8a=1">&#160;&#160;&#160;&#160;X&#160;&#160;&#160;&#160;</xsl:if>
            </td>
            <td colspan="2" style='font-size:10pt;border:none'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:21pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 8a
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:31.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Check all methods/materials used for indirect education.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:29.25pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              8b.    Estimated Size of Audiences Reached through Communication and Events
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="9" style='font-size:10pt;text-align:right;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              Estimated No. of target population reached
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
              Source of Data
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Nutrition Education Radio PSAs
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='371']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='371']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Nutrition Education TV PSAs
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='372']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='372']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Nutrition Education Articles
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='373']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='373']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Billboard, Bus or Van Wraps, or Other Signage
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='374']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='374']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-size:10pt;text-align:right;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:center;background:silver;mso-pattern:auto none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Community Events/Fairs -- in which Participated
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='375']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='375']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Community Events/Fairs -- Only Sponsored
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='376']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='376']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="9" style='font-weight:bold;font-size:10pt;text-align:right;'>
              Other
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='377']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='377']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:21.5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:24.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 8b
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:40.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              For each type of communication channel and event enter the estimated number of individuals in the target
              population(s) reached and the code of the source of the data used to tabulate the estimate.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:65.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              1 = commercial market data on audience size<br/>
              2 = survey of target audience<br/>
              3 = visual estimate<br/>
              4 = other
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              9. Expenditures by Sources of Funding  (See Instructions)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
            </td>
            <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
              Expenditures for Reporting Year
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              l. Public Cash Contributions -- State and Local Tax Revenue <b>only</b>
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='441']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>

          </tr>

          <tr style='mso-height-source:userset;height:28.4pt;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              2. Public and Private Cash Contributions  -- <b>other than</b> State and Local Tax Revenue
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='442']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;font-weight:bold;'>
              <b>3. Sum of Lines 1 &amp; 2</b>
            </td>
            <td style='text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='443']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:6.0pt;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:left;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              4. Public In-Kind Contributions (non-cash)
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='444']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              5. Private Cash Contributions to State SNAP Agency only
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='445']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              6. Indian Tribal Organization Contributions
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='446']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;font-weight:bold;'>
              <b>7. Sum of Lines 4, 5 &amp; 6</b>
            </td>
            <td style='text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='447']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:6.0pt;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
            </td>
            <td colspan="4" style='font-size:10pt;text-align:left;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
              8. Federal Reimbursement
            </td>
            <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='448']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:6.0pt;'>
            <td colspan="11" style='font-size:10pt;text-align:left;'>
            </td>

            <td colspan="4" style='font-size:10pt;text-align:left;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="11" style='font-size:10pt;text-align:left;font-weight:bold;'>
              <b>9. TOTAL SNAP-Ed EXPENDITURES:   Sum of Lines 3, 7 &amp; 8</b>
            </td>
            <td style='text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="3" style='text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='449']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:22.5pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:37.5pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 9
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17.5pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              All dollar amounts recorded in item #9 should reflect <u>actual</u> expenditures NOT those initially budgeted.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line1:  Enter the dollar value of expenditures paid
              only with State and local tax revenue designated specifically for SNAP-Ed activities.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:61.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 2:  Enter the dollar value of expenditures paid
              with public and private cash contributions.  These are contributions that are received by state
              implementing agencies or their subcontractors other than State and local tax revenues designated
              specifically for SNAP-Ed activities.  These are not from State and local tax revenues.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 3: Enter the sum of lines 1 and 2 in line 3.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:60.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 4: Enter the dollar value of expenditures paid
              with <u>public</u> in-kind (non-cash) contributions.  These contributions are defined as goods or services
              provided by a state or local agency for which no cash funds are transferred and no out-of-pocket cost
              is incurred by the contributing agency.  Typically, in-kind contributions are the value of goods or
              services provided by volunteers.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:60.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 5: Enter the dollar value of expenditures paid
              with private cash contributions made to the State SNAP Office/Agency. These contributions are funds
              provided by non-governmental groups. They may include cash provided to the State or outlays made
              directly by a non-governmental organization to cover approved SNAP-Ed costs.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 6: If applicable, enter the dollar value of
              expenditures paid with Indian Tribal Organization (ITO) contributions.  Although technically ITO
              contributions are Federal funds, for the purposes of SNAP-Ed reimbursement, they are considered state match.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 7: Enter the sum of lines 4, 5 and 6 in line 7.
              This may be less than 50% of the Total SNAP-Ed Expenditures in line 9 when there is an ITO contribution
              because FNS reimburses allowable activities conducted on Indian reservations at the 75% rate.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:49.5pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 8:  Enter the total amount of the federal
              reimbursement for SNAP-Ed; this is the total amount chargeable to FNS.  It may be greater than 50% of total
              outlays when there is an ITO contribution because FNS reimburses for allowable activities conducted on
              Indian reservations at the 75% rate.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:45.0pt;'>
            <td  style='text-align:left;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <span style='font-family:Symbol'>·</span>
            </td>
            <td colspan="16" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 9:  Enter the sum of lines 3, 7 and 8 to record
              Total (allowable) SNAP-Ed Expenditures.  This total should equal Line 3 in Question 10, Expenditures by
              Category of Spending.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:36.75pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              10. Expenditures by Category of Spending <i>(See Instructions below)</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:27.75pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost breakouts for item #10 may be the actual allocation or estimated.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:2pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="12" style='font-weight:bold;font-size:10pt;text-align:left;'>
              1.  Total Expenditures for SNAP-Ed Program Delivery
            </td>
            <td  style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='471']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="12" style='font-weight:bold;font-size:10pt;text-align:left;'>
              2.  Total Expenditures for Administrative Costs
            </td>
            <td  style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="4" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='472']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;'>
            <td colspan="12" style='font-weight:bold;font-size:10pt;text-align:left;'>
              3.  TOTAL SNAP-Ed Expenditures (State and Federal)
            </td>
            <td  style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
              $
            </td>
            <td colspan="4" style='font-weight:bold;color:blue;text-align:right;vertical-align:bottom;border-left:none;'>
              &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='473']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:21.75pt;'>
            <td colspan="17" style='border:none;'>
            </td>
          </tr>

          <xsl:variable name="test10" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='461']/Column[@ColumnOrder='1']/@Value"/>
          <xsl:choose>
            <xsl:when test="$test10=1">
              <tr style='mso-height-source:userset;height:34.5pt;'>
                <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Data provided in this table are (check one): <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span> actual   or   <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span> estimated based on FTE allocation.
                </td>
              </tr>
            </xsl:when>
            <xsl:when test="$test10=2">
              <tr style='mso-height-source:userset;height:34.5pt;'>
                <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Data provided in this table are (check one): <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span> actual   or <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span> estimated based on FTE allocation.
                </td>
              </tr>
            </xsl:when>
            <xsl:otherwise>
              <tr style='mso-height-source:userset;height:34.5pt;'>
                <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
                  Data provided in this table are (check one): <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span> actual   or <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;</span> estimated based on FTE allocation.
                </td>
              </tr>
            </xsl:otherwise>
          </xsl:choose>

          <tr style='mso-height-source:userset;height:24.0pt;font-weight:bold;'>
            <td colspan="17" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Instructions for Question 10
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:68.25pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Costs reported in this table may be calculated based on: 1) the actual expenditures associated with
              each component described above; or, 2) be estimated based on multiplying the percentage of total FTE
              time spent on nutrition education versus administration to any cost component that is not tracked
              separately as a delivery or administrative expense.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:45.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <i>
                <u>Example:</u>
              </i>
              <i>
                45% of FTEs are for administrative functions.  Apply this to the total
                expenditures and you can estimate your Total Expenditures for Administrative Costs, line 2.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 1: Count all of the following as Nutrition Education Program Delivery Expenditures:
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Dollar value of salaries and benefits associated with staff time spent
              providing approved and allowable SNAP-Ed activities.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of all food demonstration supplies.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of purchasing and/or developing educational materials
              (literature/materials/audiovisuals).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of developing and implementing media campaigns.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Dollar value of the pro-rated costs of space used to deliver SNAP-Ed.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of any SNAP-Ed evaluation efforts.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of traveling to deliver SNAP-Ed services.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of training for nutrition education providers.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Indirect costs (must be proportionate to time spent to delivery of SNAP-Ed)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Other overhead charges (space, HR services, etc).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 2:  Count all of the following as FNS Administrative Expenditures:
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Dollar value of salaries and benefits associated with staff time spent on
              SNAP-Ed administration <u>not</u> on nutrition education. (<i>example: State SNAP/IA/Project staff, support staff</i>).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of training to performing administrative functions like record keeping,
              accounting, etc.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of reporting.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Cost of equipment and office supplies.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Operating Costs.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20.0pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Indirect Costs for those administrative staff not covered above.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.75pt;'>
            <td style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

            </td>
            <td  style='text-align:center;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              ○
            </td>

            <td colspan="15" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Other overhead charges associated with administrative expenses (space,
              HR services, etc).
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30.0pt;'>
            <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              Line 3:  Sum of lines 1 and 2.  This total should equal the total reported in Line 9 of Question 9,
              Expenditure by Sources of Funding.
            </td>
          </tr>

          <xsl:if test="$totalCampaign &gt; 5">
            <tr style='mso-height-source:userset;height:10pt;'>
              <td colspan="17" style='border:none;'>
              </td>
            </tr>

            <xsl:call-template name="campaignHeaderAG"/>
            <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder &gt; 5]">
              <xsl:sort select="@SortOrder + 10000"/>
              <xsl:call-template name="printCampaignAG">
                <xsl:with-param name="mySortOrder" select="@SortOrder"/>
              </xsl:call-template>
            </xsl:for-each>

            <tr style='mso-height-source:userset;height:10pt;'>
              <td colspan="17" style='border:none;'>
              </td>
            </tr>

            <xsl:call-template name="campaignHeaderHL"/>
            <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder &gt; 5]">
              <xsl:sort select="@SortOrder + 10000"/>
              <xsl:call-template name="printCampaignHL">
                <xsl:with-param name="mySortOrder" select="@SortOrder"/>
              </xsl:call-template>
            </xsl:for-each>
          </xsl:if>

        </table>

      </body>
    </html>

  </xsl:template>

  <xsl:template name="nbsp">
    <xsl:param name="totalLength" />
    <xsl:if test="$totalLength &gt; 0">
      &#160;
      <xsl:call-template name="nbsp">
        <xsl:with-param name="totalLength" select="$totalLength - 1"/>
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <xsl:template name="emptyCampaignAG">
    <xsl:param name="totalEmptyLength" />
    <xsl:if test="$totalEmptyLength &gt; 0">
      <tr style='mso-height-source:userset;'>
        <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:left;'>
          <xsl:value-of select="6-$totalEmptyLength"/>

        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="3" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
      </tr>

      <xsl:call-template name="emptyCampaignAG">
        <xsl:with-param name="totalEmptyLength" select="$totalEmptyLength - 1"/>
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <xsl:template name="emptyCampaignHL">
    <xsl:param name="totalEmptyLength" />
    <xsl:if test="$totalEmptyLength &gt; 0">
      <tr style='mso-height-source:userset;'>
        <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
          <xsl:value-of select="6-$totalEmptyLength"/>
        </td>
        <td colspan="3" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="2" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="4" style='font-size:10pt;text-align:center;'>
        </td>
        <td colspan="3" style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;'>
          $&#160;
        </td>
        <td colspan="3" style='font-size:10pt;text-align:center;'>
        </td>
      </tr>

      <xsl:call-template name="emptyCampaignHL">
        <xsl:with-param name="totalEmptyLength" select="$totalEmptyLength - 1"/>
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <xsl:template name="campaignHeaderAG">
    <tr style='mso-height-source:userset;height:120pt;'>
      <td colspan="4" style='font-weight:bold;font-size:10pt;'>
        A. Name of Campaign
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        B.<br/>
        Current Year of Campaign
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        C.<br/>
        Major Campaign Activities for Current Year<br/><br/>
        <i>Use Codes</i>
      </td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
        D.<br/>
        Priority Population(s)<br/><br/>
        <i>Use Codes</i>
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        E.<br/>
        Estimated Number. of SNAP Recipients Reached
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        F.<br/>
        Estimated Number of Other Low Income Persons Reached
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        G.<br/>
        Total Estimated Reach (Low-Income, SNAP Recipients AND All Others)
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="campaignHeaderHL">
    <tr style='mso-height-source:userset;height:78.0pt;'>
      <td colspan="2" style='font-size:10pt;text-align:center;'>
      </td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
        H.<br/>
        Primary Intervention Levels<br/><br/>
        <i>Use Codes</i>
      </td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;text-align:center;'>
        I.<br/>
        Key Messages<br/><br/>
        <i>Use Codes</i>
      </td>
      <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:center;'>
        J.<br/>
        Primary Intervention Channels<br/><br/>
        <i>Use Codes</i>
      </td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
        K.<br/>
        Total Expenditure for Social Marketing Campaign for Reporting Year
      </td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:center;'>
        L.<br/>
        Total Federal SNAP-Ed Expenditure for Reporting Year
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printCampaignAG">

    <xsl:param name="mySortOrder" />
    <tr style='mso-height-source:userset;'>
      <xsl:variable name="name7A" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/@LookupId"/>

      <xsl:choose>
        <xsl:when test="string-length($name7A) &lt; 20">
          <td colspan="4" style='color:blue;font-weight:bold;;text-align:left;height: 14.2pt'>
            <xsl:value-of select="$mySortOrder" />&#160;<xsl:value-of select="$name7A" />
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='color:blue;font-weight:bold;;text-align:left;height: 28.4pt'>
            <xsl:value-of select="$mySortOrder" />&#160;<xsl:value-of select="$name7A" />
          </td>
        </xsl:otherwise>
      </xsl:choose>

      <xsl:variable name="year7B" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='1']/@TextValue"/>
      <td colspan="2" style='color:blue;font-weight:bold;;text-align:center;'>
        <xsl:value-of select="format-number($year7B,'#,##0','number')" />
      </td>
      <td colspan="2" style='color:blue;font-weight:bold;;text-align:center;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='2']/@TextValue" />
      </td>
      <td colspan="3" style='color:blue;font-weight:bold;;text-align:center;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='3']/@TextValue" />

      </td>
      <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='4']/@TextValue,'#,##0','number')" />
      </td>
      <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='5']/@TextValue,'#,##0','number')" />
      </td>
      <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='6']/@TextValue,'#,##0','number')" />
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printCampaignHL">

    <xsl:param name="mySortOrder" />
    <tr style='mso-height-source:userset;'>
      <td colspan="2" style='font-size:10pt;text-align:center;'>
        <xsl:value-of select="$mySortOrder" />
      </td>

      <td colspan="3" style='font-weight:bold;color:blue;text-align:center;vertical-align:bottom;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='7']/@TextValue" />
      </td>
      <td colspan="2" style='text-align:center;font-weight:bold;color:blue;vertical-align:bottom;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='9']/@TextValue" />
      </td>
      <td colspan="4" style='text-align:center;font-weight:bold;color:blue;vertical-align:bottom;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='14']/@TextValue" />
      </td>
      <td style='color:blue;font-weight:bold;text-align:left;vertical-align:bottom;border-right:none;'>
        $
      </td>
      <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-left:none;'>
        &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='16']/@TextValue,'#,##0','number')" />
      </td>
      <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
        &#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='17']/@TextValue,'#,##0','number')" />
      </td>
    </tr>
  </xsl:template>

</xsl:stylesheet>