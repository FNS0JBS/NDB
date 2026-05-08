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

  <!--Row  Number  Counter-->
  <xsl:variable name="showRowNumber" select="count(/Submissions/Submission/SubmissionData/Row[@RowNumber='6'])"/>

  <xsl:variable name="showPageNumber">
    <xsl:choose>
      <xsl:when test="$showRowNumber &lt;= 5"> 1 </xsl:when>
      <xsl:otherwise>
        <!--<xsl:value-of select="floor(($showRowNumber - 5) div 25) + 2" />-->
        <xsl:if test="((($showRowNumber - 5) mod 25) = 0)">
          <xsl:value-of select="floor(($showRowNumber - 5) div 25) + 1" />
        </xsl:if>
        <xsl:if test="((($showRowNumber - 5) mod 25) > 0)">
          <xsl:value-of select="floor(($showRowNumber - 5) div 25) + 2" />
        </xsl:if>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>


  <!--PrintPageBreak-->
  <xsl:template name="printPageBreaks">
    <xsl:param name="currPageNumber"/>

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
    <xsl:value-of select="35 * $currPageNumber"/>
    <xsl:text disable-output-escaping="yes">
	       &lt;/x:Row>
	      &lt;/x:RowBreak>
	</xsl:text>
    <xsl:if test="$currPageNumber = $showPageNumber - 1">
      <xsl:text disable-output-escaping="yes">
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
		</xsl:text>
    </xsl:if>
    <xsl:if test="$currPageNumber &lt; $showPageNumber - 1">
      <xsl:call-template name="printPageBreaks">
        <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
      </xsl:call-template>
    </xsl:if>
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
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.5in .0in .25in .0in;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;
	}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:0pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:536.5pt}
tr
	{mso-height-source:auto;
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
	</xsl:text>
            <xsl:choose>
              <xsl:when test="$showPageNumber != 1">
                <xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>

                <xsl:call-template name="printPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1"/>
                </xsl:call-template>

                <xsl:text disable-output-escaping="yes">
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
              </xsl:when>
              <xsl:otherwise>
                <xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
              </xsl:otherwise>
            </xsl:choose>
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
	</xsl:text>
            <xsl:choose>
              <xsl:when test="$showPageNumber != 1">
                <xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>

                <xsl:call-template name="printPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1"/>
                </xsl:call-template>

                <xsl:text disable-output-escaping="yes">
	   &lt;/x:ExcelWorksheet>
	  &lt;/x:ExcelWorksheets>
	 &lt;/x:ExcelWorkbook>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
              </xsl:when>
              <xsl:otherwise>
                <xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	  		&lt;x:Scale>99&lt;/x:Scale>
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
          </xsl:otherwise>
        </xsl:choose>
      </head>

      <!--Debugging code
Row number:   <xsl:value-of select="$showRowNumber"/>
<br/>
Page Number:   <xsl:value-of select="$showPageNumber"/>
Row list:<xsl:value-of select="position()"/>-->


      <!--Main Template-->
      <body link="blue" vlink="purple">
        <table cellspacing="0">

          <col style="mso-width-source:userset;width:192pt"/>
          <col style="mso-width-source:userset;width:15pt"/>
          <col style="mso-width-source:userset;width:59pt"/>
          <col style="mso-width-source:userset;width:5pt"/>
          <col style="mso-width-source:userset;width:9pt"/>
          <col style="mso-width-source:userset;width:45pt"/>
          <col style="mso-width-source:userset;width:53pt"/>
          <col style="mso-width-source:userset;width:6pt"/>
          <col style="mso-width-source:userset;width:52pt"/>
          <col style="mso-width-source:userset;width:7.5pt"/>
          <col style="mso-width-source:userset;width:93pt"/>


          <xsl:call-template name="printform">
            <xsl:with-param name="currRowNumber" select="1"/>
            <xsl:with-param name="currPageNumber" select="1"/>
          </xsl:call-template>
        </table>

      </body>
    </html>
  </xsl:template>

  <!--PrintFormHead starts here-->

  <xsl:template name="printformHead">

    <tr style='mso-height-source:userset;height:2pt;'>
      <td colspan="11" style='font-weight:bold;border-top:none;padding-bottom:0pt;text-align:right;
border-left:none;border-right:none;border-bottom-width:2pt;font-size:6pt;'>
        <!--OMB APPROVED NO. 0584-0339<br/>
        Expiration Date: 06/30/2014-->
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.5pt;'>
      <td colspan="3" style='font-weight:bold;font-size:15;vertical-align:middle;text-align:center;border-BOTTOM:none;
border-left:none;border-top-width:2pt'>
        U.S. DEPARTMENT OF AGRICULTURE
      </td>
      <!--<td colspan="2" style='text-align:left;border-BOTTOM:none;border-right:none;border-left:none;border-top-width:2pt;'>
1a.
</td>-->
      <td colspan="4" style='vertical-align:middle;text-align:left;border-BOTTOM:none;
border-left:none;border-top-width:2pt;'>
        STATE NAME
      </td>
      <td colspan="4" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;
border-right:none;border-top-width:2pt;'>
        QUARTER COVERED
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.5pt;'>
      <td colspan="3" style='font-weight:bold;font-size:15;vertical-align:bottom;text-align:center;border-BOTTOM:none;
border-left:none;border-top:none'>
        FOOD AND NUTRITION SERVICE
      </td>
      <td colspan="2" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;border-right:none;
border-left:none;border-top:none;'>
      </td>
      <td colspan="2" style='vertical-align:middle;text-align:LEFT;border-BOTTOM:none;
border-left:none;border-top:none;'>
        <span style='font-weight:bold'>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
        </span>
      </td>

      <xsl:variable name="test" select="/Submissions/Submission/Time/ForCYMonth/@FiscalQuarter"/>
      <xsl:choose>
        <xsl:when test="$test='1'">
          <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160;&#160;  <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  First<br/>&#160;&#160;  ___&#160;  Second
          </td>
          <td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;border-left:none;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160;&#160;  ___&#160;  Third<br/>&#160;&#160;  ___&#160;  Fourth
          </td>
        </xsl:when>

        <xsl:when test="$test='2'">
          <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160; ___&#160;  First<br/>&#160; <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  Second
          </td>
          <td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;border-left:none;'>
            &#160; ___&#160;  Third<br/>&#160;  ___&#160;  Fourth
          </td>
        </xsl:when>

        <xsl:when test="$test=3">
          <td colspan="3" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160;&#160;&#160;     ___&#160;  First<br/>&#160;&#160;&#160;    ___&#160;  Second
          </td>
          <td colspan="1" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;border-left:none;'>
            &#160;&#160;&#160;&#160;&#160;&#160;      <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  Third<br/>&#160;&#160;&#160;&#160;&#160;&#160;          ___&#160;  Fourth
          </td>
        </xsl:when>

        <xsl:when test="$test='4'">
          <td colspan="4" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  First&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                    ___&#160;  Third<br/>&#160;&#160;&#160;&#160;&#160;&#160;        ___&#160;  Second&#160;&#160;&#160;&#160;&#160;&#160;&#160;         <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  Fourth
          </td>
        </xsl:when>

        <xsl:otherwise>
          <td colspan="4" style='vertical-align:middle;TEXT-ALIGN:LEFT;
border-right:none;border-top:none;PADDING-LEFT:0;'>
            &#160;&#160;&#160;&#160;&#160;&#160;       __&#160; First&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;                   __&#160; Third<br/>&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; Second&#160;&#160;&#160;&#160;&#160;&#160;&#160;        __&#160; Fourth
          </td>
        </xsl:otherwise>

      </xsl:choose>
    </tr>

    <tr style='mso-height-source:userset;height:13pt;'>
      <td colspan="3" style='font-weight:bold;border-top:none;vertical-align:top;text-align:center;
border-bottom:none;padding-top:0;border-left:none;text-align:center;font-size:15'>
        SNAP EMPLOYMENT AND TRAINING
      </td>
      <!--<td colspan="2" style='vertical-align:top;text-align:LEFT;border-right:none;
border-left:none;border-bottom:none;padding-top:0;'>
1b.
</td>-->
      <td colspan="4" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom:none;padding-top:0;'>
        STATE CODE
      </td>
      <td colspan="4" style='vertical-align:top;TEXT-ALIGN:LEFT;
border-right:none;border-bottom:none;padding-top:0;'>
        FEDERAL FISCAL YEAR<br/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="3" style='vertical-align:top;TEXT-ALIGN:center;
border-bottom-width:1.2pt;border-top:none;border-left:none;font-size:15;font-weight:bold;padding-top:0;'>
        &#160;  (E &amp; T) PROGRAM ACTIVITY REPORT
      </td>
      <td colspan="2" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;border-right:none;'>
      </td>
      <td colspan="2" style='vertical-align:top;text-align:LEFT;
border-left:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;mso-number-format:General;'>
        <span style='font-weight:bold'>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>&#160;&#160;&#160;&#160;
        </span>
      </td>
      <td colspan="4" style='vertical-align:top;TEXT-ALIGN:LEFT;
border-right:none;border-bottom-width:1.2pt;padding-top:0;BORDER-TOP:NONE;'>
        &#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold'>
          <xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
          <xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
          <xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
        </span><xsl:if test="string-length(/Submissions/Submission/Revision) &gt; 0">
          , Revision <span style='font-weight:bold'>
            <xsl:value-of select="/Submissions/Submission/Revision"/>
          </span>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:2pt;'>
      <td colspan="11" style='TEXT-ALIGN:left;padding-left:0pt;
border-right:none;border-top-width:1.2pt;border-left:none;padding-top:0pt;'>
        <!--<span>
          Public reporting burden for this collection of information is estimated to average 32 hours per response,
          including the time for reviewing instructions, searching existing data sources, gathering and maintaining the
          data needed, and completing and reviewing the collection of information.
        </span>
        <span style='font-weight:bold'>
          An agency may not conduct or sponsor,
          and a person is not required to respond to, a collection of information unless it displays a currently valid
          OMB control number.
        </span>
        <span>
          Send comments regarding this burden estimate or any other aspect of this collection of
          information, including suggestions for reducing this burden estimate or any other aspect of Food and Nutrition
          Services, Office of Research, Nutrition and Analysis, Alexandria, VA 22302 (0584-0339). Do not return the
          completed form to this address.
        </span>-->
      </td>
    </tr>
  </xsl:template>

  <!--PrintFormHead ends here-->

  <!--PrintFormBody starts here-->
  <xsl:template name="printformBody">
    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="11" style='vertical-align:middle;TEXT-ALIGN:center;
border-right:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
        COMPLETE ON FIRST QUARTER REPORT
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:22pt;'>
      <td colspan="11" style='vertical-align:top;TEXT-ALIGN:left;vertical-align:middle;
border-top:none;border-left:none;border-right:none;'>
        1. Number of work registrants receiving SNAP on October 1 of the new fiscal year:<br/>
        &#160;&#160;&#160;&#160;&#160;
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="11" style='vertical-align:middle;TEXT-ALIGN:center;
border-right:none;border-top:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
        COMPLETE EACH QUARTER
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:22pt;'>
      <td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:13;padding-top:0;font-weight:bold;'>
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
        MONTH 1
      </td>
      <td colspan="3" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
        MONTH 2
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
        MONTH 3
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;padding-top:0;'>
        QUARTERLY<BR/>TOTAL
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:middle;TEXT-ALIGN:center;
border-top:none;border-left:none;font-size:9pt;BORDER-RIGHT:NONE;padding-top:0;'>
        FISCAL YEAR TO DATE
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:20pt;'>
      <td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;padding-top:0pt;border-top:none;border-left:none;'>
        2. Number of new work registrants
      </td>
      <td colspan="1"  style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='2']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
        </span>
      </td>
    </tr>


    <tr style='mso-height-source:userset;height:22pt;'>
      <td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;
border-top:none;border-left:none;padding-top:0pt;'>
        3. Number of ABAWD applicants and recipients <br/>&#160;&#160;&#160;     participating in qualifying components
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='3']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:35pt;'>
      <td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;padding-top:0pt;
border-left:none;'>
        4. Number of all other applicants and recipients<br/>&#160;&#160;&#160;     (including ABAWDs involved in <u>non-qualifying</u> <br/>&#160;&#160;&#160;     activities) participating in qualifying components
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;border-left:none;BORDER-RIGHT:NONE;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
        </span>
      </td>
    </tr>


    <tr style='mso-height-source:userset;height:23pt;'>
      <td colspan="2"  style='vertical-align:middle;TEXT-ALIGN:left;
border-top:none;border-left:none;padding-top:0pt;'>
        5. Number of ABAWD case months used under the <br/>&#160;&#160;&#160;  State agency's 15% exemption allowance
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="3" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;'>
        <span style='font-weight:bold;color:blue;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="2" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
    
border-top:none;border-left:none;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
        </span>
      </td>
      <td colspan="1" rowspan="1" style='vertical-align:bottom;TEXT-ALIGN:right;
border-top:none;border-left:none;BORDER-RIGHT:NONE;'>
        <span style=''>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
        </span>
      </td>
    </tr>

  </xsl:template>
  <!--PrintFormBody ends here-->

  <!--DYNAMIC-TEMPLATE starts here-->

  <xsl:template name="printformDynamicSection">
    <xsl:param name="currRowNumber"/>
    <xsl:param name="currShowRowNumber"/>
    <xsl:param name="currPageNumber"/>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="11"  style='TEXT-ALIGN:center;vertical-align:middle;font-size:13;
border-top:none;border-left:none;border-right:none;font-weight:bold;padding-top:0;'>
        COMPLETE ON FOURTH QUARTER REPORT FOR ENTIRE FISCAL YEAR
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="11"  style='TEXT-ALIGN:left;border-left:none;border-right:none;'>
        6. Number of individuals who participated in each component <i>(list components and attach separate sheet if necessary)</i>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="2"  rowspan="2" style='vertical-align:middle;border-bottom:none;TEXT-ALIGN:CENTER;border-left:none;'>
        COMPONENTS
      </td>
      <td colspan="9"  rospan="1" style='TEXT-ALIGN:CENTER;border-right:none;'>
        NUMBER WHO PARTICIPATED IN EACH COMPONENT
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="4"  rospan="1" style='TEXT-ALIGN:CENTER;border-right:none;'>
        ABAWD
      </td>
      <td colspan="3"  rospan="1" style='TEXT-ALIGN:CENTER;border-right:none;'>
        NON-ABAWD
      </td>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:CENTER;border-right:none;'>
        TOTAL
      </td>
    </tr>

    <xsl:for-each select = "/Submissions/Submission/SubmissionData/Row[@RowNumber='6']">
      <xsl:variable name="rowPosition" select="position()"/>
      <xsl:if test="($rowPosition &lt;= $showRowNumber) and ($rowPosition >= $currRowNumber) and ($rowPosition &lt; ($currRowNumber + $currShowRowNumber))">
        <xsl:variable name="RowNumber" select="./@RowNumber"/>
        <xsl:variable name="LookupId" select="./@LookupId"/>
        <xsl:variable name="RowIdentifier" select="./@RowIdentifier"/>

        <tr style='mso-height-source:userset;height:11pt;'>
          <td colspan="2"  style='text-align:left;padding-top:0pt;border-left:none;'>
            <xsl:value-of select="./@Description1"/>
          </td>
          <td colspan="4"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;border-right:none;'>
            <xsl:value-of select="format-number(./Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="3"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;border-right:none;'>
            <xsl:value-of select="format-number(./Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
          </td>
          <td colspan="2"  style='TEXT-ALIGN:right;padding-top:0pt;font-weight:bold;color:blue;border-right:none;'>
            <xsl:value-of select="format-number(./Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
          </td>
        </tr>
      </xsl:if>
    </xsl:for-each>


    <xsl:call-template name="printformBlankRows">
      <xsl:with-param name="blankRowNumber" select="$currRowNumber + $currShowRowNumber - 1 - $showRowNumber"/>
    </xsl:call-template>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:CENTER;border-LEFT:none;'>
        TOTAL COMPONENT PARTICIPATION
      </td>
      <td colspan="4"  rospan="1" style='TEXT-ALIGN:right;font-weight:bold;border-LEFT:none;'>
        <xsl:if test="$currPageNumber = $showPageNumber">
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6T']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </xsl:if>
      </td>
      <td colspan="3"  rospan="1" style='TEXT-ALIGN:right;font-weight:bold;border-LEFT:none;'>
        <xsl:if test="$currPageNumber = $showPageNumber">
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6T']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </xsl:if>
      </td>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:right;font-weight:bold;border-LEFT:none;border-right:none;'>
        <xsl:if test="$currPageNumber = $showPageNumber">
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6T']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:25pt;'>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:CENTER;border-LEFT:none;border-right:none;'>
        EMPLOYMENT AND TRAINING PROGRAM PARTICIPATION
      </td>
      <td colspan="9"  rospan="1" style='TEXT-ALIGN:center;vertical-align:middle;border-right:none;border-left:none;'>
        NUMBER WHO PARTICIPATED IN THE E &amp; T PROGRAM
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:25pt;'>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:left;border-LEFT:none;'>
        7. Number of individuals who participated in the E &amp; T Program during the fiscal year
      </td>
      <td colspan="4"  rospan="1" style='TEXT-ALIGN:right;color:blue;vertical-align:middle;font-weight:bold;border-LEFT:none;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="3"  rospan="1" style='TEXT-ALIGN:right;color:blue;vertical-align:middle;font-weight:bold;border-LEFT:none;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
      </td>
      <td colspan="2"  rospan="1" style='TEXT-ALIGN:right;color:blue;vertical-align:middle;font-weight:bold;border-LEFT:none;border-right:none;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
      </td>
    </tr>

  </xsl:template>

  <!--PrintformDYNAMICSection Ends-->

  <!--         PrintForm Blank Rows         -->
  <xsl:template name="printformBlankRows">
    <xsl:param name="blankRowNumber"/>
    <xsl:if test="$blankRowNumber > 0">
      <tr style='mso-height-source:userset;height:9pt;'>
        <td colspan="2"  style='text-align:center;border-top:none;border-right:none;border-left:none;'> </td>
        <td colspan="4"  style='TEXT-ALIGN:CENTER;border-top:none;border-right:none;'></td>
        <td colspan="3" style='border-right:none;'></td>
        <td colspan="2" style='border-right:none;'></td>
      </tr>
      <xsl:call-template name="printformBlankRows">
        <xsl:with-param name="blankRowNumber" select="$blankRowNumber - 1"/>
      </xsl:call-template>
    </xsl:if>

  </xsl:template>


  <!--FOOTER-TEMPLATE starts here-->
  <xsl:template name="printformFoot">
    <xsl:param name="currPageNumber"/>

    <tr style='mso-height-source:userset;height:14pt;'>
      <td colspan="11"  style='TEXT-ALIGN:center;vertical-align:bottom;font-size:9pt;
border-top:none;border-left:none;border-right:none;padding-top:0pt'>
        I CERTIFY THAT THIS REPORT IS CORRECT AND COMPLETE TO THE BEST OF MY KNOWLEDGE.
      </td>
    </tr>



    <tr style='mso-height-source:userset;height:25pt;'>
      <td colspan="1"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
        SIGNATURE
      </td>
      <td colspan="5"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
        TITLE
      </td>
      <td colspan="3"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;padding-top:0pt;'>
        DATE<br/>
        &#160;&#160;&#160;&#160;&#160;      <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td colspan="2"  style='TEXT-ALIGN:left;vertical-align:top;
border-top:none;border-left:none;border-right:none;padding-top:0pt;'>
        TELEPHONE
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:25pt;'>
      <td colspan="1"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
        STAMP/CERTIFY DATE<br/>
        <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="5"  style='text-align:left;padding-right:0;padding-top:0;
border-left:none;'>
        LAST UPDATED BY<br/>
        <span style='font-weight:bold;'>
          <xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@Name)"/>
        </span>
      </td>
      <td colspan="5"  style='text-align:left;padding-top:0;
border-left:none;border-right:none;'>
        LAST UPDATED ON<br/>
        <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:24pt;'>
      <td colspan="1"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;border-left:none;border-top:1.5pt solid;'>
        FNS-583 (11-11) Previous Editions Obsolete<br/>NDB Electronic Version
      </td>
      <td colspan="8" style='font-size:20pt;font-weight:bold;border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;border-right:none;border-left:none;border-top:1.5pt solid;'>
        &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;SBU
        <!--No further monies or other benefits may be paid out under this program unless this report is completed and filed as required by regulation (7 CFR 273.7)-->
      </td>
      <td colspan="2"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;border-left:none;border-top:1.5pt solid;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
        <br/>Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$showPageNumber"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:20pt;'>
      <td style='border-bottom:none;border-left:none;border-top:none;'></td>
      <td colspan="9" style='font-size:6.0pt;padding-top:0pt;text-align:center;vertical-align:middle;'>
        <span style=''>No further monies or other benefits may be paid out under this program unless this report is completed and filed as required by regulation (7 CFR 273.7)</span>
      </td>
      <td style='border-bottom:none;border-right:none;border-top:none;'></td>
    </tr>

  </xsl:template>

  <xsl:template name="printform">
    <xsl:param name="currRowNumber"/>
    <xsl:param name="currPageNumber"/>
    <xsl:if test="$currPageNumber &lt;= $showPageNumber">
      <xsl:call-template name="printformHead"/>
      <xsl:choose>
        <xsl:when test="$currPageNumber=1">
          <xsl:call-template name="printformBody"/>
          <xsl:call-template name="printformDynamicSection">
            <xsl:with-param name="currRowNumber" select="$currRowNumber"/>
            <xsl:with-param name="currShowRowNumber" select="5"/>
            <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
          </xsl:call-template>
        </xsl:when>
        <xsl:otherwise>
          <xsl:call-template name="printformDynamicSection">
            <xsl:with-param name="currRowNumber" select="$currRowNumber"/>
            <xsl:with-param name="currShowRowNumber" select="25"/>
            <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
          </xsl:call-template>
        </xsl:otherwise>
      </xsl:choose>

      <xsl:call-template name="printformFoot">
        <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
      </xsl:call-template>


      <xsl:if test="$currPageNumber!=$showPageNumber">
        <PageBreaks/>
        <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
        </tr>
        <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
        </tr>
        <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
        </tr>
        <tr style="mso-height-source:userset;height:20pt;page-break-before:always;">
          <td colspan="11" style="border:none"></td>
        </tr>
      </xsl:if>

      <xsl:choose>
        <xsl:when test="$currPageNumber=1">
          <xsl:call-template name="printform">
            <xsl:with-param name="currPageNumber" select="$currPageNumber+1"/>
            <xsl:with-param name="currRowNumber" select="$currRowNumber+5"/>
          </xsl:call-template>
        </xsl:when>
        <xsl:otherwise>
          <xsl:call-template name="printform">
            <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
            <xsl:with-param name="currRowNumber" select="$currRowNumber + 25"/>
          </xsl:call-template>
        </xsl:otherwise>
      </xsl:choose>
    </xsl:if>

  </xsl:template>
</xsl:stylesheet>

