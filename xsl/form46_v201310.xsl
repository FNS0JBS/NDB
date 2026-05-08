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

  <!--        Column number counter      -->
  <xsl:variable name = "showColList" select="/Submissions/Submission/Columns46"/>
  <xsl:variable name = "showColNumber" select="count($showColList/Column)"/>
  <!--
<xsl:variable name = "showColNumber" select="40"/>
-->
  <xsl:variable name="tempPageNumber">
    <xsl:choose>
      <xsl:when test="$showColNumber&lt;=4">1	</xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="floor(($showColNumber - 0.5) div 4) + 1"/>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name = "showPageNumber" select="number($tempPageNumber)"/>

  <!--			 printPageBreaks 						-->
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
    <xsl:value-of select="42 * $currPageNumber"/>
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
	margin:.3in .5in .3in .5in;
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
	width:536.5pt}
tr
	{mso-height-source:userset;
	height:16.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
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
	</xsl:text>
            <xsl:choose>
              <xsl:when test="$showPageNumber != 1">
                <xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>88&lt;/x:Scale>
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
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	      &lt;x:FitToPage/>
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
	      	&lt;x:Scale>88&lt;/x:Scale>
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
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	      &lt;x:FitToPage/>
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

      <!--			 main template 					-->
      <body link="blue" vlink="purple">
        <table cellspacing="0">
          <col style="mso-width-source:userset;width:87.1pt"/>
          <col style="mso-width-source:userset;width:95.9pt"/>
          <col style="mso-width-source:userset;width:46.3pt"/>
          <col style="mso-width-source:userset;width:77.9pt"/>
          <col style="mso-width-source:userset;width:27.2pt"/>
          <col style="mso-width-source:userset;width:19.0pt"/>
          <col style="mso-width-source:userset;width:32.7pt"/>
          <col style="mso-width-source:userset;width:53.5pt"/>
          <col style="mso-width-source:userset;width:24.5pt"/>
          <col style="mso-width-source:userset;width:75.4pt"/>

          <xsl:call-template name="printForm">
            <xsl:with-param name="currColNumber" select="1"/>
            <xsl:with-param name="currPageNumber" select="1"/>
          </xsl:call-template>
        </table>
      </body>
    </html>

  </xsl:template>

  <!--			 printForm 						-->
  <xsl:template name="printForm">
    <xsl:param name="currColNumber"/>
    <xsl:param name="currPageNumber"/>

    <xsl:if test ="$currPageNumber&lt;=$showPageNumber">
      <xsl:call-template name="printFormHead"/>
      <xsl:call-template name="printFormBody">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currShowColNumber" select="4"/>
        <xsl:with-param name="submissionCells" select="/Submissions/Submission/SubmissionData/Row"/>
      </xsl:call-template>

      <xsl:call-template name="printFormFoot">
        <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
      </xsl:call-template>

      <xsl:if test="$currPageNumber!=$showPageNumber">
        <PageBreaks/>
        <tr style="mso-height-source:userset;height:2pt;page-break-before: always; ">
          <td colspan="10" style="border:none;"></td>
        </tr>
      </xsl:if>

      <xsl:call-template name="printForm">
        <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
        <xsl:with-param name="currColNumber" select="$currColNumber + 4"/>
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <!--			 printFormHead 						-->
  <xsl:template name="printFormHead">
    <tr style='mso-height-source:userset;height:20.4pt;'>
      <td colspan="10" style='border-top:none;border-left:none;border-right:none;font-size:6.0pt;vertical-align:justify;'>
        <div align="right">
        </div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:14.2pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top: 2pt solid;border-bottom:none;'>
        <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:17.0pt;'>
      <td colspan="10" style='font-size:10.0pt;font-weight:bold;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <div align="center">ISSUANCE RECONCILIATION REPORT</div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:11.3pt;'>
      <td colspan="10" style='border-top:none;border-left:none;border-right:none;'>
        <div align="center">NOTE: Report due 90 days after end of report month</div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:30.8pt;'>
      <td colspan="10" style='text-align:justify;border-top: 1.2pt solid;font-size:7.0pt;border-left:none;border-right:none;'>
        <div align="left">
          According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless it 
          displays a valid OMB control number. The valid OMB control number for this information collection is 0584-0080. The time required 
          to complete this collection is estimated to average 4 hours per response, including the time to review instructions, search 
          existing data sources, gather the data needed, and complete and review the information collection.
        </div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:11.3pt;'>
      <td colspan="2" style='border-bottom:none;border-left:none;'>
        1. NAME AND ADDRESS OF RECONCILIATION POINT
      </td>
      <td colspan="4" style='border-bottom:none;'>
        2. TYPE OF REPORT
      </td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>
        4. CONSOLIDATED RECONCILIATION REPORT
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:14.2pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
      <td colspan="4" style='text-align:center;border-top:none;border-bottom:none;'>&#160;</td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-right:none;'>&#160; </td>
    </tr>
    <tr style='mso-height-source:userset;height:14.2pt;'>
      <td rowspan="3" colspan="2" style='font-weight:bold;border-top:none;border-left:none;'>
        <b>
          &#160;&#160;&#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
          <br/>
          <xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'">
            &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
            &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
          </xsl:if>
        </b>
      </td>
      <td colspan="4" style='text-align:center;border-top:none;border-bottom:none;'>
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/SubmissionType/@SubmissionTypeId='INITIAL'">
            <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
            Initial Report&#160;&#160;&#160;&#160;___ Final&#160;&#160;&#160;&#160;
          </xsl:when>
          <xsl:when test="/Submissions/Submission/SubmissionType/@SubmissionTypeId='CLOSE'">
            ___ Initial Report&#160;&#160;&#160;&#160;
            <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
            Final&#160;&#160;&#160;&#160;
          </xsl:when>
          <xsl:otherwise>
            ___ Initial Report&#160;&#160;&#160;&#160;
            ___ Final&#160;&#160;&#160;&#160;
          </xsl:otherwise>
        </xsl:choose>
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/Revision>0">
            <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
            Revision
          </xsl:when>
          <xsl:otherwise>
            ___ Revision
          </xsl:otherwise>
        </xsl:choose>
      </td>
      <td colspan="4" style='text-align:left;border-top:none;border-bottom:none;border-right:none;'>
        &#160;&#160; NUMBER OF PROJECT AREAS:   <b>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='1']/@Value,'###','number')"/>
        </b>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:14.2pt;'>
      <td colspan="4" style='text-align:center;border-top:none;border-left:none;'>
        For <b>
          <xsl:choose>
            <xsl:when test="/Submissions/Submission/Time/@Level = 'Year'">
              FY <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
            </xsl:when>
            <xsl:when test="/Submissions/Submission/Time/@Level = 'Quarter'">
              Quarter <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
              FY <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
            </xsl:when>
            <xsl:when test="/Submissions/Submission/Time/@Level = 'Month'">
              <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarMonth"/>/<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarYear"/>
            </xsl:when>
          </xsl:choose>
        </b>,
        Revision <b>
          <xsl:value-of select="/Submissions/Submission/Revision"/>
        </b>
      </td>
      <td colspan="4" style='text-align:left;border-top:none;border-right:none;'>
        &#160;&#160; NUMBER OF ISSUANCE POINTS:
        <b>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='4']/Column[@ColumnOrder='2']/@Value,'###','number')"/>
        </b>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:35.3pt;'>
      <td colspan="4" style='text-align:left;border-left:none;'>
        3. PROJECT CODE FOR RECONCILIATION POINT <br/>
        &#160;&#160;&#160;&#160;<b>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
        </b>
      </td>
      <td colspan="4" style='text-align:center;border-right:none;'>&#160;</td>
    </tr>
  </xsl:template>

  <!--			 printFormFoot 						-->
  <xsl:template name="printFormFoot">
    <xsl:param name="currPageNumber"/>
    <tr style='mso-height-source:userset;height:83.5pt;'>
      <td colspan="10" style='border-left:none;border-right:none;'>
        16. REMARKS  (* Specify and/or describe)<br/>
        <!--<xsl:variable name = "remarks" select="/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@TextValue"/>-->
        <br/><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@TextValue"/>
        <b>
          <!--<xsl:choose>
            <xsl:when test="contains(normalize-space(remarks), '~')">
              <xsl:if test="substring-before(normalize-space(remarks),'~') != '' and substring-after(normalize-space(remarks), '~')!= ''">
                <xsl:value-of select = "substring-before(normalize-space(remarks), '~')"/>
                <br/>
                <xsl:value-of select = "substring-after(normalize-space(remarks), '~')"/>
              </xsl:if>
              <xsl:if test="substring-before(normalize-space(remarks),'~') = ''">
                <xsl:value-of select = "substring-after(normalize-space(remarks), '~')"/>
              </xsl:if>
              <xsl:if test="substring-after(normalize-space(remarks),'~') = ''">
                <xsl:value-of select = "substring-before(normalize-space(remarks), '~')"/>
              </xsl:if>
              <xsl:if test="normalize-space(remarks) = '~'">
              </xsl:if>
            </xsl:when>
            <xsl:otherwise>
              <xsl:value-of select = "normalize-space(remarks)"/>
            </xsl:otherwise>
          </xsl:choose>-->
          <!--<xsl:choose>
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
          </xsl:choose>-->
        </b>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:22.5pt;'>
      <td colspan="10" style='border-left:none;border-right:none;'>
        <div align="left">
          I CERTIFY that this report was compiled in accordance with the procedures set forth in the SNAP Regulations. I further
          certify that this report is true and correct and I understand that I make these certifications under penalty of law.
        </div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:28.3pt;'>
      <td style='border-left:none;'>
        17. DATE
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td colspan="4">18. SIGNATURE</td>
      <td colspan="5" style='border-right:none;'>19. TITLE</td>
    </tr>
    <tr style='mso-height-source:userset;height:28.3pt;'>
      <td style='border-left:none; '>
        STAMP/CERTIFY DATE
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="4">
        LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="5" style='border-right:none;'>
        LAST UPDATED ON
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;border-bottom:none;border-left:none;border-right:none;'>FORM FNS-46 (10-13) Previous Editions Obsolete</td>
      <td colspan="2" rowspan="2" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:middle;font-size:20pt;font-weight:bold;border-left:none;border-bottom:none;border-right:none;'>
        SBU
      </td>
      <td colspan="5" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-bottom:none;border-left:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>

      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border:none;'>NDB Electronic Version</td>
      <td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border:none;'>
        Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$showPageNumber"/>
      </td>
    </tr>

  </xsl:template>

  <xsl:template name="printFormBodyHead">
    <xsl:param name="currColNumber"/>
    <xsl:param name="currShowColNumber"/>

    <xsl:for-each select="$showColList/Column">
      <xsl:sort select="./@ColumnOrder" data-type="number"/>
      <xsl:variable name="colPosition" select="position()"/>
      <xsl:if test="($colPosition &lt;= $showColNumber) and ($colPosition >= $currColNumber) and ($colPosition &lt; ($currColNumber + $currShowColNumber))">
        <xsl:choose>
          <xsl:when test="($colPosition mod 4) = 1">
            <td colspan="1" style='text-align:center;font-weight:bold;'>
              <xsl:choose>
                <xsl:when test="@Description='FSP.EBTO1.EB'">
                  <xsl:value-of select="./@ProgramIdDisplay"/>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:value-of select="./@Description"/>
                </xsl:otherwise>
              </xsl:choose>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 2">
            <td colspan="3" style='text-align:center;font-weight:bold;'>
              <xsl:choose>
                <xsl:when test="@Description='FSP.EBTO1.EB'">
                  <xsl:value-of select="./@ProgramIdDisplay"/>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:value-of select="./@Description"/>
                </xsl:otherwise>
              </xsl:choose>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 3">
            <td colspan="2" style='text-align:center;font-weight:bold;'>
              <xsl:choose>
                <xsl:when test="@Description='FSP.EBTO1.EB'">
                  <xsl:value-of select="./@ProgramIdDisplay"/>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:value-of select="./@Description"/>
                </xsl:otherwise>
              </xsl:choose>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 0">
            <td colspan="1" style='text-align:center;font-weight:bold;border-right:none;'>
              <xsl:choose>
                <xsl:when test="@Description='FSP.EBTO1.EB'">
                  <xsl:value-of select="./@ProgramIdDisplay"/>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:value-of select="./@Description"/>
                </xsl:otherwise>
              </xsl:choose>
            </td>
          </xsl:when>
        </xsl:choose>
      </xsl:if>
    </xsl:for-each>

    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 4">
      <td colspan="1">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 3">
      <td colspan="3">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 2">
      <td colspan="2">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 1">
      <td colspan="1" style='border-right:none;'>&#160;</td>
    </xsl:if>
  </xsl:template>

  <xsl:template name="printFormBodyRow">
    <xsl:param name="currColNumber"/>
    <xsl:param name="currRowNumber"/>
    <xsl:param name="currShowColNumber"/>
    <xsl:param name="submissionCells"/>
    <xsl:param name="calculatedFlag"/>

    <xsl:for-each select="$showColList/Column">
      <xsl:sort select="./@ColumnOrder" data-type="number"/>
      <xsl:variable name="colPosition" select="position()"/>
      <xsl:if test="($colPosition &lt;= $showColNumber) and ($colPosition >= $currColNumber) and ($colPosition &lt; ($currColNumber + $currShowColNumber))">
        <xsl:variable name="lookupId" select="./@ProgramId"/>
        <xsl:variable name="columnOrder" select="./@ColumnOrder"/>
        <xsl:choose>
          <xsl:when test="($colPosition mod 4) = 1">
            <td colspan="1">
              <xsl:choose>
                <xsl:when test=	"$calculatedFlag!=1">
                  <xsl:attribute name="style">
                    <xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
                  </xsl:attribute>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:attribute name="style">
                    <xsl:value-of select="'text-align:right;'" />
                  </xsl:attribute>
                </xsl:otherwise>
              </xsl:choose>
              <xsl:value-of select="format-number($submissionCells[@RowNumber=$currRowNumber and @LookupId=$lookupId]/Column[@ColumnOrder=$columnOrder]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 2">
            <td colspan="3">
              <xsl:choose>
                <xsl:when test=	"$calculatedFlag!=1">
                  <xsl:attribute name="style">
                    <xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
                  </xsl:attribute>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:attribute name="style">
                    <xsl:value-of select="'text-align:right;'" />
                  </xsl:attribute>
                </xsl:otherwise>
              </xsl:choose>
              <xsl:value-of select="format-number($submissionCells[@RowNumber=$currRowNumber and @LookupId=$lookupId]/Column[@ColumnOrder=$columnOrder]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 3">
            <td colspan="2">
              <xsl:choose>
                <xsl:when test=	"$calculatedFlag!=1">
                  <xsl:attribute name="style">
                    <xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
                  </xsl:attribute>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:attribute name="style">
                    <xsl:value-of select="'text-align:right;'" />
                  </xsl:attribute>
                </xsl:otherwise>
              </xsl:choose>
              <xsl:value-of select="format-number($submissionCells[@RowNumber=$currRowNumber and @LookupId=$lookupId]/Column[@ColumnOrder=$columnOrder]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
          <xsl:when test="($colPosition mod 4) = 0">
            <td colspan="1">
              <xsl:choose>
                <xsl:when test=	"$calculatedFlag!=1">
                  <xsl:attribute name="style">
                    <xsl:value-of select="'color:blue;font-weight:bold;text-align:right;border-right:none;'" />
                  </xsl:attribute>
                </xsl:when>
                <xsl:otherwise>
                  <xsl:attribute name="style">
                    <xsl:value-of select="'text-align:right;border-right:none;'" />
                  </xsl:attribute>
                </xsl:otherwise>
              </xsl:choose>
              <xsl:value-of select="format-number($submissionCells[@RowNumber=$currRowNumber and @LookupId=$lookupId]/Column[@ColumnOrder=$columnOrder]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
        </xsl:choose>
      </xsl:if>
    </xsl:for-each>

    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 4">
      <td colspan="1">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 3">
      <td colspan="3">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 2">
      <td colspan="2">&#160;</td>
    </xsl:if>
    <xsl:if test="($currColNumber + $currShowColNumber - 1 - $showColNumber) >= 1">
      <td colspan="1" style='border-right:none;'>&#160;</td>
    </xsl:if>

  </xsl:template>

  <xsl:template name="printFormBody">
    <xsl:param name="currColNumber"/>
    <xsl:param name="currShowColNumber"/>
    <xsl:param name="submissionCells"/>

    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>5. Issuance Type Used</td>
      <xsl:call-template name="printFormBodyHead">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>ISSUANCES DURING CURRENT MONTH</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6a. Total Regular Ongoing Issuance this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="6"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6b. Total D-SNAP (New Participation) Issuance this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="7"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6c. Total Disaster Supplements Issuance this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="8"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>        
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6d. Total Replacements Issuance this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="9"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6e. Total Issuance to State/Federal Investigators this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="10"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>        
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6f. Total Other Issuance this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="11"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>6. Total All Issuance this month (Lines 6a, 6b, 6c, 6d, 6e and 6f)</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="12"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
        <xsl:with-param name="calculatedFlag" select="1"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>RETURNS DURING CURRENT MONTH</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>7a. Total D-SNAP Returns this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="13"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>7b. Total Non-D-SNAP Returns this month</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="14"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>       
      </xsl:call-template>
    </tr>
 
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>7. Total Returns this month (Lines 7a and 7b)</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="15"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
        <xsl:with-param name="calculatedFlag" select="1"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>NET TOTAL ISSUANCE</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>8. Net Total All Issuance (Line 6 minus Line 7)</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="16"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
        <xsl:with-param name="calculatedFlag" select="1"/>
      </xsl:call-template>
    </tr>    
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>MASTER FILE RECONCILIATION</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;border-bottom:none;'>9. Issuance record not found on Master Issuance File</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="17"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>10. Value of unauthorized duplicate/replacement transacted</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="18"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>11. All other Issuances not validated and reconciled by final report</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="19"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>OTHER ISSUANCE LIABILITIES</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;border-bottom:none;'>12. Unauthorized Issuance after FNS Directive</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="20"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>13. Unauthorized Issuance in court order/settlement</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="21"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='font-weight:bold;border-left:none;'>TOTALS</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="-1"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;border-bottom:none;'>14. Total Overissuance (Add line 9 through 13)</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="22"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
        <xsl:with-param name="calculatedFlag" select="1"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:15.3pt;'>
      <td colspan="3" style='border-left:none;'>15. Total valid Issuance (Line 8 minus Line 14)</td>
      <xsl:call-template name="printFormBodyRow">
        <xsl:with-param name="currColNumber" select="$currColNumber"/>
        <xsl:with-param name="currRowNumber" select="23"/>
        <xsl:with-param name="currShowColNumber" select="$currShowColNumber"/>
        <xsl:with-param name="submissionCells" select="$submissionCells"/>
        <xsl:with-param name="calculatedFlag" select="1"/>
      </xsl:call-template>
    </tr>    
    
  </xsl:template>


</xsl:stylesheet>
