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
	margin:.5in .5in .25in .5in;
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
	width:561.0pt}
tr
	{mso-height-source:userset;
	height:14.0pt}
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
          <col style="mso-width-source:userset;width:49.5pt"/>
          <col style="mso-width-source:userset;width:49.5pt"/>
          <col style="mso-width-source:userset;width:13.5pt"/>
          <col style="mso-width-source:userset;width:84.0pt"/>
          <col style="mso-width-source:userset;width:56.5pt"/>
          <col style="mso-width-source:userset;width:48.5pt"/>
          <col style="mso-width-source:userset;width:74.5pt"/>
          <col style="mso-width-source:userset;width:19.5pt"/>
          <col style="mso-width-source:userset;width:19.5pt"/>
          <col style="mso-width-source:userset;width:51.0pt"/>
          <col style="mso-width-source:userset;width:30.0pt"/>
          <col style="mso-width-source:userset;width:28.5pt"/>
          <col style="mso-width-source:userset;width:40.5pt"/>

          <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'>
            <td colspan="13" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
              <div align="center">FEDERAL FINANCIAL REPORT</div>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:26pt;'>
            <td colspan="13" style='vertical-align:top;text-align:center;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
              <div align="center">
                <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/><br/>(Follow form instructions)
              </div>
            </td>
          </tr>

          <!--<tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="13" style='vertical-align:top;text-align:center;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
      <div align="center"><xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/></div>
      </td>
  </tr>-->

          <!--<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">(Follow form instructions)</div>
    </td>
  </tr>-->

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="4" style='border-bottom:none;'>
              1. Federal Agency and Organizational Element
            </td>
            <td colspan="7" style='border-bottom:none;border-right:none;'>
              2. Federal Grant or Other Identifying Number Assigned by Federal Agency
            </td>
            <td colspan="1" style='border-left:none;border-right:none;border-bottom:none;text-align:center;'>
              Page
            </td>
            <td colspan="1" style='border-left:none;border-bottom:none;text-align:center;'>
              of
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="4" style='border-top:none;border-bottom:none;'>
              &#160;&#160;&#160;&#160;to Which Report is Submitted<br/>
            </td>
            <td colspan="7" style='border-top:none;border-bottom:none;'>
              &#160;&#160;&#160;&#160;
            </td>
            <td colspan="1" style='border-top:none;border-bottom:none;text-align:center;'>
              1
            </td>
            <td colspan="1" style='border-top:none;border-bottom:none;text-align:right;'>
              1&#160;&#160;&#160;&#160;
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28pt;'>
            <td colspan="4" style='border-top:none;border-bottom:none;font-weight:bold;vertical-align:middle;text-align:left;'>
              &#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA
            </td>
            <td colspan="7" style='border-top:none;border-bottom:none;'>

            </td>
            <td colspan="1" style='border-top:none;border-bottom:none;text-align:center;'>

            </td>
            <td colspan="1" style='border-top:none;border-bottom:none;text-align:right;'>
              <br/>
              pages
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="13" style='border-bottom:none;'>
              3. Recipient Organization (Name and complete address including Zip code)<br/>
              <b>
                &#160;&#160;&#160;&#160;
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
                <br/>
                &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
                &#160;&#160;&#160;&#160;
                <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''">
                  <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,
                </xsl:if>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
              </b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:60pt;'>
            <td colspan="2" style='border-bottom:none;'>
              4a. DUNS Number<br/><br/>
              &#160;&#160;&#160;&#160;&#160;<b>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/>
              </b>

            </td>
            <td colspan="2" style='border-bottom:none;'>
              4b. EIN
            </td>
            <td colspan="4" style='border-bottom:none;'>
              5. Recipient Account Number or Identifying Number<br/>
              &#160;&#160;&#160;&#160;<br/><br/>
              &#160;&#160;&#160;&#160;&#160;<b>
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
              </b>

            </td>
            <td colspan="2" style='border-bottom:none;'>
              6. Report Type<br/>
              <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Quarterly'">
                <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Quarterly<br/>
                __ Semi-Annual<br/>
                __ Annual<br/>
                __ Final
              </xsl:if>
              <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Semi-Annual'">
                __ Quarterly<br/>
                <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Semi-Annual<br/>
                __ Annual<br/>
                __ Final
              </xsl:if>
              <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Annual'">
                __ Quarterly<br/>
                __ Semi-Annual<br/>
                <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Annual<br/>
                __ Final
              </xsl:if>
              <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Final'">
                __ Quarterly<br/>
                __ Semi-Annual<br/>
                __ Annual<br/>
                <span style='text-decoration:underline;font-weight:bold;'> &#160;X&#160;</span> Final
              </xsl:if>
            </td>
            <!--EWu;CR4319-->
            <!--<td colspan="3" style='border-bottom:none;'>
      7. Basis of Accounting<br/><br/><br/><br/>
      __ Cash __ Accrual
    </td>-->
            <td colspan="3" style='border-bottom:none;'>
              7. Basis of Accounting<br/> __ Cash<br/> __ Accrual
            </td>
          </tr>

          <!--EWu;CR4319-->

          <tr style='mso-height-source:userset;height:25pt;'>
            <td colspan="4" style='border-bottom:none;border-right:none;'>
              8. Project/Grant Period (Month, Day, Year)<br/>From:
            </td>
            <td colspan="3" style='border-bottom:none;border-left:none;'>
              <br/>To:
            </td>
            <td colspan="6" style='border-bottom:none;'>
              9. Reporting Period End Date (Month, Day, Year)
            </td>
          </tr>

          <!--<tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="4" style='border-top:none;border-bottom:none;'>
      From:
    </td>
    <td colspan="3" style='border-top:none;border-bottom:none;'>
      To:
    </td>
    <td colspan="6" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;
      <b><xsl:choose>
          <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 1">
            12/31/
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 2">
            03/31/
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 3">
            06/30/
          </xsl:when>
          <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 4">
            09/30/
          </xsl:when>
          <xsl:otherwise>
          </xsl:otherwise>
        </xsl:choose>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>
      </b>
    </td>
  </tr>-->

          <tr style='mso-height-source:userset;height:32pt;'>
            <td colspan="4" style='border-top:none;border-bottom:none;'>
              &#160;&#160;<b>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1710']/Column[@ColumnOrder='1']/@TextValue"/>
              </b>
            </td>
            <td colspan="3" style='border-top:none;border-bottom:none;'>
              &#160;&#160;<b>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1710']/Column[@ColumnOrder='2']/@TextValue"/>
              </b>
            </td>
            <td colspan="6" style='border-top:none;border-bottom:none;'>
              &#160;&#160;&#160;
              <b>
                <xsl:choose>
					<!--CR 15366 Release 6.11 Sasikumar J . Calendar Year values moved next to the months to avoid spaces-->
                  <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 1">
                    12/31/<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>
                  </xsl:when>
                  <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 2">
                    03/31/<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>
                  </xsl:when>
                  <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 3">
                    06/30/<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>
                  </xsl:when>
                  <xsl:when test="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter = 4">
                    09/30/<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>
                  </xsl:when>
                  <!--<xsl:otherwise>
                  </xsl:otherwise>-->
                </xsl:choose>
                <!--<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CalendarYear"/>-->
              </b>
              <br/>
              &#160;&#160;&#160;&#160;Quarter <b>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalQuarter"/>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
              </b>, FY <b>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalYear"/>
                <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>
              </b>, <b>
                <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
                <br/>
                &#160;&#160;&#160;&#160;Revision <b>
                  <xsl:value-of select="/Submissions/Submission/Revision"/>
                </b>
                of <b>
                  <xsl:value-of select="/Submissions/Submission/TotalRevision"/>
                </b>
              </b>
            </td>
          </tr>

          <!--<tr style='mso-height-source:userset;height:14pt;'>
    <td colspan="4" style='border-top:none;border-bottom:none;'>
    </td>
    <td colspan="3" style='border-top:none;border-bottom:none;'>
    </td>
    <td colspan="6" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;Revision <b>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </b>
      of <b>
        <xsl:value-of select="/Submissions/Submission/TotalRevision"/>
      </b>
    </td>
  </tr>-->

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              10. <b>Transactions</b>
            </td>
            <td colspan="4" style='border-bottom:none;text-align:center;'>
              Cumulative
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              <i>(Use lines a-c for single or combined multiple grant reporting)</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              &#160;&#160;<b>Federal Cash:</b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;a. Cash Receipts
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11010']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;b. Cash Disbursements
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11021']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;c. Cash on Hand (line a minus b)
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11030']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              <i>(Use lines d-o for single grant reporting)</i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              &#160;&#160;<b>Federal Expenditures and Unobligated Balance:</b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;d. Total Federal funds authorized
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12010']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;e. Federal share of expenditures
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12021']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;f. Federal share of unliquidated obligations
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12030']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;g. Total Federal share (sum of lines e and f)
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12041']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;h. Unobligated balance of Federal funds (line d minus g)
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12050']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              &#160;&#160;<b>Recipient Share:</b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;i. Total recipient share required
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13010']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;j. Recipient share of expenditures
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13021']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;k. Remaining recipient share to be provided (line i minus j)
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13030']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="13" style='border-bottom:none;'>
              &#160;&#160;<b>Program Income:</b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;l. Total Federal share of program income earned
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14010']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;m. Program income expended in accordance with the deduction alternative
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14021']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;n. Program income expended in accordance with the addition alternative
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14030']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="9" style='border-bottom:none;'>
              &#160;&#160;&#160;&#160;o. Unexpended program income (line l minus line m or line n)
            </td>
            <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14041']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="1" style='border-bottom:none;'>
            </td>
            <td colspan="2" style='border-bottom:none;'>
              a. Type
            </td>
            <td colspan="1" style='border-bottom:none;'>
              b. Rate
            </td>
            <td colspan="1" style='border-bottom:none;'>
              c. Period From
            </td>
            <td colspan="1" style='border-bottom:none;'>
              Period To
            </td>
            <td colspan="1" style='border-bottom:none;'>
              d. Base
            </td>
            <td colspan="3" style='border-bottom:none;'>
              e. Amount Charged
            </td>
            <td colspan="3" style='border-bottom:none;'>
              f. Federal Share
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="1" rowspan="2" style='border-bottom:none;border-top:none;'>
              11. Indirect<br/>
              Expense
            </td>
            <td colspan="2" style='border-bottom:none;color:blue;font-weight:bold;'>

              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='1']/@Value = 1">
                  Provisional
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='1']/@Value = 2">
                  Predetermined
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='1']/@Value = 3">
                  Final
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='1']/@Value = 4">
                  Fixed
                </xsl:when>
                <xsl:otherwise>
                </xsl:otherwise>
              </xsl:choose>

            </td>

            <td colspan="1" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
              <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='2']/@Value"/>
            </td>

            <td colspan="1" style='border-bottom:none;'>
              <span style='font-weight:bold;color:blue'>
                &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='3']/@TextValue"/>
              </span>
            </td>
            <td colspan="1" style='border-bottom:none;'>
              <span style='font-weight:bold;color:blue'>
                &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='4']/@TextValue"/>
              </span>
            </td>

            <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
              <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='6']/@Value"/>
            </td>
            <td colspan="3" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15010']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>

            <td colspan="2" style='border-bottom:none;color:blue;font-weight:bold;'>

              <xsl:choose>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='1']/@Value = 1">
                  Provisional
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='1']/@Value = 2">
                  Predetermined
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='1']/@Value = 3">
                  Final
                </xsl:when>
                <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='1']/@Value = 4">
                  Fixed
                </xsl:when>
                <xsl:otherwise>
                </xsl:otherwise>
              </xsl:choose>

            </td>

            <td colspan="1" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
              <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='2']/@Value"/>
            </td>

            <td colspan="1" style='border-bottom:none;'>
              <span style='font-weight:bold;color:blue'>
                &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='3']/@TextValue"/>
              </span>
            </td>
            <td colspan="1" style='border-bottom:none;'>
              <span style='font-weight:bold;color:blue'>
                &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='4']/@TextValue"/>
              </span>
            </td>

            <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
              <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='6']/@Value"/>
            </td>
            <td colspan="3" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15021']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:14pt;'>
            <td colspan="5" style='border-bottom:none;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="1" style='border-bottom:none;'>
              g. Totals:
            </td>
            <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15030']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
              <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15030']/Column[@ColumnOrder='2']/@Value"/>
            </td>
            <td colspan="3" style='border-bottom:none;vertical-align:middle;text-align:right;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15030']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42pt;'>
            <td colspan="13" style='border-bottom:none;'>
              12. <i>Remarks: Attach any explanations deemed necessary or information required by Federal sponsoring agency in compliance with governing legislation:</i>
              <br/>
              <span style='font-weight:bold;color:blue'>
                &#160;
                <xsl:value-of select="/Submissions/Submission/Remarks"/>
              </span>
            </td>
          </tr>

          <!--EWu;CR4319-->
          <!--<tr style='mso-height-source:userset;height:28pt;'>
    <td colspan="13" style='border-bottom:none;'>
      <b>13. Certification: By signing this report, I certify that it is true, complete, and accurate to the best of my knowledge. I am aware that
      any false, fictitious, or fraudulent information may subject me to criminal, civil, or administrative penalties. (U.S. Code, Title 18, Section 1001)</b>
    </td>
  </tr>-->
          <tr style='mso-height-source:userset;height:48pt;'>
            <td colspan="13" style='border-bottom:none;'>
              <b>
                13. Certification: By signing this report, I certify to the best of my knowledge and belief that the report is true, complete, and accurate,
                and the expenditures, disbursements and cash receipts are for the purposes and intent set forth in the award documents. I am aware that any false,
                fictitious, or fraudulent information may subject me to criminal, civil, or administrative penalties. (U.S. Code, Title 18, Section 1001)
              </b>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28pt;'>
            <td colspan="7" rowspan="2" style='border-bottom:none;'>
              a. Typed or Printed Name and Title of Authorized Certifying Official
              <br/><span style='text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Certifier/@Name"/>
              </span>
            </td>
            <td colspan="6" style='border-bottom:none;'>
              c. Telephone (Area code, number, and extension)
              <br/><span style='text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Certifier/@WorkPhone"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28pt;'>
            <td colspan="6" style='border-bottom:none;'>
              d. Email Address
              <br/><span style='text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Certifier/@Email"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28pt;'>
            <td colspan="7" style='border-bottom:none;'>
              b. Signature of Authorized Certifying Official
            </td>
            <td colspan="6" style='border-bottom:none;'>
              e. Date Report Submitted (Month, Day, Year)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:28pt;'>
            <td colspan="3" style=''>
              STAMP/CERTIFY DATE
              <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/StampDate"/>
              </span>
            </td>
            <td colspan="2" style=''>
              LAST UPDATED BY
              <br/><span style='text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
              </span>
            </td>
            <td colspan="2" style='border-right:none;'>
              LAST UPDATED ON
              <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
              </span>
            </td>
            <td colspan="6" style='background:silver;mso-pattern:auto none;'>
              14. Agency use only:
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:12.0pt;'>
            <td colspan="8" style='border: 1pt solid;vertical-align:bottom;font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-right:none;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
            </td>
            <td colspan="5" style='border: 1pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>Standard Form 425 - Revised 10/11/2011</td>

          </tr>
          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="8" style='vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
            <td colspan="5" style='vertical-align:top;font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
              OMB Approval Number: 0348-0061<br/>
              Expiration Date: 2/28/2015
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:42pt;'>
            <td colspan="13" style='font-size:6pt;'>
              <b>Paperwork Burden Statement</b><br/>
              According to the Paperwork Reduction Act, as amended, no persons are required to
              respond to a collection of information unless it displays a valid OMB Control Number. The valid OMB control
              number for this information collection is 0348-0061. Public reporting burden for this collection of
              information is estimated to average 1.5 hours per response, including time for reviewing instructions,
              searching existing data sources, gathering and maintaining the data needed, and completing and reviewing
              the collection of information. Send comments regarding the burden estimate or any other aspect of this
              collection of information, including suggestions for reducing this burden, to the Office of Management and
              Budget, Paperwork Reduction Project ( 0348-0061), Washington, DC 20503.
            </td>
          </tr>
        </table>

      </body>
    </html>

  </xsl:template>

</xsl:stylesheet>