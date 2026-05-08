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

  <xsl:variable name = "showColNumber">4</xsl:variable>
  <xsl:variable name ="showSubmissionTypeId">
    <xsl:value-of select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/>
  </xsl:variable>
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
	margin:.5in .5in .5in .5in;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:525.3pt}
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
	border: 0.5pt solid #c0c0c0; 
	padding-left:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"#,##0_);\(#,##0\)";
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
  &lt;x:Name>Page&lt;/x:Name>
     &lt;x:WorksheetOptions>
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
      &lt;x:Scale>90&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>31&lt;/x:Row>
      &lt;/x:RowBreak>
      
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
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
      &lt;x:Scale>90&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>31&lt;/x:Row>
      &lt;/x:RowBreak>
      
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
    
    <!--&lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$G$49&lt;/x:Formula>
 &lt;/x:ExcelName>-->
   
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
          <col style="mso-width-source:userset;width:124pt"/>
          <col style="mso-width-source:userset;width:39.5pt"/>
          <col style="mso-width-source:userset;width:28.2pt"/>
          <col style="mso-width-source:userset;width:50.8pt"/>
          <col style="mso-width-source:userset;width:17pt"/>
          <col style="mso-width-source:userset;width:62pt"/>
          <col style="mso-width-source:userset;width:22.5pt"/>
          <col style="mso-width-source:userset;width:45pt"/>
          <col style="mso-width-source:userset;width:31pt"/>
          <col style="mso-width-source:userset;width:28.2pt"/>
          <col style="mso-width-source:userset;width:73.4pt"/>

          <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29-->
          <tr style='mso-height-source:userset;height:10pt;font-weight:bold;'>
            <td colspan="11"  style='border-left:none;border-right:none;border-top:none;font-size:6pt;border-bottom:none;vertical-align:justify;'>
              <div align="right">
                <!--FORM APPROVED OMB. NO. 0584-0280-->
              </div>
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:10pt;font-weight:bold;'>
            <td colspan="11"  style='border-left:none;border-right:none;border-top:none;font-size:6pt;border-bottom:none;vertical-align:justify;'>
              <div align="right">
                <!--Expiration Date: 03/31/2016-->
              </div>
            </td>
          </tr>
          
          <tr style='mso-height-source:userset;height:76pt;'>
            <td colspan="2"  style='font-weight:bold;border-top:2.0pt solid;vertical-align:top;text-align:center;
border-BOTTOM:none;border-left:none;'>
              U.S. DEPARTMENT OF AGRICULTURE<br/><span style='font-weight:normal'>FOOD AND NUTRITION SERVICE</span>
            </td>
            <td colspan="5"  style='border-top:2.0pt solid;vertical-align:top;text-align:left;border-bottom:none;
border-left:none;'>
              1. STATE<br/>&#160;&#160;&#160;   <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
              </span>
              <br/>&#160;&#160;&#160;    <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
              </span>
              <br/>&#160;&#160;&#160;    <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@Address1"/>
              </span>
              <br/>&#160;&#160;&#160;    <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Agency/@State"/> - <xsl:value-of select="/Submissions/Submission/Agency/@Zip"/>
              </span>
            </td>
            <xsl:variable name="test" select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/>

            <xsl:choose>
              <xsl:when test="$test='30D'">
                <td colspan="4"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;
border-left:none;'>
                  4A. TYPE OF SUBMISSION
                  <br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("</span><span style='font-style:italic'>X</span><span>" ONE)</span>
                  <br/><br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span> 30 - Day,&#160;  Revision <span style='font-weight:bold'>
                    <xsl:value-of select="/Submissions/Submission/Revision"/>
                  </span>
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  90 - Day
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;       &#160;&#160;&#160;  Revision No.&#160;  ___&#160;
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      E.&#160;  ___&#160;  Closeout
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      F.&#160;  ___&#160;  Other
                </td>
              </xsl:when>
              <xsl:when test="$test='60D'">
                <td colspan="4"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;
border-left:none;'>
                  4A. TYPE OF SUBMISSION
                  <br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("X" ONE)</span>
                  <br/><br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  60 - Day, Revision <span style='font-weight:bold'>
                    <xsl:value-of select="/Submissions/Submission/Revision"/>
                  </span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  Closeout</span>
                </td>
              </xsl:when>
              <xsl:when test="$test='90D'">
                <td colspan="4"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;
border-left:none;'>
                  4A. TYPE OF SUBMISSION
                  <br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("</span><span style='font-style:italic'>X</span><span>" ONE)</span>
                  <br/><br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day </span>
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  90 - Day, Revision <span style='font-weight:bold'>
                    <xsl:value-of select="/Submissions/Submission/Revision"/>
                  </span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  Closeout</span>
                </td>
              </xsl:when>
              <xsl:when test="$test='CLOSE'">
                <td colspan="4"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;
border-left:none;'>
                  4A. TYPE OF SUBMISSION
                  <br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("</span><span style='font-style:italic'>X</span><span>" ONE)</span>
                  <br/><br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day </span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day</span>
                  <br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  Closeout, Revision <span style='font-weight:bold'>
                    <xsl:value-of select="/Submissions/Submission/Revision"/>
                  </span>
                </td>
              </xsl:when>
              <xsl:otherwise>
                <td colspan="4"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;
border-left:none;'>
                  4A. TYPE OF SUBMISSION
                  <br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("</span><span style='font-style:italic'>X</span><span>" ONE)</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A. __&#160;  30 - Day</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B. __&#160;  60 - Day (Optional)</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C. __&#160;  90 - Day</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D. __&#160;  Closeout</span>
                </td>
              </xsl:otherwise>
            </xsl:choose>
          </tr>

          <tr style='mso-height-source:userset;height:72pt;'>
            <td colspan="2" rowspan="1" style='border-top:none;text-align:left;vertical-align:top;
border-BOTTOM:none;border-left:none;'>
              <span style='font-size:11pt;font-weight:bold'>
                &#160;&#160;&#160;&#160;&#160;&#160;      REPORT OF THE <br/>SUMMER FOOD SERVICE<br/>PROGRAM FOR CHILDREN
              </span>
            </td>
            <td colspan="5" rowspan="1" style='text-align:left;border-BOTTOM:none;border-left:none;vertical-align:top;'>
              2. CALENDAR YEAR<br/><br/>
              <span style='font-weight:bold;'>
                &#160;&#160;&#160;   <xsl:value-of select="(/Submissions/Submission/ForCYMonth/@CalendarYear)"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:37pt;'>
            <td colspan="2" rowspan="2" style='border-top:none;text-align:left;vertical-align:top;border-bottom:none;border-left:none;'>
              <i>
                State Agency:&#160;  Submit report according to
                the instructions 30 and 90 days following
                the month being reported. Send original to the Regional Administrator, Food and Nutrition Service.
              </i>
            </td>
            <td colspan="5" rowspan="2" style='text-align:left;vertical-align:top;border-left:none;border-bottom:none;'>
              3. MONTH<br/><br/>
              <span style='font-weight:bold;'>
                &#160;&#160;&#160;   <xsl:value-of select="substring-before(/Submissions/Submission/ForCYMonth/@Description,' ')"/>
              </span>
            </td>
            <xsl:variable name="s1" select="(/Submissions/Submission/SubmissionData/Row[@RowNumber=4]/Column[@ColumnOrder=1]/@Value)"/>
            <xsl:choose>
              <xsl:when test="$s1=1">
                <td colspan="4" rowspan="2" style='text-align:left;border-right:none;
border-top:none;'>
                  4B. LAST REPORTING MONTH<br/>&#160;&#160;&#160;&#160;&#160;     OF FISCAL YEAR?<br/><br/><span style='text-align:left'>
                    &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;  YES
                  </span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           ___&#160;&#160;   NO</span>
                </td>
              </xsl:when>
              <xsl:when test="$s1=-1">
                <td colspan="4" rowspan="2" style='text-align:left;border-right:none;
border-top:none;'>
                  4B. LAST REPORTING MONTH<br/>&#160;&#160;&#160;&#160;&#160;     OF FISCAL YEAR?<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           ___&#160;  YES</span>
                  <br/><br/><span style='text-align:left'>
                    &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           <span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;   NO
                  </span>
                </td>
              </xsl:when>
              <xsl:otherwise>
                <td colspan="4" rowspan="2" style='text-align:left;border-right:none;border-top:none;'>
                  4B. LAST REPORTING MONTH<br/>&#160;&#160;&#160;&#160;&#160;     OF FISCAL YEAR?<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           ___&#160;  YES</span>
                  <br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           ___&#160;&#160;   NO</span>
                </td>
              </xsl:otherwise>
            </xsl:choose>

          </tr>

          <tr style='mso-height-source:userset;height:35pt;'>
            <!--<td colspan="2" rowspan="1" style='border-top:none;text-align:top;
border-left:none;'>
</td>-->
            <!--<td colspan="3" rowspan="1" style='border-top:none;text-align:top;
border-left:none;'>
</td>-->
          </tr>

          <tr style='mso-height-source:userset;height:45pt;'>
            <td colspan="11"  style='text-align:left;
border-left:none;border-right:none;'>
              <i>
                According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless it displays a
                valid OMB Control Number. The valid OMB Control Number for this information collection is 0584-0280.The time required to complete this
                information collection is estimated to average 2 hours per response, including the time to review instructions, search existing data resources,
                gather the data needed, and complete and review the information collection.
              </i>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:15pt;'>
            <td colspan="11"  style='text-align:center;
border-left:none;border-right:none;vertical-align:middle;font-weight:bold;font-size:9pt;'>
              PART A - MEALS SERVED
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="5" rowspan="1" style='font-weight:bold;text-align:center;border-right:none;
border-left:none;font-size:9pt;vertical-align:bottom;border-bottom:none;'>
              &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;          MEAL TYPE
            </td>
            <td colspan="6" rowspan="1" style='text-align:CENTER;
border-right:none;font-weight:bold;font-size:9pt;'>
              TOTAL MEALS - ALL SPONSORS<br/>Report every month
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="5" rowspan="1" style='text-align:left;border-top:none;border-left:none;border-right:none;'>
            </td>
            <td colspan="3" rowspan="1" style='text-align:center'>
              SELF-PREP/RURAL SITES<br/>(A)
            </td>
            <td colspan="3" rowspan="1" style='text-align:center;border-right:none;'>
              OTHER SITES<BR/>(B)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='vertical-align:middle;text-align:left;border-right:none;'>
              ACTUAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;vertical-align:middle;BORDER-LEFT:NONE;'>
              =T("5.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-top:none;border-bottom:none;font-weight:bold;'>
              BREAKFASTS
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ESTIMATED
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;vertical-align:middle;BORDER-LEFT:NONE;'>
              =T("6.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;border-top:none;BORDER-LEFT:NONE;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              TOTAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("7.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ACTUAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("8.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;vertical-align:middle;border-bottom:none;border-top:none;font-weight:bold;'>
              LUNCHES
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ESTIMATED
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("9.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-top:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              TOTAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("10.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-top:none;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ACTUAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("11.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-bottom:none;border-top:none;vertical-align:middle;font-weight:bold;'>
              SUPPERS
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ESTIMATED
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("12.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-top:none;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              TOTAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("13.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;border-bottom:none;vertical-align:middle;border-right:none;'>
              ACTUAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("14.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;vertical-align:middle;border-bottom:none;border-top:none;font-weight:bold;'>
              SUPPLEMENTS
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ESTIMATED
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("15.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-top:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;border-top:none;'>
              TOTAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("16.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-bottom:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ACTUAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("17.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:17pt;'>
            <td colspan="2" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;vertical-align:middle;border-top:none;border-bottom:none;font-weight:bold;'>
              TOTAL
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              ESTIMATED
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("18.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:18pt;'>
            <td colspan="2" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;border-top:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:left;vertical-align:middle;border-right:none;'>
              TOTAL
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;BORDER-LEFT:NONE;vertical-align:middle;'>
              =T("19.")
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:15pt;'>
            <td colspan="11" rowspan="1" style='text-align:left;
border-left:none;border-right:none;'>
              I CERTIFY that this report is true and correct to the best of my knowledge and belief.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="5" rowspan="1" style='text-align:left;
border-left:none;border-right:none;vertical-align:top;'>
              20. SIGNATURE
            </td>
            <td colspan="3" rowspan="1" style='text-align:left;vertical-align:top;
border-right:none;'>
              21. TITLE
            </td>
            <td colspan="3" rowspan="1" style='text-align:left;vertical-align:top;
border-right:none;'>
              22. DATE SIGNED<br/><span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
                &#160;&#160;&#160;&#160;&#160;      <xsl:value-of select="/Submissions/Submission/SignDate"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="5" rowspan="1" style='text-align:left;
border-left:none;border-right:none;'>
            </td>
            <td colspan="6" rowspan="1" style='text-align:left;vertical-align:top;
border-right:none;'>
              23. ADMINISTERING AGENCY<br/>
              &#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="2" rowspan="1" style='vertical-align:top;text-align:left;border-left:none;border-right:none;border-bottom:2.0pt solid;'>
              STAMP/CERTIFY DATE<br/>
              <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
                <xsl:value-of select="/Submissions/Submission/StampDate"/>
              </span>
            </td>
            <td colspan="4" rowspan="1" style='vertical-align:top;text-align:left;border-right:none;border-bottom:2.0pt solid;'>
              LAST UPDATED BY<br/>
              <span style='font-weight:bold;'>
                <xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@UserId)"/>
              </span>
            </td>
            <td colspan="5" rowspan="1" style='vertical-align:top;text-align:left;border-right:none;border-bottom:2.0pt solid;mso-number-format:"mm\/dd\/yy";'>
              LAST UPDATED ON<br/>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
              </span>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:26pt;'>
            <td  colspan="2"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;'>
              FORM FNS - 418 (08-16) Previous editions obsolete<br/>NDB Electronic Version
            </td>
            <td  colspan="6"  style='border-bottom:none;border-top:none;padding-top:0pt;text-align:center;vertical-align:middle;font-size:20pt;font-weight:bold;border-right:none;border-left:none;'>
              SBU
            </td>
            <td  colspan="3" style='vertical-align:top;padding-top:0pt;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
              <br/>Page 1 of 2
            </td>
          </tr>
          <tr style='mso-height-source:userset;height:36pt;'>
            <td style='border-bottom:none;border-top:none;padding-top:0pt;border-left:none;'></td>
            <td   colspan="9"  style='padding-top:0pt;text-align:center;vertical-align:top;font-size:9pt;'>
              <i>
                NO FURTHER MONIES OR OTHER BENEFITS MAY BE PAID OUT UNDER THESE PROGRAMS UNLESS THIS REPORT IS COMPLETE AND FILED AS REQUESTED BY EXISTING REGULATIONS (7 C.F.R 225)
              </i>
            </td>
            <td style='border-bottom:none;border-top:none;padding-top:0pt;border-right:none;'></td>
          </tr>

          <tr style='mso-height-source:userset;height:10pt;page-break-before: always; '>
            <td colspan="11" style='border-bottom:none;border-top:none;padding-top:0pt;border-right:none;border-left:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:10pt;page-break-before: always; '>
            <td colspan="11" style='border:none;'></td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="11" rowspan="1" style='text-align:center;font-size:9pt;
border-left:none;border-right:none;vertical-align:middle;'>
              <span style='font-weight:bold'>PART B - COMMODITIES</span><br/>(Complete for 90-Day report for last reporting month of the fiscal year.)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:23pt;'>
            <td colspan="10" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;'>
              24. CUMULATIVE MEALS (All Types) ACTUALLY SERVED BY SPONSORS ELIGIBLE TO RECEIVE USDA DONATED
              <br/>&#160;&#160;&#160;&#160;&#160;     COMMODITIES. <i>(If no sponsors are eligible to receive commodities, enter "X".)</i>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;border-right:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="11" rowspan="1" style='text-align:center;font-size:9pt;
border-left:none;border-right:none;vertical-align:middle;'>
              <span style='font-weight:bold'>PART C - MEALS SERVED</span><br/>(Complete according to instructions for July 90-Day Report Only)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:36pt;'>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:BOTTOM;border-bottom:none;'>
              MEAL TYPE<br/>(Actual Meals Served)
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;'>
              SCHOOL SPONSORS
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;'>
              GOVERNMENT SPONSORS
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;'>
              RESIDENTIAL CAMPS
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;'>
              NATIONAL YOUTH SPORTS PROGRAM
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;'>
              NON-PROFIT PRIVATE SPONSORS
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:bottom;border-bottom:none;border-right:none;'>
              TOTAL
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:25pt;'>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:middle;border-TOP:none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;'>
              (A)
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;'>
              (B)
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;'>
              (C)
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;'>
              (D)
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;'>
              (E)
            </td>
            <td colspan="1" rowspan="1" style='text-align:center;
border-left:none;vertical-align:top;border-TOP:none;border-right:none;'>
              (F)
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;border-left:none;vertical-align:middle;border-right:none;'>
              BREAKFASTS <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;25.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;border-right:none;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              LUNCHES <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;26.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;border-right:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              SUPPERS <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;27.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:center;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;border-right:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              SUPPLEMENTS <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;28.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              TOTAL <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;29.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:33pt;'>
            <td colspan="11" rowspan="1" style='text-align:center;font-size:9pt;
border-left:none;border-right:none;vertical-align:middle;border-top:none;font-weight:bold;'>
              PART D - PARTICIPATION - JULY 90-DAY REPORT ONLY
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              NO. OF SPONSORS <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;30.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;border-right:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              NO. OF SITES <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;31.</span>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;border-right:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>

            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;
border-left:none;vertical-align:middle;border-right:none;'>
              NO. OF RURAL SITES <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;32.</span><br/>(Include in 31 above)
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;
border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;background:silver;mso-pattern:auto none;
vertical-align:middle;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;'>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-right:none;background:silver;mso-pattern:auto none;
vertical-align:middle;'>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:50pt;'>
            <td colspan="1" rowspan="1" style='text-align:left;border-left:none;vertical-align:middle;border-right:none;'>
              ADA OF SPONSORS <span style='font-weight:normal'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;33.</span><br/>REPORTED LINE 30
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;border-left:none;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='text-align:right;color:blue;font-weight:bold;vertical-align:middle;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:38pt;'>
            <td colspan="11" rowspan="1" style='text-align:left;
border-left:none;border-right:none;vertical-align:top;border-bottom-width:2.0pt;'>
              34. REMARKS<br/>&#160;&#160;&#160;&#160;&#160;     <xsl:value-of select = "/Submissions/Submission/Remarks"/>
            </td>
          </tr>


          <tr style='mso-height-source:userset;height:26pt;'>
            <td  colspan="2"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;'>
              FORM FNS - 418 (08-16) Previous editions obsolete<br/>NDB Electronic Version
            </td>
            <td   colspan="6"  style='border-bottom:none;padding-top:0pt;text-align:LEFT;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:none;'>
            </td>
            <td  colspan="3" style='vertical-align:top;padding-top:0pt;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
              <br/>Page 2 of 2
            </td>
          </tr>
        </table>
      </body>
    </html>
  </xsl:template>
</xsl:stylesheet>





