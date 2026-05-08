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
        <div align="right"><!--FORM APPROVED OMB NO. 0584-0542-->   <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29--></div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="17" style='font-family:TimesNewRoman;font-size:11pt;vertical-align:justify;border-top:none;border-left:none;border-right:none;border-bottom:none;'>
        <div align="right"><!--Expires 08/31/2016-->    <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29--></div>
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
	{mso-header-data:"";				
	mso-footer-data:"&amp;\0022 Times New Roman\,Regular\0022 &amp;R &amp; &amp;P of &amp;N";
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
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>
          <col style="mso-width-source:userset;width:55pt"/>


          <!--TEST AREA color:#999999; border-left:none;border-right:none;border-bottom:none;border-top:none;-->
       
          
  <tr><td colspan="16" style='font-family:Arial;font-size:12pt;vertical-align:middle;text-align:center'>Supplemental Nutrition Assistance Program Education (SNAP-Ed)</td></tr>
  <tr><td colspan="16" style='font-family:Arial;font-size:12pt;vertical-align:middle;text-align:center'>Education and Administrative Reporting System (EARS) Form</td></tr>         
  <tr style='mso-height-source:userset;height:22pt;'>
    <td colspan="6" style='font-family:Arial;vertical-align:bottom;font-size:10pt;text-align:left;border-right:none;'>FNS-759 (03/17) Previous Editions Obsolete.</td>
    <td colspan="4" style='font-family:Arial;vertical-align:bottom;font-size:14pt;text-align:center;border-left:none;border-right:none;'>SBU</td>
    <td colspan="6" style='font-family:Arial;vertical-align:bottom;font-size:10pt;text-align:right;border-left:none;'>Electronic Form Version Designed in Adobe 11.0 version</td>
  </tr>

         
   <!--item1-->
          
    <tr style='mso-height-source:userset;'>
      <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white; mso-pattern:auto none;'>ITEM 1</td>
      <td colspan="15" style='font-family:Arial;font-size:10pt;font-weight:bold;background:silver;mso-pattern:auto none;'>Data on SNAP-ED</td>
    </tr>          

    <tr style='mso-height-source:userset;font-weight:bold;font-size:10pt;'>
      <td colspan="1" style=''>State:</td>
      <td colspan="2" style=''>
        <u>
          &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
        </u>
      </td>
    </tr>
          
    <tr>
      <td colspan="3" style='vertical-align:middle;font-size:10pt;font-weight:bold;'>
        Federal Fiscal Year:
      </td>
      <td colspan="2" style='vertical-align:middle;font-weight:bold;'>
        <u>
          &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
        </u>
      </td>
    </tr>            
          
    <tr>
      <td colspan="16" rowspan="4" style='vertical-align:top;font-size:11pt;'>
        An <b>Implementing Agency</b> is an organization that has a contract or formal agreement with the State Supplemental Nutrition Assistance Program (SNAP) to develop and deliver nutrition education and obesity prevention activities. If your State directly administers programs, then your State Agency must complete this form. Use one form per Implementing Agency.
      </td>
    </tr>  
    <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
    <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
    <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
    
    <tr>
      <td  colspan="4" rowspan="1" style='vertical-align:top;font-size:11pt;font-weight:bold;'>Implementing Agency name:</td>
      <td colspan="12" rowspan="1" style='vertical-align:top;font-size:11pt;'>&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    </tr>         
         

        

          <!--item2-->


      <tr >
        <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white;mso-pattern:auto none;'>ITEM 2</td>
        <td colspan="15" style='font-family:Arial;font-size:10pt;font-weight:bold;background:silver;mso-pattern:auto none;'>Direct Education - information on participation by age and sex</td>
      </tr>

          <tr style='mso-height-source:userset;height:45pt;'> <!--<tr style='mso-height-source:userset;height:79.5pt;'>-->
            <td colspan="16" rowspan="3" style='font-size:11pt;'>
              <b>Number of SNAP-Ed participants (unduplicated) by age group and sex:</b><br/>
              Reporting an unduplicated count means providing the number of unique individuals, regardless of the number of sessions he/she has participated in a direct education intervention.<br/>
              A row may have both <b>actual counts</b> and <b>estimated counts</b>. <b>Actual counts</b> should be used whenever possible. <b>Estimated counts</b> are appropriate in certain cases, such as when single presentations are given to families at school events.
            </td>
          </tr>

          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Age</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Female</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Male</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Actual Count</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Estimated Count</td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Total</td>
          </tr>


          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Less than 5 years</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>5-17 years</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>18-59 years</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>60 years or older</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:20pt;'>
            <td colspan="5" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>Total</td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="2" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
            </td>
            <td colspan="3" rowspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:center;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
            </td>
          </tr>
          

          <tr style='mso-height-source:userset;height:30pt;'>
            <td colspan="16" rowspan="1" style='font-family:calibri;font-size:11pt;vertical-align:middle;text-align:left;'>
              <b>Explanation of estimation method(s)</b> - 3000 character limit For any <b>estimated counts</b>, please describe the methods used to determine the number of participants.
            </td>
          </tr>

          <tr style='mso-height-source:userset;height:80pt;'>
            <td colspan="16" rowspan="5" style='font-family:calibri;font-size:10pt;vertical-align:middle;text-align:left;'>
              <span style='font-weight:bold;'>
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='6']/Column[@ColumnOrder='1']/@TextValue"/>
              </span>
            </td>
          </tr>

          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
          
          
          
          <!--ITEM 3-->

  <tr >
    <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white;mso-pattern:auto none;'>ITEM 3</td>
    <td colspan="15" style='font-family:Arial;font-size:10pt;font-weight:bold;background:silver;mso-pattern:auto none;'>
      Direct Education - information on participation by race and ethnicity
    </td>
  </tr>


  <tr style='mso-height-source:userset;height:40pt;'>
    <td colspan="16" rowspan="3" style='font-size:11pt;'>
      <b>Number of unduplicated SNAP-Ed participants by race and ethnicity:</b><br/>
      As in Item 2, a row may have both <b>actual counts</b> and <b>estimated counts</b>. <b>Actual counts</b> should be used whenever people self-identify.<br/>
      <b>Estimated counts</b> are appropriate in certain cases, such as when individuals do not identify with a specific race and are assigned one or more than one for reporting purposes.
    </td>
  </tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
        
          
  <tr>
    <td colspan="8" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;background:silver;mso-pattern:auto none;'></td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;background:silver;mso-pattern:auto none;'>Actual Count of SNAP-Ed Participants</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;background:silver;mso-pattern:auto none;'>Estimated Count of SNAP-Ed Participants</td>
  </tr>


  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="3" rowspan="2" style='font-weight:bold;font-size:11pt;text-align:left;'>Ethnicity</td>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>Hispanic/Latino</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>Non-Hispanic/Latino</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="3" rowspan="5" style='font-weight:bold;font-size:11pt;text-align:left;'>Race (select one or more)</td>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>American Indian or Alaska Native</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>Asian</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>Black or African American</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>Native Hawaiian or Other Pacific Islander</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="5" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:left;'>White</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="8" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:right;'>Total</td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" rowspan="1" style='font-weight:bold;font-size:11pt;text-align:center;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
          
          
          
  <!--ITEM4-->

  <tr>
    <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white;mso-pattern:auto none;'>ITEM 4</td>
    <td colspan="15" style='font-family:Arial;font-size:10pt;font-weight:bold;background:silver;mso-pattern:auto none;'>Direct Education - characterizing education session format, delivery, time, and use of interactive multimedia</td>
  </tr>


  <tr style='mso-height-source:userset;height:40pt;'>
    <td colspan="16" rowspan="3" style='font-family:arial;font-size:10pt;vertical-align:top;tetx-align:left'>
      <b>Programming details:</b><br/>
      <b>Interactive multimedia</b> integrates text, audio, graphics, still images, and moving pictures into one computer-controlled, multimedia product that provides an individualized educational experience based on a participant's input.
    </td>   
  </tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>


  <tr style='mso-height-source:userset;height:40pt;'>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>Format</td>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>A. Number Delivered</td>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>B. Time Range per Session (in minutes)</td>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>C. Number of Sessions Delivered Using Interactive Multimedia</td>
  </tr>


  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>1. Single session</td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='15']/Column[@ColumnOrder='2']/@TextValue"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>2. Series of 2 to 4 sessions</td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>-->
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='2']/@TextValue"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>3. Series of 5 to 9 sessions</td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>-->
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='2']/@TextValue"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>4. Series of 10 or more sessions</td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>-->
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='2']/@TextValue"/>
    </td>
    <td colspan="4" style='font-size:11pt;font-weight:bold;text-align:center;vertical-align:middle;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:40pt;'>
    <td colspan="16" rowspan="2" style='font-size:11pt;font-weight:bold;'>
      Note: The remaining items in this form collect data on all three types of interventions, specifically direct education (denoted by DE), social marketing (denoted by SM), and policy, systems, and environmental changes (denoted by PSE).
    </td>
  </tr>
  <tr>
    <td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td>
  </tr>

         
          
 <!--ITEM5-->
          
<tr>
  <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white;mso-pattern:auto none;'>ITEM 5</td>
  <td colspan="15" style='font-family:Arial;font-size:11pt;font-weight:bold;background:silver;mso-pattern:auto none;'>Interventions - characterizing implementation</td>
</tr>

<tr style='mso-height-source:userset;height:40pt;'>
  <td colspan="16" rowspan="2" style='font-size:11pt;'>
    Codes for this item are provided on the next three pages.<br/>
    Indirect education is captured in Column I, and you can leave the column blank (have no codes for it) if indirect education is not used.
  </td>
</tr>
<tr>
  <td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td>
</tr>

  <tr style='mso-height-source:userset;height:60pt;'>
    <td colspan="2" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>A. Name or Descriptive Title for the Intervention</td>
    <td colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>B. Intervention Types(s) (DE, SM and/or PSE) <i>(Select All That Apply)</i></td>
    <td colspan="2" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>C. Year</td>
    <td colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>D. Implementation Stage(<i>Use Codes</i>)</td>
    <td colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>E. Priority Population(s) (<i>Use Codes</i>)</td>
    <td colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>F. Estimated Number of SNAP-Ed Participants Reached</td>
    <td colspan="5" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>G. Data Sources (<i>Select All That Apply</i>)</td>
    <td colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>H. Intervention Settings(<i>Use Codes</i>) and Number of Sites Per Setting</td>
    <td colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>I. Indirect Intervention Channels (<i>Use Codes</i>)</td>
    <td colspan="1" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:top;text-align:left'>J. Intervention Topic(s)</td>
  </tr>


  <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19']">
    <xsl:sort select="@SortOrder + 10000"/>
    <xsl:call-template name="printInterventions">
      <xsl:with-param name="mySortOrder" select="@SortOrder"/>
    </xsl:call-template>
  </xsl:for-each>


  <tr style='mso-height-source:userset;height:40;'>
    <td colspan="16" style='font-family:calibri;font-size:11pt;'>
      <b>Explanation of reach calculations and any assumptions made - 5000 word limit</b><br/>
      Please provide a brief description of the estimated reach for each intervention, including methods used and any assumptions made.
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:60pt;'>
    <td colspan="16" rowspan="5" style='font-family:calibri;font-size:11pt;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='20']/Column[@ColumnOrder='1']/@TextValue"/>
    </td>
  </tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>
  <tr><td style='border-left:none;border-right:none;border-bottom:none;border-top:none;'></td></tr>


  <tr ><td colspan="16" style='font-size:11pt;font-weight:bold;'></td></tr>
          
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>Codes for Item 5</b></td></tr>
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column C</b>, enter the year of the intervention (for the year on which you are reporting) out of the projected lifespan, while including</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>planning and development phases. If an intervention, such as a PSE, will be an ongoing program, do not include an end year.</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><i>Example: If you are reporting on the first year of a three-year social marketing campaign, record “1 out of 3.”</i></td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column D</b>, use the following codes (select all that apply):</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>P</b> = Planning (for social marketing, this includes market and formative research)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>D</b> = Developing (for social marketing, this includes campaign/materials design and consumer testing)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>I</b> = Implementing</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>T and E</b> = Tracking and evaluation</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column E</b>, enter <b>all</b> of the appropriate codes describing the priority population (target audience) for the intervention.</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>Ethnicity: <b>H/L</b> = Hispanic/Latino</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>N</b> = Non-Hispanic/Latino</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>Race: <b>AI/AN</b> = American Indian or Alaska Native</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>A</b> = Asian</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>B</b> = Black or African American</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>NH/PI</b> = Native Hawaiian or Other Pacific Islander</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>W</b> = White</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>Sex: <b>F</b> = Female</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>M</b> = Male</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>Age: <b>AA </b>= All ages</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>&lt;5</b>= less than 5 years</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>5-17 </b>= 5 to17 years</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>18-59 </b>= 18 to 59 years</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>&gt;60 </b>= 60 years or older</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column F,</b> interventions that only consist of direct education <b>do not</b> require a response here. Item 2 data will be used.</td></tr>
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column G,</b> for each type of communication channel and event, enter all of the applicable codes for the source(s) of the data used</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>to tabulate the estimate.</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>C</b> = Commercial market data on audience size</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>S</b> = Survey of target audience</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>V</b> = Visual estimate</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>O</b> = Other</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column H,</b> use the intervention setting codes on the next page and follow it with the number of sites per setting.</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><i>Example: If an intervention was carried out in 2 congregate meal sites, you would report “A, 2.” </i></td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column I</b>, use <b>all of the codes</b> corresponding to the indirect intervention channels used in each campaign</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>A</b> = Articles</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>B</b> = Billboards, bus/van wraps, or other signage</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>C</b> = Calendars</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>E</b> = Electronic materials (e.g. email and electronic newsletters or mailings/text messaging)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>H</b> = Hard copy materials (e.g. fact sheets, flyers, pamphlets, activity books, posters, banners, postcards, recipe cards, or newsletters for mailings)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>N</b> = Nutrition education reinforcement items (e.g., pens, pencils, wallet reference cards, magnets, door hangers, and cups with nutrition messages)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>P</b> = Point-of-sale or distribution signage (e.g., displays or window clings in retail stores)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>R</b> = Radio public service announcement</td></tr>    
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>S</b> = Social media (e.g., Facebook, Twitter, Pinterest, and blogs)</td></tr>
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>T</b> = TV public service announcement</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>V</b> = Videos (includes CD, DVD, and online video sites like YouTube)</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>W</b> = Websites</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>O10</b> = Other – please specify:</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'>For <b>Column J</b>, use the intervention topic codes and select <b>all</b> that apply.</td></tr>     
 <tr><td colspan="16" style='font-family:calibri;font-size:11pt;'><b>Setting Codes for Item 5</b></td></tr>  
                   
          

  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;'>Type of Setting by Domain</td></tr>
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Eat</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>A.&#160;&#160;&#160;&#160;&#160;Congregate meal sites/senior nutrition centers</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>B.&#160;&#160;&#160;&#160;&#160;Fast food chains</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>C.&#160;&#160;&#160;&#160;&#160;Mobile vending/food trucks</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>D.&#160;&#160;&#160;&#160;&#160;Restaurants</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>E.&#160;&#160;&#160;&#160;&#160;Soup kitchens</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>F.&#160;&#160;&#160;&#160;&#160;USDA Summer Meals sites1</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O1. Other places people go to eat:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Learn</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>G.&#160;&#160;&#160;&#160;&#160;Before- and after-school programs</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>H.&#160;&#160;&#160;&#160;&#160;Early care and education facilities (includes child care centers and day care homes as well as Head Start, preschool, and pre-kindergarten programs)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>I.&#160;&#160;&#160;&#160;&#160;Extension offices</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>J.&#160;&#160;&#160;&#160;&#160;Family resource centers</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>K.&#160;&#160;&#160;&#160;&#160;Libraries</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>L.&#160;&#160;&#160;&#160;&#160;Mobile education sites</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>M.&#160;&#160;&#160;&#160;&#160;Schools (K-12, elementary, middle, and high)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>N.&#160;&#160;&#160;&#160;&#160;Schools (colleges and universities)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O.&#160;&#160;&#160;&#160;&#160;WIC clinics2</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O2.&#160;&#160;&#160;&#160;&#160;Other places people go to learn:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Live</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>P.&#160;&#160;&#160;&#160;&#160;Emergency shelters and temporary housing sites</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>Q.&#160;&#160;&#160;&#160;&#160;Faith-based centers/places of worship</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>R.&#160;&#160;&#160;&#160;&#160;Health care clinics and hospitals</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>S.&#160;&#160;&#160;&#160;&#160;Indian reservations</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>T.&#160;&#160;&#160;&#160;&#160;Individual homes or public housing sites</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>U.&#160;&#160;&#160;&#160;&#160;Group living arrangements/residential treatment centers</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O3.&#160;&#160;&#160;&#160;&#160;Other settings where people live or live nearby:</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Play</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>V.&#160;&#160;&#160;&#160;&#160;Bicycle and walking paths</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>W.&#160;&#160;&#160;&#160;&#160;Community and recreation centers</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>X.&#160;&#160;&#160;&#160;&#160;State/county fairgrounds</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>Y.&#160;&#160;&#160;&#160;&#160;Gardens (community/school)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>Z.&#160;&#160;&#160;&#160;&#160;Parks and open spaces</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O4.&#160;&#160;&#160;&#160;&#160;Other places people go to play:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Shop</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>AA.&#160;&#160;&#160;&#160;&#160;Farmers markets</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>BB.&#160;&#160;&#160;&#160;&#160;Food assistance sites, food banks, and food pantries</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>CC.&#160;&#160;&#160;&#160;&#160;FDPIR distribution sites3</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>DD.&#160;&#160;&#160;&#160;&#160;Small food stores (≤3 registers)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>EE.&#160;&#160;&#160;&#160;&#160;Large food stores and retailers (4+registers)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O5.&#160;&#160;&#160;&#160;&#160;Other places people go to shop for or access food:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;font-weight:bold;text-align:center;background:silver;mso-pattern:auto none;'>Work</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>FF.&#160;&#160;&#160;&#160;&#160;Adult education, job training, TANF,4 and veteran services sites</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>GG.&#160;&#160;&#160;&#160;&#160;Military bases</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>HH.&#160;&#160;&#160;&#160;&#160;SNAP offices</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>II.&#160;&#160;&#160;&#160;&#160;Worksites with low-wage workers</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O6.&#160;&#160;&#160;&#160;&#160;Other places people go to work:</td></tr>
          
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>1Sites that administer the Summer Food Service Program</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>2Sites that offer activities as part of the Special Supplemental Nutrition Program for Women, Infants, and Children</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>3Sites where food for the Food Distribution Program on Indian Reservations is distributed</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>4Sites that administer the Temporary Assistance for Needy Families program</td></tr>
  <tr><td colspan="16" style='font-family:arial;font-size:10pt;text-align:left;'><b>Intervention Topic Codes for Item 5</b></td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'><u>Individual knowledge and skills</u></td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>A. MyPlate food groups and portions for a healthy eating pattern</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>B. Food shopping and resource management</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>C. Food preparation/cooking and food safety</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>D. Promoting and maintaining a healthy weight</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>E. Prevention of obesity, diabetes, and other chronic diseases</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O7. Other – please specify:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'><u>Individual behaviors</u></td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>Food and beverage consumption:</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>F. Fruits and vegetables</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>G. Whole grains</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>H. Dairy (including low-fat/fat-free milk and/or fortified soy beverages)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>I. Protein foods (including seafood; lean meats and poultry; eggs; nuts; seeds; and soy products)</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>J. Healthy fats and oils</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>K. Fiber-rich foods</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>L. Water</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>M. Limiting added sugars</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>N. Limiting saturated fats</td></tr>
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O. Limiting sodium</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'><u>Engagement in physical activity</u></td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>P. Active commuting (e.g., walking and bicycling)</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>Q. Participation in sports and recreational activities (e.g., tennis and swimming)</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>R. Reducing sedentary activities and screen time (e.g., decreasing the playing of computer games and TV viewing)</td></tr>  
  <tr><td colspan="16" style='font-size:9pt;text-align:left;'>O8. Other – please specify:</td></tr>  
          
          
          <!-- ITEM6 -->         
     
          

<tr>
  <td  colspan="1" style='font-family:Arial;font-size:10pt;font-weight:bold;background:black;color:white;mso-pattern:auto none;'>ITEM 6</td>
  <td colspan="15" style='font-family:Arial;font-size:10pt;font-weight:bold;background:silver;mso-pattern:auto none;'>Partnerships - entities that receive no direct SNAP-Ed funding but are involved in SNAP-Ed programs</td>
</tr>

<tr style='mso-height-source:userset;height:60pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:left;border-top:1px solid;border-right:1px solid;border-bottom:1px solid'>Partner Title</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:left;border-top:1px solid;border-right:1px solid;border-bottom:1px solid'>A. Number of Partners You Work With this Reporting Year</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:left;border-top:1px solid;border-right:1px solid;border-bottom:1px solid'>B. Assistance Received If Applicable(<i>Use Codes)</i></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:left;border-top:1px solid;border-right:1px solid;border-bottom:1px solid'>C. Assistance Provided If Applicable(<i>Use Codes)</i></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:bottom;text-align:left;border-top:1px solid;border-right:1px solid;border-bottom:1px solid'>D. Intervention Type(s) With Partner's Involvement (DE, SM, and/or PSE)(<i>Select All That Apply</i>)</td>            
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Agricultural organizations (includes farmers markets)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='21']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21']/Column[@ColumnOrder='7']/@TextValue"/></td>
  
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Chefs/culinary institutes</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='22']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>City and regional planning groups</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='23']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Early care and education facilities (includes child care centers and day care homes as well as Head Start, preschool, and pre-kindergarten programs)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='24']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='24']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='24']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='24']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Faith-based groups</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='25']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='25']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='25']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='25']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Food banks/food pantries</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='26']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='26']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='26']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='26']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Food stores (convenience stores, grocery stores, supermarkets, etc.)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='27']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='27']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='27']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='27']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Foundations/philanthropy organizations/nonprofits</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='28']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Government program/agency (Federal, State, local, etc.)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='29']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='29']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='29']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='29']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Hospitals/healthcare organizations (includes health insurance companies)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='30']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='30']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='30']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='30']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Human services organizations</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='31']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Indian Tribal Organizations</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='32']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Labor/workforce development groups</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='33']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Media/advertising groups</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='34']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='34']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='34']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='34']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Parks and recreation centers</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='35']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='35']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='35']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='35']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Public health organizations</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='36']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='36']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='36']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='36']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Restaurants</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='37']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='37']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='37']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='37']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Schools (preschools, K-12, elementary, middle, and high)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='38']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Schools (colleges and universities)</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='39']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='39']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='39']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='39']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Transportation groups</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='40']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='40']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='40']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='40']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Worksites</td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='41']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="2" style='font-family:calibri;font-size:11pt;font-weight:bold;'>Other (please specify):</td>
  <td  colspan="2" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42']/Column[@ColumnOrder='1']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='42']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>
<tr style='mso-height-source:userset;height:40pt;'>
  <td  colspan="4" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:right'><b>Total</b></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='43']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>                                                                                        
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43']/Column[@ColumnOrder='3']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43']/Column[@ColumnOrder='5']/@TextValue"/></td>
  <td  colspan="3" style='font-family:calibri;font-size:11pt;font-weight:bold;vertical-align:middle;text-align:center;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43']/Column[@ColumnOrder='7']/@TextValue"/></td>
</tr>


          
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'><b>Codes for Item 6</b></td></tr> 
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>For <b>Column B</b>, enter one or more of the following codes that describe the type of assistance <b>received from</b> partner entities.</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>For <b>Column C</b>, enter one or more of the following codes that describe the type of assistance <b>provided to</b> partner entities. Note that there is a category for “Other” types of support not covered.</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>A = Advertising (includes marketing) C = Consulting</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>D = Development</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>E = Evaluation and tracking F = Funding</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>H = Human resources (*staff or staff time)</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>I = Program implementation (e.g. food and beverage standards) M = Materials (publications, supplies, etc.)</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>P = Planning</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>R = Recruitment (includes program outreach)</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>S = Space (e.g., facility or room where programs take place)</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>T = Technical services (e.g. a videographer producing videos for local SNAP offices) </td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>O9 = Other - please specify:</td></tr>   
<tr><td colspan="16" style='font-family:arial;font-size:9pt;text-align:left'>*Staff members include professionals, paraprofessionals, and volunteers when applicable.</td></tr>   

          
          
        </table>

      </body>
    </html>

  </xsl:template>

  <xsl:template name="printInterventions">

    <xsl:param name="mySortOrder" />
    <tr style='mso-height-source:userset;'>      
      <td colspan="2" style='font-weight:bold;font-size:10pt;vertical-align:middle;text-align:left;mso-number-format:"\@";'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='1']/@TextValue" /></td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;vertical-align:middle;text-align:left;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='2']/@TextValue" /></td>
      <td colspan="2" style='font-weight:bold;font-size:10pt;vertical-align:middle;text-align:left;'>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='3']/@TextValue,'#,##0','number')" />&#160;Of&#160; 
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='4']/@TextValue,'#,##0','number')" />
      </td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='5']/@TextValue"/></td>
      <td colspan="4" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;mso-number-format:"\@";'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='6']/@TextValue" /></td>     
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:right;vertical-align:bottom;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='7']/@TextValue,'#,##0','number')" /></td>
      <td colspan="5" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='8']/@TextValue" /></td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='9']/@TextValue" />&#160;</td>
      <td colspan="3" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='16']/@TextValue" />&#160;</td>
      <td colspan="1" style='font-weight:bold;font-size:10pt;text-align:left;vertical-align:bottom;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='19' and @SortOrder=$mySortOrder]/Column[@ColumnOrder='18']/@TextValue" /></td>
    </tr>
  </xsl:template>
  

</xsl:stylesheet>