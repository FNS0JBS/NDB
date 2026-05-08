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
  <xsl:variable name = "showColNumber">20</xsl:variable>
  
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
	margin:.5in .0in .5in .0in;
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
	width:717.2pt}
tr
	{mso-height-source:userset;
	height:16.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:6pt;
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
</xsl:text>
            <xsl:choose>
              <xsl:when test="$showColNumber = 20">
                <xsl:text disable-output-escaping="yes">
      &lt;x:Print>
      &lt;x:Scale>94&lt;/x:Scale>
</xsl:text>
              </xsl:when>
              <xsl:otherwise>
                <xsl:text disable-output-escaping="yes">
      &lt;x:Print>
  &lt;x:FitToPage/>
</xsl:text>
              </xsl:otherwise>
            </xsl:choose>
            <xsl:text disable-output-escaping="yes">
       &lt;x:ValidPrinterInfo/>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
</xsl:text>
            <xsl:choose>
              <xsl:when test="$showColNumber = 20">
                <xsl:text disable-output-escaping="yes">
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>40&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
 &lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$X$74&lt;/x:Formula>
 &lt;/x:ExcelName>
</xsl:text>
              </xsl:when>
            </xsl:choose>
            <xsl:text disable-output-escaping="yes">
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
</xsl:text>
            <xsl:choose>
              <xsl:when test="$showColNumber = 20">
                <xsl:text disable-output-escaping="yes">
      &lt;x:Print>
      &lt;x:Scale>90&lt;/x:Scale>
</xsl:text>
              </xsl:when>
              <xsl:otherwise>
                <xsl:text disable-output-escaping="yes">
      &lt;x:Print>
  &lt;x:FitToPage/>
</xsl:text>
              </xsl:otherwise>
            </xsl:choose>
            <xsl:text disable-output-escaping="yes">
       &lt;x:ValidPrinterInfo/>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
</xsl:text>
            <xsl:choose>
              <xsl:when test="$showColNumber = 20">
                <xsl:text disable-output-escaping="yes">
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>40&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
 &lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$X$74&lt;/x:Formula>
 &lt;/x:ExcelName>
</xsl:text>
              </xsl:when>
            </xsl:choose>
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
        <xsl:choose>
          <xsl:when test="$showColNumber = 20">
            <xsl:call-template name="Col20Form"/>
          </xsl:when>
          <xsl:when test="$showColNumber = 2">
            <xsl:call-template name="Col2Form"/>
          </xsl:when>
        </xsl:choose>

      </body>
    </html>

  </xsl:template>

  <!--			 printFormHead 						-->
  <xsl:template name="printFormHead">

    <tr style='mso-height-source:userset;height:19.5pt;'>
      <td colspan="24" style='border-top:none;border-left:none;border-right:none;'>
        <div align="right">
          <b>FORM APPROVED OMB NO. 0584-0067</b>
          <br>Expiration Date: 12/31/2011</br>
        </div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:20.2pt;'>
      <td rowspan = "2" colspan="4" style='border-top: 2pt solid;vertical-align:middle;font-weight:bold;font-size:10.0pt;text-align:center;border-left:none;'>FINANCIAL STATUS REPORT</td>
      <td colspan="11" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'><b>1. FEDERAL AGENCY &amp; ORGANIZATIONAL ELEMENT TO WHICH REPORT IS SUBMITTED</b></td>
      <td colspan="3" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'><b>FEDERAL GRANT OR OTHER NUMBER</b></td>
      <td colspan="6" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-right:none;'><b>2. FISCAL YEAR</b></td>
    </tr>
    <tr style='mso-height-source:userset;height:22.2pt;'>
      <td colspan="11" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>FOOD AND NUTRITION SERVICE, USDA</td>
      <td colspan="3" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>
        Letter of Credit <br/>No. 12-35-
      </td>
      <td colspan="6" style='mso-number-format:"\@";font-weight:bold;border-top:none;border-right:none;'>
        <br/>&#160;&#160;&#160;&#160;&#160;&#160;
        <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:17pt;'>
      <td colspan="4" style='border-top: 1.2pt solid;border-left:none;border-bottom:none;'>
        <b>3. RECIPIENT ORGANIZATION</b> (Name and complete address, including
        <br/>&#160;&#160;&#160;&#160; ZIP code. Also enter assigned State code.)
      </td>
      <td colspan="6" style='border-top: 1.2pt solid;border-bottom:none;'><b>4. AGENCY DUNS NUMBER</b></td>
      <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;'>
        <b>5. RECIPIENT ACCOUNT NUMBER OR
        <br/> &#160;&#160;&#160;&#160;IDENTIFYING NUMBER</b>
      </td>
      <td colspan="3" style='border-top: 1.2pt solid;border-bottom:none;'><b>6. FINAL REPORT</b></td>
      <td colspan="6" style='border-top: 1.2pt solid;border-right:none;border-bottom:none;'><b>7. BASIS</b></td>
    </tr>
    <tr style='mso-height-source:userset;height:10pt;'>
      <td rowspan="3" colspan="4" style='font-weight:bold;border-left:none;border-top:none;'>
        <br/>
        &#160;&#160;&#160;&#160;&#160;
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
        <br/>
        &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
        &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
      </td>
      <td colspan="6" style='border-top:none;'>
        &#160;&#160;&#160;&#160;&#160;<b>
          <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/>
        </b>
      </td>
      <td colspan="5" style='mso-number-format:"\@";font-weight:bold;border-top:none;'>
        &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
      </td>
      <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
      <!--<td colspan="3" style='border-top:none;text-align:center;'>
        <xsl:if test="/Submissions/Submission/IsFinal=1">
          <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ NO
        </xsl:if>
        <xsl:if test="/Submissions/Submission/IsFinal=0">
          ___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
        </xsl:if>
      </td>-->
      <td colspan="3" style='border-top:none;text-align:center;'>
        <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Final'">
          <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ NO
        </xsl:if>
        <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName!='Final'">
          ___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
        </xsl:if>
      </td>
      <td colspan="6" style='border-top:none;border-right:none;text-align:center;'>___CASH &#160;&#160;&#160;&#160;&#160;&#160;&#160;___ ACCRUAL</td>
    </tr>
    <tr style='mso-height-source:userset;height:8.5pt;'>
      <td colspan="11" style='font-weight:bold;text-align:center;'>8. PROJECT/GRANT PERIOD </td>
      <td colspan="9" style='font-weight:bold;border-right:none;text-align:center;'>9. PERIOD COVERED BY THIS REPORT </td>
    </tr>


    <tr style='mso-height-source:userset;height:19.8pt;'>
      <td colspan="11" style='mso-number-format:"\@";vertical-align:middle;text-align:center;'>
        FY <b>
          <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
        </b>
      </td>

      <!-- <xsl:choose>
	    <xsl:when test="/Submissions/Submission/Program/@ProgramId='WIC'">
	    	Second<br/>Year
	    </xsl:when>
	    <xsl:otherwise>
	    	This<br/>Period
	    </xsl:otherwise>
	    </xsl:choose>-->
      <xsl:variable name="ForCYMonth" select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
      <xsl:variable name="OnCYMonth" select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>




      <td colspan="9" style='mso-number-format:"\@";vertical-align:middle;text-align:center;border-right:none;'>
        Quarter <b>
          <xsl:choose>
            <xsl:when test="$ForCYMonth != $OnCYMonth">
              <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter + 4"/>
            </xsl:when>
            <xsl:otherwise>
              <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
            </xsl:otherwise>
          </xsl:choose>

          <!--	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/OnCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>-->
        </b>, FY <b>
          <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
          <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
          <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
        </b>,
        <b>
          <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
        </b>,
        Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
        <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
        of <b><xsl:value-of select="/Submissions/Submission/TotalRevision"/></b>
      </td>
    </tr>



  </xsl:template>

  <!--			 printFormFoot 						-->
<xsl:template name="printFormFoot">
	<xsl:param name="currPageNumber"/>
	<xsl:param name="totalPageNumber"/>
  <tr style='mso-height-source:userset;height:12.75pt;'>
    <td colspan ="1" style='vertical-align:bottom;border-left:none;border-bottom:none;font-weight:bold;'>11. INDIRECT</td>
    <td colspan ="2" style='vertical-align:bottom;'>a. TYPE</td>
    <td colspan ="3" style='vertical-align:bottom;'>b. RATE</td>
    <td colspan ="3" style='vertical-align:bottom;'>c. PERIOD FROM</td>
    <td colspan ="4" style='vertical-align:bottom;' >PERIOD TO</td>
    <td colspan ="2" style='vertical-align:bottom;'>d. BASE</td>
    <td colspan ="4" style='vertical-align:bottom;'>e. AMOUNT CHARGED</td>
    <td colspan ="5" style='vertical-align:bottom;border-right:none;'>f. FEDERAL SHARE</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.75pt;'>
    <td colspan ="1" style='vertical-align:bottom;border-left:none;border-bottom:none;font-weight:bold;'>&#160;&#160;&#160;&#160;EXPENSE</td>
    <td colspan ="2" style='text-align:left;'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A1']/Column[@ColumnOrder='1']/@Value = 1">
        Provisional
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A1']/Column[@ColumnOrder='1']/@Value = 2">
          Predetermined
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A1']/Column[@ColumnOrder='1']/@Value = 3">
          Final
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A1']/Column[@ColumnOrder='1']/@Value = 4">
          Fixed
        </xsl:when>
        <xsl:otherwise>
          
        </xsl:otherwise>
      </xsl:choose> 
      
    </td>
    <td colspan="3" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11B1']/Column[@ColumnOrder='1']/@Value"/>
    </td>

    <td colspan="3" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11C11']/Column[@ColumnOrder='1']/@TextValue"/>
      </span>
    </td>
    <td colspan="4" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11C21']/Column[@ColumnOrder='1']/@TextValue"/>
      </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11D1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11E1']/Column[@ColumnOrder='1']/@Value"/>
    </td>
    <td colspan="5" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11F1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>

 </tr>
  <tr style='mso-height-source:userset;height:12.75pt;'>
    <td colspan ="1" style='vertical-align:bottom;border-left:none;border-bottom:none;font-weight:bold;'></td>
    <td colspan ="2" style='text-align:left;'>
      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A2']/Column[@ColumnOrder='1']/@Value = 1">
          Provisional
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A2']/Column[@ColumnOrder='1']/@Value = 2">
          Predetermined
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A2']/Column[@ColumnOrder='1']/@Value = 3">
          Final
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A2']/Column[@ColumnOrder='1']/@Value = 4">
          Fixed
        </xsl:when>
        <xsl:otherwise>

        </xsl:otherwise>
      </xsl:choose>

    </td>
    <td colspan="3" style='border-bottom:none;color:blue;font-weight:bold;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11B2']/Column[@ColumnOrder='1']/@Value"/>
    </td>

    <td colspan="3" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11C12']/Column[@ColumnOrder='1']/@TextValue"/>
      </span>
    </td>
    <td colspan="4" style='border-bottom:none;'>
      <span style='font-weight:bold;color:blue'>
        &#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11C22']/Column[@ColumnOrder='1']/@TextValue"/>
      </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11D2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11E2']/Column[@ColumnOrder='1']/@Value"/>
    </td>
    <td colspan="5" style='border-bottom:none;vertical-align:middle;text-align:right;color:blue;font-weight:bold;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11F2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td> 
  </tr>
  <tr style='mso-height-source:userset;height:12.75pt;'>
    <td colspan ="9" style='background:silver;mso-pattern:auto none;border-left:none;'>&#160;&#160;&#160; </td>
    <td colspan ="4" style='vertical-align:bottom;' >g. TOTALS</td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:right;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11GD']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="4" style='border-bottom:none;mso-number-format:"#,##0.000000_);\(#,##0.000000\)'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11GE']/Column[@ColumnOrder='1']/@Value"/>
    </td>
    <td colspan="5" style='border-bottom:none;vertical-align:middle;text-align:right;border-right:none;'>
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11GF']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <!--<tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='vertical-align:bottom;border-left:none;border-bottom:none;'>11. INDIRECT</td>
    <td colspan="10" style='text-align:left;'>a. TYPE OF RATE <br/>
    	<xsl:choose>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 1">
			    &#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>PROVISIONAL
			    &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 2">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
			     PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 3">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
			     FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 4">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; 
			    <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> FIXED
    		</xsl:when>
    		<xsl:otherwise>
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:otherwise>
    	</xsl:choose>
    </td>
    <td colspan="4" style='border-bottom:none;'>13. CERTIFICATION</td>
    <td colspan="4" rowspan="5" style='border-bottom:none;padding-left:1pt;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL</td>
    <td colspan="5" rowspan="5" style='border-bottom:none;border-right:none;padding-left:1pt;'>DATE REPORT SUBMITTED
    	<br/> <br/>
    	<span style='text-align:left;font-weight:bold;'>
    	 &#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='border-left:none;border-top:none;border-bottom:none;padding-left:12pt'>EXPENSE </td>
    <td style='border-bottom:none;'>b. RATE    </td>
    <td colspan="4" style='border-bottom:none;'>c. BASE    </td>
    <td colspan="2" style='border-bottom:none;'>d. TOTAL AMOUNT    </td>
    <td colspan="3" style='border-bottom:none;'>e. FEDERAL SHARE   </td>
    <td colspan="4" rowspan="7" style='border-top:none;'>I certify to the best of my knowledge and belief 
      that this report is correct and complete and that all outlays and unliquidated 
      obligations are for the purposes set forth in the award documents.</td>
  </tr>-->
  <!--<tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='border-left:none;border-top:none;'>&#160;</td>
    <td style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='1']/@Value,'0.######','number')"/>
	</td>
    <td colspan="4" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
    <td colspan="2" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11D']/Column[@ColumnOrder='1']/@Value,'0.######','number')"/>
	</td>
    <td colspan="3" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11E']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
  </tr>-->
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="11" style='border-left:none;border-bottom:none;'><b>12. REMARKS:</b> Attach any explanation deemed necessary or information 
      required by Federal sponsoring agency in</td>
    <td colspan="3" style='border-bottom:none;'><b>13. CERTIFICATION:</b></td>
    <td colspan="5" rowspan ="3"  style='border-bottom:none;padding-left:1pt;'>SIGNATURE OF AUTHORIZED CERTIFYING <br>OFFICIAL</br></td>
    <br/>
    <br/>
    <td colspan="5" rowspan ="3" style='border-bottom:none;border-right:none;padding-left:1pt;'>
      DATE REPORT SUBMITTED
      <br/> <br/>
      <span style='text-align:left;font-weight:bold;'>
        &#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/SignDate"/>
      </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:18.5pt;'> 
    <td colspan="11" style='border-left:none;border-top:none;padding-left:12pt;padding-top:0pt;vertical-align:top;'>
    	compliance with governing legislation. <br/>
    	<b><xsl:value-of select="/Submissions/Submission/Remarks"/></b>
    </td>
    <td colspan="4" rowspan="4" style='border-bottom:none;'>
      I certify to the best of my knowledge and belief
      that this report is correct and complete and that all outlays and unliquidated
      obligations are for the purposes set forth in the award documents.
    </td>
    
  </tr>
  
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-left:none;'>STAMP DATE</td>
    <td colspan="4" style=''>LAST UPDATED BY</td>
    <td colspan="4" style=''>LAST UPDATE ON</td>
    <!--<td colspan="4" style='border-right:none;border-bottom:none;'></td>-->
    <!--<td style='border-right:none;'>NAME</td>
    <td colspan="3" style='border-left:none;text-align:center;'>TITLE</td>
    <td colspan="5" style='border-right:none;text-align:center;'>TELEPHONE NO.</td>-->
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'>
    <td colspan="3" style='mso-number-format:"\@";border-top:none;border-bottom:none;border-left:none;'>
      <span style='text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/StampDate"/>
      </span>
    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>
      <span style='text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
      </span>
    </td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;border-bottom:none;'>
      <span style='text-align:left;font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
      </span>
    </td>
    
    <td colspan="2" style='border-right:none;'>NAME</td>
    <td colspan="3" style='border-left:none;text-align:left;'>TITLE</td>
    <td colspan="5" style='border-right:none;text-align:center;'>TELEPHONE NO.</td>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>
    	
    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;'>
    	
    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>

    </td>
    <!--<td colspan="3" style='border-top:none;border-left:none;border-bottom:none;'>&#160;</td>-->
    <td colspan="2" style='border-top:none;border-left:none;border-bottom:none;border-right:none;'>&#160;</td>
    <td colspan="3" style='border-top:none;border-left:none;border-bottom:none;border-right:none;'>&#160;</td>
    <td colspan="3" style='padding-left:0pt'>AREA CODE</td>
    <td colspan="2" style='border-right:none;'>NUMBER</td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'>
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>

    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>

    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;border-right:none;'>

    </td>
    <td colspan="3" style='border-top:none;border-bottom:none;'>

    </td>
    <td colspan="2" style='border-top:none;border-left:none;border-bottom:none;border-right:none;'>&#160;</td>
    <td colspan="3" style='border-top:none;border-left:none;border-bottom:none;border-right:none;'>&#160;</td>
    <td colspan="2" style=''>&#160;</td>
    <td style=''>-</td>
    <td colspan="2" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="7" style='border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;'>No further monies or other benefits may be paid out under 
      this program unless this</td>
    <td colspan="17" style='text-align:right;border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;'>NOTE: When reordering this form specify &quot;FNS-777 Child Nutrition &quot; </td>
    
  </tr>
  <tr style='mso-height-source:userset;height:12.5pt;'>
    <td colspan="7" style='border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      report is completed and filed as required by existing regulation (34 C.F.R 256)
    </td>
    <td colspan="17" style='text-align:right;border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;border-top:none;'></td>

  </tr>
  <tr style='mso-height-source:userset;height:34.0pt;'>
    <td colspan="24" style='border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      Public reporting burden for this collection of information is estimated to average 30 minutes per response, 
      including the time for reviewing instructions, searching existing data sources, gathering and maintaining 
      the data needed and completing and reviewing the collection of information.  An agency may not conduct or 
      sponsor, and a person is not required to respond to a collection of information unless it displays a currently 
      valid OMB Control Number, 0584-0067.  Send comments regarding this burden estimate or any other aspect of 
      this collection of information, including suggestions for reducing this burden, to:  
      U.S. Department of Agriculture, Food and Nutrition Services, Office of Research, Nutrition and Analysis, 
      Alexandria, VA 22302.  Do not return the completed form to this address.
    </td>    
  </tr>

  <tr style='mso-height-source:userset;height:18.5pt;'> 
    <td colspan="7" style='border:none;'>Form FNS-777 (05/09) Previous Editions are Obsolete</td>
    <td colspan="8" rowspan="2"  style='width:10px;font-size:16.0pt;font-weight:bold;border: 0pt solid;border-right:none;border-top:none;border-bottom:none;border-left:none'>
      <div align="center"> SBU </div>
    </td>
    <td colspan="9" style='text-align:right;border:none;'>
     Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/><br/> 
     Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$totalPageNumber"/></td>
  </tr>

</xsl:template>
  
  
  


  <xsl:template name="Col2Form">

    <table cellspacing="0">

      <xsl:call-template name="printFormHead"/>

      <tr style='mso-height-source:userset;height:11.5pt;'>
        <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-left:none;'>10. STATUS OF FUNDS</td>
        <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-right:none;'>
          <div align="center">FOOD STAMP PROGRAM</div>
        </td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
        <td colspan="5" style='border-bottom:none;'>01</td>
        <td colspan="5" style='border-bottom:none;'>02</td>
        <td colspan="4" style='border-bottom:none;'>03</td>
        <td colspan="7" style='border-bottom:none;border-right:none;'>04</td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
        <td colspan="5" style='border-top:none;border-bottom:none;'>CERTIFICATION</td>
        <td colspan="5" style='border-top:none;border-bottom:none;'>ISSUANCE</td>
        <td colspan="4" style='border-top:none;border-bottom:none;'>PERFORMANCE</td>
        <td colspan="7" style='border-top:none;border-bottom:none;border-right:none;'>REPORTING</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          d. Net outlays this report period <br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          e. Net outlays to date<br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          <p>
            g. Total Federal share of outlays<br/>
            <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span>
          </p>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          i. Less: Non-Federal share of unliquidated <br/>
          <span>&#160;&#160;&#160;obligations shown on line h</span>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          k. Total Federal share of outlays<br/>
          <span>&#160;&#160;&#160;and unliquidated obligations </span>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>
          l. Total cumulative amount of Federal<br/>
          <span>&#160;&#160;&#160;funds authorized</span>
        </td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
        <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
      </tr>

      <xsl:call-template name="printFormFoot">
        <xsl:with-param name="currPageNumber" select="1"/>
        <xsl:with-param name="totalPageNumber" select="1"/>
      </xsl:call-template>

    </table>
  </xsl:template>

  <!--			 printFormPageOneBodyRow 						-->
  <xsl:template name="printFormPageOneBodyRow">
    <xsl:param name="currRowNumber">-1</xsl:param>
    <xsl:param name="currColOffset">0</xsl:param>
    <xsl:param name="calculatedFlag">0</xsl:param>
    <!-- Modified by Sasikumar J for CR 3991 Release 5.26 Column 2 should display values from FY 2012 onwards-->
    <xsl:variable name="FiscalYear" select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
    <!-- Modification ends here -->
    <xsl:choose>
      <xsl:when test=	"$calculatedFlag!=1">
        
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <!-- Modified by Sasikumar J for CR 3991 Release 5.26 Column 2 should display values from FY 2012 onwards-->
        <xsl:choose>          
          <xsl:when test="$FiscalYear>=2012">
            <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
            </td>            
          </xsl:when>
          <xsl:otherwise>
            <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>            
          </xsl:otherwise>
        </xsl:choose>
        <!-- Modification ends here -->
          <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td  style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>        
        <!-- Modified by Sasikumar J for CR 3991 Release 5.26 Row N YTD should display values from FY 2012 onwards-->
        <!--<td colspan="4" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>-->
        <xsl:choose>
          <xsl:when test="$FiscalYear>=2012 and $currRowNumber='10N'">
            <td colspan="4" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
          <xsl:otherwise>
            <td colspan="4" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
          </xsl:otherwise>
        </xsl:choose>
        <!-- Modification ends here -->
      </xsl:when>
      <xsl:otherwise>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <!-- Modified by Sasikumar J for CR 3991 Release 5.26 Column 2 should display values from FY 2012 onwards-->
        <xsl:choose>
          <xsl:when test="$FiscalYear>=2012">
            <td colspan="2" style='text-align:right;vertical-align:bottom;'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
            </td>
          </xsl:when>
          <xsl:otherwise>
            <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
          </xsl:otherwise>
        </xsl:choose>
        <!-- Modification ends here -->
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td  style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="4" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        
      </xsl:otherwise>
      
    </xsl:choose>

  </xsl:template>

  <!--			 printFormPageTwoBodyRow 						-->
  <xsl:template name="printFormPageTwoBodyRow">
    <xsl:param name="currRowNumber">-1</xsl:param>
    <xsl:param name="currColOffset">0</xsl:param>
    <xsl:param name="calculatedFlag">0</xsl:param>

    <xsl:choose>
      <xsl:when test=	"$calculatedFlag!=1">

        <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+1)]/@Value,'#,##0','number')"/>
        </td>
        <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
        </td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td  style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="4" style='text-align:right;vertical-align:bottom;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+10)]/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:otherwise>
        <td colspan="2" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+1)]/@Value,'#,##0','number')"/>
        </td>
        <td colspan="2" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
        </td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td  style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;border-right:none;'>&#160;</td>
        <td colspan="4" style='text-align:right;vertical-align:bottom;border-right:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+10)]/@Value,'#,##0','number')"/>
        </td>

      </xsl:otherwise>

    </xsl:choose>

  </xsl:template>






  <!--			 Col20Form 						-->
  <xsl:template name="Col20Form">

    <table cellspacing="0">
      <col style="mso-width-source:userset;width:57.6pt"/>
      <col style="mso-width-source:userset;width:80.6pt"/>
      <col style="mso-width-source:userset;width:5.8pt"/>
      <col style="mso-width-source:userset;width:57.6pt"/>
      <col style="mso-width-source:userset;width:5.8pt"/>
      <col style="mso-width-source:userset;width:8.6pt"/>
      <col style="mso-width-source:userset;width:49.0pt"/>
      <col style="mso-width-source:userset;width:28.8pt"/>
      <col style="mso-width-source:userset;width:25.9pt"/>
      <col style="mso-width-source:userset;width:23.1pt"/>
      <col style="mso-width-source:userset;width:28.8pt"/>
      <col style="mso-width-source:userset;width:5.8pt"/>
      <col style="mso-width-source:userset;width:57.6pt"/>
      <col style="mso-width-source:userset;width:57.6pt"/>
      <col style="mso-width-source:userset;width:17.3pt"/>
      <col style="mso-width-source:userset;width:37.4pt"/>
      <col style="mso-width-source:userset;width:54.7pt"/>
      <col style="mso-width-source:userset;width:11.5pt"/>
      <col style="mso-width-source:userset;width:20.1pt"/>
      <col style="mso-width-source:userset;width:23.1pt"/>
      <col style="mso-width-source:userset;width:8.6pt"/>
      <col style="mso-width-source:userset;width:8.6pt"/>
      <col style="mso-width-source:userset;width:11.5pt"/>
      <col style="mso-width-source:userset;width:31.8pt"/>

      <xsl:call-template name="printFormHead"/>

      <tr style='mso-height-source:userset;height:11.5pt;'>
        <td colspan="3" style='font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
        <td colspan="10" style='font-size:8.0pt;font-weight:bold;border-left:none;'>
          <div align="center">CHILD AND ADULT CARE PROGRAM</div>
        </td>
        <td colspan="7" style='font-size:8.0pt;font-weight:bold;'>
          <div align="center">SUMMER PROGRAM</div>
        </td>
        <td colspan="4" style='font-size:8.0pt;font-weight:bold;border-right:none;'>
          <div align="center">ADVANCES</div>
        </td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-left:none;border-bottom:none;'>&#160;</td>
        <td colspan="2" style='border-bottom:none;'>01</td>
        <td colspan="2" style='border-bottom:none;'>02</td>
        <td colspan="2" style='border-bottom:none;'>03</td>
        <td colspan="3" style='border-bottom:none;'>04</td>
        <td style='border-bottom:none;'>05</td>
        <td style='border-bottom:none;'>06</td>
        <td colspan="2" style='border-bottom:none;'>07</td>
        <td style='border-bottom:none;'>08</td>
        <td colspan="3" style='border-bottom:none;'>09</td>
        <td colspan="4" style='border-bottom:none;border-right:none;'>10</td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>MEAL SERVICE</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SPONSOR</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>AUDIT</td>
        <td colspan="3" style='border-top:none;border-bottom:none;'>START-UP</td>
        <td style='border-top:none;border-bottom:none;'>CASH FOR</td>
        <td style='border-top:none;border-bottom:none;'>MEAL SERVICE</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SPONSOR</td>
        <td style='border-top:none;border-bottom:none;'>INSPECTION</td>
        <td colspan="3" style='border-top:none;border-bottom:none;'>STATE ADMIN.</td>
        <td colspan="4" style='border-top:none;border-right:none;border-bottom:none;'>TOTAL</td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-top:none;border-left:none;border-top:none;'>&#160;</td>
        <td colspan="2" style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="2" style='border-top:none;border-top:none;'>ADMIN.</td>
        <td colspan="2" style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="3" style='border-top:none;border-top:none;'>&amp; EXPANSION</td>
        <td style='border-top:none;border-top:none;'>COMMODITIES</td>
        <td style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="2" style='border-top:none;border-top:none;'>ADMIN.</td>
        <td style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="3" style='border-top:none;border-top:none;'>FUNDS</td>
        <td colspan="4" style='border-top:none;border-right:none;border-top:none;padding-left:0pt;'>(Add Cols. 1,2,6 &amp; 7)</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10A'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
        <xsl:call-template name ="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10B'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10C'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          d. Net outlays this report period <br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10D'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          e. Net outlays to date<br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10E'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10F'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          <p>
            g. Total Federal share of outlays<br/>
            <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span>
          </p>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10G'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10H'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          i. Less: Non-Federal share of unliquidated <br/>
          <span>&#160;&#160;&#160;obligations shown on line h</span>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10I'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10J'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          k. Total Federal share of outlays and<br/>
          <span>&#160;&#160;&#160; unliquidated obligations </span>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10K'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          l. Total cumulative amount of Federal<br/>
          <span>&#160;&#160;&#160;funds authorized</span>
        </td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10L'"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10M'"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>n. Advances Only</td>
        <xsl:call-template name="printFormPageOneBodyRow">
          <xsl:with-param name="currRowNumber" select="'10N'"/>
        </xsl:call-template>
      </tr>
      <xsl:call-template name="printFormFoot">
        <xsl:with-param name="currPageNumber" select="1"/>
        <xsl:with-param name="totalPageNumber" select="2"/>
      </xsl:call-template>


      <PageBreaks/>
      <tr style='mso-height-source:userset;height:2pt;page-break-before: always; '>
        <td colspan="24" style='border:none;'></td>
      </tr>

      <xsl:call-template name="printFormHead"/>
      <tr style='mso-height-source:userset;height:11.5pt;'>
        <td colspan="3" style='font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
        <td colspan="4" style='font-size:8.0pt;font-weight:bold;border-left:none;'>
          <div align="center">SAE</div>
        </td>
        <td colspan="7" style='font-size:8.0pt;font-weight:bold;'>
          <div align="center">SCHOOL PROGRAMS</div>
        </td>
        <td colspan="6" style='font-size:8.0pt;font-weight:bold;'>
          <div align="center">&#160;</div>
        </td>
        <td colspan="4" style='font-size:8.0pt;font-weight:bold;border-right:none;'>
          <div align="center">TOTALS</div>
        </td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-left:none;border-bottom:none;'>&#160;</td>
        <td colspan="2" style='border-bottom:none;'>11</td>
        <td colspan="2" style='border-bottom:none;'>12</td>
        <td colspan="2" style='border-bottom:none;'>13</td>
        <td colspan="3" style='border-bottom:none;'>14</td>
        <td style='border-bottom:none;'>15</td>
        <td style='border-bottom:none;'>16</td>
        <td colspan="2" style='border-bottom:none;'>17</td>
        <td style='border-bottom:none;'>18</td>
        <td colspan="3" style='border-bottom:none;'>19</td>
        <td colspan="4" style='border-bottom:none;border-right:none;'>20</td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SAE</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SAE</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SPECIAL MILK</td>
        <td colspan="3" style='border-top:none;border-bottom:none;'>SCHOOL LUNCH</td>
        <td style='border-top:none;border-bottom:none;'>SCHOOL</td>
        <td style='border-top:none;border-bottom:none;'>SCH. CASH</td>
        <td colspan="2" style='border-top:none;border-bottom:none;'>SUMMER CASH</td>
        <td style='border-top:none;border-bottom:none;'>&#160;</td>
        <td colspan="3" style='border-top:none;border-bottom:none;'>&#160;</td>
        <td colspan="4" style='border-top:none;border-right:none;border-bottom:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'>
        <td colspan="3" style='border-top:none;border-left:none;border-top:none;'>&#160;</td>
        <td colspan="2" style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="2" style='border-top:none;border-top:none;'>(FD ONLY)</td>
        <td colspan="2" style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="3" style='border-top:none;border-top:none;'>&#160;</td>
        <td style='border-top:none;border-top:none;'>BREAKFAST</td>
        <td style='border-top:none;border-top:none;'>FOR COMMOD.</td>
        <td colspan="2" style='border-top:none;border-top:none;'>FOR COMMOD.</td>
        <td style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="3" style='border-top:none;border-top:none;'>&#160;</td>
        <td colspan="4" style='border-top:none;border-right:none;border-top:none;padding-left:0pt;font-size:5.0pt;'>(Add Cols.1-9,11,13-17)</td>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10A'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10B'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10C'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          d. Net outlays this report period <br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10D'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          e. Net outlays to date<br/>
          <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10E'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10F'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          <p>
            g. Total Federal share of outlays<br/>
            <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span>
          </p>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10G'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10H'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          i. Less: Non-Federal share of unliquidated <br/>
          <span>&#160;&#160;&#160;obligations shown on line h</span>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10I'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10J'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          k. Total Federal share of outlays and<br/>
          <span>&#160;&#160;&#160; unliquidated obligations </span>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10K'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>
          l. Total cumulative amount of Federal<br/>
          <span>&#160;&#160;&#160;funds authorized</span>
        </td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10L'"/>
          <xsl:with-param name="currColOffset" select="10"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:17.9pt;'>
        <td colspan="3" style='vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
        <xsl:call-template name="printFormPageTwoBodyRow">
          <xsl:with-param name="currRowNumber" select="'10M'"/>
          <xsl:with-param name="currColOffset" select="10"/>
          <xsl:with-param name="calculatedFlag" select="1"/>
        </xsl:call-template>
      </tr>
      <tr style='mso-height-source:userset;height:10.1pt;'>
        <td colspan="7" style='font-weight:bold;vertical-align:bottom;border-left:none;border-bottom:none;'>Enter amount federal outlays &amp; unpaid obligations for special developmental</td>
        <td colspan="2" style='vertical-align:middle;text-align:center;'>SMP</td>
        <td colspan="3" style='vertical-align:middle;text-align:center;'>NSLP</td>
        <td colspan="1" style='vertical-align:middle;text-align:center;'>SBP</td>
        <td colspan="1" style='vertical-align:middle;text-align:center;'>CACFP</td>
        <td colspan="2" style='vertical-align:middle;text-align:center;'>SFSP</td>
        <td style='vertical-align:bottom;border-bottom:none;'>&#160;</td>
        <td colspan="3" style='vertical-align:bottom;border-bottom:none;'>&#160;</td>
        <td colspan="4" style='vertical-align:bottom;border-right:none;border-bottom:none;'>&#160;</td>
      </tr>
      <tr style='mso-height-source:userset;height:10.1pt;'>
        <td colspan="7" style='font-weight:bold;vertical-align:bottom;border-left:none;border-top:none;'>project funds used or obligated by program. (Amounts included in item k)</td>
        <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='14']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='15']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="1" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='16']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='17']/@Value,'#,##0','number')"/>
        </td>
        <td style='background:silver;mso-pattern:auto none;color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='18']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="3" style='background:silver;mso-pattern:auto none;color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-top:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='19']/@Value,'#,##0','number')"/>
        </td>
        <td colspan="4" style='text-align:right;vertical-align:bottom;border-right:none;border-top:none;'>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10N']/Column[@ColumnOrder='20']/@Value,'#,##0','number')"/>
        </td>
      </tr>

      <xsl:call-template name="printFormFoot">
        <xsl:with-param name="currPageNumber" select="2"/>
        <xsl:with-param name="totalPageNumber" select="2"/>
      </xsl:call-template>

    </table>
  </xsl:template>

</xsl:stylesheet>

