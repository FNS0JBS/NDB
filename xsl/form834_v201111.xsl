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
	margin:.5in .25in .5in .25in;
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
	width:687pt}
tr
	{mso-height-source:userset;
	height:24.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:9pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"\#\,\#\#0";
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
          <col style="mso-width-source:userset;width:90.0pt"/>
          <col style="mso-width-source:userset;width:100.5pt"/>
          <col style="mso-width-source:userset;width:88.5pt"/>
          <col style="mso-width-source:userset;width:40.5pt"/>
          <col style="mso-width-source:userset;width:25.5pt"/>
          <col style="mso-width-source:userset;width:21.7pt"/>
          <col style="mso-width-source:userset;width:85.5pt"/>
          <col style="mso-width-source:userset;width:71.3pt"/>
          <col style="mso-width-source:userset;width:14.3pt"/>
          <col style="mso-width-source:userset;width:16.5pt"/>
          <col style="mso-width-source:userset;width:73.5pt"/>
          <col style="mso-width-source:userset;width:30.0pt"/>
          <col style="mso-width-source:userset;width:23.3pt"/>

          <tr style='mso-height-source:userset;height:24pt;'>
            <td colspan="13" style='font-size:8.0pt;vertical-align:top;border-top:none;border-left:none;border-right:none;'>
              <div align="right">
              </div>
            </td>
          </tr>
          <tr>
            <td colspan="7" style="border-top: 2pt solid; border-bottom:none;height:30pt"></td>
            <td style="border-top:2pt solid; border-bottom:none;background-color:silver;mso-pattern:auto none;"></td>
            <td colspan="5" style="border-top:2pt solid;"></td>
          </tr>
          <tr>
            <td colspan="7" style='vertical-align:middle;border-top: none;text-align:center;border-bottom:none;'>
              <span style='font-size:12pt;font-weight:bold;'>U.S. DEPARTMENT OF AGRICULTURE</span><br />
              <span style='font-size:9pt;'>FOOD AND NUTRITION SERVICE</span><br />
              <span style='font-size:10pt;font-weight:bold;'>STATE AGENCY (NSLP/SNAP)</span><br />
              <span style='font-size:10pt;font-weight:bold;'>DIRECT CERTIFICATION RATE DATA ELEMENT REPORT</span><br />
            </td>
            <td style='vertical-align:middle;border-top: none; border-bottom:none;text-align:center;height:70pt;mso-pattern:auto none; background-color:silver;'>
              <span style='font-size:11pt;font-weight:bold'>State</span></td>
            <td style='border-top:none; border-bottom:none'></td>
            <td colspan='3' style='vertical-align:middle;border: 2px solid black; text-align:left;font-size:10pt;font-weight:bold'>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@StateName"/>
            </td>
            <td style='border-top: none; border-bottom:none;'></td>
          </tr>
          <tr>
            <td colspan='7' rowspan='5' style='text-align:left;border-top:none; border-bottom:none;font-size:9.5pt'>
              This annual interagency report collects data elements from the State agencies that administer the Supplemental Nutrition Assistance Program (SNAP) and from the State agencies that administer the National School Lunch Program (NSLP).
              <br /><br />
              A separate, completed FNS-834 report must be submitted to the Food and Nutrition Service (FNS) no later than December 1st each school year by:
              <br /><br />
              &#160;&#160;&#160;&#160;• the SNAP State agency, providing Data Element #2 below; and<br />
              &#160;&#160;&#160;&#160;• each State agency that administers the NSLP, providing Data Element #3 below.<br /><br />
              These data elements are needed to compute the Direct Certification Rate with SNAP that is required by the Food, Conservation, and Energy Act of 2008 (Public Law 110-246) and by the Richard B. Russell National School Lunch Act, as amended by the Healthy, Hunger-Free Kids Act of 2010 (Public Law 111-296) and promulgated by the regulations published on February 22, 2013, the <span style='font-style:italic;'>National School Lunch Program: Direct Certification Continuous  Improvement Plans required by the Healthy, Hunger-Free Kids Act of 2010,</span> which added a new section 7 CFR 245.12 to NSLP regulations and amended SNAP regulations at 7 CFR 272.5 to allow for this collection.
              <br /><br />
              For an understanding of the formula to calculate NSLP direct certification rate with SNAP, and to see how these data elements come into play, please refer to the reverse side of this form.
              <br />
            </td>
            <td style='border-top:none; background-color:silver; mso-pattern:auto none; height:45pt'></td>
            <td colspan='5' style='border-top:none;'></td>
          </tr>
          <tr>
            <td style='background-color:silver; border-bottom:none;mso-pattern:auto none;'></td>
            <td colspan='5' style='border-bottom:none;'></td>
          </tr>
          <tr>
            <td style='background-color:silver; border-top:none; border-bottom:none;mso-pattern:auto none;'></td>
            <td colspan='5' style='border-top:none;border-bottom:none;'></td>
          </tr>
          <!-- Row 7-->
          <tr>
            <td style='vertical-align:middle;border-top: none; border-bottom:none;text-align:center;height:70pt;mso-pattern:auto none; background-color:silver;font-size:11pt;font-weight:bold'>
              School<br />Year
            </td>
            <td style='border-bottom:none;border-top:none;'></td>
            <td colspan='3' style='vertical-align:middle;;border:2pt solid black;text-align:left;font-size:10pt;font-weight:bold;'>              
              <!--CR 25934 Release 6.11 : RChandrawat on 03/27/2015-->
              <!--<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear -1"/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>-->
              <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear "/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear+1"/>
              <!--CR 25934 Release 6.11 : RChandrawat on 03/27/2015-->
            </td>
            <td style='border-bottom:none;border-top:none'></td>
          </tr>
          <tr>
            <td style='height:80pt;background-color:silver; border-top:none;border-bottom:none;mso-pattern:auto none;'></td>
            <td colspan='5' style='border-top:none;'></td>
          </tr>
          <tr>
            <td colspan='2' style='font-size:10pt;vertical-align:middle;border-top: none; border-bottom:none;text-align:left;height:40pt;mso-pattern:auto none; background-color:silver;font-weight:bold;'>State Agency Name and Address:</td>
            <td colspan='11' style='text-align:left;vertical-align:middle;border:2pt solid black;font-size:10pt;font-weight:bold;'>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br />
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/>,
              <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/>,
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
                <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/>,
              </xsl:if>
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,
              <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
              <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
                &#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
              </xsl:if>
              
            </td>
          </tr>
          <tr>
            <td colspan='2' style='font-size:10pt;vertical-align:middle;border-top: none; border-bottom:none;text-align:left;height:40pt;mso-pattern:auto none; background-color:silver;font-weight:bold;'>Contact Information: <span style='font-weight:normal'>(Name, Title, Email, Phone)</span>
            </td>
            <td colspan='11' style='text-align:left;vertical-align:middle;border:2pt solid black;font-size:10pt;font-weight:bold;'>
              <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowOrder=11]/Column[@ColumnOrder=1]/@TextValue)>0">
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder=11]/Column[@ColumnOrder=1]/@TextValue" />,
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowOrder=12]/Column[@ColumnOrder=1]/@TextValue)>0">
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder=12]/Column[@ColumnOrder=1]/@TextValue" />,
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowOrder=13]/Column[@ColumnOrder=1]/@TextValue)>0">
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder=13]/Column[@ColumnOrder=1]/@TextValue" />,
              </xsl:if>
              <xsl:if test="string-length(/Submissions/Submission/SubmissionData/Row[@RowOrder=14]/Column[@ColumnOrder=1]/@TextValue)>0">
                <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder=14]/Column[@ColumnOrder=1]/@TextValue" />
              </xsl:if>
            </td>
          </tr>
          <!--Row 11-->
          <tr>
            <td colspan='13' style='height:60pt;font-size:10pt'>
              <br />According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless it contains a valid OMB control number. The valid OMB number for this collection is 0584-0577. The time required to complete this information collection is 30 minutes per response, including the time to review instructions, to search existing data resources, to gather the data needed, and to complete and review the information collection.
              <br />
            </td>
          </tr>
          <tr style='height:10pt'>
            <td colspan='13' style='border-bottom:none; border-left:none;border-right:none;'></td>
          </tr>
          <tr>
            <td colspan='5' style='font-size:10pt;vertical-align:middle;border-top: none; border-bottom:none;text-align:center;height:30pt;mso-pattern:auto none; background-color:silver;font-weight:bold;'>SNAP State agency completes this section</td>
            <td style='border-top:none;border-bottom:none'></td>
            <td colspan='7' style='font-size:10pt;vertical-align:middle;border-top: none; border-bottom:none;text-align:center;height:30pt;mso-pattern:auto none; background-color:silver;font-weight:bold;'>NSLP State agency completes this section</td>
          </tr>
          <tr>
            <td colspan='5' style='height:110pt;font-size:10pt'>
              <span style='font-weight:bold;'>Data Element #2</span>  – The number of school-aged children in SNAP households during the months of July, August, and September.<br /><br />
              Please enter, in the box provided below, the unduplicated count of the number of children ages 5 to 17 years at any time during the months of July, August, or September of this school year who were members of households receiving assistance under SNAP at any time during the months of July, August, or September of this school year. See reverse side for specific instructions.<br />
            </td>
            <td style='border-bottom:none;border-top:none'></td>
            <td colspan='7' style='height:110pt;font-size:10pt'>
              <span style='font-weight:bold;'>Data Element # 3</span>  – The number of SNAP Children in Special Provision Schools Operating in a Non-Base Year.<br /><br />
              Please enter, in the box provided below, the number of children from households receiving SNAP benefits that attend schools operating under the provisions of 7 CFR 245.9, if such schools were reporting in a year other than the base year. See reverse side for specific instructions.<br />
            </td>
          </tr>
          <tr>
            <td colspan='5' style='border-bottom:none;'></td>
            <td style='border-bottom:none;border-top:none'></td>
            <td colspan='7' style='border-bottom:none;'></td>
          </tr>
          <tr>
            <td colspan='2' style='border-bottom:none;border-top:none;font-size:10pt;font-weight:bold;height:40pt;vertical-align:middle'>Data Element #2  </td>
            <td colspan='2' style='text-align:center;vertical-align:middle;border:2pt solid black;font-size:10pt;font-weight:bold;color:blue'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=20]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td style='border-top:none;border-bottom:none'></td>
            <td style='border-top:none;border-bottom:none'></td>
            <td colspan='3' style='border-bottom:none;border-top:none;font-size:10pt;font-weight:bold;height:40pt;vertical-align:middle'>Data Element #3  </td>
            <td colspan='3' style='text-align:center;vertical-align:middle;border:2pt solid black;font-size:10pt;font-weight:bold;color:blue'>
              <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=30]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
            </td>
            <td style='border-top:none;border-bottom:none'></td>
          </tr>
          <tr>
            <td colspan='5' style='border-top:none;'></td>
            <td style='border-top:none;border-bottom:none'></td>
            <td colspan='7' style='border-top:none;'></td>
          </tr>
          <tr style='height:10pt'>
            <td colspan='13' style='border-top:none;border-right:none;border-left:none; '></td>
          </tr>
          <tr>
          <td colspan='13' style='vertical-align:middle;text-align:center;height:30pt;mso-pattern:auto none; background-color:silver;font-size:10pt;font-weight:bold'>
            Optional - The NSLP or SNAP State agency may complete this section, if applicable
          </td>
          </tr>
          <tr>
            <td colspan='13'></td>
          </tr>
          <tr>
            <td colspan='9' style='font-size:10pt;text-align:left;vertical-align:middle;height:50pt; border-top:none;border-bottom:none;border-right:none'>
              <span style='font-weight:bold'>Special Circumstances</span><br /><br />
              If there are special circumstances that would affect the direct certification rate calculation for your State that you would like to bring to our attention, please let us know by marking an "X" in the box to the right. See reverse side for more instruction.
            </td>
            <td style='border-top:none;border-bottom:none;border-left:none;'></td>
            <td style='text-align:center;vertical-align:middle;border:2pt solid black;font-size:10pt'>
              <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowOrder=40]/Column[@ColumnOrder='1']/@Value > 0">
                <span style="font-size:24pt">X</span>
              </xsl:if>
            </td>
            <td colspan='2' style='border-top:none;border-bottom:none'></td>
          </tr>
          <tr>
            <td colspan='13' style='border-top:none;'></td>
          </tr>
          <tr style='mso-height-source:userset;height:25.0pt;'>
            <td colspan="3" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:8pt;border:none;'>
              FORM FNS-834 (11-11) <span style='font-style:italic'>Previous Editions Obsolete</span> <br></br>
              NDB Electronic Version
            </td>
            <td colspan='5' style='border:none'></td>
            <td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:8pt;text-align:right;border:none;'>
              Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> <br></br>
              Page 1 of 1 <br></br>
            </td>
          </tr>
          <tr>
            <td colspan="13" style='font-weight:bold;vertical-align:middle;border-BOTTOM:none;height:15.0pt;
border-left:none;border-right:none;border-top:none;text-align:center'>
              <span style='vertical-align:top;font-size:20pt;font-weight:bold;'>SBU</span>
            </td>
          </tr>
        </table>

      </body>
    </html>

  </xsl:template>


</xsl:stylesheet>