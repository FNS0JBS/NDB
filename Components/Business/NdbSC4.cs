using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{

    public class NdbSC4 : SCReport
    {
        protected string[] elementArray;
        bool SpecialHandle;

        private new void init()
        {
            LocationIn = "0";
            base.init();
            this.elementArray = elementList.Split(new Char[] { ',' });
            this.elementNumber = this.elementArray.Length;

            for (int i = 0; i < this.elementNumber; i++)
            {
                this.elementArray[i].Trim();
                if (elementArray[i].IndexOf(':') < 0) elementArray[i] = elementArray[i] + "::";
            }

            //CR 2212
            SpecialHandle = CheckElementIdsForSH(this.ElementList);
        }
        public NdbSC4()
        {
        }

        public NdbSC4(string _reportName, string _reportTime, string _elementList)
            : base(_reportName, _reportTime, "0", _elementList)
        {
            this.elementArray = _elementList.Split(new Char[] { ',' });
            this.elementNumber = this.elementArray.Length;
            for (int i = 0; i < this.elementNumber; i++) this.elementArray[i].Trim();
        }

        private DataSet getReportData(string locationType)
        {
            // sql statement template
            string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId
			";
            // build column list sub-sql statement
            string locationList = "";

            if (locationType == "STATE")
            {
                locationList = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42,43,44,45,46,47,48,49,50,51,52,53,54,55,56,75,80,81,82,85";
            }
            else
            {
                locationList = "0";
            }
            string sqlColumn = "";
            for (int i = 0; i < elementNumber; i++)
            {
                //sqlColumn += "SUM(CASE WHEN (MM.ElementId = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END) C"+elementArray[i];
                //sqlColumn += "SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType IS NULL THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup IS NULL THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END) [C"+elementArray[i]+"], ";
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + GetSubQuery3(elementArray[i], reportTime, this.DataBaseName) + " ";

                //CR 2212
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + GetSubQuery(this.ReportName, reportTime, reportTime, "", elementArray[i], this.DataBaseName) + " ";
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? GetSubQuery(this.ReportName, reportTime, reportTime, locationList == "0" ? "0" : "", elementArray[i], this.DataBaseName) : "'--'") + " ";

                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) END [C" + elementArray[i] + "], ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END [EFC" + elementArray[i] + "],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", this.reportTime.ToString());
            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "STATE")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId \n ORDER BY S.StateId ";
            }
            else
            {
                sqlStatement = "SELECT 'US' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.reportTime.ToString(), locationList);
            ndbQuery.IsSC4 = true;  //CR 2186
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
            {
                Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                sqlStatement = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
            }
            else
                sqlStatement = ndbQuery.Sql + sqlStatement;
            return executeSQLDataSet(sqlStatement);
        }

        public override SAExcelApplication GenerateWorkBook()
        {
            init();
            DataSet dataState = getReportData("STATE");
            DataSet dataUS = getReportData("US");

            //SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportName + ".xlsx";
            xlw.Open(reportTemplatePath);

            xlw.set_DataSource("dataState", 65000, dataState);
            xlw.set_DataSource("dataUS", 65000, dataUS);

            xlw.set_DataSource("reportTime", 65000, reportTime);

            object[,] header = new Object[1, elementNumber];
            for (int i = 0; i < elementNumber; i++) header[0, i] = getElementDescription(elementArray[i]);
            xlw.set_DataSource("header", 65000, header);
            xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
            xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

            //CR2398 -- only show the footnote for "incomplete states" when all elements are from SNAP programs and yearly level selected
            if (this.reportTime.Length == 4 && NdbSC3.checkIfAllElementsInSNAP(this.elementList))
                xlw.set_DataSource("incompleteFootnote", 1, "Note: States in red font reporting for the fiscal year is incomplete or does not exist.");



            //get header column information
            // convert to application
            xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
            // edit footer
            SetFooter();
            // late formatting-- hard coded, need to be improved later on
            SACells cells = xlApp.Worksheets[tabIndex].Cells;
            // format the report time
            string displayTime = cells[3, 1].Value.ToString();
            if (displayTime.Length == 4)
            {
                cells[3, 1].Value = "FY " + displayTime;
            }
            else if (displayTime.Substring(4, 1).ToUpper() == "Q")
            {
                cells[3, 1].Value = "FY " + displayTime.Substring(0, 4) + " Q" + displayTime.Substring(5, 1);
            }
            else
            {
                int CYMonth = Int32.Parse(displayTime);
                cells[3, 1].Value = new DateTime(CYMonth / 100, CYMonth % 100, 1).ToString("MMM yyyy").ToUpper();
            }
            // Adjust column header row height
            int lastDataCol = (elementNumber * 2) + 1;
            SARange rangeData = xlApp.Worksheets[1].Cells.get_Range(4, 1, 4, lastDataCol);
            rangeData.AutofitHeight();

            // clean the unused columns
            SAStyle emptyStyle = xlApp.CreateStyle();
            //			int startCol;// = elementNumber + 2;
            //			if (elementNumber <=7) startCol = 16;
            //			else if(elementNumber <= 15) startCol = 32;
            //			else startCol = 47;
            int startCol, printAreaLastCol;
            if (elementNumber <= 7)
            {
                printAreaLastCol = 15;
                //startCol = (elementNumber * 2) + 2;
                startCol = 16;
            }
            else
            {
                printAreaLastCol = (elementNumber * 2) + 1;
                startCol = (elementNumber * 2) + 2;
            }

            for (int row = 3; row < 100; row++)
            {
                for (int col = startCol; col <= 199; col++)
                {
                    cells[row, col].Style = emptyStyle;
                }
            }
            // set up the page for printing
            SAPageSetup pageSetup = xlApp.Worksheets[tabIndex].PageSetup;
            //pageSetup.FitToPagesTall = true;
            pageSetup.FitToPagesTall = 2;
            //			if(elementNumber <=7)	{
            //				pageSetup.FitToPagesWide = 1;
            //				//pageSetup.PrintArea = cells.get_Range(1,1,81,15);
            //			}
            //			else if(elementNumber <= 15) {
            //				pageSetup.FitToPagesWide = 2;
            //				//pageSetup.PrintArea = cells.get_Range(1,1,81,31);
            //			}
            //			else {
            //				pageSetup.FitToPagesWide = 3;
            //				//pageSetup.PrintArea = cells.get_Range(1,1,81,46);
            //			}
            pageSetup.FitToPagesWide = (elementNumber / 7);
            if ((elementNumber % 7) > 0) pageSetup.FitToPagesWide = ((int)pageSetup.FitToPagesWide) + 1;

            pageSetup.PrintArea = cells.get_Range(1, 1, 81, printAreaLastCol);

            formatDecimalElements();

            //CR 2398 - highlight states with incomplete data when user chose yearly level and all elements are in SNAP programs
            if (this.reportTime.Length == 4 && NdbSC3.checkIfAllElementsInSNAP(this.elementList))
            {
                int rowOffset = 4;
                NdbSC3.highlightStateWithIncompleteData(this.xlApp, this.elementList, 0, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
            }
                return xlApp;
        }


        protected override void formatElementCol(int elementIndex, string formatString)
        {
            formatDecimalColumn(elementColStart + 2 * elementIndex, xlApp.Worksheets[1], formatString);
        }

        //CR 2212 added method to determine show value in report, "  " or "--"
        //"  " is for an element submitted with form in time period/location, but for the element itself no value submitted
        //"--" is for an element does not submit with form in time period/lcation
        public string GetSubQuery(string ReportName, string ReportStartingTime, string ReportTime, string LocationId, string ElementId, string DatabaseName)
        {
            string SubQuery = "'--'", SubQueryLocation = "", SubQueryLocation12 = "", SubQueryTime = "", SubQueryCheckElements = "", SubQuerySubProgram = "";
            string FiscalYear = "", FiscalQuarter = "", CalenderMonth = "";
            string UsingDB = "", OriginalElementId = ElementId;
            string[] IncludePrograms027 = { "FSP.GRHO1.GH", "FSP.SSIO1.CA", "FSP.WRID1.CA", "FSP.WRID2.CA", "SNAP-OP", "FSP.EBTO1.EB", "FSP.PCOD1.CA" };
            string IncludeProgramsInQuery = "";

            //if (ElementId)
            //    return SubQuery;

            //build up subquery criteria for checking program
            foreach (string item in IncludePrograms027)
            {
                IncludeProgramsInQuery = IncludeProgramsInQuery + "'" + item + "',";
            }

            IncludeProgramsInQuery = IncludeProgramsInQuery.Substring(0, IncludeProgramsInQuery.Length - 1);

            IncludeProgramsInQuery = "(" + IncludeProgramsInQuery + ")";

            if (DatabaseName.Trim().ToUpper() == "ANALYSIS")
                UsingDB = "S1";
            else if (DatabaseName.Trim().ToUpper() == "PRELOAD")
                UsingDB = "S2";
            else if (DatabaseName.Trim().ToUpper() == "YEAREND")
                UsingDB = "S2";
            else if (DatabaseName.Trim().ToUpper() == "PUBLIC")
                UsingDB = "S3";
            else if (DatabaseName.Trim().ToUpper() == "GREENSHEETS")
                UsingDB = "S4";

            ElementId = ElementId.Trim();

            //a single element selected
            //for example: 27917:B:GH, 27917:S:FSP.SSIO1.CA
            string[] NumberOfElements = ElementId.Split(',');

            if ((ElementId.Split(',').Length == 2 && ElementId.EndsWith(",")) || (ElementId.Split(',').Length == 1))
            {
                //if ElementId does not start with 27 or 113, exist special handling 
                if (!ElementId.StartsWith("27") && !ElementId.StartsWith("113"))
                    if (ReportName.StartsWith("SS"))
                        return "'  '";
                    else
                        return SubQuery;

                ElementId = ElementId.Replace("::", "").Replace(",", "");

                if (ElementId.Contains(":"))
                    ElementId = ElementId.Substring(0, ElementId.IndexOf(':'));

                OriginalElementId = OriginalElementId.Replace("::", "");

                if (OriginalElementId.Contains(":"))
                {
                    if (OriginalElementId.StartsWith("27") && (OriginalElementId.Contains(":")))
                    {
                        int index = OriginalElementId.IndexOf(':', OriginalElementId.IndexOf(':') + 2);

                        string[] SubElementId = OriginalElementId.Split(':');

                        if (Array.FindAll(IncludePrograms027, s => s.Equals(SubElementId[2].Replace(",",""))).Length > 0)
                            //SubQuerySubProgram = " And (ProgramId Like '%" + SubElementId[2] + "') ";
                            SubQuerySubProgram = " (ProgramId Like '%" + SubElementId[2].Replace(",", "") + "') ";
                        else
                        {
                            foreach (var program in IncludePrograms027)
                            {
                                if (program.EndsWith(SubElementId[2].Replace(",", "")))
                                    //SubQuerySubProgram = " And (ProgramId Like '%" + SubElementId[2] + "') ";
                                    SubQuerySubProgram = " (ProgramId Like '%" + SubElementId[2].Replace(",", "") + "') ";
                            }
                        }
                    }

                    if (ElementId.Contains(":"))
                        ElementId = ElementId.Substring(0, ElementId.IndexOf(':'));
                }
            }

            LocationId = LocationId.Replace(",", "");

            string ReportDate = ReportTime.Trim();

            #region Header_Hide
            //check if selected elements are within SNAP-ED, SNAP-OP, FSP.GRHO1.GH, FSP.SSIO1.CA, FSP.WRID1.CA and FSP.WRID2.CA
            //programs as CR2212 required to check.
            SubQueryCheckElements = @"(Case When ((" + ElementId + @" Not In (Select Distinct ElementId From " +
                                    UsingDB + @".dbo.TMeasure113)) And (" + ElementId + @" Not In (Select Distinct ElementId From " +
                                    UsingDB + @".dbo.TMeasure027  Where ProgramId In 
                                    ('FSP.GRHO1.GH', 'FSP.SSIO1.CA', 'FSP.WRID1.CA', 'FSP.WRID2.CA', 'SNAP-OP', 'FSP.EBTO1.EB', 'FSP.PCOD1.CA')))) Then '--'";
            #endregion

            if (ReportDate.Length > 4)
            {
                if (ReportDate.Contains("Q"))
                {
                    FiscalYear = ReportDate.Substring(0, 4);
                    FiscalQuarter = ReportDate.Substring(5, 1);
                }
                else
                {
                    FiscalYear = ReportDate.Substring(0, 4);
                    CalenderMonth = ReportDate.Substring(4, 2);
                }
            }
            else if (ReportDate.Length == 4)
            {
                FiscalYear = ReportDate;
            }

            //get time info
            if (ReportTime.Trim().Length == 4)//fiscal year
                SubQueryTime = " FiscalYear = '" + FiscalYear + "' ";
            else if ((ReportTime.Trim().Length == 6) && (ReportTime.ToUpper().Contains("Q"))) //fiscal quarter
                SubQueryTime = " FiscalYear = '" + FiscalYear + "' And FiscalQuarter = '" + FiscalQuarter + "' ";
            else
                SubQueryTime = " CYMonth = '" + ReportTime.Trim() + "' ";

            //get location information
            if (LocationId.Trim() != "")
            {
                if (int.Parse(LocationId) < 0) //region
                    SubQueryLocation = @"(Select Distinct AgencyId From D2i..TAgency A Join D2i..TState S 
                                        On A.StateId = S.StateId Where RegionId = '" + LocationId + "')";
                else if (int.Parse(LocationId) == 0) //US
                    SubQueryLocation = @"(Select Distinct AgencyId From D2i..TAgency)";
                else if (int.Parse(LocationId) < 100) //state
                    SubQueryLocation = @"(Select Distinct AgencyId From D2i..TAgency Where StateId = '" +
                        (LocationId.Trim().Length == 1 ? '0' + LocationId.Trim() : LocationId.Trim()) + "')";
                else //agency
                    SubQueryLocation = @"(Select Distinct AgencyId From D2i..TAgency Where AgencyId = '" +
                        (LocationId.Trim().Length == 1 ? '0' + LocationId.Trim() : LocationId.Trim()) + "')";
            }

            //For SC12 only
            SubQueryLocation12 = SubQueryLocation;

            //check every SC/SS report to use query acoordingly
            if ((ReportName == "SC4") || (ReportName == "SC3") || (ReportName == "SC12") || (ReportName == "SC9"))
            {
                if (ReportTime.Trim().Length == 4) //fiscal year
                    SubQueryTime = " FiscalYear = '" + FiscalYear + "'";
                else if ((ReportTime.Trim().Length == 6) && (ReportTime.Contains("Q"))) //fiscal quarter
                    SubQueryTime = " FiscalYear = '" + FiscalYear + "' And FiscalQuarter = '" + FiscalQuarter + "' ";
                else //fiscal year and month
                    SubQueryTime = " FiscalYear = '" + FiscalYear + "' And FiscalMonth = '" + CalenderMonth + "' ";


                //if (ReportName == "SC9")
                //{
                    if (LocationId.Trim() == "")
                        SubQueryLocation = " Left(AgencyId, 2) = " + @" Right('0' + NN.LocationId, 2) ";
                    else if (LocationId.StartsWith("-") || LocationId == "0")
                        SubQueryLocation = " AgencyId In " + SubQueryLocation;
                    else
                        SubQueryLocation = " Left(AgencyId, 2) In " + SubQueryLocation;
                //}
                

                if ((ReportName == "SC3") || (ReportName == "SC4"))
                {
                    SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27___')) Then '--'

                            When " + ElementId + " Like '113%' And Exists(Select Top 1 * From " + UsingDB + @".dbo.TMeasure113 
                            Where IsSystemEstimate = 0 And " + SubQueryLocation +
                            @" And " + SubQueryTime +
                            @" Order By RevisionWeight Desc) Then '  ' 
                            When " + ElementId + @" Like '27___'  Then '  '
                            Else '-- ' End)";
                }
                else if (ReportName == "SC9")
                {
                       SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27___')) Then '--'

                            When " + ElementId + " Like '113%' And Exists(Select Top 1 * From " + UsingDB + @".dbo.TMeasure113 
                            Where IsSystemEstimate = 0 And " + SubQueryLocation +
                            @" And " + SubQueryTime +
                            @" And AgencyId In (Select AgencyId From D2i..TAgency A Join D2i..TState S On A.StateId = S.StateId Where RegionId = NN.locationId " +
                            @") Order By RevisionWeight Desc) Then '  ' 

                            When " + ElementId + @" Like '27___' Then '  ' Else '--' End)";
                }
                else //SC12
                {
                    string LocationQuery = "";

                    if (LocationId == "0") //US
                    {
                        LocationQuery = "";
                    }
                    else if (LocationId.StartsWith("-")) //Region
                    {
                        LocationQuery = " Where RegionId = " + LocationId;
                    }
                    else //State
                    {
                        LocationQuery = " Where S.StateId Like '" + (LocationId.Trim().Length == 1 ? "0" + LocationId.Trim() : LocationId.Trim()) + "%'";
                    }
                    
                    SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27___')) Then '--'

                            When " + ElementId + " Like '113%' And Exists(Select Top 1 * From " + UsingDB + @".dbo.TMeasure113 
                            Where IsSystemEstimate = 0 And AgencyId In " + SubQueryLocation12 + 
                            @" And " + SubQueryTime +
                            @" And AgencyId In (Select AgencyId From D2i..TAgency A Join D2i..TState S On A.StateId = S.StateId " + LocationQuery +
                            @") Order By RevisionWeight Desc) Then '  ' 

                            When " + ElementId + @" Like '27___' Then '  ' Else '--' End)";
                }

            }

            else if ((ReportName == "SC1") || (ReportName == "SC1S"))
                SubQuery = @"(Case When ((ED.ElementId Not Like '113%') And (ED.ElementId Not Like '27___')) Then '--'

                            When ED.ElementId Like '113%' And Exists(Select Top 1 * From " + UsingDB + @".dbo.TMeasure113 
                            Where IsSystemEstimate = 0 And AgencyId In " + SubQueryLocation +
                            @" And " + SubQueryTime + @" Order By RevisionWeight Desc) Then '  '

                            When ED.ElementId Like '27___' Then '  ' Else '--' End)";

            else if ((ReportName == "SC5") || (ReportName == "SC6") || (ReportName == "SC7") || (ReportName == "SC8")
                 || (ReportName == "SC10") || (ReportName == "SC11"))
            {
                if (ReportTime.Trim().Length == 4)//fiscal year
                    SubQueryTime = " FiscalYear = '" + FiscalYear + "' ";
                else if ((ReportTime.Trim().Length == 6) && (ReportTime.ToUpper().Contains("Q"))) //fiscal quarter
                    SubQueryTime = " FiscalYear = '" + FiscalYear + "' And FiscalQuarter = '" + FiscalQuarter + "' ";
                else //month
                    SubQueryTime = " CYMonth = '" + ReportTime.Trim() + "' ";

                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27___')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 Where IsSystemEstimate = 0 
                            And Substring(AgencyId, 1 , 2) = Right('0' + NN.LocationId, 2) And " + SubQueryTime +
                            @" Order By RevisionWeight Desc) Then ' ' 

                            When " + ElementId + @" Like '27___'  Then ' ' Else '--' End)";

            }
            else if ((ReportName == "SC2") || (ReportName == "SC2S"))
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27___')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 And AgencyId In " +
                            SubQueryLocation + @" And (TM113.FiscalYear = NN.TimeString) Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27___' Then ' ' Else '--' End)";
            }
            //for SS reports
            else if ((ReportName == "SS1") || (ReportName == "SS1w"))
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27%')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 And " +
                            (LocationId != "" ? @"AgencyId In " + SubQueryLocation : @" AgencyId = TA.AgencyId ") +
                            @" And (TM113.CYMonth = '" + ReportTime + @"' ) Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27%' And Exists(Select Top 1 * From s1..TMeasure027 As TM027 
                            Where IsSystemEstimate = 0 And " + (SubQuerySubProgram.Trim() == "" ? " ProgramId In " + IncludeProgramsInQuery :
                            " (ProgramId In " + IncludeProgramsInQuery + " And " + SubQuerySubProgram + ")") + " And " +
                            
                            (LocationId != "" ? @"AgencyId In " + SubQueryLocation : @" AgencyId = TA.AgencyId ") +
                            @" And (TM027.CYMonth = '" + ReportTime + @"' ) " + 
                            @" Order By RevisionWeight Desc) Then ' ' Else '--' End)";

            }
            else if ((ReportName == "SS5") || (ReportName.Contains("SS3")) || (ReportName == "SS4")) //similar with SS1 and SS1w
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27%')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 And " +
                            (LocationId == "100" ? @" AgencyId In (Select AgencyId From D2i..TAgency A Join D2i..TState S 
                            On A.StateId = S.StateId Where RegionId = MM.LocationId) " : @" AgencyId = TA.AgencyId ") +
                            " And " + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27%' And Exists(Select Top 1 * From s1..TMeasure027 As TM027  
                            Where IsSystemEstimate = 0 And ProgramId In " + IncludeProgramsInQuery + " And " +
                            (LocationId == "100" ? @" AgencyId In (Select AgencyId From D2i..TAgency A Join D2i..TState S 
                            On A.StateId = S.StateId Where RegionId = MM.LocationId) " : @" AgencyId = TA.AgencyId ") +
                            " And " + SubQueryTime + (SubQuerySubProgram.Trim() == "" ? " And ProgramId In " + IncludeProgramsInQuery :
                            " And (ProgramId In " + IncludeProgramsInQuery + " And " + SubQuerySubProgram + ")")
                            
                            + @" Order By RevisionWeight Desc) Then ' ' Else '--' End)";
            }
            else if (ReportName == "SS8")
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27%')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 And " +
                            (LocationId != "" ? @"AgencyId In " + SubQueryLocation : @" AgencyId = TA.AgencyId ") +
                            @" And " + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27%' And Exists(Select Top 1 * From s1..TMeasure027 As TM027 
                            Where IsSystemEstimate = 0 " + (SubQuerySubProgram.Trim() == "" ? " And ProgramId In " + IncludeProgramsInQuery :
                            " And (ProgramId In " + IncludeProgramsInQuery + " And " + SubQuerySubProgram + ")") + " And " +
                            (LocationId != "" ? @" AgencyId In " + SubQueryLocation : @" AgencyId = TA.AgencyId ") +
                            @" And " + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' Else '--' End)";

            }
            else if (ReportName == "SS6")
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27%')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 And " +
                            (LocationId.ToString().Trim() == "" ? @"AgencyId = TA.AgencyId " : @" 1 = 1 ") +
                            @" And " + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27%' And Exists(Select Top 1 * From s1..TMeasure027 As TM027 
                            Where IsSystemEstimate = 0 " + (SubQuerySubProgram.Trim() == "" ? " And ProgramId In " + IncludeProgramsInQuery :
                            " And (ProgramId In " + IncludeProgramsInQuery + " And " + SubQuerySubProgram + ")") + " And " +
                            (LocationId.ToString().Trim() == "" ? @"AgencyId = TA.AgencyId " : @" 1 = 1 ") +
                            @" And " + SubQueryTime  + @" Order By RevisionWeight Desc) Then ' ' Else '--' End)";

            }
            else if ((ReportName.Contains("SS2")) || (ReportName == "SS7"))
            {
                SubQuery = @"(Case When ((" + ElementId + @" Not Like '113%') And (" + ElementId + @" Not Like '27%')) Then '--'

                            When " + ElementId + @" Like '113%' And Exists(Select Top 1 * From " + UsingDB +
                            @".dbo.TMeasure113 As TM113 Where IsSystemEstimate = 0 " + SubQueryLocation +
                            " And " + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' " +

                            " When " + ElementId + @" Like '27%' And Exists(Select Top 1 * From s1..TMeasure027 As TM027 
                            Where IsSystemEstimate = 0 " + (SubQuerySubProgram.Trim() == "" ? " And ProgramId In " + 
                            IncludeProgramsInQuery : " And (ProgramId In " + IncludeProgramsInQuery + " And " + SubQuerySubProgram + ")") + " And " +
                            SubQueryLocation + SubQueryTime + @" Order By RevisionWeight Desc) Then ' ' Else '--' End)";
            }
            else
                SubQuery = "'--'";

            return SubQuery;
        }

        //check ElementIds to determine if they need special handling(SH) for '--' or '  ' as CR 2212 requested
        public bool CheckElementIdsForSH(string ElementIds)
        {
            bool retValue = true;

            string[] elementIds = ElementIds.Split(',');

            foreach (string item in elementIds)
            {
                if (!item.StartsWith("113") && !item.StartsWith("27") && (item != ""))
                {
                    retValue = false;
                    break;
                }
            }

            return retValue;
        }
    }
}