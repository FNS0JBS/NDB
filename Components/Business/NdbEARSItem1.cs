using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data;
using System.Data.SqlClient;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    //used since 759 form version 201609        
	public class NdbEARSItem1: NdbReport
    {
        protected string locationId;
        protected string timeId;    //ex: 201609
        protected Dictionary<string, int> RecordCount;
        protected static int maxRows = 20;   //replace info marker up to the max # of rows and columns
        protected static int maxCols = 20;
        protected static int chartRowOffset = 3; //how many rows start from the last data row is the chart table.
        protected static int startRow = 7; //from which row data start populate
                
        
         
        SAStyle TotalLineStyle;
        public NdbEARSItem1(){

            this.ReportName = "EARS Item 1";
            this.TemplateFileName = "EARSItem1.xlsx";

            RecordCount = new Dictionary<string, int>();
            
            
        }

        //implement the abstract function GetTimeList, "TimeIn" value is already assigned in GetReport.cs, when TimeIn is assigned, this function is called to populate TimeList
        protected override void GetTimeList() {
			this.TimeList = this.TimeIn.Split(new Char[]{','})[0]+"09";
		}

        //need to implement the abstract functions GetTimeList and GetLocationList, or the compiler will complain.
        protected override void GetLocationList() { }

        
        //This is the function called from outside to generate and return the report from GetReport.aspx.cs
        public override SAExcelApplication GenerateWorkBook()
        {
            DataSet ds;
            xlApp = new SAExcelApplication();
            //Create the workbook based on an existing template.
            xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName, false);

            //It is so weird to declare styles here.
            TotalLineStyle = xlApp.CreateStyle();
            TotalLineStyle.BackgroundColor = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(197, 217, 241)); //get the RGB value from Excel form cell.
            TotalLineStyle.Font.Bold = 1;
            TotalLineStyle.set_BorderLineStyle(Border.Part.Top, Border.LineStyle.Medium);
            TotalLineStyle.set_BorderColor(Border.Part.Top, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(191, 191, 191))); //light gray

            
            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;

            //locationId = "X";
            //timeId = "201609";
            
            if (locationId == "X")
            {

                /******************************************
                 ALL - include States, Regions, and US
                *******************************************/
                
                ds = GetAllData(timeId, "0");  //Get all Data
 
                //Regions
                DataTable dtRegion = lookup.GetRegionList().Tables[0];
                foreach (DataRow dr in dtRegion.Rows)
                {
                    string regionId = dr["RegionId"].ToString(); 
                    if ( regionId == "-1") continue;    //do not include DOD region
                    
                    //Put States in that region first:
                    DataTable dtState = lookup.GetStateList(Convert.ToInt32(dr["RegionId"])).Tables[0];
                    foreach (DataRow drState in dtState.Rows)
                    {
                        string stateId = drState["StateId"].ToString();
                        //only consider 53 states, exclude AS,GU,MP
                        //CR 2498
                        //if (stateId.Equals("3") || stateId.Equals("14") || stateId.Equals("75")) continue;
                        if (stateId.Equals("3") || stateId.Equals("75")) continue;
                        PutBlock(xlApp, stateId, 'S', ds, "StateId=" + stateId, drState["ShortName"].ToString());

                    }

                    //Put region:
                    PutBlock(xlApp, regionId, 'R', ds, "RegionId=" + regionId, dr["ShortName"].ToString());
                }

                
                //US
                PutBlock(xlApp, "0", 'U', ds, "", "US");
            
            }
            //US Level
            else if (locationId == "0")
            {
                ds = GetAllData(timeId, "0");  //Get all Data
                PutBlock(xlApp, locationId, 'U', ds, "", "US");
            }
            //Region Level location
            else if (Convert.ToInt64(locationId) < 0)
            {
                ds = GetAllData(timeId, locationId);  //Get all Data
                //I don't have to filter here, because GetAllData already gets only data for the region.
                PutBlock(xlApp, locationId, 'R', ds);

            }
            //State Level location
            else if (Convert.ToInt64(locationId) < 100)
            {
                ds = GetAllData(timeId, locationId);  //Get all Data
                //I don't have to filter here, because GetAllData already gets only data for the state.
                PutBlock(xlApp, locationId, 'S', ds);

            }
            
            //hide the template; SAWorksheet is 1-based.
            xlApp.Worksheets[1].Visible = SAXlSheetVisibility.saxlSheetVeryHidden;
            //need to call this function after the template being hidden. or Excel can't open the file!!!
            xlApp.Worksheets[2].Select();

            return xlApp;
        }

        protected void PutBlock(SAExcelApplication xlApp, string locationId, char locationLevel, DataSet ds, string filter = "", string sheetName="")
        {
            int curRow = 0;


            xlApp.Worksheets.workSheets.CopySheet(xlApp.Worksheets.workSheets["template"], xlApp.Worksheets.Count, sheetName !="" ? sheetName : lookup.GetName(Convert.ToInt32(locationId)));
            ////After the copy, number of worksheets increase by 1.
            ////SAWorksheets is 1-based, instead of 0-based(however ExcelWriter Worksheets is 0-based) !!!!
            BindInfo(xlApp.Worksheets[xlApp.Worksheets.Count], locationId, locationLevel, maxRows, maxCols);
            curRow = BindData(xlApp.Worksheets[xlApp.Worksheets.Count], ds, filter, locationLevel);
            DrawChart(xlApp.Worksheets[xlApp.Worksheets.Count], curRow + chartRowOffset);

            for (int i = startRow - 1; i < curRow; i++)
            {
                //adjust row height:
                RowProperties rowProps = xlApp.Worksheets[xlApp.Worksheets.Count].worksheet.GetRowProperties(i);
                rowProps.AutoFitHeight();
            }
            
        }


        protected void BindInfo(SAWorksheet sheet, string locationId, char locationLevel, int maxRows, int maxColumns)
        {
            string regionName = "";
            string stateName = "";

            if(locationLevel == 'U'){
                //regionName = "All";
                //regionName = stateName = "All";
            }
            else if(locationLevel == 'R'){
                regionName = lookup.GetName(Convert.ToInt32(locationId));
                //stateName = "All";
            }
            else if(locationLevel == 'S'){
                DataSet ds = lookup.GetStateInfo(locationId);
                regionName = ds.Tables[0].Rows[0]["RegionName"].ToString();
                stateName = ds.Tables[0].Rows[0]["StateName"].ToString();
            }


            //scan through top rows until maxRows for the data marker
            string value;
            string replace;
            for (int i = 1; i < maxRows; i++)
            {
                for (int j = 1; j < maxColumns; j++)
                {
                    value = sheet.Cells[i,j].Value.ToString().Trim();
                    //in the format of $.....$
                    if (value != "" && value.ElementAt(0) == '$' && value.ElementAt(value.Length - 1) == '$')
                    {
                        string marker = value.Replace("$","");
                        switch (marker)
                        {
                            case "FiscalYear": replace = "Fiscal Year " + this.TimeIn.Substring(0, 4); break;
                            case "Date": replace = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"); break;
                            case "Time": replace = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt"); break;
                            case "Region": replace = regionName == "" ? "" : "Region: " + regionName; break;
                            case "State": replace = stateName == "" ? "" : "State: " + stateName; break;
                            case "ReportTitle": replace = locationLevel == 'U' ? "National Data" : locationLevel == 'R' ? regionName + " Data" : locationLevel == 'S' ? stateName + " Data" : ""; break;
                            default: replace = ""; break;
                        }

                        sheet.Cells[i, j].Value = replace;
                    }

                }
            }
        }

        //return where is the current row location
        protected int BindData(SAWorksheet sheet, DataSet ds, string filter, char locationLevel)
        {
            int startColumn = 1;
            int curRow = startRow;
            string curRegionId = "";
            string curStateId = "";
            string curStateAgencyId = "";
            int curRegionStart = 0;
            int curStateStart = 0;
            bool insertTotal = false;


            DataRow[] dtRows = ds.Tables[0].Select(filter,"RegionId,State,StateAgency");
            

            BuildRecordCount(dtRows);
            
            if (dtRows.Count() == 0)
            {
                sheet.Cells[curRow, startColumn].Value = "No Data Exists!";

                curRow++;
                sheet.DeleteRows(curRow, 400 - curRow + 1);
                return curRow;
            }

            for (int i = 0; i < dtRows.Count(); i++)
            {
                DataRow dr = dtRows[i];
                //if change a new region:
                if (dr["RegionId"].ToString() != curRegionId)
                {
                    if (curRegionId != "")  //not the first region.
                    {
                        //merge region column?
                        //sheet.Cells.MergeCells(curRegionStart, startColumn, curRow - curRegionStart, 1);
                        //Put a region total line:
                        sheet.Cells[curRow, startColumn + 4].Value = "Regional Total";
                        sheet.Cells[curRow, startColumn + 5].Value = RecordCount[curRegionId];
                        sheet.Cells.get_Range(curRow, startColumn, startColumn, startColumn + 5).Style = TotalLineStyle; //highlight the total line
                        insertTotal = true;
                    }
                    curRegionStart = curRow + (insertTotal ? 1 : 0);
                    curRegionId = dr["RegionId"].ToString();
                }
                else
                {   //set font color to white except the first row in the region.
                    sheet.Cells[curRow, startColumn].Style.Font.Color = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255));
                    sheet.Cells[curRow, startColumn].Style.set_BorderColor(Border.Part.Top, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255)));
                    sheet.Cells[curRow - 1, startColumn].Style.set_BorderColor(Border.Part.Bottom, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255)));
                    
                }

                if (dr["StateId"].ToString() != curStateId)
                {
                    if (curStateId != "")
                    {
                        sheet.Cells.MergeCells(curStateStart, startColumn + 5, curRow - curStateStart, 1);  //merge the rows of # of implementing agencies per state
                        //If I put the value before merge, the value will not be gone.
                        sheet.Cells[curRow - 1, startColumn + 5].Value = RecordCount[curStateId];   //put # of implementing agencies of the state

                    }

                    curStateStart = curRow + (insertTotal ? 1 : 0);
                    curStateId = dr["StateId"].ToString();
                }
                else
                {   //set font color = white for subsequent items from same state.
                    sheet.Cells[curRow, startColumn + 1].Style.Font.Color = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255,255,255));
                    sheet.Cells[curRow, startColumn + 1].Style.set_BorderColor(Border.Part.Top, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255,255,255)));
                    sheet.Cells[curRow-1, startColumn + 1].Style.set_BorderColor(Border.Part.Bottom, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255)));
                    
                }

                if (dr["AgencyParent"].ToString() != curStateAgencyId)
                {
                    curStateAgencyId = dr["AgencyParent"].ToString();
                }
                else
                {
                    //set font color = white for subsequent items from same state agency.
                    sheet.Cells[curRow, startColumn + 2].Style.Font.Color = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255));
                    sheet.Cells[curRow, startColumn + 2].Style.set_BorderColor(Border.Part.Top, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255)));
                    sheet.Cells[curRow - 1, startColumn + 2].Style.set_BorderColor(Border.Part.Bottom, MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 255)));

                }


                if (insertTotal) { curRow++; insertTotal = false; }
                
                PutRow(sheet, dr, startColumn, curRow);
                curRow++;

            }
            //merge cells for region column
            //CR 2498
            //sheet.Cells.MergeCells(curRegionStart, startColumn, curRow - curRegionStart, 1);
            if (locationLevel == 'U' || locationLevel == 'R')
            { //merge the column of "# of implenting agencies" if region or us level. 
                //CR 2498
                //sheet.Cells.MergeCells(curStateStart, startColumn + 5, curRow - curStateStart, 1);
                sheet.Cells[curRow - 1, startColumn + 5].Value = RecordCount[curStateId];   //put # of implementing agencies of the state
            }
            //Put a total line:
            sheet.Cells[curRow, 5].Value = locationLevel == 'U' || locationLevel == 'R' ? "Regional Total" : "Total";
            sheet.Cells[curRow, 6].Value = locationLevel == 'U' || locationLevel == 'R' ? RecordCount[curRegionId] : RecordCount[curStateId];
            sheet.Cells.get_Range(curRow, startColumn, 1, 6).Style = TotalLineStyle;
            
            if (locationLevel == 'U')
            {
                curRow++;
                sheet.Cells[curRow, 5].Value = "National Total";
                sheet.Cells[curRow, 6].Value = dtRows.Count().ToString();
                sheet.Cells.get_Range(curRow, startColumn, 1, 6).Style = TotalLineStyle;
            }
            //hide columns:
            sheet.worksheet.GetColumnProperties(0).Hidden = locationLevel == 'R' || locationLevel == 'S' ? true:false;
            sheet.worksheet.GetColumnProperties(1).Hidden = locationLevel == 'S' ? true:false;

            curRow++;
            sheet.DeleteRows(curRow , 400 - curRow + 1);
            return curRow;
        }

        //Draw the chart for Implementing Agency
        protected void DrawChart(SAWorksheet sheet, int startRow)
        {
            int startColumn = 3;
            int row = 0;
            DataRow dr;
            string implAgencyType;

            //lookup is an inherited object from NdbReport
            DataTable dtImplAgencyType = lookup.GetImplAgencyType();
            for (int i = 0; i < dtImplAgencyType.Rows.Count; i++)
            {
                dr = dtImplAgencyType.Rows[i];
                row = startRow + i;
                implAgencyType = dr["Description"].ToString();
                sheet.Cells[row, startColumn].Value = implAgencyType.Replace("IA - ", "");
                sheet.Cells[row, startColumn + 1].Value = 
                        RecordCount.ContainsKey(implAgencyType)? RecordCount[implAgencyType] : 0;
                
            }
            row = row + 1;
            //The last row if for None - State Agency Only 
            sheet.Cells[row, startColumn].Value = "None - State Agency Only"; 
            sheet.Cells[row, startColumn + 1].Value = RecordCount.ContainsKey("None - State Agency Only") ? RecordCount["None - State Agency Only"] : 0;


        
        }
        

        protected void PutRow(SAWorksheet sheet, DataRow dr, int startCol, int row)
        {
            sheet.Cells[row, startCol++].Value = dr["Region"].ToString();
            sheet.Cells[row, startCol++].Value = dr["State"].ToString();
            sheet.Cells[row, startCol++].Value = dr["StateAgency"].ToString();
            sheet.Cells[row, startCol++].Value = dr["ImplAgency"].ToString();
            sheet.Cells[row, startCol++].Value = dr["ImplAgencyType"].ToString().Replace("IA - ", "");
            sheet.Cells[row, startCol++].Value = 1; //default number of implementing agency

            //adjust row height:
            RowProperties rowProps = sheet.worksheet.GetRowProperties(row);
            rowProps.AutoFitHeight();
        }

        protected void BuildRecordCount(DataRow[] rows)
        {
            RecordCount.Clear();
            for(int i=0; i< rows.Count(); i++){

                DataRow dr = rows[i];
                string regionId = dr["RegionId"].ToString().Trim();
                if(RecordCount.ContainsKey(regionId)) RecordCount[regionId] ++;
                else RecordCount.Add(regionId, 1);

                string stateId = dr["StateId"].ToString().Trim();
                if (RecordCount.ContainsKey(stateId)) RecordCount[stateId]++;
                else RecordCount.Add(stateId, 1);

                string stateAgencyId = dr["AgencyParent"].ToString().Trim();
                if (RecordCount.ContainsKey(stateAgencyId)) RecordCount[stateAgencyId]++;
                else RecordCount.Add(stateAgencyId, 1);

                string implAgencyType = dr["ImplAgencyType"].ToString().Trim();
                if (RecordCount.ContainsKey(implAgencyType)) RecordCount[implAgencyType]++;
                else RecordCount.Add(implAgencyType, 1);

            }
        }

        protected DataSet GetAllData(string reportTime, string locationId)
        {
            long id = Convert.ToInt64(locationId);
            char locationType;

            
            locationType = id == 0 ? 'U' : id < 0 ? 'R' : id < 100 ? 'S' : 'A';
            
            SqlParameter[] parms = new SqlParameter[] {
                new SqlParameter("reportTime",reportTime),
                new SqlParameter("locationType",locationType),
                new SqlParameter("locationId",locationId)
            };

            string Sql =

@"
Select R.RegionId, R.name as Region, S.StateId, S.name as State, AP.AgencyId as AgencyParent, AP.shortname as StateAgency, A.AgencyId as Agency, A.name as ImplAgency, AAP.AgencyTypeId, IT.InventoryTypeId, 
    case when IT.Description is null then 'None - State Agency Only' else IT.Description end as ImplAgencyType from
(
	Select distinct APFW.AgencyId from TAgency_Program_FormWhen APFW where APFW.FormId = '759' 
	and @reportTime between APFW.CYMonthStart and APFW.CYMonthEnd
) Q 
inner join TAgency A on Q.AgencyId = A.AgencyId
inner join TState S on S.StateId = A.StateId
inner join TRegion R on R.RegionId = S.RegionId
left join TAgency AP on A.AgencyParent = AP.AgencyId
left join TAgency_AgencyType AAP on AAP.AgencyId = A.AgencyId and (AAP.AgencyTypeId = 'IMPA' or AAP.AgencyTypeId = 'SA')
left join TInventoryType IT on AAP.InventoryTypeId = IT.InventoryTypeId and IT.InventoryTypeId like 'IA%'
where (@locationType = 'U' or
(@locationType = 'R' and Convert(varchar(10),R.RegionId) = @locationId) or
(@locationType = 'S' and Convert(varchar(10),S.StateId) = @locationId) or
(@locationType = 'A' and A.AgencyId = @locationId))
and @reportTime between AAP.CYMonthStart and AAP.CYMonthEnd";
//order by R.RegionId, S.name, AP.shortname";
            
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Sql, parms);
            
        }

       

    }
}