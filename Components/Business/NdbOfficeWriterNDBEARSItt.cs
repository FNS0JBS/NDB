using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Data;
using System.Data.SqlClient;

//NdbOfficeWriterNDBEARSItt
//template class for EARSItem2 and EARSItem3 reports

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBEARSItt : NdbOfficeWriterReport
    {
        protected string ReportId; //ex: NDBEARSIt2
        protected string locationId;
        protected string timeId;    //ex: 201609
        protected string elementIdList; //somehow _elementList value in NdbReport will be erased in GetReport.aspx.cs
        protected ExcelApplication xlApp;
        protected Workbook workbook;

        protected Dictionary<string, string> dicSheetName = new Dictionary<string, string>(); //mapping between sheetname and location Id

        public NdbOfficeWriterNDBEARSItt()
        {
            
        }

        protected override void GetTimeList()
        {
            this.TimeList = this.TimeIn.Split(new Char[] { ',' })[0] + "09";
        }

        protected override void GetLocationList() {

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];

            if(locationId == "X")
            {
                _locationList = lookup.GetStateByRegion(-8) + lookup.GetStateByRegion(-7) + lookup.GetStateByRegion(-6)
                    + lookup.GetStateByRegion(-5) + lookup.GetStateByRegion(-4) + lookup.GetStateByRegion(-3) + lookup.GetStateByRegion(-2)
                    + "-8,-7,-6,-5,-4,-3,-2,0";

                //GetParticipatingAgency depends on time, so TimeList needs to be ran before GetLocationList?
                DataTable dtIAs = GetParticipatingAgency(this.TimeList, "0").Tables[0];
                for (int i = 0; i < dtIAs.Rows.Count; i++)
                {
                    _locationList += "," + dtIAs.Rows[i]["Agency"].ToString();
                }

            }
            else
            {
                long type = Convert.ToInt64(locationId);
                
                if (type == 0)  
                    _locationList = "-8,-7,-6,-5,-4,-3,-2,0";
                else if (type < 0)  
                    _locationList = lookup.GetStateByRegion(Convert.ToInt32(locationId)) + type.ToString();
                else if (type < 100) 
                {
                    _locationList = "";
                    //GetParticipatingAgency depends on time, so TimeList needs to be ran before GetLocationList?
                    DataTable dtIAs = GetParticipatingAgency(this.TimeList, locationId).Tables[0];
                    for (int i = 0; i < dtIAs.Rows.Count; i++)
                    {
                        _locationList += dtIAs.Rows[i]["Agency"].ToString() + ",";
                    }
                    _locationList += locationId.ToString();
                }
                else
                    _locationList = locationId.ToString();

            }
            //CR 2498
            //_locationList = _locationList.Replace(",14,", ",");
            _locationList = _locationList.Replace(",3,", ",");
            _locationList = _locationList.Replace(",75,", ",");
        }

        
        //open ExcelApplication in a ExcelTemplat, populate data for each location, save as another ExcelApplication, then return.
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            xlApp = GenerateWorkTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);


            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;

            DataSet reportData = GetAllData();
            reportData.DataSetName = "D";
            xlt.RemoveExtraDataMarkers = true;

            //starts from the 2nd sheet (template is the 1st sheet)
            for(int i=1; i< workbook.Worksheets.Count; i++)
            {
                string sheetName = workbook.Worksheets[i].Name;

                if (!dicSheetName.ContainsKey(sheetName)) { continue; } //something wrong.

                string locationId = dicSheetName[sheetName];

                if (locationId == "") { continue; } //something wrong.

                DataView reportView = new DataView(reportData.Tables[0], "locationId='"+locationId+"'", "", DataViewRowState.CurrentRows);
                
                bindingProperties.WorksheetName = sheetName;
                if (reportView.Count > 0)
                {
                    xlt.BindData(reportView, "D", bindingProperties);
                    xlt.BindCellData("", "NoData", bindingProperties);
                }
                else
                {
                    //bind an empty table to the sheet if no data available for the location. SoftArtisians will throw error when bind reportView with empty rows.
                    DataTable dataTable = new DataTable("D");
                    xlt.BindData(dataTable, "D", bindingProperties);
                    xlt.BindCellData("No data available", "NoData", bindingProperties);
                    
                }

                BindInfo(xlt, bindingProperties, locationId);
                
            }

            
            return xlt;

        }

        //create templates for all locations, then do the binding in GenerateWorkBook
        protected virtual ExcelApplication GenerateWorkTemplate()
        {

            DataSet ds;
            //string sheetName = "";
            xlApp = new ExcelApplication();
            //Create the workbook based on an existing template.
            workbook = xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName);
            

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;
            dicSheetName.Clear();
            //locationId = "X";
            //timeId = "201609";

            if (locationId == "X")
            {

                /******************************************
                 ALL - include Agencies, States, Regions, and US
                *******************************************/

                ds = GetParticipatingAgency(timeId, "0"); //Get All Participating Agencies

                //Regions
                DataTable dtRegion = lookup.GetRegionList().Tables[0];
                foreach (DataRow dr in dtRegion.Rows)
                {
                    string regionId = dr["RegionId"].ToString();
                    if (regionId == "-1") continue;    //do not include DOD region

                    //Put States in that region first:
                    DataTable dtState = lookup.GetStateList(Convert.ToInt32(dr["RegionId"])).Tables[0];
                    foreach (DataRow drState in dtState.Rows)
                    {
                        string stateId = drState["StateId"].ToString();
                        //only consider 53 states, exclude AS,GU,MP
                        //CR 2498
                        //if (stateId.Equals("3") || stateId.Equals("14") || stateId.Equals("75")) continue;
                        if (stateId.Equals("3") || stateId.Equals("75")) continue;
                        //Get all agencies in the state order by regionId, stateId and agencyId
                        DataRow[] agencies = ds.Tables[0].Select("StateId=" + stateId, "RegionId,State,Agency");
                        
                        for(int i=0;i<agencies.Count();i++)
                        {
                            DataRow drAgency = agencies[i];
                            CreateSheet(drAgency["Agency"].ToString(), drAgency["Agency"].ToString());
                        }

                        CreateSheet(drState["ShortName"].ToString(), stateId);
                    }

                    //Put region:
                    CreateSheet(dr["ShortName"].ToString(), regionId);
                }


                //US
                CreateSheet("US", "0");
            }
            //US Level
            else if (locationId == "0")
            {
                //Regions
                DataTable dtRegion = lookup.GetRegionList().Tables[0];
                foreach (DataRow dr in dtRegion.Rows)
                {
                    string regionId = dr["RegionId"].ToString();
                    if (regionId == "-1") continue;    //do not include DOD region

                    CreateSheet(dr["ShortName"].ToString(), regionId);
                
                }

                //US
                CreateSheet("US", "0");
            }

            //Region Level location
            else if (Convert.ToInt64(locationId) < 0)
            {
                DataTable dtState = lookup.GetStateList(Convert.ToInt32(locationId)).Tables[0];
                foreach (DataRow drState in dtState.Rows)
                {
                    string stateId = drState["StateId"].ToString();
                    //only consider 53 states, exclude AS,GU,MP
                    //CR 2498
                    //if (stateId.Equals("3") || stateId.Equals("14") || stateId.Equals("75")) continue;
                    if (stateId.Equals("3") || stateId.Equals("75")) continue;
                    CreateSheet(drState["ShortName"].ToString(), stateId);
                }

                CreateSheet(lookup.GetName(Convert.ToInt32(locationId)), locationId);
            }
            //State Level location
            else if (Convert.ToInt64(locationId) < 100)
            {
                ds = GetParticipatingAgency(timeId, locationId); //Get All Participating Agencies
                
                //Get all agencies in the state order by regionId, stateId and agencyId
                DataRow[] agencies = ds.Tables[0].Select("StateId=" + locationId, "RegionId,State,Agency");

                for (int i = 0; i < agencies.Count(); i++)
                {
                    DataRow drAgency = agencies[i];
                    CreateSheet(drAgency["Agency"].ToString(), drAgency["Agency"].ToString());
                }

                CreateSheet(lookup.GetName(Convert.ToInt32(locationId)), locationId);
            }

            //IA
            else
            {
                CreateSheet(locationId, locationId);
            }


            //hide the template; 
            //need to call this function after the template being hidden. or Excel can't open the file!!!
            workbook.Worksheets[0].Visibility = Worksheet.SheetVisibility.Hidden;
            workbook.Worksheets[1].Select();


            return xlApp;
           

        }


        protected virtual void CreateSheet(string sheetName, string locationId)
        {
            workbook.Worksheets.CopySheet(workbook.Worksheets["template"], workbook.Worksheets.Count, sheetName);
            dicSheetName.Add(sheetName, locationId);
        }

        protected virtual DataSet GetAllData()
        {

            string elementListInBracket = "[" + String.Join("],[",GetElementList()) + "]"; //ex: [75007],[75012]
            this.ElementList = elementIdList;
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList, lookup.GetReportCutOffTime(this.ReportId, DataBaseName));
            //use Pivot table.
            string sql = ndbQuery.Sql + "      SELECT LocationId,AgencyId,StateId,RegionId,LookupId, " + elementListInBracket + " from @MeasureTime As SourceTable Pivot(Avg(CellValue) For [ElementId] in (" + elementListInBracket + ")) As D";
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
        }

        protected virtual string[] GetElementList()
        {
            return elementIdList.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        }
        
        
        protected virtual void BindInfo(SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt, DataBindingProperties bindingProperties, string locationId)
        {
            string us = "";
            string regionName = "";
            string stateName = "";
            string IA = "";
            
            if (locationId == "0") {
                us = "US Total";        
            }
            else if(Convert.ToInt64(locationId) < 0)
            {
                regionName = lookup.GetName(Convert.ToInt32(locationId));
            }
            else if(Convert.ToInt64(locationId) < 100)
            {
                DataTable dt = lookup.GetStateInfo(locationId).Tables[0];
                regionName = dt.Rows[0]["RegionName"].ToString();
                stateName = dt.Rows[0]["StateName"].ToString();
            }
            else
            {
                DataRow dr = lookup.GetAgencyInfo(locationId).Tables[0].Rows[0];
                regionName = dr["RegionName"].ToString();
                stateName = dr["StateName"].ToString();
                IA = locationId;
            }

            xlt.BindCellData("Fiscal Year " + this.TimeIn.Substring(0, 4), "FiscalYear", bindingProperties);
            xlt.BindCellData("DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"), "Date", bindingProperties);
            xlt.BindCellData("TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt"), "Time", bindingProperties);
            xlt.BindCellData(us==""? regionName == "" ? "" : ("Region: " + regionName) : "US Total", "Region", bindingProperties);
            xlt.BindCellData(stateName == "" ? "" : "State: " + stateName, "State", bindingProperties);
            xlt.BindCellData(IA == "" ? "" : "IA: " + IA, "IA", bindingProperties);
            
            
        }

        //clean up all charts and delete rows given the sheet, in case if no data available. (still pending on client's decision)
        //ex: CleanUpSheet(workbook.Worksheets[6], 5, 60);
        protected virtual void CleanUpSheet(Worksheet worksheet, int startRow, int count)
        {
            //Remove all charts
            while (worksheet.Charts.Count > 0)
                worksheet.Charts.Remove(0);
            //Delete certain rows
            worksheet.DeleteRows(startRow, count);
        }


        //Get Participating EARS agencies given reporting time and locationId
        //This is copied from EARSItem1.cs
        protected DataSet GetParticipatingAgency(string reportTime, string locationId)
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