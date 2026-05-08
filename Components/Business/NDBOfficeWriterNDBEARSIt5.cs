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


namespace Ndb8.Business
{

    public class NdbOfficeWriterNDBEARSIt5 : NdbOfficeWriterReport
    {
        protected string ReportId; //ex: NDBEARSIt5
        protected string locationId;
        protected string timeId;    //ex: 201609
        protected string elementIdList; //we are not using element Ids in EARSItem5.
        ExcelApplication xlApp;
        Workbook workbook;
        
        protected Dictionary<string, string> dicSheetName = new Dictionary<string, string>(); //mapping between sheetname and location Id

        //Dictionary of # of interventions
        protected Dictionary<string, Dictionary<string, long>> dicI = new Dictionary<string, Dictionary<string, long>>();
        //Dictionary of Participating agencies
        protected Dictionary<string, Dictionary<string, Dictionary<string, int>>> dicA = new Dictionary<string, Dictionary<string, Dictionary<string, int>>>();

        //key value to the cell on static table. 
        protected static Dictionary<string, string> dicTemplateField = new Dictionary<string, string>()
        {
            //Column B
            {"ColB_IndirectEducation","B0" },
            {"ColB_DE","B1" },
            {"ColB_SM","B2" },
            {"ColB_PSE","B3" },
            {"ColB_DE,SM","B4"},
            {"ColB_DE,PSE","B5" },
            {"ColB_SM,PSE","B6" },
            {"ColB_DE,SM,PSE","B7" },
            //Column D
            {"ColD_P","D0" },
            {"ColD_D","D1" },
            {"ColD_I","D2" },
            {"ColD_T & E","D3"},
            //Column E
            {"ColE_H/L","E0" },
            {"ColE_N","E1" },
            {"ColE_F","E2" },
            {"ColE_M","E3" },
            {"ColE_AI/AN","E4" },
            {"ColE_A","E5" },
            {"ColE_B","E6" },
            {"ColE_NH/PI","E7" },
            {"ColE_W","E8" },
            {"ColE_<5","E9" },
            {"ColE_5-17","E10" },
            {"ColE_18-59","E11" },
            {"ColE_>60","E12" },
            {"ColE_AA","E13" },
            //Column F
            {"ColF_EstimatedReach","F0" },
            //Column G
            {"ColG_C","G0" },
            {"ColG_S","G1" },
            {"ColG_V","G2" },
            {"ColG_O","G3" },

        };



        protected static Dictionary<string, string[]> dicTypeOfSettings = new Dictionary<string, string[]>()
        {
            {"A", new string[2]{"EAT","Congregate meal sites/senior nutrition centers"} },
            {"B", new string[2]{"EAT","Fast food chains"} },
            {"C", new string[2]{"EAT","Mobile vending/food trucks"}},
            {"D", new string[2]{"EAT","Restaurants"}},
            {"E", new string[2]{"EAT","Soup kitchens"}},
            {"F", new string[2]{"EAT","USDA Summer Meals sites"}},
            {"O1", new string[2]{"EAT","Other places people go to eat"}},

            {"G", new string[2]{"LEARN","Before- and after-school programs"}},
            {"H", new string[2]{"LEARN","Early care and education facilities (includes child care centers and day care homes as well as Head Start, preschool, and pre-kindergarten programs)"}},
            {"I", new string[2]{"LEARN","Extension offices"}},
            {"J", new string[2]{"LEARN","Family resource centers"}},
            {"K", new string[2]{"LEARN","Libraries"}},
            {"L", new string[2]{"LEARN","Mobile education sites"}},
            {"M", new string[2]{"LEARN","Schools (K-12, elementary, middle, and high)"}},
            {"N", new string[2]{"LEARN","Schools (colleges and universities)"}},
            {"O", new string[2]{"LEARN","WIC clinics"}},
            {"O2", new string[2]{"LEARN","Other places people go to learn"}},

            {"P", new string[2]{"LIVE","Emergency shelters and temporary housing sites"}},
            {"Q", new string[2]{"LIVE","Faith-based centers/places of worship"}},
            {"R", new string[2]{"LIVE","Health care clinics and hospitals"}},
            {"S", new string[2]{"LIVE","Indian reservations"}},
            {"T", new string[2]{"LIVE","Individual homes or public housing sites"}},
            {"U", new string[2]{"LIVE","Group living arrangements/residential treatment centers"}},
            {"O3", new string[2]{"LIVE","Other settings where people live or live nearby"}},

            {"V", new string[2]{"PLAY","Bicycle and walking paths"}},
            {"W", new string[2]{"PLAY","Community and recreation centers"}},
            {"X", new string[2]{"PLAY","State/county fairgrounds"}},
            {"Y", new string[2]{"PLAY","Gardens (community/school)"}},
            {"Z", new string[2]{"PLAY","Parks and open spaces"}},
            {"O4", new string[2]{"PLAY","Other places people go to play"}},

            {"AA", new string[2]{"SHOP","Farmers markets"}},
            {"BB", new string[2]{"SHOP","Food assistance sites, food banks, and food pantries"}},
            {"CC", new string[2]{"SHOP","FDPIR distribution sites3"}},
            {"DD", new string[2]{"SHOP","Small food stores (≤3 registers)"}},
            {"EE", new string[2]{"SHOP","Large food stores and retailers (4+registers)"}},
            {"O5", new string[2]{"SHOP","Other places people go to shop for or access food"}},

            {"FF", new string[2]{"WORK","Adult education, job training, TANF,4 and veteran services sites"}},
            {"GG", new string[2]{"WORK","Military bases"}},
            {"HH", new string[2]{"WORK","SNAP offices"}},
            {"II", new string[2]{"WORK","Worksites with low-wage workers"}},
            {"O6", new string[2]{"WORK","Other places people go to work"}}
            
        };

        protected static Dictionary<string, string> dicChannels = new Dictionary<string, string>()
        {
            {"A","Articles"},
            {"B","Billboards, bus/van wraps, or other signage"},
            {"C","Calendars"},
            {"E","Electronic materials"},
            {"H","Hard copy materials"},
            {"N","Nutrition education reinforcement items"},
            {"P","Point-of-sale or distribution signage"},
            {"R","Radio public service announcement"},
            {"S","Social media"},
            {"T","TV public service announcement"},
            {"V","Videos"},
            {"W","Websites"},
            {"O","Other"}

        };


        protected static Dictionary<string, string[]> dicTopics = new Dictionary<string, string[]>()
        {
            {"A", new string[2]{"Individual knowledge and skills","MyPlate food groups and portions for a healthy eating pattern"} },
            {"B", new string[2]{"Individual knowledge and skills","Food shopping and resource management"} },
            {"C", new string[2]{"Individual knowledge and skills","Food preparation/cooking and food safety"} },
            {"D", new string[2]{"Individual knowledge and skills","Promoting and maintaining a healthy weight"} },
            {"E", new string[2]{"Individual knowledge and skills","Prevention of obesity, diabetes, and other chronic diseases"} },
            {"F", new string[2]{"Individual behaviors", "Fruits and vegetables"} },
            {"G", new string[2]{"Individual behaviors", "Whole grains"} },
            {"H", new string[2]{"Individual behaviors", "Dairy"} },
            {"I", new string[2]{"Individual behaviors", "Protein foods"} },
            {"J", new string[2]{"Individual behaviors", "Healthy fats and oils"} },
            {"K", new string[2]{"Individual behaviors", "Fiber-rich foods"} },
            {"L", new string[2]{"Individual behaviors", "Water"} },
            {"M", new string[2]{"Individual behaviors", "Limiting added sugars"} },
            {"N", new string[2]{"Individual behaviors", "Limiting saturated fats"} },
            {"O", new string[2]{"Individual behaviors", "Limiting sodium"} },
            {"P", new string[2]{"Engagement in physical activity", "Active commuting"} },
            {"Q", new string[2]{"Engagement in physical activity", "Participation in sports and recreational activities" } },
            {"R", new string[2]{"Engagement in physical activity", "Reducing sedentary activities and screen time"} },
            {"S", new string[2]{"Engagement in physical activity", "Other"} }

        };

        
        public NdbOfficeWriterNDBEARSIt5()
        {
            ReportId = "NDBEARSIt5";
            ReportName = "EARS Item 5";
            TemplateFileName = "EARSItem5.xlsx";
            
            elementIdList = @"";// no elements used in this EARSItem5 report.
        }

        protected override void GetTimeList()
        {
            this.TimeList = this.TimeIn.Split(new Char[] { ',' })[0] + "09";
        }

        protected string GetFormVersion()
        {

            int fiscalYear = Convert.ToInt16(this.TimeList.Substring(0, 4));
            return fiscalYear >= 2018 ? "201703" : "201609";
            //according to FPRS CR 40027 -- The new Form Version will begin with the FY18 report.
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

        
        //open ExcelApplication in a ExcelTemplat, populate data for each location, then return.
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;
            //for US location: use a different function and return.
            if (locationId == "0") return GenerateWorkBookUS();

            xlApp = GenerateWorkTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);


            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
           

            DataSet reportData = GetAllData(timeId, locationId=="X"?"0":locationId); 
            reportData.DataSetName = "D";
            xlt.RemoveExtraDataMarkers = true;

            //starts from the 2nd sheet (template is the 1st sheet)
            for(int i=1; i< workbook.Worksheets.Count; i++)
            {
                string sheetName = workbook.Worksheets[i].Name;

                if (!dicSheetName.ContainsKey(sheetName)) { continue; } //something wrong.

                string locationId = dicSheetName[sheetName];

                if (locationId == "") { continue; } //something wrong.

                long id = Convert.ToInt64(locationId);
                string locationCriteria;


                locationCriteria = id == 0 ? "" : id < 0 ? ("regionId='"+locationId+"'") : id < 100 ? ("stateId='"+locationId+"'") : ("agencyId='"+locationId+"'");

                DataView reportView = new DataView(reportData.Tables[0], locationCriteria, "regionId,stateId,agencyId,submissionId,rowIdentifier", DataViewRowState.CurrentRows);

                
                bindingProperties.WorksheetName = sheetName;
                if (reportView.Count > 0)
                {
                    long numOfTotalSites;
                    FillDictionaries(reportView);
                    DataSet DS = ConvertDictionaryToDataset(out numOfTotalSites);
                    
                    xlt.BindData(reportView, "D", bindingProperties);
                    xlt.BindCellData("", "NoData", bindingProperties);
                    //bind static tables here:
                    xlt.BindData(DS.Tables["Interventions"], "SI", bindingProperties);
                    xlt.BindData(DS.Tables["Agencies"], "SA", bindingProperties);
                    //bind dynamic tables here:
                    xlt.BindData(DS.Tables["TypeOfSettings"], "H", bindingProperties);
                    xlt.BindData(DS.Tables["IndirectChannels"], "I", bindingProperties);
                    xlt.BindData(DS.Tables["Topics"], "J", bindingProperties);

                    //special handling -- exclude Other from list/graph, but still count into total, so we need a seperate parameter here.
                    xlt.BindCellData(numOfTotalSites, "numOfTotalSites", bindingProperties);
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

        
        //US using a different template than other location criteria.
        public SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBookUS()
        {
            xlApp = GenerateWorkTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;

            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            
            DataSet reportData = GetAllData(timeId, locationId);
            reportData.DataSetName = "D";
            xlt.RemoveExtraDataMarkers = true;


            DataView reportView = new DataView(reportData.Tables[0], "", "regionId,stateId,agencyId,submissionId,rowIdentifier", DataViewRowState.CurrentRows);

            //No need to specify worksheet. since the data source should bind accross multiple sheets.
            if (reportView.Count > 0)
            {
                long numOfTotalSites;
                FillDictionaries(reportView);
                DataSet DS = ConvertDictionaryToDataset(out numOfTotalSites);

                xlt.BindData(reportView, "D", bindingProperties);
                xlt.BindCellData("", "NoData", bindingProperties);
                
                xlt.BindData(DS.Tables["Interventions"], "SI", bindingProperties);
                xlt.BindData(DS.Tables["Agencies"], "SA", bindingProperties);

                xlt.BindData(DS.Tables["Topics"], "J", bindingProperties);

                xlt.BindData(DS.Tables["TypeOfSettings"], "H", bindingProperties);
                //special handling -- exclude Other from list/graph, but still count into total, so we need a seperate parameter here.
                xlt.BindCellData(numOfTotalSites, "numOfTotalSites", bindingProperties);

                xlt.BindData(DS.Tables["IndirectChannels"], "I", bindingProperties);
                
            }
            else
            {
                //bind an empty table to the sheet if no data available for the location. SoftArtisians will throw error when bind reportView with empty rows.
                DataTable dataTable = new DataTable("D");
                xlt.BindData(dataTable, "D", bindingProperties);
                xlt.BindCellData("No data available", "NoData", bindingProperties);

            }

            BindInfo(xlt, bindingProperties, locationId);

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
            int totalSheetsInTemplate = workbook.Worksheets.Count;  //sheets for US span from 1 to end (zero based) 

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
                        //if (stateId.Equals("3") || stateId.Equals("14") || stateId.Equals("75")) continue;
                        //CR 2498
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
            //US Level -- show only one US tab
            else if (locationId == "0")
            {
                //Regions
                //
                //DataTable dtRegion = lookup.GetRegionList().Tables[0];
                //foreach (DataRow dr in dtRegion.Rows)
                //{
                //    string regionId = dr["RegionId"].ToString();
                //    if (regionId == "-1") continue;    //do not include DOD region

                //    CreateSheet(dr["ShortName"].ToString(), regionId);

                //}
                //

                //US
                //CreateSheet("US", "0");
                //Since use a different template for US location, don't need to create sheet. just use the template.
            }

            //Region Level location -- show only one region tab
            else if (Convert.ToInt64(locationId) < 0)
            {
                //
                //DataTable dtState = lookup.GetStateList(Convert.ToInt32(locationId)).Tables[0];
                //foreach (DataRow drState in dtState.Rows)
                //{
                //    string stateId = drState["StateId"].ToString();
                //    //only consider 53 states, exclude AS,GU,MP
                //    if (stateId.Equals("3") || stateId.Equals("14") || stateId.Equals("75")) continue;

                //    CreateSheet(drState["ShortName"].ToString(), stateId);
                //}
                //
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
            if (locationId != "0")
            {
                //hide all sheets in template
                for(int i = 0; i < totalSheetsInTemplate; i++)
                {
                    workbook.Worksheets[i].Visibility = Worksheet.SheetVisibility.Hidden;

                }
                //need to call this function after the template being hidden. or Excel can't open the file!!! 
                workbook.Worksheets[totalSheetsInTemplate].Select();

            }
            else
            {
                //only hide the first sheet.
                workbook.Worksheets[0].Visibility = Worksheet.SheetVisibility.Hidden;
                workbook.Worksheets[1].Select();
            }

            return xlApp;
           

        }


        protected virtual void CreateSheet(string sheetName, string locationId)
        {
            workbook.Worksheets.CopySheet(workbook.Worksheets["template"], workbook.Worksheets.Count, sheetName);
            dicSheetName.Add(sheetName, locationId);
            
        }
        
        public DataSet GetAllData(string reportTime, string locationId)
        {
            long id = Convert.ToInt64(locationId);
            char locationType;

                        

            locationType = id == 0 ? 'U' : id < 0 ? 'R' : id < 100 ? 'S' : 'A';

            SqlParameter[] parms = new SqlParameter[] {
                new SqlParameter("reportTime",reportTime),
                new SqlParameter("locationType",locationType),
                new SqlParameter("locationId",locationId)
            };

            string sql = @"
select PA.StateId, PA.AgencyId, PA.StateName, PA.RegionId,PA.SubmissionId, PA.RowIdentifier
 ,[759.$Version$.B_5.A_X] as [B_5.A_X],[759.$Version$.B_5.B_X] as [B_5.B_X],[759.$Version$.B_5.D_X] as [B_5.D_X],[759.$Version$.B_5.E_X] as [B_5.E_X],[759.$Version$.B_5.G_X] as [B_5.G_X],[759.$Version$.B_5.H_X] as [B_5.H_X],[759.$Version$.B_5.I_X] as [B_5.I_X],[759.$Version$.B_5.J_X] as [B_5.J_X]
 ,[759.$Version$.B_5.C] as [B_5.C],[759.$Version$.B_5.F_X] as [B_5.F_X]
from
(select A.AgencyId, ST.StateId,ST.name as StateName, R.RegionId, DR.SubmissionId, DR.LookupId,DR.RowIdentifier,DR.FormId,DR.CellValue,DR.formCellId from TSubmissionDataTextRow759 DR
inner join TSubmission759 S on DR.SubmissionId = S.SubmissionId
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TState ST on ST.STateId = A.StateId
inner join TRegion R on R.RegionId = ST.RegionId
inner join (
		select max(Revision) as Revision,AgencyId, ForCYMonth,OnCYMonth,FormId,[Version] from TSubmission759
		group by AgencyId, ForCYMonth, OnCYMonth,FormId, [Version]
	) M on S.AgencyId = M.AgencyId and S.ForCYMonth = M.ForCYMonth and S.OnCYMonth = M.OnCYMonth and M.FormId = S.FormId and M.[Version] = S.[Version] and M.Revision = S.Revision

where S.FormId = '759' and S.[Version] = '$Version$' and S.ForCYMonth = @reportTime
and (@locationType = 'U' or
(@locationType = 'R' and Convert(varchar(10),R.RegionId) = @locationId) or
(@locationType = 'S' and Convert(varchar(10),ST.StateId) = @locationId) or
(@locationType = 'A' and A.AgencyId = @locationId))

) as SourceTable
pivot (max(CellValue) for formCellId in ([759.$Version$.B_5.A_X],[759.$Version$.B_5.B_X],[759.$Version$.B_5.D_X],[759.$Version$.B_5.E_X],[759.$Version$.B_5.G_X],[759.$Version$.B_5.H_X],[759.$Version$.B_5.I_X],[759.$Version$.B_5.J_X])) as PA

left join

(
	select *, 
    case when [759.$Version$.B_5.C1] is null and [759.$Version$.B_5.C2] is null then ' of '
		when [759.$Version$.B_5.C1] is null then '  of' + Convert(varchar(10), cast([759.$Version$.B_5.C2] as int))
		when [759.$Version$.B_5.C2] is null then Convert(varchar(10), cast([759.$Version$.B_5.C1] as int)) + ' of '
		else Convert(varchar(10), cast([759.$Version$.B_5.C1] as int)) + ' of ' + Convert(varchar(10), cast([759.$Version$.B_5.C2] as int))
	end as [759.$Version$.B_5.C]

    from 
	(select A.AgencyId, ST.StateId, ST.name as StateName, R.RegionId, DR.SubmissionId,DR.LookupId,DR.RowIdentifier,DR.FormId,DR.CellValue,DR.formCellId from TSubmissionDataRow759 DR
	inner join TSubmission759 S on DR.SubmissionId = S.SubmissionId
	inner join TAgency A on S.AgencyId = A.AgencyId
	inner join TState ST on ST.STateId = A.StateId
	inner join TRegion R on R.RegionId = ST.RegionId
	inner join (
			select max(Revision) as Revision,AgencyId, ForCYMonth,OnCYMonth,FormId,[Version] from TSubmission759
			group by AgencyId, ForCYMonth, OnCYMonth,FormId, [Version]
		) M on S.AgencyId = M.AgencyId and S.ForCYMonth = M.ForCYMonth and S.OnCYMonth = M.OnCYMonth and M.FormId = S.FormId and M.[Version] = S.[Version] and M.Revision = S.Revision

	where S.FormId = '759' and S.[Version] = '$Version$' and S.ForCYMonth = @reportTime
	and @locationType = 'U' or
	(@locationType = 'R' and Convert(varchar(10),R.RegionId) = @locationId) or
	(@locationType = 'S' and Convert(varchar(10),ST.StateId) = @locationId) or
	(@locationType = 'A' and A.AgencyId = @locationId)

	) as SourceTable
	pivot (avg(CellValue) for formCellId in ([759.$Version$.B_5.C1],[759.$Version$.B_5.C2],[759.$Version$.B_5.F_X])) as PivotTable

) as PB on PA.SubmissionId = PB.SubmissionId and PA.RowIdentifier = PB.RowIdentifier
order by PA.RegionId, PA.StateId, PA.AgencyId, PA.SubmissionId, Convert(decimal,PB.RowIdentifier)

            ";

            sql = sql.Replace("$Version$", GetFormVersion());

            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);

        }

        public void FillDictionaries(DataView dv)
        {
            //clean all dictionaries
            clearDictionaries();

            string fc;
            string key;
            string agencyId;
            string stateName;
            char delimiter = ',';
            foreach(DataRowView rowview in dv)
            {
                DataRow dr = rowview.Row;

                agencyId = dr["AgencyId"].ToString().Trim();
                stateName = dr["StateName"].ToString().Trim();
                fc = getFormCellId("B");
                key = (dr[fc] is DBNull) ? "IndirectEducation" : dr[fc].ToString();  //Indirect Education Only

                //Column B:  Intervention Type(s) (DE, SM and/or PSE) 
                putInDictionary("B", key, 1);
                putInAgencyDictionary("B", key, agencyId);

                //Column D: Implementation Stage
                fc = getFormCellId("D");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: P,D,I,T & E
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(',');
                    foreach(var str in substrings)
                    {
                        putInDictionary("D", str.Trim(),1 );
                        putInAgencyDictionary("D", str.Trim(), agencyId);
                    }
                }

                //Column E: Priority Populations
                fc = getFormCellId("E");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: H/L,B,W,F,M,18-59,>60
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(delimiter);
                    foreach (var str in substrings)
                    {
                        putInDictionary("E", str.Trim(), 1);
                        putInAgencyDictionary("E", str.Trim(), agencyId);
                    }
                }
                //Column F: Estimated Reach (Dictionary is an over kill for this column, but just for consistency)
                fc = getFormCellId("F");
                long value = (dr[fc] is DBNull) ? 0 : Convert.ToInt64(dr[fc]);  //example: 400

                if(value >= 0)  //even though the value is zero, I still need to count is as an implementing agency.
                {
                    putInDictionary("F", "EstimatedReach", value);
                    putInAgencyDictionary("F", "EstimatedReach", agencyId);
                }


                //Column G: Data Sources
                fc = getFormCellId("G");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: C,S,V,O
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(delimiter);
                    foreach (var str in substrings)
                    {
                        putInDictionary("G", str.Trim(), 1);
                        putInAgencyDictionary("G", str.Trim(), agencyId);
                    }
                }

                //Column H: Intervention Settings and Number of Sites Per Setting
                fc = getFormCellId("H");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: E,1;H,25;J,12;O,25;P,3;Q,30;R,3;T,3;AA,3;BB,16
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(';');
                    foreach (var str in substrings)
                    {
                        string[] pair = str.Split(',');
                        if (pair.Length == 2)
                        {
                            putInDictionary("H", pair[0].Trim(), 1);    //# of interventions
                            putInDictionary("HSites", pair[0].Trim(), Convert.ToInt64(pair[1].Trim()));  //# of sites.
                            putInAgencyDictionary("H", pair[0].Trim(), agencyId);

                            
                        }
                    }
                }

                //Column I: Indirect Intervention Channels
                fc = getFormCellId("I");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: A,E,H,N,R,S,V,W
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(',');
                    foreach (var str in substrings)
                    {
                        putInDictionary("I", str.Trim(), 1);    //count how many interventions are of this channel
                        putInAgencyDictionary("I", str.Trim(), agencyId); //count # of participating agencies of this channel
                    }
                }

                //Column J: Intervention Topics
                fc = getFormCellId("J");
                key = (dr[fc] is DBNull) ? "" : dr[fc].ToString();  //example: A,B,C,D,E,F,G,H,I,J,K,L,M,N,O,Q,R
                if (key.Length > 0)
                {
                    string[] substrings = key.Split(',');
                    foreach (var str in substrings)
                    {
                        putInDictionary("J", str.Trim(), 1);    //# of interventions
                        putInAgencyDictionary("J", str.Trim(), agencyId); //# of participating agencies
                    }
                }



            }

        }

        
        public DataSet ConvertDictionaryToDataset(out long numOfTotalSites)
        {
            DataSet ds = new DataSet("ALL");
            DataTable dt = new DataTable("Interventions");
            foreach (string fieldName in dicTemplateField.Values)
                dt.Columns.Add(fieldName);

            
            DataRow dr = dt.NewRow();

            foreach(var column in dicI.Keys)
            {
                //Static tables
                if(column=="B" || column=="D" || column=="E" || column=="G"|| column=="F")
                foreach (KeyValuePair<string, long> entry in dicI[column])
                {
                    string colName = dicTemplateField["Col"+column+"_"+entry.Key];

                    if (colName == null || !dt.Columns.Contains(colName)) throw new Exception(column + " Field name doesn't exist" + entry.Key);
                    dr[colName] = entry.Value;
                }

            }
            dt.Rows.Add(dr);
            ds.Tables.Add(dt);

            DataTable dtAgency = new DataTable("Agencies");
            foreach (string fieldName in dicTemplateField.Values)
                dtAgency.Columns.Add(fieldName);

            DataRow drAgency = dtAgency.NewRow();

            foreach (var column in dicA.Keys)
            {
                //Static tables
                if (column == "B" || column == "D" || column == "E" || column == "G" || column== "F")
                    foreach (KeyValuePair<string, Dictionary<string,int>> entry in dicA[column])
                    {
                        string colName = dicTemplateField["Col"+column+"_"+entry.Key];
                        if (colName == null || !dt.Columns.Contains(colName)) throw new Exception(column + " Field name doesn't exist" + entry.Key);

                        drAgency[colName] = entry.Value.Keys.Count;  //how many participating agencies

                    }
            }
            dtAgency.Rows.Add(drAgency);
            ds.Tables.Add(dtAgency);

            //Create a dynamic table for column H
            DataTable dtSettings = new DataTable("TypeOfSettings");
            dtSettings.Columns.Add("H0");   //Type of Setting
            dtSettings.Columns.Add("H1");   //# of interventions
            dtSettings.Columns.Add("H2");   //# of participating agencies
            dtSettings.Columns.Add("Category");   //upper level of category of the settings:EAT
            dtSettings.Columns.Add("HSites");   //# of sites

            numOfTotalSites = 0; //count # of total sites manually, because we need to exclude Others from list/graph, but include them in the total

            if (dicI.ContainsKey("H"))
            foreach (KeyValuePair<string, long> entry in dicI["H"])
            {
                DataRow drSettings = dtSettings.NewRow();
                if (!dicTypeOfSettings.ContainsKey(entry.Key)) continue; //The key is not defined in our list.

                //special handling to exclude "others" from list, but include in site total.
                if (entry.Key.StartsWith("O") && entry.Key.Length > 1) //O1,O2,O3,O4,O5,O6 (but not O)
                {
                    numOfTotalSites += dicI["HSites"].ContainsKey(entry.Key) ? dicI["HSites"][entry.Key] : 0;
                    continue;
                }
                /////

                drSettings["Category"] = dicTypeOfSettings[entry.Key][0];
                drSettings["H0"] = dicTypeOfSettings[entry.Key][1];
                drSettings["H1"] = entry.Value;
                drSettings["H2"] = dicA["H"].ContainsKey(entry.Key) ? dicA["H"][entry.Key].Keys.Count : 0; //we supposed that agency list exists for this setting symbol
                drSettings["HSites"] = dicI["HSites"].ContainsKey(entry.Key) ? dicI["HSites"][entry.Key] : 0;   //supposed the dictionary of sites have this symbol too.
                dtSettings.Rows.Add(drSettings);

                numOfTotalSites += dicI["HSites"].ContainsKey(entry.Key) ? dicI["HSites"][entry.Key] : 0;
            }
            dtSettings.DefaultView.Sort = "Category";
            dtSettings = dtSettings.DefaultView.ToTable();

            //remove category from the 2nd item to the remaining items in that category -- for drawing chart
            string tempCategory = "";
            for (int i = 0; i < dtSettings.Rows.Count; i++)
            {
                if (dtSettings.Rows[i]["Category"].ToString() == tempCategory)
                    dtSettings.Rows[i]["Category"] = "";
                else
                    tempCategory = dtSettings.Rows[i]["Category"].ToString();
            }
            /////////////////////////////
            ds.Tables.Add(dtSettings);

            //Create a dynamic table for column I
            DataTable dtChannels = new DataTable("IndirectChannels");
            dtChannels.Columns.Add("I0");   //key
            dtChannels.Columns.Add("I1");
            dtChannels.Columns.Add("I2");
            dtChannels.Columns.Add("I3");

            if(dicI.ContainsKey("I"))
            foreach (KeyValuePair<string, long> entry in dicI["I"])
            {
                DataRow drChannels = dtChannels.NewRow();
                if (!dicChannels.ContainsKey(entry.Key)) continue;

                drChannels["I0"] = entry.Key;
                drChannels["I1"] = dicChannels[entry.Key];
                drChannels["I2"] = entry.Value;
                drChannels["I3"] = dicA["I"].ContainsKey(entry.Key) ? dicA["I"][entry.Key].Keys.Count : 0;

                dtChannels.Rows.Add(drChannels);
            }
            dtChannels.DefaultView.Sort = "I0";
            dtChannels = dtChannels.DefaultView.ToTable();

            ds.Tables.Add(dtChannels);

            //Create a dynamic table for column J
            DataTable dtTopics = new DataTable("Topics");
            dtTopics.Columns.Add("J0");
            dtTopics.Columns.Add("J1");
            dtTopics.Columns.Add("J2");
            dtTopics.Columns.Add("J3");
            dtTopics.Columns.Add("Category");

            if(dicI.ContainsKey("J"))
            foreach (KeyValuePair<string, long> entry in dicI["J"])
            {
                DataRow drTopics = dtTopics.NewRow();
                if (!dicTopics.ContainsKey(entry.Key)) continue;

                drTopics["J0"] = entry.Key;
                drTopics["J1"] = dicTopics[entry.Key][1];
                drTopics["J2"] = entry.Value;
                drTopics["J3"] = dicA["J"].ContainsKey(entry.Key) ? dicA["J"][entry.Key].Keys.Count : 0;
                drTopics["Category"] = dicTopics[entry.Key][0];

                dtTopics.Rows.Add(drTopics);
            }
            dtTopics.DefaultView.Sort = "J0";
            dtTopics = dtTopics.DefaultView.ToTable();

            //remove category from the 2nd item to the remaining items in that category -- for drawing chart
            tempCategory = "";
            for (int i = 0; i < dtTopics.Rows.Count; i++)
            {
                if (dtTopics.Rows[i]["Category"].ToString() == tempCategory)
                    dtTopics.Rows[i]["Category"] = "";
                else
                    tempCategory = dtTopics.Rows[i]["Category"].ToString();
            }

            ds.Tables.Add(dtTopics);

            return ds;
        }

       

        private void clearDictionaries()
        {
            foreach(var column in dicI.Keys)
            {
                dicI[column].Clear();
            }

            foreach(var column in dicA.Keys)
            {
                foreach(var key in dicA[column].Keys)
                {
                    dicA[column][key].Clear();
                }
                dicA[column].Clear();
            }
        }
       


        //put into the dictionary : dicI (count # of interventions for each symbol, or # of sites, etc)
        private void putInDictionary(string column, string key, long value)
        {
            if (key == "") return;

            //check if the dictionary for that column exists
            if (!dicI.ContainsKey(column))
                dicI.Add(column, new Dictionary<string, long>());



            if (dicI[column].ContainsKey(key))
                dicI[column][key] = dicI[column][key] + value;
            else
                dicI[column].Add(key, value);
            
        }

        private void putInAgencyDictionary(string column, string key, string agency)
        {
            if (key == "" || agency == "") return;

            if (!dicA.ContainsKey(column))
                dicA.Add(column, new Dictionary<string, Dictionary<string, int>>());

            if (!dicA[column].ContainsKey(key))
                dicA[column].Add(key, new Dictionary<string, int>());

            //put the agency for that specific key of the column, ex: key "DE" for column "B"
            if (!dicA[column][key].ContainsKey(agency))
                dicA[column][key].Add(agency, 1);
        }

       
        private string getFormCellId(string column)
        {
            return "B_5." + column + "_X";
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
            
            if (locationId == "0") { us = "US Total"; }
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
            xlt.BindCellData(us==""?regionName == "" ? "" : ("Region: " + regionName) : "US Total", "Region", bindingProperties);
            xlt.BindCellData(stateName == "" ? "" : "State: " + stateName, "State", bindingProperties);
            xlt.BindCellData(IA == "" ? "" : "IA: " + IA, "IA", bindingProperties);
            
            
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