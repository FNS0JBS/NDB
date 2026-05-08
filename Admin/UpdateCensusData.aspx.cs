using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Configuration;
using System.Data.SqlClient;
using Ndb8.Common;
using System.Text;

namespace Ndb8.Web.Admin
{

    public partial class UpdateCensusData : PageBase
    {
        
        protected void Page_Load(object sender, EventArgs e)
        {
            
        }


        protected void OK_Click(object sender, System.EventArgs e)
        {


            try
            {
                UpdateCensus uc = new UpdateCensus();
                int rowsAffected = uc.UpdateCensusData(NdbUser==null? "NDB_DBA" : NdbUser.UserId); 

                msgLabel.Text = "Census Data Updated succuessfully<br /> # of Rows Updated/Inserted:" + rowsAffected;

            }
            catch(Exception ex)
            {
                msgLabel.Text = "Updating Census Data Failed<br/>" + ex.Message;
                msgLabel.Style.Add("Color", "Red");
                

            }
        }

        
    }

    public class CensusState
    {
        public int Year;
        public int Population;
        public string Geoname;
        public int GeoId;

        public CensusState(int year, int population, string name, int id)
        {
            Year = year;
            Population = population;
            Geoname = name;
            GeoId = id;
        }
    }
    public class UpdateCensus
    {
        //CR 2445 Census Data API: Variables in /data/2019/pep/population/variables

        public static string CENSUS_ANNUAL_STATE = @"https://api.census.gov/data/{0}/pep/population?get=DATE_CODE,POP,GEO_ID&for=state:*&key={1}";

        protected Dictionary<int, List<CensusState>> dicCensus = new Dictionary<int, List<CensusState>>();

        string UpdateCensusSql = @"Update P1.DBO.TPermanentData
                Set CellValue = @population, UpdateDateTime = d2i.dbo.FGetEasternTime(), JournalId = S1.dbo.FGetJournalId()+1, LastUpdateUserId = @userId, isloaded = 0
                Where ElementId = 53013 and StateId = @stateId and FiscalYear = @fiscalYear and CYMonth = @cymonth

                IF @@ROWCOUNT = 0

                INSERT INTO P1.DBO.TPermanentData (ElementId, AgencyId, CYMonth, ProgramId, LookupId, CellValue, SubmissionId, RevisionWeight, AggregateMethod, IsA9, IsS10, FiscalYear, FiscalQuarter, FiscalMonth, CalendarMonth, StateId, RegionId, IsSystemEstimate, IsUserEstimate, IsBlend, IsCalc, IsLoaded, UpdateDateTime, JournalId, LastUpdateUserId) 
                SELECT E.ElementId, S.StateId, CY.CYMonth, P.ProgramId, char(0), @population, 0, 0, E.AggregateMethod, CY.ISA9, CY.IsS10, CY.FiscalYear,
					CY.FiscalQuarter, CY.FiscalMonth, CY.CalendarMonth, S.StateId, S.RegionId, 0, 0, 0, 0, 0, d2i.dbo.FGetEasternTime(), S1.dbo.FGetJournalId()+1	, @userId
				FROM TElement E 
				INNER JOIN TCYMonth CY ON CY.CYMonth = @cymonth
				INNER JOIN TState S ON S.StateId = @stateId 
				INNER JOIN P1.DBO.TPermanentDataProgram P ON P.ElementId = E.ElementId
				WHERE E.ElementId = 53013

        ";

        //Fetch data via Census Developer tool and load into database.
        public int UpdateCensusData(string userId)
        {

            //Census bureau release data in December for the year, e.g 2018 Dec for 2010 Apr ~ 2018 July
            //so we always get the previous year's data.
            int year = System.DateTime.Today.Year - 1;
            int beginningYear = year - year % 10;   //every 10 years census is conducted.
            string key = ConfigurationManager.AppSettings["CensusAPIKey"];
            
            string annual_state_url = String.Format(CENSUS_ANNUAL_STATE, year, key);

            //without this line we "Could not create SSL/TLS secure channel"
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            //download example: https://api.census.gov/data/2018/pep/population?get=DATE_CODE,POP,GEONAME&for=state:*&key=807ea24e5169872f87251aa3ef8231a8a6bc1c85
            using (WebClient wc = new System.Net.WebClient())
            {
                try
                {
                    string response = wc.DownloadString(annual_state_url);

                    //Census bureau provides a non-standard JSON format so this piece of code won't work. 
                    //JavaScriptSerializer serializer = new JavaScriptSerializer();
                    //var data = serializer.Deserialize<List<CensusState>>(json);

                    response = response.Trim();
                    response = response.TrimStart('[').TrimEnd(']');    //remove the begining and ending square bracket
                    string[] list = response.Split(new string[] { "],\n[", "],[", "], [" }, StringSplitOptions.RemoveEmptyEntries);

                    //check the headerline, if it has 4 components:
                    if (list[0].Split(',').Length != 4)
                    {
                        throw new Exception("Census format should have 4 components:DATE_CODE,POP,GEONAME,state");
                    }
                    dicCensus.Clear();
                    string currentState = "";
                    int j = 0;
                    for (int i = 1; i < list.Length; i++)
                    {
                        string[] array = list[i].Split(',');

                        //skip the first two lines for the state, because they are census and estimation base
                        if (currentState != array[3]) { currentState = array[3]; i = i + 2; j = 0; }    
                        array = list[i].Split(',');

                        int yy = Convert.ToInt16(array[0].Trim(new char[] { '"' }));    //remove the heading and trailing double quotation marks.
                        int pop = Convert.ToInt32(array[1].Trim(new char[] { '"' }));
                        string statename = array[2].Trim(new char[] { '"' });
                        int geoid = Convert.ToInt16(array[3].Trim(new char[] { '"' }));
                        geoid = geoid == 72 ? 43 : geoid;    //Puerto Rico' state Id is 43 instead of 72 in NDB. 
                        if (!dicCensus.Keys.Contains(geoid))
                        {
                            dicCensus.Add(geoid, new List<CensusState>());
                        }
                        dicCensus[geoid].Add(new CensusState(j + beginningYear, pop, statename, geoid));
                        j++;
                    }
                }
                catch (Exception ex)
                {
                    //no record will be insert to database if any exception occurs.
                    throw new Exception(annual_state_url + "<br />" + ex.Message);
                }

            }
            
            
            int total_rows_affected = 0;
            StringBuilder sb = new StringBuilder(); 
            using (SqlConnection conn = new SqlConnection(NdbConfiguration.ConnectionString))
            {
                conn.Open();
                SqlTransaction trans = conn.BeginTransaction();

                try
                {
                    foreach (var stateId in dicCensus.Keys)
                    {
                        foreach (CensusState cs in dicCensus[stateId])
                        {
                            //instead of sending multiple SQL commands, I use a single big query to speed up.   
                            sb.Append(UpdateCensusSql.Replace("@userId", "'" + userId + "'").Replace("@population", cs.Population.ToString()).Replace("@stateId", cs.GeoId.ToString()).Replace("@fiscalYear", cs.Year.ToString()).Replace("@cymonth", cs.Year.ToString() + "09"));
                        }
                    }

                    SqlCommand cmd = new SqlCommand(sb.ToString(), conn, trans);
                    total_rows_affected = cmd.ExecuteNonQuery();
                }
                catch (Exception ex)
                {
                    //something wrong happen
                    try
                    {
                        trans.Rollback();
                    }
                    catch
                    {
                    }
                    throw ex;
                }
                trans.Commit();
            }
            return total_rows_affected;
        }


        
    }

}