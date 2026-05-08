using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{

    public class NdbSNFA004R1 : NdbReport
    {
        int reportYear;
        string FYHeader;
        string reportDate, reportTime;
        //ArrayList SAArray = new ArrayList();

        protected int sheetNumber;

        protected int stMonth, cyMonth;

        bool FQ = true;	//Final Quater
        int it =   0;	//step count
        private string[] regionName = { "NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN" };
        private string[] sheetName = { "NERO", "MARO", "SERO", "MWRO", "SWRO", "MPRO", "WRO" };

        public NdbSNFA004R1()
        {
            this.ReportName = "SNFA004R1";
        }

        public override SAExcelApplication GenerateWorkBook()
        {
            int timeStrYear;
            string timeStr = this.TimeIn.Split(new Char[] { ',' })[0];
            timeStrYear = Convert.ToInt32(timeStr.Substring(0, 4));

            FYHeader = "FISCAL YEAR " + reportYear.ToString();

            xlApp = new SAExcelApplication();
            xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA004R1.xlsx", false);

            string location = this.LocationIn.Split(new Char[] { ',' })[0];
            reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

            if (location == "X")
            {
                /******************************************
                 * ALL - include States, Regions, and US
                 *****************************************/
                //
                // Loop through each region and individual states within region
                //
                for (int l = -8; l < -1; l++)
                {
                    ShowREData(l.ToString(), cyMonth, FQ);
                }

                it = 0;
                ShowSTData("0", cyMonth, FQ);	//US total
            }
            else if (Convert.ToInt32(location) == 0)	//US total only
            {
                it = 0;
                ShowSTData(location, cyMonth, FQ);
            }
            else if (Convert.ToInt32(location) < 0)
            {
                /**********
                 * Region
                 *********/

                ShowREData(location, cyMonth, FQ);
                it = 0;
                ShowSTData(location, cyMonth, FQ);	//US total

            }
            else if (Convert.ToInt32(location) > 0)
            {
                /**********
                 * State
                 *********/
                //
                //	Process the selected individual state
                //
                it = 10;
                ShowSTData(location, cyMonth, FQ);	//State and US total only
            }


            return xlApp;
        }




        //get STATE data
        private DataSet GetData(string location, int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE,FD.FORCYMONTH, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME,FD.REVISION,FD.SUBMISSIONTYPEID FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REVISION,SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, 
			(SELECT DD.AGENCYID, PP.STATE,PP.NAME, DD.REVISION,PP.REGIONID, DD.SUBMISSIONID,DD.SUBMISSIONTYPEID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.statusID='P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID,  REVISION,SUBMISSIONTYPEID,
			FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ )
			AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and statusID='P') DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU
			WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			ORDER BY AGENCYID,ROWNUMBER, COLUMNNUMBER
			");
            if (location == "ALL")
                sql.Replace("$LO$", "");
            else if (Convert.ToInt32(location) < 0)	//Region
                sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
            else	//State
                sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }

        // for Quarter 4 only
        private DataSet GetData4(string location, int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.FORCYMONTH,FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME,FD.REVISION,FD.SUBMISSIONTYPEID FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REVISION,SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, 
			(SELECT DD.AGENCYID, PP.STATE,PP.NAME, DD.REVISION,PP.REGIONID, DD.SUBMISSIONID,DD.SUBMISSIONTYPEID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.StatusID='P' ) BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID,  REVISION,SUBMISSIONTYPEID,
			FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ )
			AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and statusID='P') DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU
			WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			ORDER BY AGENCYID,ROWNUMBER, COLUMNNUMBER
			");
            if (location == "ALL")
                sql.Replace("$LO$", "");
            else if (Convert.ToInt32(location) < 0)	//Region
                sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
            else	//State
                sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //get regional total data
        private DataSet GetReData(string location, int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(SELECT FORMCELLID, SUM(CELLVALUE) CELLVALUE, REGIONID FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.StatusID='P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$) AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and StatusID='P') DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT GROUP BY FORMCELLID, REGIONID
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID ORDER BY REGIONID,ROWNUMBER, COLUMNNUMBER
			");

            sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //for Quarter 4 only
        private DataSet GetReData4(string location, int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(SELECT FORMCELLID, SUM(CELLVALUE) CELLVALUE, REGIONID FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.StatusID='P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$) AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and StatusID='P') DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT GROUP BY FORMCELLID, REGIONID
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID ORDER BY REGIONID,ROWNUMBER, COLUMNNUMBER
			");

            sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //get US total data
        private DataSet GetUSData(int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(select FORMCELLID, sum(cellvalue) CELLVALUE FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.StatusID='P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then (FORCYMONTH*100+10 +REVISION) else (FORCYMONTH*100+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId )
			AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and StatusID='P') DD WHERE DD.AGENCYID =PP.AGENCYID AND 
			DD.WEIGHT =PP.HD ) SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT 
			GROUP BY FORMCELLID ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			ORDER BY ROWNUMBER, COLUMNNUMBER
			");

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //for Quarter 4 only
        private DataSet GetUSData4(int cymonth)
        {
            StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(select FORMCELLID, sum(cellvalue) CELLVALUE FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.PROGRAMID= 'TEFAP-SUP' and TS.StatusID='P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then 0 else (FORCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'TEFAP-SUP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId )
			AND FORCYMONTH between $SM$ and $CM$ and ProgramId = 'TEFAP-SUP' and StatusID='P') DD WHERE DD.AGENCYID =PP.AGENCYID AND 
			DD.WEIGHT =PP.HD ) SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT 
			GROUP BY FORMCELLID ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			ORDER BY ROWNUMBER, COLUMNNUMBER
			");

            sql.Replace("$CM$", cymonth.ToString());
            sql.Replace("$SM$", stMonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //State and US total only
        private void ShowSTData(string location, int cymonth, bool FQ)
        {
            SAWorksheet sheet;
            sheet = createOneSheet();

            DataSet ds, dsus;
            int count;
            DataSet dRegion;
            // Report Header
            sheet.Cells[4, 4].Value = FYHeader;
            sheet.Cells[1, 9].Value = reportDate;
            sheet.Cells[2, 9].Value = reportTime;
            if (Convert.ToInt32(location) > 0)
            {
                dRegion = GetRegion(location);
                sheet.Name = sheetName[8 + Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
            }

            if (Convert.ToInt32(location) > 0)		//For State
            {
                if (FQ)
                    ds = GetData(location, cymonth);
                else
                    ds = GetData4(location, cymonth);

                count = ds.Tables[0].Rows.Count;

                if (count > 0)
                {
                    sheet.Cells[8, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(6).ToString();		//State Name
                    sheet.Cells[9, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(7).ToString();		//AgencyName	
                    sheet.Cells[10, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(5).ToString();	//AgencyId
                    sheet.Cells[8, 3].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(8).ToString();		//Revision
                    //Quarter
                    if ("CLOSE".Equals(ds.Tables[0].Rows[0].ItemArray.GetValue(9).ToString()))
                        sheet.Cells[8, 2].Value = "F";
                    else
                    {
                        string qtr = ds.Tables[0].Rows[0].ItemArray.GetValue(3).ToString().Substring(4, 2);
                        int Q;
                        switch (qtr.Trim())
                        {
                            case "12": Q = 1;
                                break;
                            case "03": Q = 2;
                                break;
                            case "06": Q = 3;
                                break;
                            default: Q = 4;
                                break;
                        }
                        sheet.Cells[8, 2].Value = Q;
                    }

                    for (int i = 6; i < 10; i++)			//set zero for all data
                        for (int j = 8; j < 17; j++)
                            sheet.Cells[j, i].Value = null;

                    for (int i = 0; i < count; i++)
                    {
                        if ("7c".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[8, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7d".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[9, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7f".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[10, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7g".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[11, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7i".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[12, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7j".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[13, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7k".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[14, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7l".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[15, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                        if ("7m".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                        {
                            int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                            sheet.Cells[16, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                        }
                    }//end for

                }//end count
                else
                    it = 0; //Not show no data state
            }//end location great than 0				

            //national total
            sheet.Cells[8 + it, 1].Value = "NATIONAL TOTAL";
            sheet.Name = "US";
            for (int i = 6; i < 10; i++)
                for (int j = 8 + it; j < 17 + it; j++)
                    sheet.Cells[j, i].Value = null;

            for (int i = 4; i < 6; i++)			//copy row instruction
                for (int j = 8; j < 17; j++)
                    sheet.Cells[j + it, i].Value = sheet.Cells[j, i].Value;


            if (FQ)
                dsus = GetUSData(cymonth);
            else
                dsus = GetUSData4(cymonth);

            count = dsus.Tables[0].Rows.Count;

            if (count > 0)
            {
                for (int i = 0; i < count; i++)
                {
                    if ("7c".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 8, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7d".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 9, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7f".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 10, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7g".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 11, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7i".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 12, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7j".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 13, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7k".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 14, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7l".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 15, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7m".Equals(dsus.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsus.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 16, 5 + col].Value = dsus.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                }//end for
            }//end count 

        }//end of void


        //Region 
        private void ShowREData(string location, int cymonth, bool FQ)
        {
            SAWorksheet sheet;
            sheet = createOneSheet();
            DataSet ds, dsre;
            int count;
            int sheetNum = 1;
            // Report Header
            sheet.Name = sheetName[8 + Convert.ToInt32(location)];
            sheet.Cells[4, 4].Value = FYHeader;
            sheet.Cells[1, 9].Value = reportDate;
            sheet.Cells[2, 9].Value = reportTime;

            if (FQ)
                ds = GetData(location, cymonth);
            else
                ds = GetData4(location, cymonth);

            count = ds.Tables[0].Rows.Count;

            string agid = "";	//AgencyId

            if (count > 0)
            {
                agid = ds.Tables[0].Rows[0].ItemArray.GetValue(5).ToString();
                sheet.Cells[8, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(6).ToString();
                sheet.Cells[9, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(7).ToString();
                sheet.Cells[10, 1].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(5).ToString();
                sheet.Cells[8, 3].Value = ds.Tables[0].Rows[0].ItemArray.GetValue(8).ToString();

                if ("CLOSE".Equals(ds.Tables[0].Rows[0].ItemArray.GetValue(9).ToString()))
                    sheet.Cells[8, 2].Value = "F";
                else
                {
                    string qtr = ds.Tables[0].Rows[0].ItemArray.GetValue(3).ToString().Substring(4, 2);
                    int Q;
                    switch (qtr.Trim())
                    {
                        case "12": Q = 1;
                            break;
                        case "03": Q = 2;
                            break;
                        case "06": Q = 3;
                            break;
                        default: Q = 4;
                            break;
                    }
                    sheet.Cells[8, 2].Value = Q;
                }

                for (int i = 6; i < 10; i++)
                    for (int j = 8; j < 17; j++)
                        sheet.Cells[j, i].Value = null;
                it = 0;
            }//end count > 1	

            for (int i = 0; i < count; i++)
            {
                if (agid.Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(5).ToString()))
                {
                    if ("7c".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[8 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7d".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[9 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7f".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[10 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7g".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[11 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7i".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[12 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7j".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[13 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7k".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[14 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7l".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[15 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7m".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(ds.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[16 + it, 5 + col].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                }//end if equal
                else
                {
                    
                        it = it + 10; //go to next State          
          
                    agid = ds.Tables[0].Rows[i].ItemArray.GetValue(5).ToString();

                    if (it > 68)
                    {
                        sheet.Name = sheetName[8 + Convert.ToInt32(location)] + " " + Convert.ToString(sheetNum);
                        sheet = createOneSheet();
                        sheetNum = sheetNum + 1;
                        sheet.Name = sheetName[8 + Convert.ToInt32(location)] + " " + Convert.ToString(sheetNum);
                        it = 0;
                    }

                    sheet.Cells[8 + it, 1].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(6).ToString();
                    sheet.Cells[9 + it, 1].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(7).ToString();
                    sheet.Cells[10 + it, 1].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(5).ToString();
                    sheet.Cells[8 + it, 3].Value = ds.Tables[0].Rows[i].ItemArray.GetValue(8).ToString();

                    if ("CLOSE".Equals(ds.Tables[0].Rows[i].ItemArray.GetValue(9).ToString()))
                        sheet.Cells[8 + it, 2].Value = "F";
                    else
                    {
                        string qtr = ds.Tables[0].Rows[i].ItemArray.GetValue(3).ToString().Substring(4, 2);
                        int Q;
                        switch (qtr.Trim())
                        {
                            case "12": Q = 1;
                                break;
                            case "03": Q = 2;
                                break;
                            case "06": Q = 3;
                                break;
                            default: Q = 4;
                                break;
                        }
                        sheet.Cells[8 + it, 2].Value = Q;
                    }

                    for (int ii = 6; ii < 10; ii++)
                        for (int j = 8; j < 17; j++)
                            sheet.Cells[j + it, ii].Value = null;

                    for (int ii = 4; ii < 6; ii++)
                        for (int j = 8; j < 17; j++)
                            sheet.Cells[j + it, ii].Value = sheet.Cells[j, ii].Value;
                    i--;
                }//end else

            }//end for


            //regional total
            
            
             it = it + 10;
            
            if (it > 68)
            {
                sheet.Name = sheetName[8 + Convert.ToInt32(location)] + " " + Convert.ToString(sheetNum);
                sheet = createOneSheet();
                sheetNum = sheetNum + 1;
                sheet.Name = sheetName[8 + Convert.ToInt32(location)] + " " + Convert.ToString(sheetNum);
                it = 0;
            }

            sheet.Cells[8 + it, 1].Value = regionName[8 + Convert.ToInt32(location)];

            for (int ii = 6; ii < 10; ii++)
                for (int j = 8; j < 17; j++)
                    sheet.Cells[j + it, ii].Value = null;

            for (int i = 4; i < 6; i++)
                for (int j = 8; j < 17; j++)
                    sheet.Cells[j + it, i].Value = sheet.Cells[j, i].Value;


            if (FQ)
                dsre = GetReData(location, cymonth);
            else
                dsre = GetReData4(location, cymonth);

            count = dsre.Tables[0].Rows.Count;

            if (count > 0)
            {
                for (int i = 0; i < count; i++)
                {
                    if ("7c".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 8, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7d".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 9, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7f".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 10, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7g".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 11, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7i".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 12, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7j".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 13, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7k".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 14, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7l".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 15, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                    if ("7m".Equals(dsre.Tables[0].Rows[i].ItemArray.GetValue(0).ToString()))
                    {
                        int col = Convert.ToInt32(dsre.Tables[0].Rows[i].ItemArray.GetValue(1));
                        sheet.Cells[it + 16, 5 + col].Value = dsre.Tables[0].Rows[i].ItemArray.GetValue(2);
                    }
                }//end for
            }//end count 
            it = 0;
        }//end of void


        private SAWorksheet createOneSheet()
        {
            if (sheetNumber > 0)
                xlApp.Worksheets[sheetNumber].Copy();

            sheetNumber++;

            SAWorksheet sheet = xlApp.Worksheets[sheetNumber];
            sheet.ShowGridlines = 0;

            for (int i = 18; i < 78; i++)
                for (int j = 1; j < 10; j++)
                    sheet.Cells[i, j].Value = null;
            for (int i = 8; i < 18; i++)
            {
                for (int j = 1; j < 4; j++)
                    sheet.Cells[i, j].Value = null;
                for (int j = 6; j < 10; j++)
                    sheet.Cells[i, j].Value = null;
            }

            return sheet;
        }



        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            int year = Convert.ToInt32(timeIn[0].Substring(0, 4));
            reportYear = year;
            stMonth = (year - 1) * 100 + 10;
            switch (timeIn[0].Substring(4, 2))
            {
                case "Q1":
                    cyMonth = (year - 1) * 100 + 12;
                    break;
                case "Q2":
                    cyMonth = year * 100 + 3;
                    break;
                case "Q3":
                    cyMonth = year * 100 + 6;
                    break;
                case "Q4":
                    FQ = false;
                    cyMonth = year * 100 + 9;
                    break;
                default:
                    cyMonth = year * 100 + 9;
                    break;
            }
        }



        protected override void GetLocationList()
        {
            //			//this.LocationList = "0";
            //			string[] locationIn = this.LocationIn.Split(new Char[] {','});
            //			this.LocationList = locationIn[0].ToString();
        }


        //get the region based on StateID
        private DataSet GetRegion(string location)
        {
            StringBuilder sql = new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
            sql.Replace("$LOCATION$", location);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }



    }
}