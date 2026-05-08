using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbEARSR7 : NdbEARSR178 {



		protected override void Init(){
			this.ReportName = "EARS R7";
			this.TemplateFileName="EARSR7.xlsx";
			timeTitleColumnIndex=8;
			yearTitleColumnIndex=3;
			chartStartRow = 12;
			chartEndRow =33;
			noDataNoteRow =5;
		}

		protected override void ProcessChart(SAWorksheet sheet, int dataCount) {
			if (dataCount< 1) HideChart(sheet);
		}


		protected override void BuildMap(){
			base.BuildMap();

			formColumnMap.Add("75540", 2); formRowMap.Add("75540",7);
			formColumnMap.Add("75539", 3); formRowMap.Add("75539",7);
			formColumnMap.Add("75510", 4); formRowMap.Add("75510",7);
			formColumnMap.Add("75509", 5); formRowMap.Add("75509",7);
			formColumnMap.Add("0", 6); formRowMap.Add("0",7);
			formColumnMap.Add("1", 7); formRowMap.Add("1",7);

			formColumnMap.Add("75550", 2); formRowMap.Add("75550",8);
			formColumnMap.Add("75549", 3); formRowMap.Add("75549",8);
			formColumnMap.Add("75520", 4); formRowMap.Add("75520",8);
			formColumnMap.Add("75519", 5); formRowMap.Add("75519",8);
		}


		protected override string GetElementList(){
			return "75509,75510,75519,75520,75539, 75540,75549,75550,75019";
		}


		protected override DataSet GetAllData(){
			this.ElementList = GetElementList();
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList,lookup.GetReportCutOffTime("EARSR1",DataBaseName) );

			string sql = ndbQuery.Sql + GetFinalSql()
				+ "    SELECT ElementId, LocationId, AgencyId, StateId, RegionId, LookupId, CellValue FROM @MeasureTime " ;


			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql
				);
		}


		protected override string GetTempDataSql(){

			return  @"
					DECLARE @MeasureTemp table (
					ElementId int NOT NULL,
					AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
					TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
					ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL,  LookupId varchar(30) NULL, 
					CellValue decimal(22,4) NULL)

					INSERT INTO @MeasureTemp
					SELECT '0' As ElementId, AgencyId, stateId, regionId, CYMonth, FiscalYear, FiscalQuarter,FiscalMonth, NULL, NULL, NULL, (CASE WHEN CellValue > 1 THEN 0 ELSE 1 END) 
					FROM S1..TMeasure075 
					WHERE ElementId = 75019 AND FiscalYear = $FiscalYear$
					UNION 
					SELECT '1' As ElementId, AgencyId, stateId, regionId, CYMonth, FiscalYear, FiscalQuarter,FiscalMonth, NULL, NULL, NULL, 1
					FROM S1..TMeasure075 
					WHERE ElementId = 75019 AND FiscalYear = $FiscalYear$
			";
		}

	}
}
