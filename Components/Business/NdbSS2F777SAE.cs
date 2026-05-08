#region File_Summary
	///<summary>
	///#####################################################################
	///
	/// File Name:			NdbSS2F777SAE.cs
	/// Goal:				Implement CER 2176 to develop a new report for 
	///						generating SS2F77SAE 
	/// 
	///####################################################################
	///</summary>
#endregion File_Summary

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Web;

namespace Ndb8.Business 
{
	/// <summary>
	/// 
	/// </summary>
	public class NdbSS2F777SAE : NdbSS
	{

		protected int rowCounter = 0, elementCounter = 0;

		public NdbSS2F777SAE()
		{
			this.reportId = "SS2F777SAE";           
		}

		public override void openTemplate()
		{
            
            this.ElementList = "3096,3147,3181,3198,3215,";
            this.TimeList = this.TimeList + "09";
            if (Int32.Parse(this.LocationList) == 0)
               GenerateTemplate(true);
            else
               GenerateTemplate(false);
            return;
       }

        
        //CR 2194
        private string GetSubmission777CNSAEData(int location, string oncymonth, bool total)
        {
           StringBuilder sql = new StringBuilder();

            sql.Append(@"
					DECLARE @MaxRevision TABLE
						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), SubmissionTypeWeight int, Revision int)
					INSERT INTO @MaxRevision
		SELECT S21.AgencyId, S21.ForCYMonth, S21.OnCYMonth, S21.SubmissionTypeId, ST.SubmissionTypeWeight, S21.Revision
		FROM TSubmission777SAE S21
			INNER JOIN (
				SELECT S21.AgencyId, MAX(S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) MaxWeight
				FROM TSubmission777SAE S21
					INNER JOIN TAgency A ON S21.AgencyId = A.AgencyId
					INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId AND APFW.FormId = '777SAE' 
					AND APFW.ProgramId = 'CN' AND APFW.CYMonthStart <= $time$
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
				WHERE ForCYMonth = $time$ AND (OnCYMonth = ForCYMonth)  
					   $Location$
				GROUP BY S21.AgencyId) SMAX ON S21.AgencyId = SMAX.AgencyId 
			INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
		WHERE S21.ForCYMonth = $time$  AND (OnCYMonth = ForCYMonth) 
			AND (S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) = SMax.MaxWeight
		ORDER BY 1, 2, 3 DESC, 5 DESC, 4 DESC


					
					select $Colum$
                    from
					(SELECT (S1.AgencyId + ' ' + A.Name) AS Name,  SD.CellValue as cellvalue,'N'+ replace(Substring(SD.FormcellId,14,LEN(SD.formcellid)-13),'.','') as Formcellid
				    FROM @MaxRevision S6 LEFT JOIN TSubmission777SAE S1
						 ON S1.AgencyId = S6.AgencyId 
                         AND S1.ForCYMonth = S6.ForCYMonth 
				         AND S1.OnCYMonth = S6.OnCYMonth 
						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
                         AND S1.Revision = S6.Revision
                    LEFT JOIN TSubmissionData777SAE SD 
                              ON S1.SubmissionId = SD.SubmissionId
					INNER JOIN TFormCell FC ON FC.FormCellId= SD.FormCellId AND FC.ColumnNumber IN ('11') AND FC.RowNumber IN ('10F','10I','10K','10L','10M') 
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId )
					as SourceTable
					 PIVOT
                      (min(cellvalue) for formcellid In( N10F11,N10I11,N10K11,N10L11,N10M11)) AS PivotTable");
           
            if (!total)
            {
                if (location > 0)
                    sql.Replace("$Location$", "and S.StateId =" + location);
                else
                    sql.Replace("$Location$", "and S.RegionId =" + location);
                sql.Replace("$Colum$", "Name, N10F11,NUll,N10I11,null,N10K11,null,N10L11,null,N10M11");
            }
            else if (location== 0)
            {
                sql.Replace("$Location$", " ");
                sql.Replace("$Colum$", "' 'as name, sum(N10F11),NUll,sum(N10I11),null,sum(N10K11),null,sum(N10L11),null,sum(N10M11)");
            }
            else
            {
                if (location > 0)
                    sql.Replace("$Location$", "and S.StateId =" + location);
                else
                    sql.Replace("$Location$", "and S.RegionId =" + location);
                sql.Replace("$Colum$", "' 'as name, sum(N10F11),NUll,sum(N10I11),null,sum(N10K11),null,sum(N10L11),null,sum(N10M11)");
            }
            sql.Replace("$time$", oncymonth);

            
            return sql.ToString();
        }                 

		public override void setDataSource()
		{
			DataSet[] dsTable = new DataSet[17];

            
			string[] elementArray = this.ElementList.Split(new Char[] {','});
			string [] elementNameArray = new string [elementArray.Length];
            
            string CYMonth = this.TimeList;
            int location = Int32.Parse(this.LocationList);
            
			//get element number
			elementCounter = elementArray.Length - 1; 
          

			if (Int32.Parse(this.LocationList) == 0)
			{
				for ( int i = -8 ; i <= -1; i++)
				{

                    dsTable[(8 + i) * 2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSubmission777CNSAEData(i, CYMonth, false));
					addDataSource(dsTable[(8+i)*2]);
                    dsTable[1 + (8 + i) * 2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSubmission777CNSAEData(i, CYMonth, true));
					addDataSource(dsTable[1+(8+i)*2]);
					
					//count how many line used on the sheet
					if (dsTable[(8 + i)* 2].Tables[0].Rows.Count > 0)
						rowCounter = rowCounter + dsTable[(8 + i)* 2].Tables[0].Rows.Count + 1; 
					else
						rowCounter = rowCounter + dsTable[(8 + i)* 2].Tables[0].Rows.Count + 2; 
                    					
				}
				
				rowCounter = rowCounter + dsTable[1].Tables[0].Rows.Count;

                dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSubmission777CNSAEData(0, CYMonth, true));
				addDataSource(dsTable[16]);
			}
			else 
			{
				
					int Id;
                    dsTable[0] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSubmission777CNSAEData(location, CYMonth, false));
					addDataSource(dsTable[0]);

                    dsTable[1] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSubmission777CNSAEData(location, CYMonth, true));
                    if (dsTable[1].Tables[0].Rows.Count > 0)
                    {
                        Id = location;
                        string name = lookup.GetName(Id);
                        dsTable[1].Tables[0].Rows[0][0] = name;
                    }
					addDataSource(dsTable[1]);
                    rowCounter = rowCounter + dsTable[0].Tables[0].Rows.Count;
					
						if (dsTable[0].Tables[0].Rows.Count < 1 && dsTable[1].Tables[0].Rows.Count < 1)
							xlw.set_DataSource("None", 10, "No data found for this criteria");
						else 
							xlw.set_DataSource("None", 10, "");
									
			}

			
				xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
				xlw.set_DataSource("TITLE", 10, getTimeDescription(this.TimeList));

				xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

				setElementsColumn();
				return;
		}
		
		public override void outputReport() 
		{
			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[1,1].Value = sheet.Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));
			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			//Adjust the height of the 4th row to display column headings completely
			SARange rangeData = sheet.Cells.get_Rows(4, 1);
			rangeData.AutofitHeight();
			//Set the width of first column so names of States are displayed completely
			rangeData = sheet.Cells.get_Columns(1, 1);
			//*** ExcelWriter's AutofitWidth() method overestimates width and doesn't quite work
			//rangeData.AutofitWidth();   
			rangeData.ColumnWidth = 38;

			int printAreaLastCol = (((this.elementCount-1)*2)+1 < 8) ? 8 : ((this.elementCount-1)*2)+1;
			SAPageSetup pageSetup = sheet.PageSetup;
            
            pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, rowCounter+ 15, printAreaLastCol);
            //pageSetup.PrintArea = sheet.Cells.get_Columns(1, printAreaLastCol);
            //pageSetup.PrintArea = sheet.PageSetup.PrintArea.;

            formatDecimalElements();
		}
	
	
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0];
		}

		protected override void GetLocationList() 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		protected override void formatElementCol(int elementIndex, string formatString)
		{
			formatDecimalColumn( elementColStart+2*elementIndex, xlApp.Worksheets[1], formatString);
		}
	}

	
}