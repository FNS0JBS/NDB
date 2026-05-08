
using System;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data.SqlClient;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    public class ExcelReport583 : ExcelReport
    {
        private int nExPages;
        private int nExPages_ETC;
        private int nExPages_CMS;
        private int nDataRows;
        private const int exPageLineStart = 53;//38;
        private const int exPageLineStart2 = 38;
        private const int exPageLineEnd = 101;//86;
        private const int exPageLineEnd2 = 86;
        private const int exPageColumnStart = 0;
        private const int exPageColumnEnd = 10;
        private const int nExPageLines = exPageLineEnd - exPageLineStart + 1;
        private const int nExPageColumns = exPageColumnEnd - exPageColumnStart + 1;
        private const int maxNumDataRowsTemplate = 25;
        private const int exPageDataRowLineStart = 61;//47;
        private const int exPageDataRowLineStart2 = 47;
        private int exPageLineStart_CMS = 0;

        /******************************       *****************************/
        private static string SqlSubmissionDataRow583_Page1_ETC = @"
        SELECT TOP 5 S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.202110.6A.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6B.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6C.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier and sdtr.LookupId=sdr.LookupId
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$
		and sdr.LookupId NOT like 'CMS%'
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";

        private static string SqlSubmissionDataRow583_Page1_CMS = @"
        SELECT TOP 5 S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XA.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XB.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XC.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier and sdtr.LookupId=sdr.LookupId
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$ 
		and sdr.LookupId  LIKE 'CMS%'
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";

        private static string SqlSubmissionDataRow583_Page2_ETC = @"
		SELECT S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.202110.6A.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6B.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6C.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR 
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier and sdtr.LookupId=sdr.LookupId
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$ AND SDR.RowIdentifier NOT IN /*(0,1,2,3,4)*/
		(
		select top 5  CAST(RowIdentifier AS INT)  RowIdentifier
		from TSubmissionDataRow583 
		where 
		--SubmissionId = 6000002488152 
		SubmissionId = sdr.SubmissionId 
		and LookupId NOT LIKE 'CMS%' 
		group by CAST(RowIdentifier AS INT) 
		order by CAST(RowIdentifier AS INT)  asc
		)
		and sdr.LookupId NOT LIKE 'CMS%'
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";

        private static string SqlSubmissionDataRow583_Page2_CMS = @"
		SELECT S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XA.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XB.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.202110.6XC.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR 
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier and sdtr.LookupId=sdr.LookupId
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$ AND SDR.RowIdentifier NOT IN /*(0,1,2,3,4)*/
		(
		select top 5  CAST(RowIdentifier AS INT)  RowIdentifier
		from TSubmissionDataRow583 
		where 
		--SubmissionId = 6000002488152 
		SubmissionId = sdr.SubmissionId 
		and LookupId LIKE 'CMS%' 
		group by CAST(RowIdentifier AS INT) 
		order by CAST(RowIdentifier AS INT)  asc
		)
		and sdr.LookupId LIKE 'CMS%'
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";


        private static string SqlSubmissionDataRow583_Page1 = @"
        SELECT TOP 5 S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.201710.6A.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.201710.6B.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.201710.6C.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$ 
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";

        private static string SqlSubmissionDataRow583_Page2 = @"
		SELECT S.SubmissionId,S.FormId,CAST(SDR.RowIdentifier AS INT) RowIdentifier,SDR.LookupId, SDTR.CellValue Column01, 
		SUM(CASE SDR.FormCellId WHEN '583.201710.6A.1' THEN SDR.CellValue ELSE NULL END) Column02,
		SUM(CASE SDR.FormCellId WHEN '583.201710.6B.1' THEN SDR.CellValue ELSE NULL END) Column03,
		SUM(CASE SDR.FormCellId WHEN '583.201710.6C.1' THEN SDR.CellValue ELSE NULL END) Column04
		FROM TSubmissionDataRow583 SDR 
		LEFT JOIN TSubmissionDataTextRow583 SDTR ON SDTR.SubmissionId = SDR.SubmissionId AND  SDTR.RowIdentifier = SDR.RowIdentifier
		INNER JOIN TSubmission583 S ON S.SubmissionId = SDR.SubmissionId
		WHERE SDR.SubmissionId = $SUBMISSIONID$ AND SDR.RowIdentifier NOT IN (0,1,2,3,4)
		GROUP BY S.SubmissionId,S.FormId,SDR.RowIdentifier,SDR.LookupId,SDTR.CellValue
        ORDER BY RowIdentifier";


        /******************************    Release 8.11   *****************************/

        public ExcelReport583()
        {
        }
        public ExcelReport583(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        public override Workbook GenerateWorkbook()
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(TemplateFile);

            //Bind Submission Data and Text
            DataSet dsData = GetSubmissionDataAndText();

            //Bind MetaData
            DataSet dsMeta = GetSubmissionMetaData();

            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;

            
            //Bind FNS-583 Submission Data row
            if (FormId == "583" && FormVersion == "202110")
            {
                DataSet dsDataRow583_Page1_ETC = GetSubmissionDataRow_Page1_ETC();
                xlt.BindData(dsDataRow583_Page1_ETC, "DR1", bindingProperties);

                DataSet dsDataRow583_Page1_CMS = GetSubmissionDataRow_Page1_CMS();
                xlt.BindData(dsDataRow583_Page1_CMS, "DR2", bindingProperties);
            }
            else if (FormId == "583" && FormVersion == "201710")
            {
                DataSet dsDataRow583_Page1 = GetSubmissionDataRowPage1();
                xlt.BindData(dsDataRow583_Page1, "DR1", bindingProperties);
            }

            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data
            BindCellData(xlt, bindingProperties);           //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();

            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            //DataSet dsDataRow_exPage = GetSubmissionDataRowPage2();
            //GenerateExpandedPage(wb, dsDataRow_exPage);
            //PostProcessing(wb, dsMeta);

            if (FormId == "583" && FormVersion == "202110")
            {
                DataSet dsDataRow_exPage_ETC = GetSubmissionDataRow_Page2_ETC();
                GenerateExpandedPage_ETC(wb, dsDataRow_exPage_ETC);

                DataSet dsDataRow_exPage_CMS = GetSubmissionDataRow_Page2_CMS();
                GenerateExpandedPage_CMS(wb, dsDataRow_exPage_CMS);
                

            }
            else if (FormId == "583" && FormVersion == "201710")
            {
                DataSet dsDataRow_exPage = GetSubmissionDataRowPage2();
                GenerateExpandedPage(wb, dsDataRow_exPage);
               
            }

            PostProcessing(wb, dsMeta);

            return wb;
        }

        
        protected DataSet GetSubmissionDataRow_Page1_ETC()
        {
            string sql = SqlSubmissionDataRow583_Page1_ETC;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            int nRows = ds.Tables[0].Rows.Count;
            if (nRows < 5)
            {
                //insert empty rows                 
                for (int i = 0; i < 5 - nRows; i++)
                {
                    //var newR = ds.Tables[0].NewRow();
                    ds.Tables[0].Rows.Add();
                }
            }
            return ds;
        }
       
        /// <summary>
        /// FNS-583(v202110)  
        /// </summary>
        /// <returns></returns>
        protected DataSet GetSubmissionDataRow_Page1_CMS()
        {
            string sql = SqlSubmissionDataRow583_Page1_CMS;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            int nRows = ds.Tables[0].Rows.Count;
            if (nRows < 5)
            {
                //insert empty rows                 
                for (int i = 0; i < 5 - nRows; i++)
                {
                    //var newR = ds.Tables[0].NewRow();
                    ds.Tables[0].Rows.Add();
                }
            }
            return ds;
        }
       
        protected DataSet GetSubmissionDataRow_Page2_ETC()
        {
            string sql = SqlSubmissionDataRow583_Page2_ETC;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            nDataRows = ds.Tables[0].Rows.Count;

            if (nDataRows == 0)
            {
                nExPages_ETC = 0;
            }
            else
            {
                nExPages_ETC = (nDataRows - 1) / 25 + 1;
            }
            return ds;
        }

        protected DataSet GetSubmissionDataRow_Page2_CMS()
        {
            string sql = SqlSubmissionDataRow583_Page2_CMS;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            nDataRows = ds.Tables[0].Rows.Count;

            if (nDataRows == 0)
            {
                nExPages_CMS = 0;
            }
            else
            {
                nExPages_CMS = (nDataRows - 1) / 25 + 1;
            }
            return ds;
        }

        // 583 201710

        protected DataSet GetSubmissionDataRowPage1()
        {
            string sql = SqlSubmissionDataRow583_Page1;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            int nRows = ds.Tables[0].Rows.Count;
            if (nRows < 5)
            {
                //insert empty rows                 
                for (int i = 0; i < 5 - nRows; i++)
                {
                    //var newR = ds.Tables[0].NewRow();
                    ds.Tables[0].Rows.Add();
                }
            }
            return ds;
        }

        //CCR 45289 Release 7.4 PGao
        protected DataSet GetSubmissionDataRowPage2()
        {
            string sql = SqlSubmissionDataRow583_Page2;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            nDataRows = ds.Tables[0].Rows.Count;

            if (nDataRows == 0)
            {
                nExPages = 0;
            }
            else
            {
                nExPages = (nDataRows - 1) / 25 + 1;
            }
            return ds;
        }

        private void GenerateExpandedPage_ETC(Workbook wb, DataSet ds)
        {
            DataTable dt = ds.Tables[0];
            Worksheet ws = wb.Worksheets[0];
            Area srcArea = ws.CreateArea(exPageLineStart, exPageColumnStart, exPageLineEnd - exPageLineStart + 1, exPageColumnEnd - exPageColumnStart + 1);
            CopyPasteProperties copyPasteProps = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);
            for (int i = 1; i < nExPages_ETC; i++)
            {
                ws.CopyPaste(exPageLineStart + nExPageLines * i, 0, srcArea, copyPasteProps);
                //exPageLineStart_CMS = exPageLineStart + nExPageLines * i ;
            }
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                int excelRowIndex = 1 + i % maxNumDataRowsTemplate + exPageDataRowLineStart + i / maxNumDataRowsTemplate * (exPageLineEnd - exPageLineStart + 1);
                ws.Cells[excelRowIndex, 0].Value = dt.Rows[i]["LookupId"];
                ws.Cells[excelRowIndex, 1].Value = dt.Rows[i]["Column01"];
                ws.Cells[excelRowIndex, 2].Value = dt.Rows[i]["Column02"];
                ws.Cells[excelRowIndex, 6].Value = dt.Rows[i]["Column03"];
                ws.Cells[excelRowIndex, 9].Value = dt.Rows[i]["Column04"];
            }
            return;
        }
        private void GenerateExpandedPage_CMS(Workbook wb, DataSet ds)
        {
            DataTable dt_CMS = ds.Tables[0];
            Worksheet ws_CMS = wb.Worksheets[1];
            Area srcArea = ws_CMS.CreateArea(exPageLineStart - 4, exPageColumnStart, exPageLineEnd - exPageLineStart + 1, exPageColumnEnd - exPageColumnStart + 1);
            CopyPasteProperties copyPasteProps = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);
            for (int i = 1; i < nExPages_CMS; i++)
            {
                ws_CMS.CopyPaste(exPageLineStart - 4 + nExPageLines * i, 0, srcArea, copyPasteProps);
            }
            for (int i = 0; i < dt_CMS.Rows.Count; i++)
            {
                int excelRowIndex = i % maxNumDataRowsTemplate + exPageDataRowLineStart + i / maxNumDataRowsTemplate * (exPageLineEnd - exPageLineStart + 1);
                ws_CMS.Cells[excelRowIndex, 0].Value = dt_CMS.Rows[i]["LookupId"];
                ws_CMS.Cells[excelRowIndex, 1].Value = dt_CMS.Rows[i]["Column01"];
                ws_CMS.Cells[excelRowIndex, 2].Value = dt_CMS.Rows[i]["Column02"];
                ws_CMS.Cells[excelRowIndex, 6].Value = dt_CMS.Rows[i]["Column03"];
                ws_CMS.Cells[excelRowIndex, 9].Value = dt_CMS.Rows[i]["Column04"];
            }
            return;
        }

        private void GenerateExpandedPage(Workbook wb, DataSet ds)
        {
            DataTable dt = ds.Tables[0];
            Worksheet ws = wb.Worksheets[0];
            Area srcArea = ws.CreateArea(exPageLineStart2, exPageColumnStart, exPageLineEnd2 - exPageLineStart2 + 1, exPageColumnEnd - exPageColumnStart + 1);

            CopyPasteProperties copyPasteProps = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);

            for (int i = 1; i < nExPages; i++)
            {
                ws.CopyPaste(exPageLineStart2 + nExPageLines * i, 0, srcArea, copyPasteProps);
            }

            for (int i = 0; i < dt.Rows.Count; i++)
            {

                int excelRowIndex = i % maxNumDataRowsTemplate + exPageDataRowLineStart2 + i / maxNumDataRowsTemplate * (exPageLineEnd2 - exPageLineStart2 + 1);
                ws.Cells[excelRowIndex, 0].Value = dt.Rows[i]["LookupId"];
                ws.Cells[excelRowIndex, 1].Value = dt.Rows[i]["Column01"];
                ws.Cells[excelRowIndex, 2].Value = dt.Rows[i]["Column02"];
                ws.Cells[excelRowIndex, 6].Value = dt.Rows[i]["Column03"];
                ws.Cells[excelRowIndex, 9].Value = dt.Rows[i]["Column04"];
            }
            return;
        }
        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {

            if (FormId == "583" && FormVersion == "202110")
            {
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                string forCYMonthFiscalQuarter = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalQuarter"].ToString();
                string stateName = ds_meta.Tables[0].Rows[0]["StateName"].ToString();
                string stateCode = ds_meta.Tables[0].Rows[0]["StateCode"].ToString();
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();

                Worksheet ws_ETC = wb_submission.Worksheets[0];
                //Worksheet ws_CMS;
                //if (FormId == "583" && FormVersion == "202110")
                //    ws_CMS = wb_submission.Worksheets[1];

                ws_ETC.Cells["D3"].Value = stateName;
                ws_ETC.Cells["D3"].Style.Font.Bold = true;
                ws_ETC.Cells["D5"].Value = agencyId + " " + agencyName;
                ws_ETC.Cells["D5"].Style.Font.Bold = true;

                //ws_CMS.Cells["D54"].Value = stateName;
                //ws_CMS.Cells["D54"].Style.Font.Bold = true;
                //ws_CMS.Cells["D56"].Value = agencyId + " " + agencyName;
                //ws_CMS.Cells["D56"].Style.Font.Bold = true;

                //Federal Fiscal Year [H5]
                string strFiscalYear = forCYMonthFiscalYear + ", Revision " + revision;
                ws_ETC.Cells["H5"].Value = strFiscalYear;
                CharacterRun charrun = ws_ETC.Cells["H5"].GetCharacters(4, 15);
                //ws_CMS.Cells["H56"].Value = strFiscalYear;

                //CharacterRun charrun2 = ws_CMS.Cells["H56"].GetCharacters(4, 15);
                //charrun1.Font.Bold = false;

                string strQuarterCovered = ws_ETC.Cells["H3"].Value.ToString();
                //Quarter 
                switch (forCYMonthFiscalQuarter)
                {
                    case "1":
                        strQuarterCovered = strQuarterCovered.Replace("___  First", "  X    First");
                        break;
                    case "2":
                        strQuarterCovered = strQuarterCovered.Replace("___  Second", "  X    Second");
                        break;
                    case "3":
                        strQuarterCovered = strQuarterCovered.Replace("___  Third", "  X    Third");
                        break;
                    case "4":
                        strQuarterCovered = strQuarterCovered.Replace("___  Fourth", "  X    Fourth");
                        break;
                    default:
                        break;
                }

                int pos = strQuarterCovered.IndexOf("X");
                ws_ETC.Cells["H3"].Value = strQuarterCovered;
                charrun = ws_ETC.Cells["H3"].GetCharacters(pos - 2, 5);
                charrun.Font.Bold = true;
                charrun.Font.Underline = Font.UnderlineStyle.Single;

                
                Worksheet ws_CMS;
                //if (FormId == "583" && FormVersion == "202110")
                //{
                    //StampDate
                    if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString() != "")
                    {
                        string strStampDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                        ws_ETC.Cells["A46"].Value += strStampDate;
                        pos = ws_ETC.Cells["A46"].Value.ToString().IndexOf(strStampDate);
                        charrun = ws_ETC.Cells["A46"].GetCharacters(pos, strStampDate.Length);
                        charrun.Font.Bold = true;

                        //ws_CMS.Cells["A92"].Value += strStampDate;
                        //pos = ws_CMS.Cells["A92"].Value.ToString().IndexOf(strStampDate);
                        //charrun = ws_CMS.Cells["A92"].GetCharacters(pos, strStampDate.Length);
                        //charrun.Font.Bold = true;
                    }

                    //update by
                    //string strUpdatedBy = ds_meta.Tables[0].Rows[0]["UserName"].ToString();
                    string strUpdatedBy = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                    ws_ETC.Cells["B46"].Value += strUpdatedBy;
                    pos = ws_ETC.Cells["B46"].Value.ToString().IndexOf(strUpdatedBy);
                    charrun = ws_ETC.Cells["B46"].GetCharacters(pos, strUpdatedBy.Length);
                    charrun.Font.Bold = true;

                    //ws_CMS.Cells["B92"].Value += strUpdatedBy;
                    //pos = ws_CMS.Cells["B92"].Value.ToString().IndexOf(strUpdatedBy);
                    //charrun = ws_CMS.Cells["B92"].GetCharacters(pos, strUpdatedBy.Length);
                    //charrun.Font.Bold = true;

                    //update time
                    string strUpdatedOn = DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                    ws_ETC.Cells["G46"].Value += strUpdatedOn;
                    pos = ws_ETC.Cells["G46"].Value.ToString().IndexOf(strUpdatedOn);
                    charrun = ws_ETC.Cells["G46"].GetCharacters(pos, strUpdatedOn.Length);
                    charrun.Font.Bold = true;

                    //ws_CMS.Cells["G92"].Value += strUpdatedOn;
                    //pos = ws_CMS.Cells["G92"].Value.ToString().IndexOf(strUpdatedOn);
                    //charrun = ws_CMS.Cells["G92"].GetCharacters(pos, strUpdatedOn.Length);
                    //charrun.Font.Bold = true;

                    //printed on
                    //string strPrintedOn = "Printed On "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt"); //Release 8.2 CR 50205 - Convert UTC to EST/EDT - Vinoth K
                    //         //string strNumPages = "Page 1 of " + (nExPages_ETC + 1).ToString();
                    //string strNumPages_ETC = "Page 1 of " + (nExPages_ETC+1).ToString();
                    //string strNumPages_CMS = "Page 1 of " + (nExPages_CMS+1).ToString();
                    //ws_ETC.Cells["J46"].Value = strNumPages_ETC + Environment.NewLine + strPrintedOn;
                    //Worksheet ws_CMS;
                    //if (FormId == "583" && FormVersion == "202110")
                    //{
                    //    ws_CMS = wb_submission.Worksheets[1];
                    //    ws_CMS.Cells["J93"].Value = strNumPages_CMS + Environment.NewLine + strPrintedOn;
                    //}

                    for (int i = 0; i < nExPages_ETC; i++)
                    {
                        ws_ETC.InsertHorizontalPageBreak(ws_ETC.Cells[51 + nExPageLines * i, 0]);
                        ws_ETC.Cells[54 + nExPageLines * i, 3].Value = stateName;
                        ws_ETC.Cells[54 + nExPageLines * i, 3].Style.Font.Bold = true;
                        ws_ETC.Cells[56 + nExPageLines * i, 3].Value = agencyId + " " + agencyName;
                        ws_ETC.Cells[56 + nExPageLines * i, 3].Style.Font.Bold = true;

                        ws_ETC.Cells[54 + nExPageLines * i, 7].Value = strQuarterCovered;
                        ws_ETC.Cells[56 + nExPageLines * i, 7].Value = strFiscalYear;

                        pos = strQuarterCovered.IndexOf("X");
                        charrun = ws_ETC.Cells[54 + nExPageLines * i, 7].GetCharacters(pos - 2, 5);
                        charrun.Font.Bold = true;
                        charrun.Font.Underline = Font.UnderlineStyle.Single;

                        if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString() != "")
                        {
                            string strStampDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                            ws_ETC.Cells[90 + nExPageLines * i, 0].Value += strStampDate;
                            pos = ws_ETC.Cells[90 + nExPageLines * i, 0].Value.ToString().IndexOf(strStampDate);
                            charrun = ws_ETC.Cells[90 + nExPageLines * i, 0].GetCharacters(pos, strStampDate.Length);
                            charrun.Font.Bold = true;
                        }

                        //if (i != nExPages_ETC - 1)
                        //{
                        //    ws_ETC.Cells[72 + nExPageLines * i, 3].Value = "";
                        //    ws_ETC.Cells[72 + nExPageLines * i, 7].Value = "";
                        //    ws_ETC.Cells[72 + nExPageLines * i, 10].Value = "";
                        //}

                        if (i != nExPages_ETC - 1)
                        {
                            ws_ETC.Cells[88 - 1 + nExPageLines * i, 3].Value = "";
                            ws_ETC.Cells[88 - 1 + nExPageLines * i, 7].Value = "";
                            ws_ETC.Cells[88 - 1 + nExPageLines * i, 10].Value = "";
                        }

                        //update by
                        ws_ETC.Cells[90 + nExPageLines * i, 1].Value += strUpdatedBy;
                        pos = ws_ETC.Cells[90 + nExPageLines * i, 1].Value.ToString().IndexOf(strUpdatedBy);
                        charrun = ws_ETC.Cells[90 + nExPageLines * i, 1].GetCharacters(pos, strUpdatedBy.Length);
                        charrun.Font.Bold = true;
                        //update time
                        ws_ETC.Cells[90 + nExPageLines * i, 6].Value += strUpdatedOn;
                        pos = ws_ETC.Cells[90 + nExPageLines * i, 6].Value.ToString().IndexOf(strUpdatedOn);
                        charrun = ws_ETC.Cells[90 + nExPageLines * i, 6].GetCharacters(pos, strUpdatedOn.Length);
                        charrun.Font.Bold = true;
                        //printed on &page number
                        //strNumPages = "Page " + (i + 2).ToString() + " of " + (nExPages_ETC + 1).ToString();
                        //            strNumPages_ETC = "Page " + (i + 2).ToString() + " of " + (nExPages_ETC+1).ToString();
                        //ws_ETC.Cells[93 + nExPageLines * i, 10].Value = strNumPages_ETC + Environment.NewLine + strPrintedOn;
                    }
                    ws_CMS = wb_submission.Worksheets[1];
                    //ws_CMS.Cells["J93"].Value = strNumPages_CMS + Environment.NewLine + strPrintedOn;


                    for (int i = 0; i < nExPages_CMS; i++)
                    {
                        //ws_CMS.InsertHorizontalPageBreak(ws_CMS.Cells[55 + nExPageLines * i, 0]);
                        //ws_CMS.Cells[103 + nExPageLines * i, 3].Value = stateName;
                        //ws_CMS.Cells[103 + nExPageLines * i, 3].Style.Font.Bold = true;
                        //ws_CMS.Cells[105 + nExPageLines * i, 3].Value = agencyId + " " + agencyName;
                        //ws_CMS.Cells[105 + nExPageLines * i, 3].Style.Font.Bold = true;

                        //ws_CMS.Cells[54 + nExPageLines * i, 7].Value = strQuarterCovered;
                        //ws_CMS.Cells[56 + nExPageLines * i, 7].Value = strFiscalYear;

                        //pos = strQuarterCovered.IndexOf("X");
                        //charrun = ws_CMS.Cells[54 + nExPageLines * i, 7].GetCharacters(pos - 2, 5);
                        //charrun.Font.Bold = true;
                        //charrun.Font.Underline = Font.UnderlineStyle.Single;

                        //////////////////

                        //ws_CMS.InsertHorizontalPageBreak(ws_CMS.Cells[55 + nExPageLines * i, 0]);
                        ws_CMS.Cells[54 - 1 + nExPageLines * i, 3].Value = stateName;
                        ws_CMS.Cells[54 - 1 + nExPageLines * i, 3].Style.Font.Bold = true;
                        ws_CMS.Cells[56 - 1 + nExPageLines * i, 3].Value = agencyId + " " + agencyName;
                        ws_CMS.Cells[56 - 1 + nExPageLines * i, 3].Style.Font.Bold = true;

                        ws_CMS.Cells[54 - 1 + nExPageLines * i, 7].Value = strQuarterCovered;
                        ws_CMS.Cells[56 - 1 + nExPageLines * i, 7].Value = strFiscalYear;

                        pos = strQuarterCovered.IndexOf("X");
                        charrun = ws_CMS.Cells[54 - 1 + nExPageLines * i, 7].GetCharacters(pos - 2, 5);
                        charrun.Font.Bold = true;
                        charrun.Font.Underline = Font.UnderlineStyle.Single;

                        /*
                        ws_ETC.InsertHorizontalPageBreak(ws_ETC.Cells[55 + nExPageLines * i, 0]);
                        ws_ETC.Cells[54 + nExPageLines * i, 3].Value = stateName;
                        ws_ETC.Cells[54 + nExPageLines * i, 3].Style.Font.Bold = true;
                        ws_ETC.Cells[56 + nExPageLines * i, 3].Value = agencyId + " " + agencyName;
                        ws_ETC.Cells[56 + nExPageLines * i, 3].Style.Font.Bold = true;

                        ws_ETC.Cells[54 + nExPageLines * i, 7].Value = strQuarterCovered;
                        ws_ETC.Cells[56 + nExPageLines * i, 7].Value = strFiscalYear;

                        pos = strQuarterCovered.IndexOf("X");
                        charrun = ws_ETC.Cells[54 + nExPageLines * i, 7].GetCharacters(pos - 2, 5);
                        charrun.Font.Bold = true;
                        charrun.Font.Underline = Font.UnderlineStyle.Single;
                        */

                        //////////////

                        if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString() != "")
                        {
                            string strStampDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                            //ws_CMS.Cells[92 - 1 + nExPageLines * i, 0].Value += strStampDate;
                            //pos = ws_CMS.Cells[92 - 1 + nExPageLines * i, 0].Value.ToString().IndexOf(strStampDate);
                            //charrun = ws_CMS.Cells[92 - 1 + nExPageLines * i, 0].GetCharacters(pos, strStampDate.Length);
                            ws_CMS.Cells[92 - 3 + nExPageLines * i, 0].Value += strStampDate;
                            pos = ws_CMS.Cells[92 - 3 + nExPageLines * i, 0].Value.ToString().IndexOf(strStampDate);
                            charrun = ws_CMS.Cells[92 - 3 + nExPageLines * i, 0].GetCharacters(pos, strStampDate.Length);
                            charrun.Font.Bold = true;
                        }

                        //if (i != nExPages_CMS - 1)
                        //{
                        //	ws_CMS.Cells[72 + nExPageLines * i, 3].Value = "";
                        //	ws_CMS.Cells[72 + nExPageLines * i, 7].Value = "";
                        //	ws_CMS.Cells[72 + nExPageLines * i, 10].Value = "";
                        //}
                        if (i != nExPages_CMS - 1)
                        {
                            //ws_CMS.Cells[87 - 1 + nExPageLines * i, 3].Value = "";
                            //ws_CMS.Cells[87 - 1 + nExPageLines * i, 7].Value = "";
                            //ws_CMS.Cells[87 - 1 + nExPageLines * i, 10].Value = "";
                            ws_CMS.Cells[87 - 3 + nExPageLines * i, 3].Value = "";
                            ws_CMS.Cells[87 - 3 + nExPageLines * i, 7].Value = "";
                            ws_CMS.Cells[87 - 3 + nExPageLines * i, 10].Value = "";
                        }


                        ////update by
                        //ws_CMS.Cells[92 - 1 + nExPageLines * i, 1].Value += strUpdatedBy;
                        //pos = ws_CMS.Cells[92 - 1 + nExPageLines * i, 1].Value.ToString().IndexOf(strUpdatedBy);
                        //charrun = ws_CMS.Cells[92 - 1 + nExPageLines * i, 1].GetCharacters(pos, strUpdatedBy.Length);
                        //charrun.Font.Bold = true;
                        //////update time
                        //ws_CMS.Cells[92 - 1 + nExPageLines * i, 6].Value += strUpdatedOn;
                        //pos = ws_CMS.Cells[92 - 1 + nExPageLines * i, 6].Value.ToString().IndexOf(strUpdatedOn);
                        //charrun = ws_CMS.Cells[92 - 1 + nExPageLines * i, 6].GetCharacters(pos, strUpdatedOn.Length);
                        //charrun.Font.Bold = true;
                        ////printed on & page number
                        ////strNumPages = "Page " + (i + 2).ToString() + " of " + (nExPages_ETC + 1).ToString();
                        //strNumPages_CMS = "Page " + (i + 1).ToString() + " of " + (nExPages_CMS).ToString();
                        //ws_CMS.Cells[92 + nExPageLines * i, 10].Value = strNumPages_CMS + Environment.NewLine + strPrintedOn;

                        ////update by
                        ws_CMS.Cells[92 - 3 + nExPageLines * i, 1].Value += strUpdatedBy;
                        pos = ws_CMS.Cells[92 - 3 + nExPageLines * i, 1].Value.ToString().IndexOf(strUpdatedBy);
                        charrun = ws_CMS.Cells[92 - 3 + nExPageLines * i, 1].GetCharacters(pos, strUpdatedBy.Length);
                        charrun.Font.Bold = true;
                        ////update time
                        ws_CMS.Cells[92 - 3 + nExPageLines * i, 6].Value += strUpdatedOn;
                        pos = ws_CMS.Cells[92 - 3 + nExPageLines * i, 6].Value.ToString().IndexOf(strUpdatedOn);
                        charrun = ws_CMS.Cells[92 - 3 + nExPageLines * i, 6].GetCharacters(pos, strUpdatedOn.Length);
                        charrun.Font.Bold = true;
                    }
                    //If second page data row is empty, then delete whole second page
                    if (nExPages_CMS < 1)
                    {
                        //ws.DeleteRows(38, 82);
                        //ws_CMS.DeleteRows(53, 97);
                        wb_submission.Worksheets.Delete(1);
                    }
                    else
                    {
                        ws_CMS.Cells["C34"].Value = "";
                        ws_CMS.Cells["G34"].Value = "";
                        ws_CMS.Cells["J34"].Value = "";
                    }
                //}
                //If second page data row is empty, then delete whole second page
                if (nExPages_ETC < 1)
                {
                    //ws.DeleteRows(38, 82);
                    ws_ETC.DeleteRows(52, 97);
                }
                else
                {
                    ws_ETC.Cells["C25"].Value = "";
                    ws_ETC.Cells["G25"].Value = "";
                    ws_ETC.Cells["J25"].Value = "";

                    ws_ETC.Cells["C34"].Value = "";
                    ws_ETC.Cells["G34"].Value = "";
                    ws_ETC.Cells["J34"].Value = "";
                }

            ////If second page data row is empty, then delete whole second page
            //if (nExPages_CMS < 1)
            //         {
            //             //ws.DeleteRows(38, 82);
            //             ws_CMS.DeleteRows(53, 97);
            //         }
            //         else
            //         {
            //             ws_CMS.Cells["C34"].Value = "";
            //             ws_CMS.Cells["G34"].Value = "";
            //             ws_CMS.Cells["J34"].Value = "";
            //         }
        }
            //FNS-583 201210
            else
            {
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                string forCYMonthFiscalQuarter = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalQuarter"].ToString();
                string stateName = ds_meta.Tables[0].Rows[0]["StateName"].ToString();
                string stateCode = ds_meta.Tables[0].Rows[0]["StateCode"].ToString();
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();

                Worksheet ws = wb_submission.Worksheets[0];

                ws.Cells["D3"].Value = stateName;
                ws.Cells["D3"].Style.Font.Bold = true;

                ws.Cells["D5"].Value = agencyId + " " + agencyName;
                ws.Cells["D5"].Style.Font.Bold = true;

                //Federal Fiscal Year [H5]
                string strFiscalYear = forCYMonthFiscalYear + ", Revision " + revision;
                ws.Cells["H5"].Value = strFiscalYear;
                CharacterRun charrun = ws.Cells["H5"].GetCharacters(4, 15);
                //charrun.Font.Bold = false;

                string strQuarterCovered = ws.Cells["H3"].Value.ToString();
                //Quarter 
                switch (forCYMonthFiscalQuarter)
                {
                    case "1":
                        strQuarterCovered = strQuarterCovered.Replace("___  First", "  X    First");
                        break;
                    case "2":
                        strQuarterCovered = strQuarterCovered.Replace("___  Second", "  X    Second");
                        break;
                    case "3":
                        strQuarterCovered = strQuarterCovered.Replace("___  Third", "  X    Third");
                        break;
                    case "4":
                        strQuarterCovered = strQuarterCovered.Replace("___  Fourth", "  X    Fourth");
                        break;
                    default:
                        break;

                }

                int pos = strQuarterCovered.IndexOf("X");
                ws.Cells["H3"].Value = strQuarterCovered;
                charrun = ws.Cells["H3"].GetCharacters(pos - 2, 5);
                charrun.Font.Bold = true;
                charrun.Font.Underline = Font.UnderlineStyle.Single;

                if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString() != "")
                {
                    string strStampDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                    ws.Cells["A30"].Value += strStampDate;
                    pos = ws.Cells["A30"].Value.ToString().IndexOf(strStampDate);
                    charrun = ws.Cells["A30"].GetCharacters(pos, strStampDate.Length);
                    charrun.Font.Bold = true;

                }


                //update by
                string strUpdatedBy = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                ws.Cells["B30"].Value += strUpdatedBy;
                pos = ws.Cells["B30"].Value.ToString().IndexOf(strUpdatedBy);
                charrun = ws.Cells["B30"].GetCharacters(pos, strUpdatedBy.Length);
                charrun.Font.Bold = true;

                //update time
                string strUpdatedOn = DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                ws.Cells["G30"].Value += strUpdatedOn;
                pos = ws.Cells["G30"].Value.ToString().IndexOf(strUpdatedOn);
                charrun = ws.Cells["G30"].GetCharacters(pos, strUpdatedOn.Length);
                charrun.Font.Bold = true;

                //printed on
                string strPrintedOn = "Printed On " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
                string strNumPages = "Page 1 of " + (nExPages + 1).ToString();
                ws.Cells["J31"].Value = strNumPages + Environment.NewLine + strPrintedOn;

                for (int i = 0; i < nExPages; i++)
                {
                    ws.InsertHorizontalPageBreak(ws.Cells[37 + nExPageLines * i, 0]);
                    ws.Cells[39 + nExPageLines * i, 3].Value = stateName;
                    ws.Cells[39 + nExPageLines * i, 3].Style.Font.Bold = true;

                    ws.Cells[41 + nExPageLines * i, 3].Value = agencyId + " " + agencyName;
                    ws.Cells[41 + nExPageLines * i, 3].Style.Font.Bold = true;

                    ws.Cells[41 + nExPageLines * i, 7].Value = strFiscalYear;

                    ws.Cells[39 + nExPageLines * i, 7].Value = strQuarterCovered;
                    pos = strQuarterCovered.IndexOf("X");
                    charrun = ws.Cells[39 + nExPageLines * i, 7].GetCharacters(pos - 2, 5);
                    charrun.Font.Bold = true;
                    charrun.Font.Underline = Font.UnderlineStyle.Single;

                    if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString() != "")
                    {
                        string strStampDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                        ws.Cells[77 + nExPageLines * i, 0].Value += strStampDate;
                        pos = ws.Cells[77 + nExPageLines * i, 0].Value.ToString().IndexOf(strStampDate);
                        charrun = ws.Cells[77 + nExPageLines * i, 0].GetCharacters(pos, strStampDate.Length);
                        charrun.Font.Bold = true;
                    }

                    if (i != nExPages - 1)
                    {
                        ws.Cells[72 + nExPageLines * i, 3].Value = "";
                        ws.Cells[72 + nExPageLines * i, 7].Value = "";
                        ws.Cells[72 + nExPageLines * i, 10].Value = "";

                    }


                    //update by
                    ws.Cells[77 + nExPageLines * i, 1].Value += strUpdatedBy;
                    pos = ws.Cells[77 + nExPageLines * i, 1].Value.ToString().IndexOf(strUpdatedBy);
                    charrun = ws.Cells[77 + nExPageLines * i, 1].GetCharacters(pos, strUpdatedBy.Length);
                    charrun.Font.Bold = true;
                    //update time
                    ws.Cells[77 + nExPageLines * i, 6].Value += strUpdatedOn;
                    pos = ws.Cells[77 + nExPageLines * i, 6].Value.ToString().IndexOf(strUpdatedOn);
                    charrun = ws.Cells[77 + nExPageLines * i, 6].GetCharacters(pos, strUpdatedOn.Length);
                    charrun.Font.Bold = true;
                    //printed on & page number
                    strNumPages = "Page " + (i + 2).ToString() + " of " + (nExPages + 1).ToString();
                    ws.Cells[78 + nExPageLines * i, 10].Value = strNumPages + Environment.NewLine + strPrintedOn;

                }

                //If second page data row is empty, then delete whole second page
                if (nExPages < 1)
                {
                    ws.DeleteRows(38, 82);

                }
                else
                {
                    ws.Cells["C25"].Value = "";
                    ws.Cells["G25"].Value = "";
                    ws.Cells["J25"].Value = "";
                }
            }

        }
    }






}