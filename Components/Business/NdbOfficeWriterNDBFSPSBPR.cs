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
    public class NdbOfficeWriterNDBFSPSBPR : NdbOfficeWriterNDBFSPSBPP
    {

        public NdbOfficeWriterNDBFSPSBPR()
        {
            this.ReportName = "NDBFSPSBPR";
        }
    }
}