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
    public class NdbFSPSBRS : NdbFSPSBPS
    {

        public NdbFSPSBRS()
        {
            this.ReportName = "FSPSBRS";
        }
    }
}