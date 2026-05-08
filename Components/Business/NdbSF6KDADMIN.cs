using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using Ndb8.Web;

namespace Ndb8.Business 
{
    public class NdbSF6KDADMIN : NdbSF6
    {
        public NdbSF6KDADMIN()
        {
            DataBaseName = "PRELOAD";
        }
    }
}