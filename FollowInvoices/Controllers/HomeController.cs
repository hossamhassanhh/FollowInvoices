using ClosedXML.Excel;
using Microsoft.Extensions.Options;
using FollowInvoices.Models;
using FollowInvoices.Utilities;
using System.Data.SqlClient;
using System.Diagnostics;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Data;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Hosting.Internal;
using System.IO;
using FollowInvoices.Data;
using DocumentFormat.OpenXml.InkML;
using Azure.Core;
using DocumentFormat.OpenXml.VariantTypes;
using DocumentFormat.OpenXml.EMMA;
using Microsoft.AspNetCore.Authorization;
using DocumentFormat.OpenXml.Office2010.Excel;
using System.Numerics;
using Microsoft.EntityFrameworkCore.Metadata.Internal;
using System.Reflection.Metadata;
using static System.Runtime.InteropServices.JavaScript.JSType;
using Microsoft.IdentityModel.Tokens;
using System.Security;

namespace FollowInvoices.Controllers
{
    [Authorize]
    public class HomeController : Controller
    {
        //private readonly string _connectionString = "Data Source=(local);Initial Catalog=FollowInvoices;Integrated Security=True;";
        //private readonly string _connectionString = "Data Source=localhost\\SQLEXPRESS;Initial Catalog=FollowInvoices;Integrated Security=True;";
        private readonly ILogger<HomeController> _logger;
        private readonly IOptions<AppSettings> _options;
        private readonly IWebHostEnvironment _hostingEnvironment;
        private readonly IConfiguration _configuration;
        private readonly string _connectionString;
        public HomeController(IConfiguration configuration, ILogger<HomeController> logger, IOptions<AppSettings> options, IWebHostEnvironment hostingEnvironment)
        {
            _configuration = configuration;
            _connectionString = _configuration.GetConnectionString("DefaultConnection");
            _logger = logger;
            _options = options;
            _hostingEnvironment = hostingEnvironment;            
        }

        //[ResponseCache(Location = ResponseCacheLocation.None, NoStore = true)]
        //[Authorize]
        
        public IActionResult Index()

        {
            return View();
        }

        public string CheckPermission()
        {
            string View = "";
            string username = User.Identity.Name;
            using (SqlConnection con = new SqlConnection(_connectionString))
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(@"SELECT Permission FROM Users WHERE DisplayName = @username", con);
                cmd.Parameters.AddWithValue("@username", username);

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        string permission = reader["Permission"]?.ToString();
                        if (permission.Trim() == "SuperAdmin")
                        {
                            return "SuperAdmin & Admin & Create & Change";
                        }
                        if ( permission.Trim() == "Admin")
                        {
                            return "Admin & Create & Change";
                        }
                        else if (permission.Trim() == "User")
                        {
                            return "Create";
                        }
                        else
                        {
                            return "Query";
                        }
                    }
                }
            }

            return "Query";
        }
        public string CheckPermittedArea()
        {
            string username = User.Identity.Name;
            using (SqlConnection con = new SqlConnection(_connectionString))
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(@"SELECT Area FROM Users WHERE DisplayName = @username", con);
                cmd.Parameters.AddWithValue("@username", username);

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        string permittedArea = reader["Area"]?.ToString();
                        if (permittedArea.Trim() == "alex")
                        {
                            return "alex";
                        }
                        if (permittedArea.Trim() == "cairo")
                        {
                            return "cairo";
                        }
                    }
                }
            }

            return "all";
        }

        public bool IsAdmin()
        {
            return CheckPermission().Contains("Admin");
        }

        // SuperAdmin is the only role allowed to perform the most sensitive
        // operations (e.g. moving a vendor's invoices to another vendor).
        // It also includes every Admin capability.
        public bool IsSuperAdmin()
        {
            return CheckPermission().Contains("SuperAdmin");
        }

        public bool CanEditArea(string locationArea)
        {
            if (!IsAdmin())
            {
                return false;
            }

            string permittedArea = CheckPermittedArea();
            string normalizedLocation = NormalizeArea(locationArea);

            // Users with area = all can edit every location.
            if (permittedArea == "all")
            {
                return true;
            }

            // Restricted users can edit only invoices of their own location.
            string restrictedLocation = RestrictedLocation(permittedArea);
            if (restrictedLocation != null)
            {
                return normalizedLocation == restrictedLocation;
            }

            return normalizedLocation == permittedArea;
        }

        private static string NormalizeArea(string area)
        {
            return (area ?? string.Empty).Trim();
        }

        // The single invoice-entry location a user is restricted to
        // ("alex" -> المعدية, "cairo" -> الرئيسي), or null for both.
        private static string RestrictedLocation(string permittedArea)
        {
            string area = NormalizeArea(permittedArea).ToLowerInvariant();
            if (area == "alex")
            {
                return "المعدية";
            }
            if (area == "cairo")
            {
                return "الرئيسي";
            }
            return null;
        }

        private static object DbValue(string value)
        {
            return string.IsNullOrWhiteSpace(value) ? (object)DBNull.Value : value;
        }

        // Turns an exception into a short Arabic reason the user can act on,
        // instead of a generic "something went wrong" message. Known causes
        // are fully Arabic; for unknown ones the technical detail is kept
        // after an explicit "التفاصيل التقنية" label.
        private static string DescribeError(Exception ex)
        {
            if (ex is SqlException sql)
            {
                switch (sql.Number)
                {
                    case 2627: // unique constraint
                    case 2601: // unique index
                        return "البيانات مكررة: يوجد سجل بنفس القيمة مسبقاً.";
                    case 547:
                        return "لا يمكن تنفيذ العملية لارتباط السجل ببيانات أخرى.";
                    case 8152:
                        return "قيمة أحد الحقول أطول من الطول المسموح به.";
                    case 8114:
                    case 241:
                    case 245:
                        return "قيمة غير صحيحة في أحد الحقول (تعارض في النوع أو التحويل).";
                    case 8178:
                        return "بيانات ناقصة: أحد الحقول المطلوبة لم يتم إرسالها.";
                    case 515:
                        return "أحد الحقول المطلوبة فارغ ولا يمكن حفظه.";
                    case 208:
                        return "عمود أو جدول غير موجود في قاعدة البيانات.";
                    case 4060:
                        return "تعذر فتح قاعدة البيانات المطلوبة.";
                    case 53:
                        return "تعذر الاتصال بخادم قاعدة البيانات.";
                    case 229:
                        return "ليس لديك صلاحية على قاعدة البيانات.";
                    case 18456:
                        return "فشل تسجيل الدخول إلى قاعدة البيانات.";
                    case 1205:
                        return "تم إلغاء العملية بسبب تعارض مع عملية أخرى. يرجى إعادة المحاولة.";
                    case 1105: // database full
                    case 5042: // log full
                        return "مساحة قاعدة البيانات ممتلئة، تعذر حفظ البيانات.";
                }
                return "حدث خطأ أثناء تنفيذ العملية على قاعدة البيانات (رقم الخطأ " + sql.Number + "). " +
                       "يرجى المحاولة مرة أخرى أو التواصل مع مسؤول النظام. التفاصيل التقنية: " + sql.Message;
            }
            if (ex is FormatException)
            {
                return "صيغة أحد القيم غير صحيحة.";
            }
            if (ex is OverflowException)
            {
                return "قيمة رقمية خارج النطاق المسموح به.";
            }
            if (ex is ArgumentNullException)
            {
                return "بيانات ناقصة: أحد الحقول المطلوبة فارغ.";
            }
            if (ex is ArgumentException)
            {
                return "قيمة غير صالحة في أحد الحقول.";
            }
            if (ex is InvalidOperationException)
            {
                return "تعذر تنفيذ العملية في الحالة الحالية. يرجى المحاولة مرة أخرى. " +
                       "التفاصيل التقنية: " + ex.Message;
            }
            if (ex is TimeoutException)
            {
                return "انتهت مهلة الاتصال. يرجى المحاولة مرة أخرى.";
            }
            if (ex is NullReferenceException)
            {
                return "بيانات ناقصة: تعذر العثور على أحد العناصر المطلوبة.";
            }
            return "حدث خطأ غير متوقع. يرجى المحاولة مرة أخرى أو التواصل مع مسؤول النظام. " +
                   "التفاصيل التقنية: " + ex.Message;
        }

        // Exchange numbers follow the same convention as ISO numbers
        // ("<number>/<ca|ax>/<yy>") and restart per location and year.
        private string GetNextExchangeNumber(SqlConnection connection, string area)
        {
            const string query = @"
SELECT MAX(TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint))
FROM InvoiceDetails
WHERE ExchangeNumber IS NOT NULL
  AND LTRIM(RTRIM(ExchangeNumber)) LIKE '%/' + @Suffix + '/' + @Year";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@Suffix", IsoLocationCode(area));
                command.Parameters.AddWithValue("@Year", IsoYearSuffix());
                object result = command.ExecuteScalar();
                if (result != DBNull.Value && result != null)
                {
                    return BuildNumberWithLocation(Convert.ToInt64(result) + 1, area);
                }
            }
            return BuildNumberWithLocation(1, area);
        }

        // Reports are ordered by ISO number descending by default (the
        // results screen offers an asc/desc toggle). Any existing ordering
        // (e.g. by exchange number or invoice date) becomes secondary.
        private static string OrderReportByIsoNumber(string sql)
        {
            if (string.IsNullOrWhiteSpace(sql)
                || sql.IndexOf("IsoNumber AS", StringComparison.OrdinalIgnoreCase) < 0
                || sql.IndexOf("InvoiceDetails", StringComparison.OrdinalIgnoreCase) < 0)
            {
                return sql;
            }

            int orderIndex = sql.IndexOf("ORDER BY", StringComparison.OrdinalIgnoreCase);
            if (orderIndex >= 0)
            {
                string tail = sql.Substring(orderIndex);
                if (tail.IndexOf("IsoNumber", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return sql;
                }
                int byIndex = tail.IndexOf("BY", StringComparison.OrdinalIgnoreCase);
                string existingOrder = byIndex >= 0 ? tail.Substring(byIndex + 2).Trim() : string.Empty;
                return sql.Substring(0, orderIndex) + IsoReportOrderBy + ", " + existingOrder;
            }

            return sql.TrimEnd() + " " + IsoReportOrderBy;
        }

        // Adds the Cairo receipt fields for Alexandria exchange requests when missing.
        private static void EnsureCairoExchangeColumns(SqlConnection connection)
        {
            const string query = @"
IF COL_LENGTH('dbo.InvoiceDetails','CairoEmployeeName') IS NULL
    ALTER TABLE dbo.InvoiceDetails ADD CairoEmployeeName nvarchar(200) NULL;
IF COL_LENGTH('dbo.InvoiceDetails','CairoReceiptDate') IS NULL
    ALTER TABLE dbo.InvoiceDetails ADD CairoReceiptDate date NULL;";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        // One-time rename of legacy exchange numbers to the new
        // "<number>/<ca|ax>/<yy>" convention. The location is each invoice's
        // own entry location and the year comes from the exchange request's
        // earliest date.
        private static void EnsureExchangeNumberFormat(SqlConnection connection)
        {
            const string query = @"
IF NOT EXISTS (
    SELECT 1 FROM sys.extended_properties
    WHERE major_id = OBJECT_ID('dbo.InvoiceDetails') AND name = N'ExchangeNumberNamingConvention')
BEGIN
    BEGIN TRANSACTION;
    BEGIN TRY
        ;WITH ExchangeInfo AS (
            SELECT LTRIM(RTRIM(ExchangeNumber)) AS ExchangeNumber,
                   RIGHT('0' + CAST(YEAR(COALESCE(
                       MIN(CASE WHEN IsoDate >= '2000-01-01' THEN IsoDate END),
                       MIN(CASE WHEN InvoiceReceiptDate >= '2000-01-01' THEN InvoiceReceiptDate END),
                       MIN(CASE WHEN FinalizeExchangeDate >= '2000-01-01' THEN FinalizeExchangeDate END),
                       GETDATE())) % 100 AS varchar(2)), 2) AS YearPart
            FROM dbo.InvoiceDetails
            WHERE ExchangeNumber IS NOT NULL
              AND LTRIM(RTRIM(ExchangeNumber)) <> ''
              AND LTRIM(RTRIM(ExchangeNumber)) NOT LIKE '%/%'
              AND TRY_CAST(LTRIM(RTRIM(ExchangeNumber)) AS bigint) IS NOT NULL
            GROUP BY LTRIM(RTRIM(ExchangeNumber))
        )
        UPDATE d
        SET ExchangeNumber = i.ExchangeNumber + '/' +
            CASE WHEN LTRIM(RTRIM(ISNULL(d.Area, N''))) = N'المعدية' THEN 'ax' ELSE 'ca' END + '/' +
            i.YearPart
        FROM dbo.InvoiceDetails d
        JOIN ExchangeInfo i ON i.ExchangeNumber = LTRIM(RTRIM(d.ExchangeNumber))
        WHERE d.ExchangeNumber IS NOT NULL
          AND LTRIM(RTRIM(d.ExchangeNumber)) NOT LIKE '%/%';

        EXEC sys.sp_addextendedproperty @name = N'ExchangeNumberNamingConvention', @value = N'1',
            @level0type = N'SCHEMA', @level0name = N'dbo',
            @level1type = N'TABLE', @level1name = N'InvoiceDetails';

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH
END";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------
        // ISO number format: "<number>/<ca|ax>/<yy>"  e.g. 1/ca/26, 1/ax/26
        //   ca = الرئيسي (Cairo)   ax = المعدية   yy = current 2-digit year
        // The sequence restarts at 1 for every location and year. Older ISO
        // numbers stored as plain numbers remain valid and unchanged.
        // ------------------------------------------------------------------
        private static string IsoLocationCode(string area)
        {
            return NormalizeArea(area) == "المعدية" ? "ax" : "ca";
        }

        // Location embedded in an ISO number ("12/ax/26" -> المعدية), or null
        // for legacy plain numbers.
        private static string IsoAreaFromNumber(string isoNumber)
        {
            string trimmed = (isoNumber ?? string.Empty).Trim();
            int firstSlash = trimmed.IndexOf('/');
            if (firstSlash < 0)
            {
                return null;
            }
            int secondSlash = trimmed.IndexOf('/', firstSlash + 1);
            if (secondSlash < 0)
            {
                return null;
            }
            string code = trimmed.Substring(firstSlash + 1, secondSlash - firstSlash - 1).Trim().ToLowerInvariant();
            if (code == "ax")
            {
                return "المعدية";
            }
            if (code == "ca")
            {
                return "الرئيسي";
            }
            return null;
        }

        private static string IsoYearSuffix()
        {
            return DateTime.Now.ToString("yy");
        }

        // Shared by ISO and exchange numbers: "<number>/<ca|ax>/<yy>".
        private static string BuildNumberWithLocation(long number, string area)
        {
            return number + "/" + IsoLocationCode(area) + "/" + IsoYearSuffix();
        }

        // Accepts both the legacy plain number and the new format:
        // "12", "12/ca/26", " 12 / AX / 2026 " -> 12
        private static bool TryParseIsoBaseNumber(string isoNumber, out long number)
        {
            number = 0;
            if (string.IsNullOrWhiteSpace(isoNumber))
            {
                return false;
            }
            string firstSegment = isoNumber.Trim().Split('/')[0].Trim();
            return long.TryParse(firstSegment, out number);
        }

        // A plain number typed by the user gets the current location/year
        // suffix; an already-formatted ISO is kept exactly as entered (it may
        // be an older ISO reused for another invoice).
        private static string NormalizeIsoNumberInput(string isoNumber, string area)
        {
            string trimmed = (isoNumber ?? string.Empty).Trim();
            if (trimmed.Length == 0 || trimmed.Contains('/'))
            {
                return trimmed;
            }
            if (!long.TryParse(trimmed, out long number))
            {
                return trimmed;
            }
            return BuildNumberWithLocation(number, area);
        }

        private static string ComputeNextIsoNumber(SqlConnection connection, string area)
        {
            const string query = @"
SELECT MAX(TRY_CAST(LEFT(LTRIM(RTRIM(IsoNumber)), CHARINDEX('/', LTRIM(RTRIM(IsoNumber)) + '/') - 1) AS bigint))
FROM InvoiceDetails
WHERE IsoNumber IS NOT NULL
  AND LTRIM(RTRIM(IsoNumber)) LIKE '%/' + @Suffix + '/' + @Year";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@Suffix", IsoLocationCode(area));
                command.Parameters.AddWithValue("@Year", IsoYearSuffix());
                object result = command.ExecuteScalar();
                if (result != DBNull.Value && result != null)
                {
                    return BuildNumberWithLocation(Convert.ToInt64(result) + 1, area);
                }
            }
            return BuildNumberWithLocation(1, area);
        }

        // ISO numbers used to be stored as bigint. The first time this runs it
        // widens the column and renames every legacy plain ISO number to the
        // new "<number>/<ca|ax>/<yy>" convention in a single transaction.
        // The year comes from each invoice's own ISO date (the year the ISO
        // was created; fallbacks: invoice date, receipt date, current year),
        // and the location from the invoice area. A base number that was
        // reused in different years therefore splits into its real years.
        private static void EnsureIsoNumberFormat(SqlConnection connection)
        {
            const string query = @"
IF EXISTS (
    SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS
    WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'InvoiceDetails'
      AND COLUMN_NAME = 'IsoNumber'
      AND DATA_TYPE NOT IN ('nvarchar','varchar','nchar','char'))
BEGIN
    BEGIN TRANSACTION;
    BEGIN TRY
        ALTER TABLE dbo.InvoiceDetails ALTER COLUMN IsoNumber nvarchar(50) NULL;

        UPDATE d
        SET IsoNumber = LTRIM(RTRIM(CONVERT(nvarchar(50), d.IsoNumber))) + '/' +
                        CASE WHEN LTRIM(RTRIM(ISNULL(d.Area, N''))) = N'المعدية' THEN 'ax' ELSE 'ca' END + '/' +
                        RIGHT('0' + CAST(YEAR(COALESCE(
                            CASE WHEN d.IsoDate >= '2000-01-01' THEN d.IsoDate END,
                            CASE WHEN d.InvoiceDate >= '2000-01-01' THEN d.InvoiceDate END,
                            CASE WHEN d.InvoiceReceiptDate >= '2000-01-01' THEN d.InvoiceReceiptDate END,
                            GETDATE())) % 100 AS varchar(2)), 2)
        FROM dbo.InvoiceDetails d
        WHERE d.IsoNumber IS NOT NULL
          AND LTRIM(RTRIM(d.IsoNumber)) NOT LIKE '%/%'
          AND TRY_CAST(LTRIM(RTRIM(d.IsoNumber)) AS bigint) IS NOT NULL;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH
END";
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        // Numeric ISO ordering for reports: newest year first, then the
        // numeric part (legacy plain numbers sort as year 00).
        private const string IsoReportOrderBy = @"ORDER BY
    CASE WHEN IsoNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(IsoNumber)), 2) ELSE '00' END DESC,
    TRY_CAST(LEFT(LTRIM(RTRIM(IsoNumber)), CHARINDEX('/', LTRIM(RTRIM(IsoNumber)) + '/') - 1) AS bigint) DESC";

        // Shared report parameters appended to each report's WHERE clause:
        // location = invoice entry location, year = ISO date year. Empty
        // values disable the corresponding filter. Values are strictly
        // validated (location is one of two known strings, year is an int),
        // so they can be embedded safely in the query text.
        private static string ReportFilterSqlFor(string location, string year)
        {
            var conditions = new List<string>();
            string normalizedLocation = NormalizeArea(location);
            if (normalizedLocation == "الرئيسي" || normalizedLocation == "المعدية")
            {
                conditions.Add("LTRIM(RTRIM(Area)) = N'" + normalizedLocation + "'");
            }
            if (int.TryParse((year ?? string.Empty).Trim(), out int parsedYear))
            {
                // Accept both "26" (ISO convention) and "2026".
                int fullYear = parsedYear < 100 ? 2000 + parsedYear : parsedYear;
                if (fullYear >= 2000 && fullYear <= 2100)
                {
                    conditions.Add("YEAR(IsoDate) = " + fullYear);
                }
            }
            return conditions.Count == 0 ? string.Empty : " AND " + string.Join(" AND ", conditions);
        }

        private static List<string> GetReportYears(SqlConnection connection)
        {
            var years = new List<string>();
            using (SqlCommand command = new SqlCommand(
                @"SELECT DISTINCT RIGHT('0' + CAST(YEAR(IsoDate) % 100 AS varchar(2)), 2) AS YearPart
                  FROM InvoiceDetails
                  WHERE IsoDate IS NOT NULL
                  ORDER BY YearPart DESC", connection))
            using (SqlDataReader reader = command.ExecuteReader())
            {
                while (reader.Read())
                {
                    years.Add(reader["YearPart"].ToString());
                }
            }
            return years;
        }

        // Report pages share the same Location/Year parameter block.
        public override void OnActionExecuting(Microsoft.AspNetCore.Mvc.Filters.ActionExecutingContext context)
        {
            base.OnActionExecuting(context);
            var descriptor = context.ActionDescriptor as Microsoft.AspNetCore.Mvc.Controllers.ControllerActionDescriptor;
            if (descriptor == null || descriptor.ActionName.IndexOf("Report", StringComparison.OrdinalIgnoreCase) < 0)
            {
                return;
            }
            string permittedArea = CheckPermittedArea();
            ViewBag.AreaLocked = RestrictedLocation(permittedArea) != null;
            ViewBag.DefaultArea = RestrictedLocation(permittedArea) ?? "الرئيسي";
            ViewBag.AreaOptions = RestrictedLocation(permittedArea) != null
                ? new List<string> { RestrictedLocation(permittedArea) }
                : new List<string> { "الرئيسي", "المعدية" };
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                ViewBag.ReportYears = GetReportYears(connection);
            }
        }

        public IActionResult AddVendor()
        {            
            var vendors = new List<Vendor>();
            using (SqlConnection con = new SqlConnection(_connectionString))
            {
                con.Open();
                using (SqlCommand cmd = new SqlCommand("SELECT Id, VendorName FROM Vendors ORDER BY Id DESC", con))
                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        vendors.Add(new Vendor
                        {
                            Id = reader.GetInt32(0),
                            VendorName = reader.GetString(1)
                        });
                    }
                }
            }

            ViewBag.IsSuperAdmin = IsSuperAdmin();
            return View(vendors);
        }
        public class Vendor
    {
        public int Id { get; set; }
        public string VendorName { get; set; }
}
        [HttpGet]
        public IActionResult ExecuteAddVendor(string vendor_name)
        {
            if (!CheckPermission().Contains("Change"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لاضافة مورد جديدة";
                return View("Failed");
            }
            int newId;
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open(); // Open the connection here

                // Insert into InvoiceDetails
                string insertQueryIntoInvoiceDetails =
                    @"INSERT INTO Vendors (VendorName)
                    OUTPUT INSERTED.Id -- Adjust 'Id' to your actual primary key column
                    VALUES (@VendorName);";
                //SELECT SCOPE_IDENTITY()
                using (SqlCommand command = new SqlCommand(insertQueryIntoInvoiceDetails, connection))
                {
                    command.Parameters.AddWithValue("@VendorName", vendor_name);


                    try
                    {
                        newId = (int)command.ExecuteScalar(); // This will return the new Id.
                    }
                    catch (Exception ex)
                    {
                        ViewBag.ErrorMessage = "تعذر إضافة المورد: " + DescribeError(ex);
                        return View("Failed");
                    }
                }
            }

            return View("AddVendorDoneNotificationView");
        }
        [HttpPost]
        public JsonResult UpdateVendor(int id, string vendorName)
        {            
            try
            {
                if (!CheckPermission().Contains("Change"))
                {
                    return Json(new { success = false, message = "ليس لديك صلاحية لتغيير اسم المورد" });
                }
                if (id <= 0 || string.IsNullOrWhiteSpace(vendorName))
                {
                    return Json(new { success = false, message = "بيانات غير صالحة" });
                }

                string connectionString = _configuration.GetConnectionString("DefaultConnection");

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    // First, get the current vendor name before update
                    string getCurrentNameQuery = "SELECT VendorName FROM Vendors WHERE Id = @Id";
                    string currentVendorName = "";

                    using (SqlCommand getCommand = new SqlCommand(getCurrentNameQuery, connection))
                    {
                        getCommand.Parameters.AddWithValue("@Id", id);
                        var result = getCommand.ExecuteScalar();
                        currentVendorName = result?.ToString() ?? "";
                    }

                    if (string.IsNullOrEmpty(currentVendorName))
                    {
                        return Json(new { success = false, message = "لم يتم العثور على المورد" });
                    }

                    // Update vendor name in Vendors table
                    string updateVendorQuery = "UPDATE Vendors SET VendorName = @VendorName WHERE Id = @Id";
                    int vendorRowsAffected = 0;

                    using (SqlCommand updateVendorCommand = new SqlCommand(updateVendorQuery, connection))
                    {
                        updateVendorCommand.Parameters.AddWithValue("@VendorName", vendorName.Trim());
                        updateVendorCommand.Parameters.AddWithValue("@Id", id);

                        vendorRowsAffected = updateVendorCommand.ExecuteNonQuery();
                    }

                    if (vendorRowsAffected == 0)
                    {
                        return Json(new { success = false, message = "لم يتم العثور على المورد" });
                    }

                    // Update vendor name in InvoiceDetails table
                    string updateInvoiceDetailsQuery = "UPDATE InvoiceDetails SET VendorName = @NewVendorName WHERE VendorName = @CurrentVendorName";
                    int invoiceRowsAffected = 0;

                    using (SqlCommand updateInvoiceCommand = new SqlCommand(updateInvoiceDetailsQuery, connection))
                    {
                        updateInvoiceCommand.Parameters.AddWithValue("@NewVendorName", vendorName.Trim());
                        updateInvoiceCommand.Parameters.AddWithValue("@CurrentVendorName", currentVendorName);

                        invoiceRowsAffected = updateInvoiceCommand.ExecuteNonQuery();
                    }

                    return Json(new
                    {
                        success = true,
                        message = $"تم تحديث اسم المورد بنجاح. تم تحديث {invoiceRowsAffected} فاتورة مرتبطة."
                    });
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error updating vendor with ID {VendorId}", id);
                return Json(new { success = false, message = "حدث خطأ أثناء التحديث: " + ex.Message });
            }
        }
        [HttpPost]
        public JsonResult DeleteVendor(int id)
        {            
            try
            {
                if (!CheckPermission().Contains("Change"))
                {
                    return Json(new { success = false, message = "ليس لديك صلاحية لاضافة مورد جديدة" });
                }
                if (id <= 0)
                {
                    return Json(new { success = false, message = "معرف المورد غير صالح" });
                }

                string connectionString = _configuration.GetConnectionString("DefaultConnection");

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    // First, check if vendor has any related invoices
                    string checkQuery = "SELECT COUNT(*) FROM InvoiceDetails WHERE VendorName IN (SELECT VendorName FROM Vendors WHERE Id = @Id)";
                    using (SqlCommand checkCommand = new SqlCommand(checkQuery, connection))
                    {
                        checkCommand.Parameters.AddWithValue("@Id", id);
                        int invoiceCount = (int)checkCommand.ExecuteScalar();

                        if (invoiceCount > 0)
                        {
                            return Json(new { success = false, message = "لا يمكن حذف المورد لأنه مرتبط بفواتير حالية" });
                        }
                    }

                    // Delete the vendor
                    string deleteQuery = "DELETE FROM Vendors WHERE Id = @Id";
                    using (SqlCommand command = new SqlCommand(deleteQuery, connection))
                    {
                        command.Parameters.AddWithValue("@Id", id);

                        int rowsAffected = command.ExecuteNonQuery();

                        if (rowsAffected > 0)
                        {
                            return Json(new { success = true, message = "تم حذف المورد بنجاح" });
                        }
                        else
                        {
                            return Json(new { success = false, message = "لم يتم العثور على المورد" });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error deleting vendor with ID {VendorId}", id);
                return Json(new { success = false, message = "حدث خطأ أثناء الحذف: " + ex.Message });
            }
        }
        // Reassigns every invoice of one vendor to another vendor.
        // Restricted to the super admin role.
        [HttpPost]
        public JsonResult MoveVendorInvoices(int id, int targetVendorId)
        {
            try
            {
                if (!IsSuperAdmin())
                {
                    return Json(new { success = false, message = "ليس لديك صلاحية لنقل فواتير الموردين" });
                }
                if (id <= 0 || targetVendorId <= 0 || id == targetVendorId)
                {
                    return Json(new { success = false, message = "يرجى اختيار مورد مصدر ومورد هدف مختلفين" });
                }

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    string sourceName = null;
                    string targetName = null;
                    using (SqlCommand command = new SqlCommand("SELECT Id, VendorName FROM Vendors WHERE Id = @SourceId OR Id = @TargetId", connection))
                    {
                        command.Parameters.AddWithValue("@SourceId", id);
                        command.Parameters.AddWithValue("@TargetId", targetVendorId);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                if (reader.GetInt32(0) == id)
                                {
                                    sourceName = reader.GetString(1);
                                }
                                else
                                {
                                    targetName = reader.GetString(1);
                                }
                            }
                        }
                    }
                    if (string.IsNullOrWhiteSpace(sourceName) || string.IsNullOrWhiteSpace(targetName))
                    {
                        return Json(new { success = false, message = "لم يتم العثور على المورد المحدد" });
                    }

                    int movedInvoices;
                    using (SqlCommand command = new SqlCommand(
                        "UPDATE InvoiceDetails SET VendorName = @TargetName WHERE LTRIM(RTRIM(VendorName)) = @SourceName", connection))
                    {
                        command.Parameters.AddWithValue("@TargetName", targetName.Trim());
                        command.Parameters.AddWithValue("@SourceName", sourceName.Trim());
                        movedInvoices = command.ExecuteNonQuery();
                    }

                    return Json(new
                    {
                        success = true,
                        movedInvoices = movedInvoices,
                        message = $"تم نقل {movedInvoices} فاتورة من المورد \"{sourceName.Trim()}\" إلى المورد \"{targetName.Trim()}\"."
                    });
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error moving invoices from vendor {VendorId} to {TargetVendorId}", id, targetVendorId);
                return Json(new { success = false, message = "تعذر نقل الفواتير: " + DescribeError(ex) });
            }
        }

        public IActionResult Create()
        {
            ViewBag.ViewName = "Create";
            ViewBag.CanEditInvoice = IsAdmin();
            if (!CheckPermission().Contains("Create"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لاضافة فاتورة جديدة";
                return View("Failed");
            }
            string permittedArea = CheckPermittedArea();
            string restrictedLocation = RestrictedLocation(permittedArea);
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(permittedArea);
            ViewBag.AreaOptions = restrictedLocation != null
                ? new List<string> { restrictedLocation }
                : new List<string> { "الرئيسي", "المعدية" };
            // The location (and therefore the ISO number) follows the user's
            // area: restricted users work on their own location, everyone
            // else starts on الرئيسي and may switch.
            string area = restrictedLocation ?? "الرئيسي";
            ViewBag.DefaultArea = area;
            ViewBag.AreaLocked = restrictedLocation != null;
            DateTime currentDateOnly = DateTime.Now.Date;
            ViewBag.IsoDate = currentDateOnly.ToString("yyyy-MM-dd");
            
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                EnsureIsoNumberFormat(connection);
                ViewBag.NextIsoNumber = ComputeNextIsoNumber(connection, area);
            }

            return View();
        }

        // Used by the Create form: when the location changes, the suggested
        // ISO number must switch to that location's sequence.
        [HttpGet]
        public JsonResult GetNextIsoNumber(string area)
        {
            string normalized = NormalizeArea(area);
            if (normalized != "الرئيسي" && normalized != "المعدية")
            {
                normalized = RestrictedLocation(CheckPermittedArea()) ?? "الرئيسي";
            }
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                EnsureIsoNumberFormat(connection);
                return Json(ComputeNextIsoNumber(connection, normalized));
            }
        }
        public IActionResult CreateOnSameIso(string isoNumber)
        {
            ViewBag.ViewName = "CreateOnSameIso";
            ViewBag.CanEditInvoice = IsAdmin();
            DateTime currentDateOnly = DateTime.Now.Date;
            ViewBag.IsoDate = currentDateOnly.ToString("yyyy-MM-dd");

            string defaultArea = RestrictedLocation(CheckPermittedArea()) ?? "الرئيسي";
            string iso = (isoNumber ?? string.Empty).Trim();
            string vendorName = null;
            string isoArea = null;

            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                EnsureIsoNumberFormat(connection);

                // Prefer the ISO that was just created (passed by the success page).
                if (iso.Length > 0)
                {
                    const string getIsoByNumber = @"
SELECT TOP 1 VendorName, Area
FROM InvoiceDetails
WHERE LTRIM(RTRIM(IsoNumber)) = @IsoNumber
ORDER BY InvoiceReceiptDate DESC";
                    using (SqlCommand command = new SqlCommand(getIsoByNumber, connection))
                    {
                        command.Parameters.AddWithValue("@IsoNumber", iso);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                vendorName = reader["VendorName"] is DBNull ? null : reader["VendorName"]?.ToString();
                                isoArea = reader["Area"] is DBNull ? null : reader["Area"]?.ToString();
                            }
                            else
                            {
                                iso = string.Empty;
                            }
                        }
                    }
                }

                if (iso.Length == 0)
                {
                    const string getIso = @"
SELECT TOP 1 IsoNumber, VendorName, Area
FROM InvoiceDetails
WHERE IsoNumber IS NOT NULL AND LTRIM(RTRIM(IsoNumber)) <> ''
ORDER BY
    CASE WHEN IsoNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(IsoNumber)), 2) ELSE '00' END DESC,
    TRY_CAST(LEFT(LTRIM(RTRIM(IsoNumber)), CHARINDEX('/', LTRIM(RTRIM(IsoNumber)) + '/') - 1) AS bigint) DESC,
    IsoNumber DESC";

                    using (SqlCommand command = new SqlCommand(getIso, connection))
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            iso = reader["IsoNumber"]?.ToString();
                            vendorName = reader["VendorName"] is DBNull ? null : reader["VendorName"]?.ToString();
                            isoArea = reader["Area"] is DBNull ? null : reader["Area"]?.ToString();
                        }
                    }
                }
                if (iso.Length == 0)
                {
                    iso = BuildNumberWithLocation(1, defaultArea);
                }

                // The reused ISO fixes the location (the suffix encodes it).
                string area = NormalizeArea(isoArea);
                if (area != "الرئيسي" && area != "المعدية")
                {
                    area = IsoAreaFromNumber(iso) ?? defaultArea;
                }
                ViewBag.NextIsoNumber = iso;
                ViewBag.VendorName = vendorName;
                ViewBag.DefaultArea = area;
                ViewBag.AreaOptions = new List<string> { area };
                ViewBag.AreaLocked = true;
            }

            return View("Create");
        }

        [HttpGet]
        public IActionResult ExecuteCreate(string userName, string isoNumber, string isoDate, string invoiceNumber, 
            string poNumber, string invoiceValue1, string invoiceValue2, string invoiceValue3, string currency1, string currency2,
            string invoiceDate, string invoiceReceiptDate, string requester,
            string vendorName, string sendToRequesterDate, string sendToVendorDate, string area, string createType)
        {            
            string permittedArea = CheckPermittedArea();
            string restrictedLocation = RestrictedLocation(permittedArea);
            if (restrictedLocation != null)
            {
                area = restrictedLocation;
            }
            string selectedArea = NormalizeArea(area);
            if (selectedArea != "الرئيسي" && selectedArea != "المعدية")
            {
                selectedArea = restrictedLocation ?? "الرئيسي";
            }
            area = selectedArea;
            if (string.IsNullOrWhiteSpace(userName))
            {
                userName = User.Identity?.Name;
            }
            // Validate required fields up front so the user gets a clear
            // reason instead of a low-level database error.
            string validationError = null;
            if (string.IsNullOrWhiteSpace(userName))
                validationError = "يرجى إدخال اسم المستخدم";
            else if (string.IsNullOrWhiteSpace(isoDate) || !DateTime.TryParse(isoDate, out _))
                validationError = "يرجى إدخال تاريخ الايزو بصيغة صحيحة";
            else if (string.IsNullOrWhiteSpace(invoiceNumber))
                validationError = "يرجى إدخال رقم الفاتورة";
            else if (string.IsNullOrWhiteSpace(vendorName))
                validationError = "يرجى اختيار المورد";
            else if (string.IsNullOrWhiteSpace(invoiceValue1) || !decimal.TryParse(invoiceValue1, out _))
                validationError = "يرجى إدخال مبلغ الفاتورة ١ بصيغة صحيحة";
            else if (string.IsNullOrWhiteSpace(currency1))
                validationError = "يرجى اختيار العملة ١";
            else if (string.IsNullOrWhiteSpace(invoiceDate) || !DateTime.TryParse(invoiceDate, out _))
                validationError = "يرجى إدخال تاريخ الفاتورة بصيغة صحيحة";
            else if (string.IsNullOrWhiteSpace(invoiceReceiptDate) || !DateTime.TryParse(invoiceReceiptDate, out _))
                validationError = "يرجى إدخال تاريخ استلام الفاتورة بصيغة صحيحة";
            if (validationError != null)
            {
                ViewBag.ErrorMessage = validationError;
                return View("Failed");
            }
            IsoDetails isoDetails = new IsoDetails();
            //DateTime isoDate = DateTime.Today;
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open(); // Open the connection here
                EnsureIsoNumberFormat(connection);

                //// Check if the ID already exists
                //string getId = @"SELECT IsoNumber FROM InvoiceDetails WHERE IsoNumber = @Id";
                //using (SqlCommand command = new SqlCommand(getId, connection))
                //{
                //    command.Parameters.AddWithValue("@Id", isoNumber);

                //    using (SqlDataReader reader = command.ExecuteReader())
                //    {
                //        if (reader.HasRows)
                //        {
                //            ViewBag.ErrorMessage = "!رقم المتابعة المدخل مكرر";
                //            return View("Failed");
                //        }
                //    }
                //}
                if (createType == "Create")
                {
                    isoNumber = ComputeNextIsoNumber(connection, selectedArea);
                }
                isoNumber = NormalizeIsoNumberInput(isoNumber, selectedArea);

                // A reused ISO already embeds its location; the invoice must
                // be saved under that same location.
                string isoArea = IsoAreaFromNumber(isoNumber);
                if (isoArea != null)
                {
                    if (restrictedLocation != null && isoArea != restrictedLocation)
                    {
                        ViewBag.ErrorMessage = "ليس لديك صلاحية لادخال البيانات على هذه المنطقة";
                        return View("Failed");
                    }
                    area = isoArea;
                    selectedArea = isoArea;
                }
                ViewBag.NextIsoNumber = isoNumber;

                if (!TryParseIsoBaseNumber(isoNumber, out long parsedIsoNumber))
                {
                    ViewBag.ErrorMessage = "يرجى التأكد من ادخال رقم الايزو بطريقة صحيحة";
                    return View("Failed");
                }

                // Block re-creating the same invoice under the same ISO.
                string duplicateCheckQuery = @"SELECT COUNT(*) FROM InvoiceDetails WHERE IsoNumber = @IsoNumber AND LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";
                using (SqlCommand duplicateCommand = new SqlCommand(duplicateCheckQuery, connection))
                {
                    duplicateCommand.Parameters.AddWithValue("@IsoNumber", isoNumber);
                    duplicateCommand.Parameters.AddWithValue("@InvoiceNumber", (invoiceNumber ?? string.Empty).Trim());
                    int existingCount = Convert.ToInt32(duplicateCommand.ExecuteScalar());
                    if (existingCount > 0)
                    {
                        ViewBag.ErrorMessage = "رقم الفاتورة موجود مسبقاً لهذا الايزو";
                        return View("Failed");
                    }
                }
                
                // Insert into InvoiceDetails
                string insertQueryIntoInvoiceDetails = @"INSERT INTO InvoiceDetails (IsoNumber, IsoDate, InvoiceNumber, 
                    PONumber, InvoiceValue1, InvoiceValue2, Currency1, Currency2, InvoiceDate,
                    InvoiceReceiptDate, Requester, VendorName, UserName, SendToRequesterDate, SendToVendorDate, Area, InvoiceEntree)
                    VALUES (@IsoNumber, @IsoDate, @InvoiceNumber, @PONumber, @InvoiceValue1, @InvoiceValue2, @Currency1, 
                    @Currency2, @InvoiceDate, @InvoiceReceiptDate, @Requester, 
                    @VendorName, @UserName, @SendToRequesterDate, @SendToVendorDate, @Area, @InvoiceEntree);";
                //SELECT SCOPE_IDENTITY()
                using (SqlCommand command = new SqlCommand(insertQueryIntoInvoiceDetails, connection))
                {
                    command.Parameters.AddWithValue("@UserName", userName);
                    command.Parameters.AddWithValue("@IsoNumber", isoNumber);
                    command.Parameters.AddWithValue("@IsoDate", isoDate);
                    command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);
                    command.Parameters.AddWithValue("@PONumber", poNumber ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@InvoiceValue1", Convert.ToDecimal(invoiceValue1));
                    command.Parameters.AddWithValue("@InvoiceValue2",
                        string.IsNullOrWhiteSpace(invoiceValue2) || invoiceValue2 == "null"
                            ? (object)DBNull.Value
                            : Convert.ToDecimal(invoiceValue2));

                    command.Parameters.AddWithValue("@Currency1", currency1);
                    command.Parameters.AddWithValue("@Currency2", currency2 ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@InvoiceDate", invoiceDate);
                    command.Parameters.AddWithValue("@InvoiceReceiptDate", invoiceReceiptDate);
                    command.Parameters.AddWithValue("@Requester", requester ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@VendorName", vendorName);
                    command.Parameters.AddWithValue("@SendToRequesterDate", sendToRequesterDate ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@SendToVendorDate", sendToVendorDate ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@Area", area ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@InvoiceEntree", userName ?? (object)DBNull.Value);

                    try
                    {

                        command.ExecuteNonQuery();
                        //isoNumber = command.ExecuteScalar().ToString();
                        //object result = command.ExecuteScalar();
                        //if (result != null)
                        //{
                        //    isoNumber = result.ToString();
                        //    isoDetails.ID = isoNumber;
                        //}

                    }
                    catch (Exception ex)
                    {
                        ViewBag.ErrorMessage = "تعذر إضافة الفاتورة: " + DescribeError(ex);
                        return View("Failed");
                    }
                }
                //string getIso = @"SELECT IsoNumber FROM InvoiceDetails WHERE Id = @Id";
                //using (SqlCommand command = new SqlCommand(getId, connection))
                //{
                //    command.Parameters.AddWithValue("@Id", id);

                //    using (SqlDataReader reader = command.ExecuteReader())
                //    {
                //        isoDetails.ID = reader["IsoNumber"]?.ToString();
                //        if (reader.HasRows)
                //        {
                //            ViewBag.ErrorMessage = "يرجي التأكد من ادخال كل البيانات بطريقة صحيحة";
                //            return View("Failed");
                //        }
                //    }
                //}
                
                
        //        // Insert into History
        //        string insertQueryIntoHistory = @"
        //    INSERT INTO History (Id, InvoiceStatus, Dat)
        //    VALUES (@InvoiceNumber, @InvoiceStatus, @ReceiptDate)
        //";

        //        using (SqlCommand command = new SqlCommand(insertQueryIntoHistory, connection))
        //        {
        //            command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);
        //            command.Parameters.AddWithValue("@InvoiceStatus", invoiceStatus);
        //            command.Parameters.AddWithValue("@ReceiptDate", invoiceReceiptDate);

        //            try
        //            {
        //                command.ExecuteNonQuery();
        //            }
        //            catch (Exception ex)
        //            {
        //                ViewBag.ErrorMessage = "يرجي التأكد من ادخال كل البيانات بطريقة صحيحة";
        //                //ViewBag.ErrorMessage = ex.Message;
        //                return View("Failed");
        //            }
        //        }                
            }

            // Redirect to another action after the insert
            return View("DoneCreate", isoDetails);
        }
        [HttpGet]
        public IActionResult ExecuteEdit(string userName, string isoNumber, string isoDate, string invoiceNumber,
            string poNumber, string invoiceValue1, string invoiceValue2, string currency1, string currency2,
            string invoiceDate, string invoiceReceiptDate, string requester,
            string vendorName, string sendToRequesterDate, string sendToVendorDate, string area)
        {
            string currentArea = area;
            using (SqlConnection permissionConnection = new SqlConnection(_connectionString))
            {
                permissionConnection.Open();
                EnsureIsoNumberFormat(permissionConnection);
                string currentAreaQuery = "SELECT Area FROM InvoiceDetails WHERE LTRIM(RTRIM(IsoNumber)) = @IsoNumber AND LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";
                using (SqlCommand currentAreaCommand = new SqlCommand(currentAreaQuery, permissionConnection))
                {
                    currentAreaCommand.Parameters.AddWithValue("@IsoNumber", isoNumber ?? (object)DBNull.Value);
                    currentAreaCommand.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber ?? (object)DBNull.Value);
                    using (SqlDataReader reader = currentAreaCommand.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            currentArea = reader["Area"] is DBNull ? null : reader["Area"]?.ToString();
                        }
                    }
                }
            }

            if (!IsAdmin() || !CanEditArea(currentArea) || !CanEditArea(area))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لتعديل فاتورة على هذه المنطقة";
                return View("Failed");
            }
            IsoDetails isoDetails = new IsoDetails();
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                string insertQueryIntoInvoiceDetails = @"Update InvoiceDetails set PONumber=@PONumber, InvoiceValue1=@InvoiceValue1, InvoiceValue2=@InvoiceValue2, 
                Currency1=@Currency1, Currency2=@Currency2, InvoiceDate=@InvoiceDate, InvoiceReceiptDate=@InvoiceReceiptDate, Requester=@Requester,
                VendorName=@VendorName, SendToRequesterDate = @SendToRequesterDate, SendToVendorDate = @SendToVendorDate, Area = @Area , InvoiceEntree = @InvoiceEntree where LTRIM(RTRIM(IsoNumber))=@IsoNumber and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber;";
                using (SqlCommand command = new SqlCommand(insertQueryIntoInvoiceDetails, connection))
                {
                    command.Parameters.AddWithValue("@UserName", userName);
                    command.Parameters.AddWithValue("@IsoNumber", isoNumber);
                    command.Parameters.AddWithValue("@IsoDate", isoDate);
                    command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);
                    command.Parameters.AddWithValue("@PONumber", poNumber ?? "");
                    command.Parameters.AddWithValue("@InvoiceValue1", Convert.ToDecimal(invoiceValue1));
                    command.Parameters.AddWithValue("@InvoiceValue2",
                        string.IsNullOrWhiteSpace(invoiceValue2) || invoiceValue2 == "null"
                            ? (object)DBNull.Value
                            : Convert.ToDecimal(invoiceValue2));

                    
                    command.Parameters.AddWithValue("@Currency1", currency1);
                    command.Parameters.AddWithValue("@Currency2", currency2 ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@InvoiceDate", invoiceDate);
                    command.Parameters.AddWithValue("@InvoiceReceiptDate", invoiceReceiptDate);
                    command.Parameters.AddWithValue("@Requester", requester ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@VendorName", vendorName);
                    command.Parameters.AddWithValue("@SendToRequesterDate", sendToRequesterDate);
                    command.Parameters.AddWithValue("@SendToVendorDate", sendToVendorDate ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@Area", area ?? (object)DBNull.Value);
                    command.Parameters.AddWithValue("@InvoiceEntree", userName ?? (object)DBNull.Value);

                    try
                    {

                        command.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        ViewBag.ErrorMessage = "تعذر تعديل الفاتورة: " + DescribeError(ex);
                        return View("Failed");
                    }
                }                               
            }
            return View("DoneEdit", isoDetails);
        }
        public IActionResult Exchange()
        {
            if (!CheckPermission().Contains("Create"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لاضافة طلب صرف";
                return View("Failed");
            }
            string permittedArea = CheckPermittedArea();
            string area = RestrictedLocation(permittedArea) ?? "الرئيسي";
            ViewBag.PermittedArea = permittedArea;
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(permittedArea);
            DateTime currentDateOnly = DateTime.Now.Date;
            ViewBag.IsoDate = currentDateOnly.ToString("yyyy-MM-dd");
            
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                EnsureCairoExchangeColumns(connection);
                EnsureExchangeNumberFormat(connection);
                ViewBag.NextExchangeNumber = GetNextExchangeNumber(connection, area);
            }
            return View();
        }        
        [HttpGet]
        public IActionResult ExecuteExchange(string vendorName, string invoiceNumbers, string exchangeNumber, string exchangeCase, string employeeName, 
             string invoiceValue, string currency, string backToRequester, string toRequesterDate,
             string cairoEmployeeName, string cairoReceiptDate)
        {
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureCairoExchangeColumns(connection);
                    EnsureExchangeNumberFormat(connection);
                    string exchangeUserArea = CheckPermittedArea();
                    bool isAlex = exchangeUserArea == "alex";
                    string restrictedLocation = RestrictedLocation(exchangeUserArea);
                    if (string.IsNullOrWhiteSpace(exchangeNumber))
                    {
                        // The exchange number follows the invoice's entry location.
                        string exchangeNumberArea = restrictedLocation ?? "الرئيسي";
                        string firstInvoice = (invoiceNumbers ?? string.Empty)
                            .Split(',')
                            .Select(n => n.Trim())
                            .FirstOrDefault(n => n.Length > 0);
                        if (!string.IsNullOrEmpty(firstInvoice))
                        {
                            using (SqlCommand areaCommand = new SqlCommand(
                                "SELECT TOP 1 Area FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName AND LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber", connection))
                            {
                                areaCommand.Parameters.AddWithValue("@VendorName", (vendorName ?? string.Empty).Trim());
                                areaCommand.Parameters.AddWithValue("@InvoiceNumber", firstInvoice);
                                string invoiceArea = NormalizeArea(areaCommand.ExecuteScalar()?.ToString());
                                if (invoiceArea == "الرئيسي" || invoiceArea == "المعدية")
                                {
                                    exchangeNumberArea = invoiceArea;
                                }
                            }
                        }
                        exchangeNumber = GetNextExchangeNumber(connection, exchangeNumberArea);
                    }
                    ViewBag.NextExchangeNumber = exchangeNumber;
                    var lst_InvoiceNumber = (invoiceNumbers ?? string.Empty)
                        .Split(',')
                        .Select(n => n.Trim())
                        .Where(n => !string.IsNullOrWhiteSpace(n))
                        .ToList();
                    if (lst_InvoiceNumber.Count == 0)
                    {
                        ViewBag.ErrorMessage = "يجب اختيار فاتورة واحدة على الأقل";
                        return View("Failed");
                    }
                    string trimmedVendorName = (vendorName ?? string.Empty).Trim();
                    #region InvoiceDetails                
                    foreach (var _invoiceNumber in lst_InvoiceNumber)
                    {
                        string getId = @"SELECT * FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                        // Check if the InvoiceDetails includes the invoice number 
                        using (SqlCommand command = new SqlCommand(getId, connection))
                        {
                            // Add parameters to the command
                            command.Parameters.AddWithValue("@VendorName", trimmedVendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber.Trim());
                            // Execute the command and retrieve data
                            using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                            {
                                DataTable dt = new DataTable();
                                adapter.Fill(dt);
                                // Check if the DataTable has data
                                if (!(dt.Rows.Count > 0))
                                {
                                    ViewBag.ErrorMessage = "يجب اضافة الفاتورة أولا";
                                    return View("Failed");
                                }
                                DataRow firstRow = dt.Rows[0];
                                string firstExchangeNo = firstRow["ExchangeNumber"]?.ToString();
                                if (!string.IsNullOrEmpty(firstExchangeNo) && !CheckPermission().Contains("Change"))
                                {
                                    ViewBag.ErrorMessage = "ليس لديك صلاحية لتعديل طلب صرف";
                                    return View("Failed");
                                    //foreach (DataRow row in dt.Rows)
                                    //{
                                    //    // Access row data - example:
                                    //    string invoiceNo = row["InvoiceNumber"]?.ToString();
                                    //    string vendor = row["VendorName"]?.ToString();
                                    //    // ... process other columns as needed

                                    //    // Or if you just need the first row:
                                    //    // DataRow firstRow = dt.Rows[0];
                                    //    // string firstInvoiceNo = firstRow["InvoiceNumber"]?.ToString();
                                    //}                                                                    
                                }
                                string invoiceArea = firstRow["Area"]?.ToString();
                                if (restrictedLocation != null && invoiceArea != restrictedLocation)
                                {
                                    ViewBag.ErrorMessage = "ليس لديك صلاحية لادخال البيانات على هذه المنطقة";
                                    return View("Failed");
                                }
                            }
                        }
                        // Create the update query with parameters to prevent SQL injection.
                        // Alexandria users also record the Cairo employee and receipt date.
                        string cairoColumns = isAlex
                            ? ", CairoEmployeeName = @CairoEmployeeName, CairoReceiptDate = @CairoReceiptDate"
                            : "";
                        string insertQuery = @"UPDATE InvoiceDetails SET EmployeeName = @EmployeeName , ExchangeNumber = @ExchangeNumber , 
                                     ExchangeCase = @ExchangeCase, InvoiceExchangeValue = @InvoiceExchangeValue, ExchangeCurrency = @ExchangeCurrency
                                    , BackToRequester = @BackToRequester, ToRequesterDate = @ToRequesterDate" + cairoColumns + @"
                                    WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                        // Execute the update query using a parameterized SqlCommand
                        using (SqlCommand command = new SqlCommand(insertQuery, connection))
                        {
                            // Add parameters to the command
                            command.Parameters.AddWithValue("@VendorName", trimmedVendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber.Trim());
                            command.Parameters.AddWithValue("@EmployeeName", DbValue(employeeName));
                            command.Parameters.AddWithValue("@ExchangeNumber", DbValue(exchangeNumber));
                            command.Parameters.AddWithValue("@ExchangeCase", DbValue(exchangeCase));
                            command.Parameters.AddWithValue("@InvoiceExchangeValue", DbValue(invoiceValue));
                            command.Parameters.AddWithValue("@ExchangeCurrency", DbValue(currency));
                            command.Parameters.AddWithValue("@BackToRequester", DbValue(backToRequester));
                            command.Parameters.AddWithValue("@ToRequesterDate", DbValue(toRequesterDate));
                            if (isAlex)
                            {
                                command.Parameters.AddWithValue("@CairoEmployeeName", DbValue(cairoEmployeeName));
                                command.Parameters.AddWithValue("@CairoReceiptDate", DbValue(cairoReceiptDate));
                            }

                            command.ExecuteNonQuery();
                        }
                    }
                    #endregion InvoiceDetails
                    return View("ExchangeDoneNotificationView");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("ExecuteExchange error: " + ex);
                ViewBag.ErrorMessage = "تعذر إضافة طلب الصرف: " + DescribeError(ex);
                return View("Failed");
            }
            
        }
        public IActionResult FinalizeExchange()
        {
            if (!CheckPermission().Contains("Create"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لانهاء طلب صرف";
                return View("Failed");
            }
            var permittedArea = CheckPermittedArea();
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(permittedArea);
            ViewBag.PermittedArea = permittedArea;
            return View();
        }

        // Entry point: choose how to find the exchange request to finalize.
        public IActionResult FinalizeExchangeChoice()
        {
            if (!CheckPermission().Contains("Create"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لانهاء طلب صرف";
                return View("Failed");
            }
            return View();
        }

        // Same finalize screen, but the request is found by its exchange number
        // (number + location + year).
        public IActionResult FinalizeExchangeByExchangeNumber()
        {
            if (!CheckPermission().Contains("Create"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لانهاء طلب صرف";
                return View("Failed");
            }
            var permittedArea = CheckPermittedArea();
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(permittedArea);
            ViewBag.PermittedArea = permittedArea;
            string restrictedLocation = RestrictedLocation(permittedArea);
            ViewBag.AreaLocked = restrictedLocation != null;
            ViewBag.DefaultArea = restrictedLocation ?? "الرئيسي";
            ViewBag.AreaOptions = restrictedLocation != null
                ? new List<string> { restrictedLocation }
                : new List<string> { "الرئيسي", "المعدية" };
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                ViewBag.ExchangeYears = GetExchangeYears(connection);
            }
            return View();
        }

        // Years present in exchange numbers (2-digit), newest first, always
        // including the current year.
        private static List<string> GetExchangeYears(SqlConnection connection)
        {
            var years = new List<string>();
            using (SqlCommand command = new SqlCommand(
                "SELECT DISTINCT RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) AS YearPart " +
                "FROM InvoiceDetails " +
                "WHERE ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' " +
                "ORDER BY YearPart DESC", connection))
            using (SqlDataReader reader = command.ExecuteReader())
            {
                while (reader.Read())
                {
                    years.Add(reader["YearPart"].ToString());
                }
            }
            string currentYear = IsoYearSuffix();
            if (!years.Contains(currentYear))
            {
                years.Insert(0, currentYear);
            }
            return years;
        }

        [HttpGet]
        public IActionResult ExecuteFinalizeExchange(string vendorName, string invoiceNumbers, string exchangeCase, string finalizeExchangeDate, string invoiceExchangeValue, string employeeName = "")
        {
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    var permittedArea = CheckPermittedArea();
                    if (permittedArea == "alex" && exchangeCase != "المراجعة")
                    {
                        ViewBag.ErrorMessage = "حالة الصرف المراجعة فقط متاحة لمستخدمي الاسكندرية";
                        return View("Failed");
                    }
                    if (permittedArea != "alex" && exchangeCase == "المراجعة")
                    {
                        ViewBag.ErrorMessage = "حالة الصرف المراجعة متاحة فقط لمستخدمي الاسكندرية";
                        return View("Failed");
                    }
                    var lst_InvoiceNumber = (invoiceNumbers ?? string.Empty)
                        .Split(',')
                        .Select(n => n.Trim())
                        .Where(n => !string.IsNullOrWhiteSpace(n))
                        .ToList();
                    if (lst_InvoiceNumber.Count == 0)
                    {
                        ViewBag.ErrorMessage = "يجب اختيار فاتورة واحدة على الأقل";
                        return View("Failed");
                    }
                    if (string.IsNullOrWhiteSpace(finalizeExchangeDate) || !DateTime.TryParse(finalizeExchangeDate, out _))
                    {
                        ViewBag.ErrorMessage = "يرجى إدخال تاريخ انهاء الصرف";
                        return View("Failed");
                    }
                    string trimmedVendorName = (vendorName ?? string.Empty).Trim();
                    #region InvoiceDetails                
                    foreach (var _invoiceNumber in lst_InvoiceNumber)
                    {
                        string getId = @"SELECT * FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                        // Check if the InvoiceDetails includes the invoice number 
                        using (SqlCommand command = new SqlCommand(getId, connection))
                        {
                            // Add parameters to the command
                            command.Parameters.AddWithValue("@VendorName", trimmedVendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber.Trim());

                            // Execute the command and retrieve data
                            using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                            {
                                DataTable dt = new DataTable();
                                adapter.Fill(dt);
                                // Check if the DataTable has data
                                if (!(dt.Rows.Count > 0))
                                {
                                    ViewBag.ErrorMessage = "يجب اضافة الفاتورة أولا";
                                    return View("Failed");
                                }
                                DataRow firstRow = dt.Rows[0];
                                string firstExchangeNo = firstRow["FinalizeExchangeCase"]?.ToString();
                                if (!string.IsNullOrEmpty(firstExchangeNo) && !CheckPermission().Contains("Change"))
                                {
                                    ViewBag.ErrorMessage = "ليس لديك صلاحية لتعديل طلب صرف";
                                    return View("Failed");
                                }
                                string invoiceArea = firstRow["Area"]?.ToString();
                                string restrictedFinalizeLocation = RestrictedLocation(permittedArea);
                                if (restrictedFinalizeLocation != null && invoiceArea != restrictedFinalizeLocation)
                                {
                                    ViewBag.ErrorMessage = "ليس لديك صلاحية لادخال البيانات على هذه المنطقة";
                                    return View("Failed");
                                }
                            }
                        }
                        // Create the update query with parameters to prevent SQL injection.
                        // The employee name entered on the screen is saved when provided.
                        string trimmedEmployeeName = (employeeName ?? string.Empty).Trim();
                        string employeeColumn = string.IsNullOrWhiteSpace(trimmedEmployeeName)
                            ? string.Empty
                            : ", EmployeeName = @EmployeeName";
                        string insertQuery = @"UPDATE InvoiceDetails SET FinalizeExchangeCase = @ExchangeCase, FinalizeExchangeDate = @FinalizeExchangeDate, InvoiceExchangeValue = @InvoiceExchangeValue" + employeeColumn + @" WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                        // Execute the update query using a parameterized SqlCommand
                        using (SqlCommand command = new SqlCommand(insertQuery, connection))
                        {
                            // Add parameters to the command
                            command.Parameters.AddWithValue("@VendorName", trimmedVendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber.Trim());
                            command.Parameters.AddWithValue("@ExchangeCase", DbValue(exchangeCase));
                            command.Parameters.AddWithValue("@FinalizeExchangeDate", DbValue(finalizeExchangeDate));
                            command.Parameters.AddWithValue("@InvoiceExchangeValue", DbValue(invoiceExchangeValue));
                            if (!string.IsNullOrWhiteSpace(trimmedEmployeeName))
                            {
                                command.Parameters.AddWithValue("@EmployeeName", trimmedEmployeeName);
                            }

                            command.ExecuteNonQuery();
                        }
                    }
                    #endregion InvoiceDetails
                    return View("FinalizeExchangeDoneNotificationView");
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر إنهاء طلب الصرف: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        //[HttpGet]
        //public IActionResult ExecuteEdit(string id, string invoiceStatus, string invoiceSapStatus)
        //{
        //    using (SqlConnection connection = new SqlConnection(_connectionString))
        //    {
        //        connection.Open();
        //        string getId = @"SELECT Id FROM InvoiceDetails WHERE Id = @Id";

        //        // Execute your SQL query using the connection
        //        using (SqlCommand command = new SqlCommand(getId, connection))
        //        {
        //            // Add parameters to the command
        //            command.Parameters.AddWithValue("@Id", id);

        //            // Execute the command and retrieve data
        //            using (SqlDataAdapter adapter = new SqlDataAdapter(command))
        //            {
        //                DataTable dt = new DataTable();
        //                adapter.Fill(dt);
        //                // Check if the DataTable has data
        //                if (!(dt.Rows.Count > 0))
        //                {
        //                    ViewBag.ErrorMessage = "يجب اضافة الفاتورة أولا";
        //                    return View("Failed");
        //                }
        //            }
        //        }
        //        #region InvoiceDetails
        //        // Create the insert query with parameters to prevent SQL injection
        //        string insertQuery = @"UPDATE InvoiceDetails SET Statu = @Statu , SapStatus = @SapStatus WHERE Id = @Id";

        //        // Execute the insert query using a parameterized SqlCommand
        //        using (SqlCommand command = new SqlCommand(insertQuery, connection))
        //        {
        //            // Add parameters to the command
        //            command.Parameters.AddWithValue("@Id", id);
        //            command.Parameters.AddWithValue("@Statu", invoiceStatus);
        //            command.Parameters.AddWithValue("@SapStatus", invoiceSapStatus);

        //            try
        //            {
        //                command.ExecuteNonQuery();
        //                //throw new Exception("An error occurred.");
        //            }
        //            catch (Exception ex)
        //            {
        //                //ViewBag.ErrorMessage = ex.Message;
        //                ViewBag.ErrorMessage = "يرجي التأكد من ادخال كل البيانات بطريقة صحيحة";
        //                return View("Failed");
        //            }
        //        }
        //        #endregion InvoiceDetails
        //        #region History
        //        //Insert into InvoiceDetails
        //        // Create the insert query with parameters to prevent SQL injection
        //        string insertQueryIntoHistory = @"INSERT INTO History (Id, InvoiceStatus, Dat)
        //    VALUES (@Id, @InvoiceStatus, @Dat)";

        //        // Execute the insert query using a parameterized SqlCommand
        //        using (SqlCommand command = new SqlCommand(insertQueryIntoHistory, connection))
        //        {
        //            // Add parameters to the command
        //            command.Parameters.AddWithValue("@Id", id);
        //            command.Parameters.AddWithValue("@InvoiceStatus", invoiceStatus);
        //            command.Parameters.AddWithValue("@Dat", DateTime.Now.Date);

        //            try
        //            {
        //                // Execute the insert command
        //                command.ExecuteNonQuery();
        //                //throw new Exception("An error occurred.");
        //            }
        //            catch (Exception ex)
        //            {
        //                // Pass the exception to the view
        //                ViewBag.ErrorMessage = "حدث خطأ فى ادخال البيانات";
        //                return View("Failed");
        //            }

        //        }
        //        #endregion
        //        // Redirect to another action after the insert
        //        return View("DoneEdit");
        //    }

        //}
        public IActionResult PassToExchange()
        {
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(CheckPermittedArea());
            return View();
        }
        [HttpGet]
        public IActionResult ExecutePassToExchange(string id, string employeeName)
        {            
            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                connection.Open();
                string getId = @"SELECT Id FROM InvoiceDetails WHERE Id = @Id";

                // Execute your SQL query using the connection
                using (SqlCommand command = new SqlCommand(getId, connection))
                {
                    // Add parameters to the command
                    command.Parameters.AddWithValue("@Id", id);

                    // Execute the command and retrieve data
                    using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                    {
                        DataTable dt = new DataTable();
                        adapter.Fill(dt);
                        // Check if the DataTable has data
                        if (!(dt.Rows.Count > 0))
                        {
                            ViewBag.ErrorMessage = "يجب اضافة الفاتورة أولا";
                            return View("Failed");
                        }
                    }
                }
                #region InvoiceDetails
                // Create the insert query with parameters to prevent SQL injection
                string insertQuery = @"UPDATE InvoiceDetails SET EmployeeName = @EmployeeName WHERE Id = @Id";

                // Execute the insert query using a parameterized SqlCommand
                using (SqlCommand command = new SqlCommand(insertQuery, connection))
                {
                    // Add parameters to the command
                    command.Parameters.AddWithValue("@Id", id);
                    command.Parameters.AddWithValue("@EmployeeName", employeeName);

                    try
                    {
                        command.ExecuteNonQuery();
                        //throw new Exception("An error occurred.");
                    }
                    catch (Exception ex)
                    {
                        ViewBag.ErrorMessage = "تعذر حفظ بيانات الموظف: " + DescribeError(ex);
                        return View("Failed");
                    }
                }
                #endregion InvoiceDetails
                
                return View("PassToExchangeDoneNotificationView");
            }

        }
        public IActionResult Query()
        {
            return View();
        }
        public IActionResult LastStep()
        {
            return View();
        }
        public IActionResult FilterByTasweyatReportView()
        {
            ViewBag.ViewName = "تسويات";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByTasweyatReport(string date, string location = null, string year = null)
        {
            ViewBag.ViewName = "تسويات";
            ViewBag.FilterDate = date;
            try
            {
                string id = "تسويات";
                ViewBag.Code = id;
                // Connection string

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName AS 'اسم المستخدم',\r\n                EmployeeName AS 'اسم الموظف',\r\n                Requester AS 'الجهه الطالبه',\r\n                IsoNumber AS 'رقم الايزو',\r\n                FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ استلام الفاتورة',\r\n                ExchangeCurrency AS 'العملة',\r\n                InvoiceExchangeValue AS 'المبلغ',\r\n                FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n                InvoiceNumber AS 'رقم الفاتورة',\r\n                FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ التسليم',\r\n                FinalizeExchangeCase AS 'نوع التسليم',\r\n                VendorName AS 'اسم المورد',\r\n                ExchangeNumber AS 'رقم طلب الصرف' \r\nFROM \r\n    InvoiceDetails where FinalizeExchangeCase = @Code and FinalizeExchangeDate = @InvoiceDate" + ReportFilterSqlFor(location, year) + " order by CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END asc, TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) asc";
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);
                        command.Parameters.AddWithValue("@InvoiceDate", date);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {

                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterBy7sabatReportView()
        {
            ViewBag.ViewName = "الحسابات";
            return View();
        }
        [HttpGet]
        public IActionResult FilterBy7sabatReport(string date, string location = null, string year = null)
        {
            ViewBag.ViewName = "الحسابات";
            ViewBag.FilterDate = date;
            try
            {
                string id = "الحسابات";
                ViewBag.Code = id;
                // Connection string

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n UserName AS 'اسم المستخدم',\r\n                EmployeeName AS 'اسم الموظف',\r\n                Requester AS 'الجهه الطالبه',\r\n                IsoNumber AS 'رقم الايزو',\r\n                FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ استلام الفاتورة',\r\n                ExchangeCurrency AS 'العملة',\r\n                InvoiceExchangeValue AS 'المبلغ',\r\n                FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n                InvoiceNumber AS 'رقم الفاتورة',\r\n                FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ التسليم',\r\n                FinalizeExchangeCase AS 'نوع التسليم',\r\n                VendorName AS 'اسم المورد',\r\n                ExchangeNumber AS 'رقم طلب الصرف'  \r\nFROM \r\n    InvoiceDetails where FinalizeExchangeCase = @Code and FinalizeExchangeDate = @InvoiceDate" + ReportFilterSqlFor(location, year) + " order by CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END asc, TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) asc";
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);
                        command.Parameters.AddWithValue("@InvoiceDate", date);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByMasrafyaReportView()
        {
            ViewBag.ViewName = "المصرفية";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByMasrafyaReport(string date, string location = null, string year = null)
        {
            ViewBag.ViewName = "المصرفية";
            ViewBag.FilterDate = date;
            try
            {
                string id = "المصرفية";
                ViewBag.Code = id;
                // Connection string

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName AS 'اسم المستخدم',\r\n                EmployeeName AS 'اسم الموظف',\r\n                Requester AS 'الجهه الطالبه',\r\n                IsoNumber AS 'رقم الايزو',\r\n                FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ استلام الفاتورة',\r\n                ExchangeCurrency AS 'العملة',\r\n                InvoiceExchangeValue AS 'المبلغ',\r\n                FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n                InvoiceNumber AS 'رقم الفاتورة',\r\n                FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ التسليم',\r\n                FinalizeExchangeCase AS 'نوع التسليم',\r\n                VendorName AS 'اسم المورد',\r\n                ExchangeNumber AS 'رقم طلب الصرف' FROM \r\n    InvoiceDetails where FinalizeExchangeCase = @Code and FinalizeExchangeDate = @InvoiceDate" + ReportFilterSqlFor(location, year) + " order by CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END asc, TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) asc";
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);
                        command.Parameters.AddWithValue("@InvoiceDate", date);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        public IActionResult FilterByMuraja3aReportView()
        {
            ViewBag.ViewName = "المراجعة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByMuraja3aReport(string date, string location = null, string year = null)
        {
            ViewBag.ViewName = "المراجعة";
            ViewBag.FilterDate = date;
            try
            {
                string id = "المراجعة";
                ViewBag.Code = id;
                ViewBag.AlwaysShowColumns = "تسليم القيود|تاريخ تسليم القيد";
                // Connection string

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName AS 'اسم المستخدم',\r\n                EmployeeName AS 'اسم الموظف',\r\n                Requester AS 'الجهه الطالبه',\r\n                IsoNumber AS 'رقم الايزو',\r\n                FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ استلام الفاتورة',\r\n                ExchangeCurrency AS 'العملة',\r\n                InvoiceExchangeValue AS 'المبلغ',\r\n                FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n                InvoiceNumber AS 'رقم الفاتورة',\r\n                FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد',\r\n                RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n                VendorName AS 'اسم المورد',\r\n                ExchangeNumber AS 'رقم طلب الصرف' \r\nFROM \r\n    InvoiceDetails where FinalizeExchangeCase = @Code and FinalizeExchangeDate = @InvoiceDate" + ReportFilterSqlFor(location, year) + " order by CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END asc, TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) asc";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);
                        command.Parameters.AddWithValue("@InvoiceDate", date);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {

                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        public IActionResult AllVoicesReportView()
        {
            ViewBag.ViewName = "استعلام عن الكل";
            return View();
        }
        [HttpGet]
        public IActionResult AllVoicesReport(string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام عن الكل";
            try
            {
                // SQL query with parameterized query
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id";
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', RTRIM(ExchangeCase) AS 'حالة طلب الصرف', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails WHERE 1 = 1" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByExchangeCaseWithDateReportView()
        {
            ViewBag.ViewName = "استعلام بحالة طلب الصرف";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByExchangeCaseWithDateReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بحالة طلب الصرف";
            id = (id ?? string.Empty).Trim();
            try
            {
                ViewBag.Code = id;
                // Connection string

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو'\r\nFROM \r\n    InvoiceDetails where LTRIM(RTRIM(ExchangeCase)) = @Code" + ReportFilterSqlFor(location, year);
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterBySapTempCodeReportView()
        {
            ViewBag.ViewName = "استعلام برقم الايزو";
            return View();
        }
        [HttpGet]
        public IActionResult FilterBySapTempCodeReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام برقم الايزو";
            try
            {
                ViewBag.Code = id;
                // Connection string

                string isoCode = (id ?? string.Empty).Trim();
                // A legacy plain number may be the base of a new-format ISO.
                string isoMatch = isoCode.Contains("/")
                    ? "IsoNumber = @Code"
                    : "(IsoNumber = @Code OR IsoNumber LIKE @Code + '/%')";
                string checkInvoiceValue2 = "SELECT InvoiceValue2 \r\nFROM \r\n    InvoiceDetails where " + isoMatch;
                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\nIsoNumber AS 'رقم الايزو' \r\nFROM \r\n    InvoiceDetails where IsoNumber = @Code" + ReportFilterSqlFor(location, year);
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureIsoNumberFormat(connection);
                    using (SqlCommand command = new SqlCommand(checkInvoiceValue2, connection))
                    {
                        command.Parameters.AddWithValue("@Code", isoCode);
                        object result = command.ExecuteScalar();

                        // Check if a valid number was returned
                        if (result == DBNull.Value || result == null)
                        {
                            sqlQuery = "SELECT \r\n  FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو'\r\n,\r\n IsoNumber AS 'رقم الايزو' FROM \r\n    InvoiceDetails where " + isoMatch + ReportFilterSqlFor(location, year);
                        }
                    }
                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", isoCode);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByInvoiceNumberReportView()
        {
            ViewBag.ViewName = "استعلام برقم الفاتورة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByInvoiceNumberReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام برقم الفاتورة";
            try
            {
                ViewBag.Code = id;
                // Connection string

                string queryCheckInvoiceValue2 = "SELECT InvoiceValue2 AS 'قيمة الفاتورة  ٢' FROM InvoiceDetails  where InvoiceNumber = @Code";

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم',\r\n  FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة ٢', \r\n    Currency1 AS 'العملة ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة ١', \r\n InvoiceNumber AS 'رقم الفاتورة', \r\n    VendorName AS 'اسم المورد', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where InvoiceNumber = @Code" + ReportFilterSqlFor(location, year);
                //string sqlQuery = "SELECT \r\n    one.EmployeeName As 'اسم الموظف',\r\n FORMAT(two.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n    two.InvoiceStatus AS 'حالة القاتورة',\r\n    one.Requester AS 'الجهه الطالبة',\r\n    FORMAT(one.Dat, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستحقاق', \r\n    one.SapStatus AS 'حالة الفاتورة على ساب', \r\n    one.Currency AS 'العملة', \r\n    one.Valu AS 'قيمة الفاتورة', \r\n    one.VendorName AS 'اسم المورد', \r\n    one.VendorCode AS 'كود المورد',\r\n    one.Contrac AS 'وصف العقد', \r\n    one.Descriptio AS 'وصف الفاتورة', \r\n    one.InvoiceNumber AS 'رقم الفاتورة', \r\n    one.IsoDate AS 'تاريخ الايزو', \r\n    one.IsoNumber AS 'رقم الايزو', \r\n    one.Id AS 'رقم استعلام ساب'\r\nFROM \r\n    InvoiceDetails AS one \r\nJOIN \r\n    [dbo].[History] AS two ON one.InvoiceNumber = two.Id \r\nWHERE \r\n    one.Id = @Code";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    using (SqlCommand command = new SqlCommand(queryCheckInvoiceValue2, connection))
                    {
                        command.Parameters.AddWithValue("@Code", id);
                        object result = command.ExecuteScalar();

                        // Check if a valid number was returned
                        if (result == DBNull.Value || result == null)
                        {
                            sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم',\r\n  FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency1 AS 'العملة ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة ١', \r\n InvoiceNumber AS 'رقم الفاتورة', \r\n    VendorName AS 'اسم المورد', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where InvoiceNumber = @Code" + ReportFilterSqlFor(location, year);
                        }
                    }

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByExchangeNumberReportView()
        {
            ViewBag.ViewName = "استعلام برقم طلب الصرف";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByExchangeNumberReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام برقم طلب الصرف";
            ViewBag.FilterDate = id;
            try
            {
                ViewBag.Code = id;
                id = (id ?? string.Empty).Trim();
                // A legacy plain number may be the base of a new-format exchange number.
                string exchangeMatch = id.Contains("/")
                    ? "ExchangeNumber = @Code"
                    : "(ExchangeNumber = @Code OR ExchangeNumber LIKE @Code + '/%')";

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where " + exchangeMatch + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByInvoiceValueReportView()
        {
            ViewBag.ViewName = "استعلام بقيمة الفاتورة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByInvoiceValueReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بقيمة الفاتورة";
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where InvoiceExchangeValue = @Code" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByRequesterReportView()
        {
            ViewBag.ViewName = "استعلام بالجهة الطالبة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByRequesterReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بالجهة الطالبة";
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where Requester = @Code" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByVendorReportView()
        {
            ViewBag.ViewName = "استعلام باسم المورد";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByVendorReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام باسم المورد";
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', RTRIM(ExchangeCase) AS 'حالة طلب الصرف', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where VendorName = @Code" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByEmployeeReportView()
        {
            ViewBag.ViewName = "استعلام باسم الموظف";
            ViewBag.Employees = EmployeeDirectory.EmployeesForArea(CheckPermittedArea());
            return View();
        }
        [HttpGet]
        public IActionResult FilterByEmployeeReport(string id, string deliveryStatus, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام باسم الموظف";
            ViewBag.AlwaysShowColumns = "تسليم القيود|تاريخ تسليم القيد";
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where EmployeeName = @Code" + ReportFilterSqlFor(location, year);

                // Filter by the delivery of entries (تسليم القيود): empty or not
                if (deliveryStatus == "empty")
                {
                    sqlQuery += " and (FinalizeExchangeCase is null or RTRIM(FinalizeExchangeCase) = '')";
                }
                else if (deliveryStatus == "notEmpty")
                {
                    sqlQuery += " and FinalizeExchangeCase is not null and RTRIM(FinalizeExchangeCase) <> ''";
                }

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByInvoiceDateReportView()
        {
            ViewBag.ViewName = "استعلام بتاريخ الفاتورة";
            return View();
        }
        public IActionResult FilterByInvoiceAgeReportView()
        {
            ViewBag.ViewName = "استعلام بالفواتير حسب عمر الفاتورة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByInvoiceDateReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بتاريخ الفاتورة";
            ViewBag.FilterDate = id;
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where InvoiceDate = @Code" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception)
            {
                ViewBag.ErrorMessage = "يرجي ادخال البيانات المطلوبة بشكل صحيح";
                return View("Failed");
            }            
        }
        [HttpGet]
        public IActionResult FilterByInvoiceAgeReport(int? days, string deliveryStatus, string backToRequester = null, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بالفواتير حسب عمر الفاتورة";
            ViewBag.AlwaysShowColumns = "تسليم القيود|تاريخ تسليم القيد";
            try
            {
                // No age selected means all invoices (0 days or more).
                if (days.HasValue && days != 1 && days != 21 && days != 30 && days != 45)
                {
                    ViewBag.ErrorMessage = "يرجى اختيار مدة صحيحة";
                    return View("Failed");
                }

                ViewBag.Code = days.HasValue ? days.ToString() : "الكل";

                string sqlQuery = @"SELECT 
  UserName As 'اسم المستخدم', 
  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',
 FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',
 FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',
    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',
    Requester AS 'الجهه الطالبة',
                ExchangeCurrency AS 'عملة طلب الصرف',
                InvoiceExchangeValue AS 'مبلغ طلب الصرف', 
    Currency2 AS 'العملة  ٢', 
    InvoiceValue2 AS 'قيمة الفاتورة  ٢', 
    Currency1 AS 'العملة  ١', 
    InvoiceValue1 AS 'قيمة الفاتورة  ١', 
    VendorName AS 'اسم المورد', 
    InvoiceNumber AS 'رقم الفاتورة', 
    IsoDate AS 'تاريخ الايزو', 
    IsoNumber AS 'رقم الايزو'
FROM 
    InvoiceDetails 
WHERE 1 = 1";

                if (days.HasValue)
                {
                    sqlQuery += " AND InvoiceDate IS NOT NULL AND DATEDIFF(day, InvoiceDate, GETDATE()) > @Days";
                }
                sqlQuery += ReportFilterSqlFor(location, year);

                // Filter by delivery of entries (تسليم القيود): empty or not.
                if (deliveryStatus == "empty")
                {
                    sqlQuery += " AND (FinalizeExchangeCase IS NULL OR RTRIM(FinalizeExchangeCase) = '')";
                }
                else if (deliveryStatus == "notEmpty")
                {
                    sqlQuery += " AND FinalizeExchangeCase IS NOT NULL AND RTRIM(FinalizeExchangeCase) <> ''";
                }

                // Filter by return to the requesting department.
                if (backToRequester == "yes")
                {
                    sqlQuery += " AND LTRIM(RTRIM(BackToRequester)) = N'نعم'";
                }
                else if (backToRequester == "no")
                {
                    sqlQuery += " AND (BackToRequester IS NULL OR LTRIM(RTRIM(BackToRequester)) <> N'نعم')";
                }

                sqlQuery += " ORDER BY InvoiceDate ASC";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        if (days.HasValue)
                        {
                            command.Parameters.AddWithValue("@Days", days.Value);
                        }
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            DataTable distinctDt = new DataTable();
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            HashSet<string> seenRows = new HashSet<string>();
                            foreach (DataRow row in dt.Rows)
                            {
                                string rowIdentifier = string.Join("|", row.ItemArray);
                                if (seenRows.Add(rowIdentifier))
                                {
                                    distinctDt.ImportRow(row);
                                }
                            }

                            ViewBag.SqlQuery = days.HasValue ? sqlQuery.Replace("@Days", days.Value.ToString()) : sqlQuery;
                            ViewBag.DataTable = distinctDt;
                            return View("ViewResult");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }

        public IActionResult FilterByInvoiceReceiptDateReportView()
        {
            ViewBag.ViewName = "استعلام بتاريخ استلام الفاتورة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByInvoiceReceiptDateReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بتاريخ استلام الفاتورة";
            ViewBag.FilterDate = id;
            try
            {
                ViewBag.Code = id;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where InvoiceReceiptDate = @Code" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Code", id);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByBackToVendorReportView()
        {
            ViewBag.ViewName = "استعلام عن ارجاع فاتورة للمورد";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByBackToVendorReport(string id, string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام عن ارجاع فاتورة للمورد";
            try
            {
                string sqlQuery = "";
                if (id == "كل الموردين")
                {
                    sqlQuery = "SELECT SendToVendorDate As 'تاريخ ارجاع الفاتورة للمورد', \r\n  UserName As 'اسم المستخدم', \r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where SendToVendorDate is not null" + ReportFilterSqlFor(location, year);
                }
                else
                {
                    sqlQuery = "SELECT SendToVendorDate As 'تاريخ ارجاع الفاتورة للمورد', \r\n  UserName As 'اسم المستخدم', \r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where VendorName = @VendorName and SendToVendorDate is not null" + ReportFilterSqlFor(location, year);
                }                

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@VendorName", id);
                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        public IActionResult FilterByBackToRequesterReportView()
        {
            ViewBag.ViewName = "استعلام عن ارجاع طلب الصرف للجهة الطالبة";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByBackToRequesterReport(string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام عن ارجاع طلب الصرف للجهة الطالبة";
            try
            {

                // SQL query with parameterized query
                string sqlQuery = "SELECT SendToRequesterDate As 'تاريخ ارجاع طلب الصرف للجهة الطالبة', \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails where ToRequesterDate is not null" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        public IActionResult FilterByAreaReportView()
        {
            ViewBag.ViewName = "استعلام بالموقع";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByAreaReport(string location = null, string year = null)
        {
            ViewBag.ViewName = "استعلام بالموقع";
            try
            {
                ViewBag.Code = location;

                // SQL query with parameterized query
                string sqlQuery = "SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\nFROM \r\n    InvoiceDetails WHERE 1 = 1" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult FilterByAreaAndDateReportView()
        {
            ViewBag.ViewName = "استعلام بالموقع و التاريخ";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByAreaAndDateReport(string location = null, string year = null, string date = null)
        {
            ViewBag.ViewName = "استعلام بالموقع و التاريخ";
            ViewBag.FilterDate = date;
            try
            {
                ViewBag.Code = location;

                // SQL query with parameterized query
                string sqlQuery = $"SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\n, FinalizeExchangeDate AS 'تاريخ طلب الصرف'\r\nFROM \r\n    InvoiceDetails WHERE 1 = 1 and FinalizeExchangeDate = @FinalizeExchangeDate" + ReportFilterSqlFor(location, year);

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@FinalizeExchangeDate", date);
                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        public IActionResult FilterByAreaAndDateAndCaseReportView()
        {
            ViewBag.ViewName = "استعلام بالموقع و التاريخ و حالة الصرف";
            return View();
        }
        [HttpGet]
        public IActionResult FilterByAreaAndDateAndCaseReport(string location = null, string year = null, string date = null, string exchangeCase = null)
        {
            ViewBag.ViewName = "استعلام بالموقع و التاريخ و حالة الصرف";
            ViewBag.FilterDate = date + " - " + exchangeCase;
            ViewBag.AlwaysShowColumns = "تسليم القيود|تاريخ تسليم القيد";
            try
            {
                ViewBag.Code = location;

                // SQL query with parameterized query
                string sqlQuery = $"SELECT \r\n  UserName As 'اسم المستخدم', \r\n  EmployeeName As 'اسم الموظف', ExchangeNumber As 'رقم طلب الصرف',\r\n FORMAT(InvoiceReceiptDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الاستلام',\r\n FORMAT(InvoiceDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الفاتورة',\r\n    FORMAT(ToRequesterDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ الارسال للجهة الطالبة',\r\n    Requester AS 'الجهه الطالبة',\r\n                ExchangeCurrency AS 'عملة طلب الصرف',\r\n                InvoiceExchangeValue AS 'مبلغ طلب الصرف', \r\n    Currency2 AS 'العملة  ٢', \r\n    InvoiceValue2 AS 'قيمة الفاتورة  ٢', \r\n    Currency1 AS 'العملة  ١', \r\n    InvoiceValue1 AS 'قيمة الفاتورة  ١', \r\n    VendorName AS 'اسم المورد', \r\n    InvoiceNumber AS 'رقم الفاتورة', \r\n    IsoDate AS 'تاريخ الايزو', \r\n    IsoNumber AS 'رقم الايزو'\r\n, FORMAT(FinalizeExchangeDate, 'dd MMMM yyyy', 'ar-EG') AS 'تاريخ تسليم القيد', RTRIM(FinalizeExchangeCase) AS 'تسليم القيود'\r\nFROM \r\n    InvoiceDetails WHERE 1 = 1 and FinalizeExchangeDate = @FinalizeExchangeDate and FinalizeExchangeCase = @ExchangeCase" + ReportFilterSqlFor(location, year) + " order by CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END asc, TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) asc";

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@FinalizeExchangeDate", date);
                        command.Parameters.AddWithValue("@ExchangeCase", exchangeCase);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);

                            // Create a new DataTable to hold distinct values
                            DataTable distinctDt = new DataTable();

                            // Add columns to the new DataTable based on the original DataTable's schema
                            foreach (DataColumn column in dt.Columns)
                            {
                                distinctDt.Columns.Add(column.ColumnName, column.DataType);
                            }

                            // Get distinct rows from the original DataTable
                            var distinctRows = dt.AsEnumerable().Distinct(DataRowComparer.Default);

                            // Add distinct rows to the new DataTable
                            foreach (DataRow row in distinctRows)
                            {
                                distinctDt.Rows.Add(row.ItemArray);
                            }

                            // Pass the distinct DataTable to the ViewBag
                            ViewBag.DataTable = distinctDt;

                            return View("ViewResult");
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر تنفيذ الاستعلام: " + DescribeError(ex);
                return View("Failed");
            }
        }
        private Cell CreateCell(string value)
        {
            Cell cell = new Cell(new CellValue(value));
            cell.DataType = new EnumValue<CellValues>(CellValues.String);
            return cell;
        }
        public IActionResult Delete()
        {
            if (!CheckPermission().Contains("Change"))
            {
                ViewBag.ErrorMessage = "ليس لديك صلاحية لحذف فاتورة";
                return View("Failed");
            }
            return View();
        }
        [HttpGet]
        public IActionResult ExecuteDelete(string id, string invoiceNumber)
        {
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureIsoNumberFormat(connection);
                    string getId = @"SELECT IsoNumber,InvoiceNumber FROM InvoiceDetails WHERE IsoNumber = @Id and InvoiceNumber = @InvoiceNumber";

                    // Execute your SQL query using the connection
                    using (SqlCommand command = new SqlCommand(getId, connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Id", id);
                        command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);

                        // Execute the command and retrieve data
                        using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                        {
                            DataTable dt = new DataTable();
                            adapter.Fill(dt);
                            // Check if the DataTable has data
                            if (!(dt.Rows.Count > 0))
                            {
                                ViewBag.ErrorMessage = "الفاتورة غير موجودة";
                                return View("Failed");
                            }
                        }
                    }
                    // Create the insert query with parameters to prevent SQL injection
                    string insertQuery = @"DELETE FROM InvoiceDetails WHERE IsoNumber = @Id and InvoiceNumber = @InvoiceNumber";

                    // Execute the insert query using a parameterized SqlCommand
                    using (SqlCommand command = new SqlCommand(insertQuery, connection))
                    {
                        // Add parameters to the command
                        command.Parameters.AddWithValue("@Id", id);
                        command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);

                        command.ExecuteNonQuery();
                    }

                    // Redirect to another action after the insert
                    return View("DoneDelete");
                }
            }
            catch (Exception ex)
            {
                ViewBag.ErrorMessage = "تعذر حذف الفاتورة: " + DescribeError(ex);
                return View("Failed");
            }            
        }
        public IActionResult Send()
        {
            return View("ThankYou");
        }
        public IActionResult ForgotPassword()
        {
            return View();
        }
        [HttpGet]
        public IActionResult GetAllVendors()
        {
            try
            {
                string sqlQuery = "SELECT VendorName FROM \r\n    Vendors";

                var invoiceNumbers = new List<string>();

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        connection.Open();
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                if (reader["VendorName"] is DBNull) continue;
                                var vendorName = reader["VendorName"].ToString().Trim();
                                if (!string.IsNullOrWhiteSpace(vendorName))
                                {
                                    invoiceNumbers.Add(vendorName);
                                }
                            }
                        }
                    }
                }

                return Json(invoiceNumbers);
            }
            catch (Exception ex)
            {
                return StatusCode(500, "تعذر جلب البيانات: " + DescribeError(ex));
            }            
        }        
        [HttpGet]
        public IActionResult GetVendorName(string vendorCode)
        {
            try
            {
                ViewBag.Code = vendorCode;

                // SQL query with parameterized query
                string sqlQuery = "SELECT VendorName FROM \r\n    Vendors \r\nWHERE \r\n    Id = @Code";
                string vendorName = string.Empty;
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        // Add the parameter to the command
                        command.Parameters.AddWithValue("@Code", vendorCode);

                        // Execute the query and retrieve the result
                        object result = command.ExecuteScalar();
                        if (result != null)
                        {
                            vendorName = result.ToString();
                        }
                    }
                }

                return Json(new { vendorName });
            }
            catch (Exception ex)
            {
                // Log the exception (optional)
                Console.WriteLine("Error fetching vendor name: " + ex.Message);

                // Return empty or handle the error gracefully
                return Json(new { vendorName = "test" });
            }            
        }
        [HttpGet]
        public IActionResult GetInvoiceNumbers(string isoNumber)
        {
            try
            {
                if (string.IsNullOrEmpty(isoNumber))
                    return BadRequest("ISO number is required");
                string trimmedIsoNumber = isoNumber.Trim();
                // A legacy plain number may be the base of a new-format ISO.
                string isoMatch = trimmedIsoNumber.Contains("/")
                    ? "LTRIM(RTRIM(IsoNumber)) = @Code"
                    : "(LTRIM(RTRIM(IsoNumber)) = @Code OR LTRIM(RTRIM(IsoNumber)) LIKE @Code + '/%')";
                string sqlQuery = @"SELECT DISTINCT LTRIM(RTRIM(InvoiceNumber)) AS InvoiceNumber
                                    FROM InvoiceDetails
                                    WHERE " + isoMatch + @"
                                      AND InvoiceNumber IS NOT NULL
                                      AND LTRIM(RTRIM(InvoiceNumber)) <> ''
                                    ORDER BY InvoiceNumber";

                var invoiceNumbers = new List<string>();

                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                    {
                        command.Parameters.AddWithValue("@Code", trimmedIsoNumber);

                        connection.Open();
                        EnsureIsoNumberFormat(connection);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                var invoiceNumber = reader["InvoiceNumber"]?.ToString()?.Trim();
                                if (!string.IsNullOrWhiteSpace(invoiceNumber))
                                {
                                    invoiceNumbers.Add(invoiceNumber);
                                }
                            }
                        }
                    }
                }

                return Json(invoiceNumbers);
            }
            catch (Exception ex)
            {
                // Log or handle the exception as necessary
                return StatusCode(500, "تعذر جلب البيانات: " + DescribeError(ex));
            }            

        }
        [HttpGet]
        public JsonResult GetVendorByIsoNumber(string isoNumber)
        {
            string trimmedIsoNumber = (isoNumber ?? string.Empty).Trim();
            if (!TryParseIsoBaseNumber(trimmedIsoNumber, out _))
            {
                return Json(new { success = false, message = "رقم الايزو غير صالح." });
            }

            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureIsoNumberFormat(connection);
                    // A legacy plain number may be the base of a new-format ISO.
                    string isoMatch = trimmedIsoNumber.Contains("/")
                        ? "IsoNumber = @IsoNumber"
                        : "(IsoNumber = @IsoNumber OR IsoNumber LIKE @IsoNumber + '/%')";
                    string query = "SELECT TOP 1 VendorName FROM InvoiceDetails WHERE " + isoMatch +
                        " AND VendorName IS NOT NULL AND LTRIM(RTRIM(VendorName)) <> ''" +
                        " ORDER BY CASE WHEN IsoNumber = @IsoNumber THEN 0 ELSE 1 END, IsoNumber DESC";
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@IsoNumber", trimmedIsoNumber);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                var vendorName = reader["VendorName"]?.ToString()?.Trim();
                                if (!string.IsNullOrWhiteSpace(vendorName))
                                {
                                    return Json(new { success = true, details = new { vendorName } });
                                }
                            }
                        }
                    }
                }
                return Json(new { success = false, message = "لم يتم العثور على مورد لهذا الايزو." });
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات المورد.", error = ex.Message });
            }
        }
        [HttpGet]
        public IActionResult GetInvoiceNumbersByVendor(string VendorName)
        {
            if (string.IsNullOrEmpty(VendorName))
                return BadRequest("اسم المورد مطلوب");

            
            string sqlQuery = @"SELECT DISTINCT LTRIM(RTRIM(InvoiceNumber)) AS InvoiceNumber
                                FROM InvoiceDetails
                                WHERE LTRIM(RTRIM(VendorName)) = @Code
                                  AND InvoiceNumber IS NOT NULL
                                  AND LTRIM(RTRIM(InvoiceNumber)) <> ''
                                ORDER BY InvoiceNumber";

            var invoiceNumbers = new List<string>();

            using (SqlConnection connection = new SqlConnection(_connectionString))
            {
                using (SqlCommand command = new SqlCommand(OrderReportByIsoNumber(sqlQuery), connection))
                {
                    command.Parameters.AddWithValue("@Code", VendorName.Trim());

                    try
                    {
                        connection.Open();
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                var invoiceNumber = reader["InvoiceNumber"]?.ToString()?.Trim();
                                if (!string.IsNullOrWhiteSpace(invoiceNumber))
                                {
                                    invoiceNumbers.Add(invoiceNumber);
                                }
                            }
                        }
                    }
                    catch (SqlException ex)
                    {
                        // Log or handle the exception as necessary
                        return StatusCode(500, "تعذر جلب البيانات: " + DescribeError(ex));
                    }
                }
            }

            return Json(invoiceNumbers);
        }
        [HttpGet]
        public JsonResult GetInvoiceData(string isoNumber, string invoiceNumber)
        {
            ViewBag.Flag = "Proccessing function GetInvoiceData...";
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }

            string trimmedIsoNumber = (isoNumber ?? string.Empty).Trim();
            string trimmedInvoiceNumber = invoiceNumber.Trim();

            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureIsoNumberFormat(connection);

                    // A legacy plain number may be the base of a new-format ISO.
                    string isoMatch = trimmedIsoNumber.Contains("/")
                        ? "LTRIM(RTRIM(IsoNumber)) = @IsoNumber"
                        : "(LTRIM(RTRIM(IsoNumber)) = @IsoNumber OR LTRIM(RTRIM(IsoNumber)) LIKE @IsoNumber + '/%')";
                    string query = "SELECT PONumber, InvoiceValue1, Currency1, InvoiceValue2, Currency2" +
                        ", VendorName , InvoiceDate, InvoiceReceiptDate, Requester, SendToRequesterDate" +
                        ", SendToVendorDate, IsoDate, Area " +
                        "FROM InvoiceDetails WHERE " + isoMatch + " and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Use parameterized query to prevent SQL injection
                        command.Parameters.AddWithValue("@IsoNumber", trimmedIsoNumber);
                        command.Parameters.AddWithValue("@InvoiceNumber", trimmedInvoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows) // Ensure there is data to read
                            {
                                // Move to the first record
                                reader.Read();
                                var invoiceData = new
                                {
                                    PONumber = reader["PONumber"]?.ToString(),
                                    invoiceValue1 = reader["InvoiceValue1"]?.ToString(),
                                    currency1 = reader["Currency1"]?.ToString(),
                                    invoiceValue2 = reader["InvoiceValue2"]?.ToString(),
                                    currency2 = reader["Currency2"]?.ToString(),
                                    vendorName = reader["VendorName"]?.ToString(),
                                    invoiceDate = reader["InvoiceDate"] is DBNull ? null
                  : Convert.ToDateTime(reader["InvoiceDate"]).ToString("yyyy-MM-dd"),
                                    invoiceReceiptDate = reader["InvoiceReceiptDate"] is DBNull ? null
                         : Convert.ToDateTime(reader["InvoiceReceiptDate"]).ToString("yyyy-MM-dd"),
                                    requester = reader["Requester"]?.ToString(),
                                    sendtoRequesterDate = reader["SendToRequesterDate"] is DBNull ? null
                      : Convert.ToDateTime(reader["SendToRequesterDate"]).ToString("yyyy-MM-dd"),
                                    sendtoVendorDate = reader["SendToVendorDate"] is DBNull ? null
                      : Convert.ToDateTime(reader["SendToVendorDate"]).ToString("yyyy-MM-dd"),
                                    isoDate = reader["IsoDate"] is DBNull ? null
              : Convert.ToDateTime(reader["IsoDate"]).ToString("yyyy-MM-dd"),
                                    area = reader["Area"]?.ToString()
                                };


                                return Json(new { success = true, details = invoiceData });
                            }
                            else
                            {
                                return Json(new { success = false, message = "لم يتم العثور على الفاتورة." });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات الفاتورة.", error = ex.Message });
            }
        }
        [HttpGet]
        public JsonResult GetInvoiceDataByVendorAndInvoice(string vendorName, string invoiceNumber)
        {
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }
            var invoiceNumbers = invoiceNumber.Split(',')
                .Select(n => n.Trim())
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .ToList();
            if (invoiceNumbers.Count == 0)
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }
            string _invoiceNumber = invoiceNumbers[0];
            string _vendorName = (vendorName ?? string.Empty).Trim();
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureCairoExchangeColumns(connection);
                    EnsureExchangeNumberFormat(connection);
                    var invoiceData = new Invoicedata();
                    string query = "SELECT EmployeeName, ExchangeCurrency, BackToRequester, ToRequesterDate, Area, InvoiceEntree, ExchangeCase, ExchangeNumber, CairoEmployeeName, CairoReceiptDate FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";
                    
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Use parameterized query to prevent SQL injection
                        command.Parameters.AddWithValue("@VendorName", _vendorName);
                        command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows) // Ensure there is data to read
                            {
                                // Move to the first record
                                reader.Read();

                                invoiceData.employeeName = reader["EmployeeName"]?.ToString();
                                invoiceData.exchangeCurrency = reader["ExchangeCurrency"]?.ToString();
                                invoiceData.backToRequester = reader["BackToRequester"]?.ToString();
                                invoiceData.toRequesterDate = reader["ToRequesterDate"] is DBNull ? null
                    : Convert.ToDateTime(reader["ToRequesterDate"]).ToString("yyyy-MM-dd");
                                invoiceData.area = reader["Area"]?.ToString();
                                invoiceData.invoiceEntree = reader["InvoiceEntree"]?.ToString();
                                invoiceData.exchangeCase = reader["ExchangeCase"]?.ToString();
                                invoiceData.exchangeNumber = reader["ExchangeNumber"]?.ToString();
                                invoiceData.cairoEmployeeName = reader["CairoEmployeeName"]?.ToString();
                                invoiceData.cairoReceiptDate = reader["CairoReceiptDate"] is DBNull ? null
                    : Convert.ToDateTime(reader["CairoReceiptDate"]).ToString("yyyy-MM-dd");
                            }
                            else
                            {
                                return Json(new { success = false, message = "الفاتورة غير موجودة لهذا المورد." });
                            }
                        }
                    }
                    if (string.IsNullOrWhiteSpace(invoiceData.exchangeNumber))
                    {
                        // The exchange number follows the invoice's entry location.
                        string numberArea = NormalizeArea(invoiceData.area);
                        if (numberArea != "الرئيسي" && numberArea != "المعدية")
                        {
                            numberArea = RestrictedLocation(CheckPermittedArea()) ?? "الرئيسي";
                        }
                        invoiceData.exchangeNumber = GetNextExchangeNumber(connection, numberArea);
                    }
                    invoiceData.invoiceExchangeValue = 0;
                    foreach (var __invoiceNumber in invoiceNumbers)
                    {
                        string QueryToGetSumOfInvoicesExchangeValues = "SELECT InvoiceValue1, Currency1, InvoiceExchangeValue FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";
                        
                        using (SqlCommand command = new SqlCommand(QueryToGetSumOfInvoicesExchangeValues, connection))
                        {
                            // Use parameterized query to prevent SQL injection
                            command.Parameters.AddWithValue("@VendorName", _vendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", __invoiceNumber);

                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.HasRows) // Ensure there is data to read
                                {
                                    // Move to the first record
                                    reader.Read();
                                    if (!string.IsNullOrEmpty(reader["InvoiceExchangeValue"]?.ToString()))
                                    {
                                        invoiceData.invoiceExchangeValue = invoiceData.invoiceExchangeValue + decimal.Parse(reader["InvoiceExchangeValue"]?.ToString());
                                        invoiceData.exchangeCurrency = reader["Currency1"]?.ToString();
                                    }
                                    else
                                    {
                                        invoiceData.invoiceExchangeValue = decimal.Parse(reader["InvoiceValue1"]?.ToString());
                                        invoiceData.exchangeCurrency = reader["Currency1"]?.ToString();
                                    }

                                }
                                else
                                {
                                    return Json(new { success = false, message = $"الفاتورة {__invoiceNumber} غير موجودة لهذا المورد." });
                                }
                            }
                        }
                    }
                    return Json(new { success = true, details = invoiceData });
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات الفاتورة.", error = ex.Message });
            }
        }
        [HttpGet]
        public JsonResult GetExchangeDataByVendorAndInvoice(string vendorName, string invoiceNumber)
        {
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }
            var invoiceNumbers = invoiceNumber.Split(',')
                .Select(n => n.Trim())
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .ToList();
            if (invoiceNumbers.Count == 0)
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }
            string _invoiceNumber = invoiceNumbers[0];
            string _vendorName = (vendorName ?? string.Empty).Trim();
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    var invoiceData = new Invoicedata();
                    string query = "SELECT EmployeeName, ExchangeNumber, ExchangeCurrency, BackToRequester, ToRequesterDate, Area, InvoiceEntree, FinalizeExchangeCase, FinalizeExchangeDate FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Use parameterized query to prevent SQL injection
                        command.Parameters.AddWithValue("@VendorName", _vendorName);
                        command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows) // Ensure there is data to read
                            {
                                // Move to the first record
                                reader.Read();

                                invoiceData.employeeName = reader["EmployeeName"]?.ToString();
                                invoiceData.exchangeNumber = reader["ExchangeNumber"]?.ToString();
                                invoiceData.exchangeCurrency = reader["ExchangeCurrency"]?.ToString();
                                invoiceData.backToRequester = reader["BackToRequester"]?.ToString();
                                invoiceData.toRequesterDate = reader["ToRequesterDate"] is DBNull ? null
                    : Convert.ToDateTime(reader["ToRequesterDate"]).ToString("yyyy-MM-dd");
                                invoiceData.area = reader["Area"]?.ToString();
                                invoiceData.invoiceEntree = reader["InvoiceEntree"]?.ToString();
                                invoiceData.finalizeExchangeCase = reader["FinalizeExchangeCase"]?.ToString();
                                invoiceData.finalizeExchangeDate = reader["FinalizeExchangeDate"] is DBNull ? null
                    : Convert.ToDateTime(reader["FinalizeExchangeDate"]).ToString("yyyy-MM-dd");


                                //return Json(new { success = true, details = invoiceData });
                            }
                            else
                            {
                                return Json(new { success = false, message = "الفاتورة غير موجودة لهذا المورد." });
                            }
                        }
                    }
                    invoiceData.invoiceExchangeValue = 0;
                    foreach (var __invoiceNumber in invoiceNumbers)
                    {
                        string QueryToGetSumOfInvoicesExchangeValues = "SELECT InvoiceValue1, Currency1, InvoiceExchangeValue FROM InvoiceDetails WHERE LTRIM(RTRIM(VendorName)) = @VendorName and LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                        using (SqlCommand command = new SqlCommand(QueryToGetSumOfInvoicesExchangeValues, connection))
                        {
                            // Use parameterized query to prevent SQL injection
                            command.Parameters.AddWithValue("@VendorName", _vendorName);
                            command.Parameters.AddWithValue("@InvoiceNumber", __invoiceNumber);

                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.HasRows) // Ensure there is data to read
                                {
                                    // Move to the first record
                                    reader.Read();
                                    if (!string.IsNullOrEmpty(reader["InvoiceExchangeValue"]?.ToString()))
                                    {
                                        invoiceData.invoiceExchangeValue = invoiceData.invoiceExchangeValue + decimal.Parse(reader["InvoiceExchangeValue"]?.ToString());
                                        invoiceData.exchangeCurrency = reader["Currency1"]?.ToString();
                                    }
                                    else
                                    {
                                        invoiceData.invoiceExchangeValue = decimal.Parse(reader["InvoiceValue1"]?.ToString());
                                        invoiceData.exchangeCurrency = reader["Currency1"]?.ToString();
                                    }

                                }
                                else
                                {
                                    return Json(new { success = false, message = $"الفاتورة {__invoiceNumber} غير موجودة لهذا المورد." });
                                }
                            }
                        }
                    }
                    return Json(new { success = true, details = invoiceData });
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات الفاتورة.", error = ex.Message });
            }
        }

        // Loads one exchange request (and its invoices) by exchange number for
        // the FinalizeExchangeByExchangeNumber screen. A plain base number
        // resolves to the newest matching request.
        [HttpGet]
        public JsonResult GetExchangeDataByExchangeNumber(string exchangeNumber)
        {
            string code = (exchangeNumber ?? string.Empty).Trim();
            if (code.Length == 0)
            {
                return Json(new { success = false, message = "رقم الصرف مطلوب." });
            }
            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();
                    EnsureExchangeNumberFormat(connection);

                    string match = code.Contains("/")
                        ? "LTRIM(RTRIM(ExchangeNumber)) = @Code"
                        : "(LTRIM(RTRIM(ExchangeNumber)) = @Code OR LTRIM(RTRIM(ExchangeNumber)) LIKE @Code + '/%')";
                    string resolveQuery = @"
SELECT TOP 1 LTRIM(RTRIM(ExchangeNumber)) AS ExchangeNumber
FROM InvoiceDetails
WHERE " + match + @"
  AND ExchangeNumber IS NOT NULL
  AND LTRIM(RTRIM(ExchangeNumber)) <> ''
ORDER BY
    CASE WHEN LTRIM(RTRIM(ExchangeNumber)) = @Code THEN 0 ELSE 1 END,
    CASE WHEN ExchangeNumber LIKE '%/[a-zA-Z][a-zA-Z]/[0-9][0-9]' THEN RIGHT(LTRIM(RTRIM(ExchangeNumber)), 2) ELSE '00' END DESC,
    TRY_CAST(LEFT(LTRIM(RTRIM(ExchangeNumber)), CHARINDEX('/', LTRIM(RTRIM(ExchangeNumber)) + '/') - 1) AS bigint) DESC";

                    string resolvedNumber = null;
                    using (SqlCommand command = new SqlCommand(resolveQuery, connection))
                    {
                        command.Parameters.AddWithValue("@Code", code);
                        resolvedNumber = command.ExecuteScalar()?.ToString()?.Trim();
                    }
                    if (string.IsNullOrWhiteSpace(resolvedNumber))
                    {
                        return Json(new { success = false, message = "لم يتم العثور على طلب صرف بهذا الرقم." });
                    }

                    const string rowsQuery = @"
SELECT InvoiceNumber, VendorName, EmployeeName, ExchangeCurrency, Currency1,
       InvoiceExchangeValue, InvoiceValue1, FinalizeExchangeCase, FinalizeExchangeDate
FROM InvoiceDetails
WHERE LTRIM(RTRIM(ExchangeNumber)) = @ExchangeNumber";

                    var invoiceNumbers = new List<string>();
                    var vendors = new HashSet<string>();
                    string employeeName = null;
                    string currency = null;
                    string finalizeCase = null;
                    string finalizeDate = null;
                    decimal exchangeValue = 0;

                    using (SqlCommand command = new SqlCommand(rowsQuery, connection))
                    {
                        command.Parameters.AddWithValue("@ExchangeNumber", resolvedNumber);
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string invoiceNumber = reader["InvoiceNumber"]?.ToString()?.Trim();
                                if (!string.IsNullOrEmpty(invoiceNumber))
                                {
                                    invoiceNumbers.Add(invoiceNumber);
                                }
                                string vendor = reader["VendorName"]?.ToString()?.Trim();
                                if (!string.IsNullOrEmpty(vendor))
                                {
                                    vendors.Add(vendor);
                                }
                                if (string.IsNullOrWhiteSpace(employeeName) && reader["EmployeeName"] != DBNull.Value)
                                {
                                    employeeName = reader["EmployeeName"].ToString();
                                }
                                if (string.IsNullOrWhiteSpace(currency))
                                {
                                    string rowCurrency = reader["ExchangeCurrency"] is DBNull ? null : reader["ExchangeCurrency"].ToString();
                                    if (string.IsNullOrWhiteSpace(rowCurrency) && reader["Currency1"] != DBNull.Value)
                                    {
                                        rowCurrency = reader["Currency1"].ToString();
                                    }
                                    currency = rowCurrency;
                                }
                                if (string.IsNullOrWhiteSpace(finalizeCase) && reader["FinalizeExchangeCase"] != DBNull.Value)
                                {
                                    finalizeCase = reader["FinalizeExchangeCase"].ToString()?.Trim();
                                }
                                if (string.IsNullOrWhiteSpace(finalizeDate) && reader["FinalizeExchangeDate"] != DBNull.Value)
                                {
                                    finalizeDate = Convert.ToDateTime(reader["FinalizeExchangeDate"]).ToString("yyyy-MM-dd");
                                }
                                decimal rowValue = 0;
                                if (reader["InvoiceExchangeValue"] != DBNull.Value)
                                {
                                    decimal.TryParse(reader["InvoiceExchangeValue"].ToString(), out rowValue);
                                }
                                else if (reader["InvoiceValue1"] != DBNull.Value)
                                {
                                    decimal.TryParse(reader["InvoiceValue1"].ToString(), out rowValue);
                                }
                                exchangeValue += rowValue;
                            }
                        }
                    }

                    if (invoiceNumbers.Count == 0)
                    {
                        return Json(new { success = false, message = "لا توجد فواتير مرتبطة بهذا الرقم." });
                    }
                    if (vendors.Count > 1)
                    {
                        return Json(new { success = false, message = "رقم الصرف مرتبط بأكثر من مورد. يرجى إنهاء الصرف من شاشة المورد." });
                    }

                    var details = new
                    {
                        exchangeNumber = resolvedNumber,
                        vendorName = vendors.FirstOrDefault(),
                        invoiceNumbers = string.Join(",", invoiceNumbers.Distinct()),
                        employeeName = employeeName ?? string.Empty,
                        exchangeCurrency = currency ?? string.Empty,
                        invoiceExchangeValue = exchangeValue,
                        finalizeExchangeCase = finalizeCase ?? string.Empty,
                        finalizeExchangeDate = finalizeDate ?? string.Empty
                    };
                    return Json(new { success = true, details = details });
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات طلب الصرف: " + DescribeError(ex) });
            }
        }
        [HttpGet]
        public JsonResult GetInvoiceDataByVendor(string vendorName, string invoiceNumber)
        {
            if (string.IsNullOrEmpty(invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }

            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    string query = "SELECT InvoiceValue1, Currency1, InvoiceValue2, Currency2" +
                        ", InvoiceDate, InvoiceReceiptDate, Requester, ToRequesterDate" +
                        ", EmployeeName, ExchangeNumber, InvoiceExchangeValue1, ExchangeCurrency1" +
                        ", InvoiceExchangeValue2, ExchangeCurrency2, IsoDate " +
                        "FROM InvoiceDetails WHERE VendorName = @VendorName and InvoiceNumber = @InvoiceNumber";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Use parameterized query to prevent SQL injection
                        command.Parameters.AddWithValue("@VendorName", vendorName);
                        command.Parameters.AddWithValue("@InvoiceNumber", invoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows) // Ensure there is data to read
                            {
                                // Move to the first record
                                reader.Read();
                                var invoiceData = new
                                {
                                    invoiceValue1 = reader["InvoiceValue1"]?.ToString(),
                                    currency1 = reader["Currency1"]?.ToString(),
                                    invoiceValue2 = reader["InvoiceValue2"]?.ToString(),
                                    currency2 = reader["Currency2"]?.ToString(),
                                    invoiceDate = reader["InvoiceDate"] is DBNull ? null
                  : Convert.ToDateTime(reader["InvoiceDate"]).ToString("yyyy-MM-dd"),
                                    invoiceReceiptDate = reader["InvoiceReceiptDate"] is DBNull ? null
                         : Convert.ToDateTime(reader["InvoiceReceiptDate"]).ToString("yyyy-MM-dd"),
                                    requester = reader["Requester"]?.ToString(),
                                    toRequesterDate = reader["ToRequesterDate"] is DBNull ? null
                      : Convert.ToDateTime(reader["ToRequesterDate"]).ToString("yyyy-MM-dd"),
                                    employeeName = reader["EmployeeName"]?.ToString(),
                                    exchangeNumber = reader["ExchangeNumber"]?.ToString(),
                                    invoiceExchangeValue1 = reader["InvoiceExchangeValue1"]?.ToString(),
                                    exchangeCurrency1 = reader["ExchangeCurrency1"]?.ToString(),
                                    invoiceExchangeValue2 = reader["InvoiceExchangeValue2"]?.ToString(),
                                    exchangeCurrency2 = reader["ExchangeCurrency2"]?.ToString(),
                                    isoDate = reader["IsoDate"] is DBNull ? null
              : Convert.ToDateTime(reader["IsoDate"]).ToString("yyyy-MM-dd")
                                };


                                return Json(new { success = true, details = invoiceData });
                            }
                            else
                            {
                                return Json(new { success = false, message = "لم يتم العثور على الفاتورة." });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات الفاتورة.", error = ex.Message });
            }
        }
        [HttpGet]
        public JsonResult GetVendorNameByInvoiceNumber(string invoiceNumber)
        {
            if (string.IsNullOrWhiteSpace(invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }
            string _invoiceNumber = invoiceNumber.Split(',')
                .Select(n => n.Trim())
                .FirstOrDefault(n => !string.IsNullOrWhiteSpace(n)) ?? string.Empty;
            if (string.IsNullOrWhiteSpace(_invoiceNumber))
            {
                return Json(new { success = false, message = "رقم الفاتورة مطلوب." });
            }

            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    string query = "SELECT VendorName FROM InvoiceDetails WHERE LTRIM(RTRIM(InvoiceNumber)) = @InvoiceNumber";

                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        // Use parameterized query to prevent SQL injection
                        command.Parameters.AddWithValue("@InvoiceNumber", _invoiceNumber);

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows) // Ensure there is data to read
                            {
                                // Move to the first record
                                reader.Read();
                                var invoiceData = new
                                {
                                    vendorName = reader["VendorName"]?.ToString()?.Trim(),
                                };


                                return Json(new { success = true, details = invoiceData });
                            }
                            else
                            {
                                return Json(new { success = false, message = "الفاتورة غير موجودة." });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                return Json(new { success = false, message = "تعذر جلب بيانات الفاتورة.", error = ex.Message });
            }
        }
    }
}