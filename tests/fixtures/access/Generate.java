// tests/fixtures/access/Generate.java
// Realistic Access databases for testing Tangle's Access support.
// Run: npm run fixtures:access   (downloads Jackcess from Maven Central, then runs this file)
//
// Jackcess writes tables, data and links to other Access files through its
// API. It cannot save queries, so this file writes them the way Access stores
// them: a row in MSysObjects (Type 5, Flags = query type) plus the rows of
// MSysQueries that describe the query (tables, joins, columns, WHERE, ...).
// Excel and ODBC linked tables are MSysObjects rows too (Type 6 and 4 with a
// Connect string). After writing, the generator opens each file again and
// asks Jackcess for every query's SQL: expected-sql.txt is that output, so a
// row in the wrong place shows up there.

import com.healthmarketscience.jackcess.*;
import com.healthmarketscience.jackcess.query.Query;
import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;

public class Generate {

  // ── MSysQueries attributes and MSysObjects types ──────────────────────────
  static final byte TYPE = 1, PARAM = 2, FLAG = 3, REMOTEDB = 4, TABLE = 5, COLUMN = 6, JOIN = 7,
      WHERE = 8, GROUPBY = 9, HAVING = 10, ORDERBY = 11;
  static final int SELECT = 0, CROSSTAB = 16, DELETE = 32, UPDATE = 48, APPEND = 64, MAKETABLE = 80,
      DDL = 96, PASSTHROUGH = 112, UNION = 128;
  static final short INNER = 1, LEFT = 2, RIGHT = 3;
  static final short P_TEXT = 10, P_LONG = 4, P_DATE = 8, P_DOUBLE = 7, P_CURRENCY = 5;
  static final int TABLES_CONTAINER = 251658241;

  static final Map<Integer, Integer> TYPE_ROW = Map.of(SELECT, 1, MAKETABLE, 2, APPEND, 3, UPDATE, 4,
      DELETE, 5, CROSSTAB, 6, DDL, 7, PASSTHROUGH, 8, UNION, 9);

  /** One saved query: its MSysQueries rows, built in the order Access writes them. */
  static final class Q {
    final String name;
    final int kind;
    final List<Object[]> rows = new ArrayList<>(); // attribute, expression, flag, extra, name1, name2
    String typeName1, typeName2, typeExpr;
    short flags = 0;
    boolean hidden = false;

    Q(String name, int kind) { this.name = name; this.kind = kind; }

    Q into(String table) { typeName1 = table; return this; }
    Q intoRemote(String table, String path) { typeName1 = table; typeName2 = path; return this; }
    Q connect(String odbc, String sql) { typeName1 = odbc; typeExpr = sql; return this; }
    Q distinct() { flags |= 0x02; return this; }
    Q star() { flags |= 0x01; return this; }
    Q top(int n) { flags |= 0x10; add(FLAG + 100, null, null, n, null, null); return this; }
    Q hidden() { hidden = true; return this; }
    Q param(String name, short type) { return add(PARAM, null, type, type == P_TEXT ? 255 : 0, name, null); }
    Q remote(String path) { return add(REMOTEDB, null, null, null, path, null); }
    Q from(String table) { return add(TABLE, null, null, null, table, null); }
    Q from(String table, String alias) { return add(TABLE, null, null, null, table, alias); }
    Q fromIn(String table, String path) { return add(TABLE, path, null, null, table, null); }
    Q col(String expr) { return add(COLUMN, expr, null, null, null, null); }
    Q col(String expr, String alias) { return add(COLUMN, expr, null, null, alias, null); }
    /** Append from a SELECT: a column and the target column it goes to. */
    Q value(String expr, String target) { return add(COLUMN, expr, null, null, null, target); }
    /** Append with VALUES (...): a literal value and its target column. */
    Q literal(String expr, String target) { return add(COLUMN, expr, (short) 0x8000, null, null, target); }
    /** Update: SET target = expr. */
    Q set(String target, String expr) { return add(COLUMN, expr, null, null, null, target); }
    /** Crosstab: flag 1 marks the PIVOT column, 2 a row heading, 0 the value. */
    Q pivot(String expr) { return add(COLUMN, expr, (short) 1, null, null, null); }
    Q rowHeading(String expr, String alias) { return add(COLUMN, expr, (short) 2, null, alias, null); }
    Q join(String left, String right, short type, String on) { return add(JOIN, on, type, null, left, right); }
    Q where(String expr) { return add(WHERE, expr, null, null, null, null); }
    Q group(String expr) { return add(GROUPBY, expr, null, null, null, null); }
    Q having(String expr) { return add(HAVING, expr, null, null, null, null); }
    Q order(String expr) { return add(ORDERBY, expr, null, null, null, null); }
    Q orderDesc(String expr) { return add(ORDERBY, expr, null, null, "D", null); }
    Q unionPart(int n, String sql) { return add(TABLE, sql, null, null, null, "X7YZ_____" + n); }
    /** A data-definition query keeps its statement in the type row. */
    Q sql(String sql) { typeExpr = sql; return this; }

    private Q add(int attr, String expr, Short flag, Integer extra, String n1, String n2) {
      rows.add(new Object[] { attr, expr, flag, extra, n1, n2 });
      return this;
    }
  }

  static final class Db {
    final String file;
    final Database.FileFormat format;
    final Map<String, List<Object[]>> tables = new LinkedHashMap<>();
    final Map<String, String[]> tableColumns = new LinkedHashMap<>();
    final Map<String, String[]> accessLinks = new LinkedHashMap<>(); // name -> {database, foreignName}
    final Map<String, String[]> otherLinks = new LinkedHashMap<>();  // name -> {type, database, foreignName, connect}
    final List<Q> queries = new ArrayList<>();

    Db(String file, Database.FileFormat format) { this.file = file; this.format = format; }

    /** Columns are "Name:TYPE"; TYPE is LONG, TEXT, MEMO, DOUBLE, MONEY, DATE or BOOLEAN. */
    Db table(String name, String... columns) { tables.put(name, new ArrayList<>()); tableColumns.put(name, columns); return this; }
    Db row(String table, Object... values) { tables.get(table).add(values); return this; }
    Db linkAccess(String name, String database, String foreignName) { accessLinks.put(name, new String[] { database, foreignName }); return this; }
    Db linkExcel(String name, String workbook, String range) {
      String ver = workbook.toLowerCase().endsWith(".xls") ? "Excel 8.0" : "Excel 12.0 Xml";
      otherLinks.put(name, new String[] { "6", workbook, range, ver + ";HDR=YES;IMEX=2;ACCDB=YES;DATABASE=" + workbook });
      return this;
    }
    Db linkText(String name, String folder, String file) {
      otherLinks.put(name, new String[] { "6", folder, file, "Text;DSN=" + file.replace('#', '.') + " Link Specification;FMT=Delimited;HDR=NO;IMEX=2;CharacterSet=65001;DATABASE=" + folder });
      return this;
    }
    Db linkOdbc(String name, String connect, String foreignName) { otherLinks.put(name, new String[] { "4", null, foreignName, connect }); return this; }
    Q query(String name, int kind) { Q q = new Q(name, kind); queries.add(q); return q; }
  }

  // ── Writing ────────────────────────────────────────────────────────────────

  static DataType type(String t) {
    switch (t) {
      case "LONG": return DataType.LONG;
      case "TEXT": return DataType.TEXT;
      case "MEMO": return DataType.MEMO;
      case "DOUBLE": return DataType.DOUBLE;
      case "MONEY": return DataType.MONEY;
      case "DATE": return DataType.SHORT_DATE_TIME;
      case "BOOLEAN": return DataType.BOOLEAN;
      default: throw new IllegalArgumentException(t);
    }
  }

  static void write(Path dir, Db spec, StringBuilder sqlOut) throws IOException {
    File f = dir.resolve(spec.file).toFile();
    f.delete();
    try (Database db = new DatabaseBuilder(f).setFileFormat(spec.format).create()) {
      for (Map.Entry<String, String[]> t : spec.tableColumns.entrySet()) {
        TableBuilder tb = new TableBuilder(t.getKey());
        boolean first = true;
        for (String c : t.getValue()) {
          String[] p = c.split(":");
          ColumnBuilder cb = new ColumnBuilder(p[0], type(p[1]));
          if (first && p[1].equals("LONG")) cb.setAutoNumber(true);
          tb.addColumn(cb);
          if (first) tb.setPrimaryKey(p[0]);
          first = false;
        }
        Table table = tb.toTable(db);
        for (Object[] r : spec.tables.get(t.getKey())) {
          Object[] full = new Object[r.length + 1];
          full[0] = Column.AUTO_NUMBER;
          System.arraycopy(r, 0, full, 1, r.length);
          table.addRow(table.getColumns().get(0).isAutoNumber() ? full : r);
        }
      }
      for (Map.Entry<String, String[]> l : spec.accessLinks.entrySet()) {
        db.createLinkedTable(l.getKey(), l.getValue()[0], l.getValue()[1]);
      }

      Table objects = db.getSystemTable("MSysObjects");
      Table queries = db.getSystemTable("MSysQueries");
      byte[] owner = null;
      for (Row r : objects) if ("MSysQueries".equals(r.getString("Name"))) owner = r.getBytes("Owner");
      Date stamp = new GregorianCalendar(2026, Calendar.MARCH, 2, 9, 30).getTime();
      int nextId = 0x00900000;

      for (Map.Entry<String, String[]> l : spec.otherLinks.entrySet()) {
        String[] v = l.getValue();
        Map<String, Object> row = new HashMap<>();
        row.put("Id", nextId++);
        row.put("ParentId", TABLES_CONTAINER);
        row.put("Name", l.getKey());
        row.put("Type", Short.parseShort(v[0]));
        row.put("DateCreate", stamp);
        row.put("DateUpdate", stamp);
        row.put("Owner", owner);
        row.put("Flags", v[0].equals("4") ? 0x20000000 : 0x00100000);
        row.put("Database", v[1]);
        row.put("ForeignName", v[2]);
        row.put("Connect", v[3]);
        objects.addRowFromMap(row);
      }

      for (Q q : spec.queries) {
        int id = nextId++;
        Map<String, Object> obj = new HashMap<>();
        obj.put("Id", id);
        obj.put("ParentId", TABLES_CONTAINER);
        obj.put("Name", q.name);
        obj.put("Type", (short) 5);
        obj.put("DateCreate", stamp);
        obj.put("DateUpdate", stamp);
        obj.put("Owner", owner);
        obj.put("Flags", q.kind | (q.hidden ? 8 : 0));
        objects.addRowFromMap(obj);

        List<Object[]> rows = new ArrayList<>();
        rows.add(new Object[] { 0, null, null, null, null, null });
        rows.add(new Object[] { (int) TYPE, q.typeExpr, (short) (int) TYPE_ROW.get(q.kind), null, q.typeName1, q.typeName2 });
        rows.add(new Object[] { (int) FLAG, null, q.flags, null, null, null });
        for (Object[] r : q.rows) {
          if ((int) r[0] == FLAG + 100) { // TOP n lives in the flag row's name1
            rows.get(2)[4] = String.valueOf(r[3]);
            continue;
          }
          rows.add(r);
        }
        rows.add(new Object[] { 255, null, null, null, null, null });
        int order = 0;
        for (Object[] r : rows) {
          Map<String, Object> m = new HashMap<>();
          m.put("ObjectId", id);
          m.put("Attribute", (byte) (int) r[0]);
          m.put("Order", new byte[] { 0, 0, 0, (byte) order++ });
          m.put("Expression", r[1]);
          m.put("Flag", r[2]);
          m.put("LvExtra", r[3]);
          m.put("Name1", r[4]);
          m.put("Name2", r[5]);
          queries.addRowFromMap(m);
        }
      }
    }

    // Read the file back: every query must turn into SQL.
    try (Database db = new DatabaseBuilder(f).setReadOnly(true).open()) {
      sqlOut.append("==== ").append(spec.file).append(" ====\n");
      List<Query> qs = new ArrayList<>(db.getQueries());
      qs.sort(Comparator.comparing(Query::getName));
      if (qs.size() != spec.queries.size()) throw new IllegalStateException(spec.file + ": query count");
      for (Query q : qs) {
        String sql = q.toSQLString();
        if (q.getType() == Query.Type.UNKNOWN) throw new IllegalStateException(spec.file + ": " + q.getName() + " did not parse");
        sqlOut.append("-- ").append(q.getName()).append(" (").append(q.getType()).append(")\n")
            .append(sql.replace("\r\n", "\n")).append("\n\n");
      }
    }
  }

  // ── The databases ──────────────────────────────────────────────────────────

  /** A claims system split the way Access apps usually are: data in a back end, queries in a front end. */
  static Db claimsBackEnd() {
    Db d = new Db("Claims_BE.accdb", Database.FileFormat.V2016);
    d.table("tblPolicy", "PolicyID:LONG", "PolicyNo:TEXT", "Insured:TEXT", "LOB:TEXT", "EffDate:DATE", "Premium:MONEY", "State:TEXT");
    d.table("tblClaim", "ClaimID:LONG", "ClaimNo:TEXT", "PolicyID:LONG", "LossDate:DATE", "ReportDate:DATE", "Status:TEXT", "AdjusterID:LONG", "CauseCode:TEXT");
    d.table("tblPayment", "PaymentID:LONG", "ClaimID:LONG", "PayDate:DATE", "PayType:TEXT", "Amount:MONEY");
    d.table("tblReserve", "ReserveID:LONG", "ClaimID:LONG", "AsOf:DATE", "CaseReserve:MONEY", "IBNRLoad:DOUBLE");
    d.table("tblAdjuster", "AdjusterID:LONG", "AdjusterName:TEXT", "Office:TEXT", "Authority:MONEY");
    d.table("tlkpCause", "CauseID:LONG", "CauseCode:TEXT", "CauseDesc:TEXT", "Catastrophe:BOOLEAN");
    d.table("Claim Notes", "NoteID:LONG", "ClaimID:LONG", "NoteDate:DATE", "Note:MEMO");
    Date d1 = date(2024, 1, 15), d2 = date(2024, 6, 3), d3 = date(2025, 2, 20);
    d.row("tblPolicy", "AU-10001", "Harbor Freight Lines", "Auto", d1, 48200.0, "NJ");
    d.row("tblPolicy", "GL-20417", "Maple Street Bakery", "GL", d2, 6150.0, "PA");
    d.row("tblPolicy", "PR-33012", "Ridgeview Apartments", "Property", d3, 91800.0, "NY");
    d.row("tblClaim", "C-24-0001", 1, d2, d2, "Open", 1, "COLL");
    d.row("tblClaim", "C-24-0002", 2, d2, d3, "Closed", 2, "SLIP");
    d.row("tblClaim", "C-25-0003", 3, d3, d3, "Open", 1, "WIND");
    d.row("tblPayment", 1, d3, "Indemnity", 12500.0);
    d.row("tblPayment", 2, d3, "Expense", 1800.0);
    d.row("tblPayment", 3, d3, "Indemnity", 145000.0);
    d.row("tblReserve", 1, d3, 30000.0, 1.08);
    d.row("tblReserve", 3, d3, 210000.0, 1.15);
    d.row("tblAdjuster", "R. Okafor", "Newark", 250000.0);
    d.row("tblAdjuster", "J. Lindqvist", "Philadelphia", 100000.0);
    d.row("tlkpCause", "COLL", "Collision", false);
    d.row("tlkpCause", "SLIP", "Slip and fall", false);
    d.row("tlkpCause", "WIND", "Windstorm", true);
    d.row("Claim Notes", 1, d3, "Recorded statement taken.");
    return d;
  }

  static Db claimsFrontEnd() {
    String be = "\\\\fileserver\\Claims\\Data\\Claims_BE.accdb";
    Db d = new Db("Claims_FE.accdb", Database.FileFormat.V2016);
    for (String t : new String[] { "tblPolicy", "tblClaim", "tblPayment", "tblReserve", "tblAdjuster", "tlkpCause", "Claim Notes" }) {
      d.linkAccess(t, be, t);
    }
    // Development factors kept by the actuaries in Excel
    d.linkExcel("xlsExposure", "C:\\Actuarial\\Reserving\\Claims-Data.xlsx", "Exposure$");
    d.linkExcel("xlsLedger", "C:\\Actuarial\\Reserving\\Claims-Data.xlsx", "Ledger$A1:K5000");
    // Local tables the front end fills and clears
    d.table("tmpClaimSummary", "RowID:LONG", "ClaimID:LONG", "LOB:TEXT", "Paid:MONEY", "CaseReserve:MONEY", "Incurred:MONEY", "Ultimate:MONEY");
    d.table("tblParams", "ParamID:LONG", "ParamName:TEXT", "ParamValue:TEXT");
    d.row("tblParams", "ValuationDate", "2025-12-31");
    d.row("tblParams", "LargeLossThreshold", "100000");

    d.query("qryOpenClaims", SELECT)
        .from("tblClaim").from("tblPolicy").from("tblAdjuster")
        .join("tblClaim", "tblPolicy", INNER, "(tblClaim.PolicyID = tblPolicy.PolicyID)")
        .join("tblClaim", "tblAdjuster", LEFT, "(tblClaim.AdjusterID = tblAdjuster.AdjusterID)")
        .col("tblClaim.ClaimID").col("tblClaim.ClaimNo").col("tblPolicy.PolicyNo").col("tblPolicy.LOB")
        .col("tblClaim.LossDate").col("tblAdjuster.AdjusterName")
        .where("(((tblClaim.Status)=\"Open\"))")
        .order("tblClaim.LossDate");
    d.query("qryPaidByClaim", SELECT)
        .from("tblPayment")
        .col("tblPayment.ClaimID").col("Sum(tblPayment.Amount)", "Paid")
        .group("tblPayment.ClaimID");
    d.query("qryLatestReserve", SELECT)
        .from("tblReserve", "r")
        .col("r.ClaimID").col("r.CaseReserve").col("r.IBNRLoad")
        .where("(((r.AsOf)=(SELECT Max(AsOf) FROM tblReserve AS r2 WHERE r2.ClaimID = r.ClaimID)))");
    d.query("qryIncurred", SELECT)
        .from("qryOpenClaims").from("qryPaidByClaim").from("qryLatestReserve")
        .join("qryOpenClaims", "qryPaidByClaim", LEFT, "(qryOpenClaims.ClaimID = qryPaidByClaim.ClaimID)")
        .join("qryOpenClaims", "qryLatestReserve", LEFT, "(qryOpenClaims.ClaimID = qryLatestReserve.ClaimID)")
        .col("qryOpenClaims.ClaimID").col("qryOpenClaims.LOB").col("Year([LossDate])", "AccYear")
        .col("Nz([Paid],0)", "PaidToDate").col("Nz([CaseReserve],0)", "CaseRes")
        .col("[PaidToDate]+[CaseRes]", "Incurred");
    d.query("qryIncurredByYear_Crosstab", CROSSTAB)
        .from("qryIncurred")
        .rowHeading("qryIncurred.LOB", "LOB")
        .pivot("qryIncurred.AccYear")
        .col("Sum(qryIncurred.Incurred)", "SumOfIncurred")
        .group("qryIncurred.LOB").group("qryIncurred.AccYear");
    d.query("qryUltimate", SELECT)
        .from("qryIncurred").from("xlsExposure")
        .join("qryIncurred", "xlsExposure", LEFT, "(qryIncurred.LOB = xlsExposure.LOB) AND (qryIncurred.AccYear = xlsExposure.AY)")
        .col("qryIncurred.ClaimID").col("qryIncurred.LOB").col("qryIncurred.Incurred")
        .col("[Incurred]*Nz(DLookUp(\"IBNRLoad\",\"qryLatestReserve\",\"ClaimID=\" & [ClaimID]),1)", "Ultimate");
    d.query("qryLargeLosses", SELECT)
        .param("[Threshold]", P_CURRENCY)
        .from("tblClaim")
        .col("tblClaim.ClaimNo").col("tblClaim.Status")
        .col("DSum(\"Amount\",\"tblPayment\",\"ClaimID=\" & [ClaimID])", "TotalPaid")
        .where("(((tblClaim.ClaimID) In (SELECT ClaimID FROM tblPayment GROUP BY ClaimID HAVING Sum(Amount) > [Threshold])))");
    d.query("qryCatClaims", SELECT)
        .from("tblClaim").from("tlkpCause")
        .join("tblClaim", "tlkpCause", INNER, "(tblClaim.CauseCode = tlkpCause.CauseCode)")
        .col("tblClaim.*")
        .where("(((tlkpCause.Catastrophe)=True))");
    d.query("qryAllTransactions_Union", UNION)
        .unionPart(1, "SELECT ClaimID, PayDate AS TxnDate, Amount, \"Payment\" AS TxnType FROM tblPayment")
        .unionPart(2, "SELECT ClaimID, AsOf, CaseReserve, \"Reserve\" FROM [tblReserve] WHERE CaseReserve <> 0 ORDER BY 1");
    d.query("qryClaimNotes_Recent", SELECT)
        .top(50)
        .from("Claim Notes", "n").from("qryOpenClaims")
        .join("n", "qryOpenClaims", INNER, "(n.ClaimID = qryOpenClaims.ClaimID)")
        .col("qryOpenClaims.ClaimNo").col("n.NoteDate").col("n.Note")
        .orderDesc("n.NoteDate");
    // Monthly refresh macro runs these in order: clear, append, update, archive
    d.query("qdel_ClaimSummary", DELETE)
        .from("tmpClaimSummary")
        .col("tmpClaimSummary.*");
    d.query("qapp_ClaimSummary", APPEND).into("tmpClaimSummary")
        .from("qryUltimate").from("qryPaidByClaim")
        .join("qryUltimate", "qryPaidByClaim", LEFT, "(qryUltimate.ClaimID = qryPaidByClaim.ClaimID)")
        .value("qryUltimate.ClaimID", "ClaimID").value("qryUltimate.LOB", "LOB")
        .value("qryPaidByClaim.Paid", "Paid").value("qryUltimate.Incurred", "Incurred")
        .value("qryUltimate.Ultimate", "Ultimate");
    d.query("qupd_ReserveLoad", UPDATE)
        .from("tblReserve").from("tmpClaimSummary")
        .join("tblReserve", "tmpClaimSummary", INNER, "(tblReserve.ClaimID = tmpClaimSummary.ClaimID)")
        .set("tblReserve.IBNRLoad", "[tmpClaimSummary].[Ultimate]/[tmpClaimSummary].[Incurred]")
        .where("(((tmpClaimSummary.Incurred)<>0) AND ((tblReserve.AsOf)=CDate(DLookUp(\"ParamValue\",\"tblParams\",\"ParamName='ValuationDate'\"))))");
    d.query("qmak_ClosedClaimsArchive", MAKETABLE).into("tblClaimArchive_2025")
        .from("tblClaim")
        .col("tblClaim.*")
        .where("(((tblClaim.Status)=\"Closed\") AND ((Year([ReportDate]))=2025))");
    d.query("qapp_ArchiveToHistory", APPEND).intoRemote("tblClaimHistory", "\\\\fileserver\\Claims\\Archive\\ClaimsHistory.accdb")
        .from("tblClaimArchive_2025")
        .value("tblClaimArchive_2025.ClaimID", "ClaimID").value("tblClaimArchive_2025.ClaimNo", "ClaimNo");
    d.query("qryLedgerCheck", SELECT)
        .from("xlsLedger").from("qryPaidByClaim")
        .join("xlsLedger", "qryPaidByClaim", LEFT, "(xlsLedger.[Claim ID] = qryPaidByClaim.ClaimID)")
        .col("xlsLedger.[Claim ID]").col("xlsLedger.Paid", "LedgerPaid").col("qryPaidByClaim.Paid", "SystemPaid")
        .where("(((Abs(Nz([xlsLedger].[Paid],0)-Nz([qryPaidByClaim].[Paid],0)))>0.01))");
    // Record source of frmClaim, saved by Access as a hidden query
    d.query("~sq_ffrmClaim", SELECT).hidden()
        .from("tblClaim").col("tblClaim.*");
    return d;
  }

  /** An older .mdb (Access 2000 format) for a member mailing list, with a link to an old .xls. */
  static Db legacyMembership() {
    Db d = new Db("Membership.mdb", Database.FileFormat.V2000);
    d.table("Members", "MemberID:LONG", "FirstName:TEXT", "LastName:TEXT", "Address:TEXT", "City:TEXT", "Zip:TEXT", "Joined:DATE", "Active:BOOLEAN");
    d.table("Dues", "DuesID:LONG", "MemberID:LONG", "Year:LONG", "Amount:MONEY", "PaidOn:DATE");
    d.table("Events", "EventID:LONG", "EventName:TEXT", "EventDate:DATE");
    d.table("Attendance", "AttendanceID:LONG", "EventID:LONG", "MemberID:LONG");
    d.table("MailingLabels", "LabelID:LONG", "FullName:TEXT", "Address:TEXT", "CityZip:TEXT");
    d.row("Members", "Ada", "Moreno", "12 Elm St", "Dover", "07801", date(2019, 4, 2), true);
    d.row("Members", "Tomas", "Reyes", "4 Oak Ave", "Dover", "07801", date(2021, 9, 14), false);
    d.row("Dues", 1, 2025, 40.0, date(2025, 1, 10));
    d.linkExcel("Donations_xls", "C:\\My Documents\\Club\\Donations 2003.xls", "Sheet1$");
    d.query("Active Members", SELECT).distinct()
        .from("Members")
        .col("Members.MemberID").col("[FirstName] & \" \" & [LastName]", "FullName").col("Members.City")
        .where("(((Members.Active)=Yes))")
        .order("Members.LastName");
    d.query("Unpaid Dues", SELECT)
        .param("[Which year?]", P_LONG)
        .from("Active Members").from("Dues")
        .join("Active Members", "Dues", LEFT, "([Active Members].MemberID = Dues.MemberID) AND (Dues.Year = [Which year?])")
        .col("[Active Members].FullName").col("[Active Members].City")
        .where("(((Dues.DuesID) Is Null))");
    d.query("Make Labels", MAKETABLE).into("MailingLabels")
        .from("Active Members").from("Members")
        .join("Active Members", "Members", INNER, "([Active Members].MemberID = Members.MemberID)")
        .col("[Active Members].FullName").col("Members.Address").col("[City] & \" \" & [Zip]", "CityZip");
    d.query("Event Turnout", SELECT)
        .from("Events").from("Attendance")
        .join("Events", "Attendance", LEFT, "(Events.EventID = Attendance.EventID)")
        .col("Events.EventName").col("Count(Attendance.MemberID)", "Attendees")
        .group("Events.EventName")
        .having("(((Count(Attendance.MemberID))>0))");
    d.query("Donors Who Are Members", SELECT)
        .from("Donations_xls", "d").from("Members", "m")
        .join("d", "m", INNER, "(d.[Last Name] = m.LastName)")
        .col("m.MemberID").col("d.Amount");
    d.query("Deactivate Lapsed", UPDATE)
        .from("Members")
        .set("Members.Active", "No")
        .where("(((Members.MemberID) Not In (SELECT MemberID FROM Dues WHERE Year >= Year(Date())-1)))");
    return d;
  }

  /** A month-end loader: pulls from SQL Server, a CSV drop and an Excel export into a staging database. */
  static Db glWarehouse() {
    Db d = new Db("GL_Warehouse.accdb", Database.FileFormat.V2016);
    String odbc = "ODBC;DRIVER=ODBC Driver 17 for SQL Server;SERVER=FINSQL01;Trusted_Connection=Yes;APP=Microsoft Office;DATABASE=Finance;";
    d.linkOdbc("dbo_GL_Account", odbc, "dbo.GL_Account");
    d.linkOdbc("dbo_GL_Journal", odbc, "dbo.GL_Journal");
    d.linkOdbc("dbo_CostCenter", odbc, "dbo.CostCenter");
    d.linkText("txtBankFeed", "C:\\Finance\\Drops", "bank_feed#csv");
    d.linkExcel("xlsGLExport", "C:\\Finance\\FY2026\\Actuals-FY2026.xlsx", "GL Export$");
    d.table("stgJournal", "StgID:LONG", "Period:TEXT", "Account:TEXT", "CostCenter:TEXT", "Amount:DOUBLE", "Source:TEXT");
    d.table("stgBank", "StgID:LONG", "TxnDate:DATE", "Description:TEXT", "Amount:DOUBLE");
    d.table("mapAccount", "MapID:LONG", "Account:TEXT", "ReportLine:TEXT", "Sign:LONG");
    d.table("factBalance", "FactID:LONG", "Period:TEXT", "ReportLine:TEXT", "CostCenter:TEXT", "Amount:DOUBLE");
    d.table("logLoad", "LogID:LONG", "Step:TEXT", "RunAt:DATE", "RowsAffected:LONG");
    d.row("mapAccount", "4000", "Revenue", -1);
    d.row("mapAccount", "5000", "Cost of sales", 1);
    d.row("mapAccount", "6100", "Salaries", 1);

    d.query("01_del_stgJournal", DELETE).from("stgJournal").col("stgJournal.*");
    d.query("02_app_stgJournal_SQL", APPEND).into("stgJournal")
        .from("dbo_GL_Journal").from("dbo_GL_Account")
        .join("dbo_GL_Journal", "dbo_GL_Account", INNER, "(dbo_GL_Journal.AccountKey = dbo_GL_Account.AccountKey)")
        .value("dbo_GL_Journal.Period", "Period").value("dbo_GL_Account.AccountNo", "Account")
        .value("dbo_GL_Journal.CostCenter", "CostCenter").value("dbo_GL_Journal.Amount", "Amount")
        .value("\"SQL\"", "Source")
        .where("(((dbo_GL_Journal.Period)=[Forms]![frmLoad]![txtPeriod]))");
    d.query("03_app_stgJournal_Excel", APPEND).into("stgJournal")
        .from("xlsGLExport")
        .value("xlsGLExport.Period", "Period").value("xlsGLExport.Account", "Account")
        .value("xlsGLExport.[Cost Centre]", "CostCenter").value("xlsGLExport.Amount", "Amount")
        .value("\"Excel\"", "Source");
    d.query("04_del_stgBank", DELETE).from("stgBank").col("stgBank.*");
    d.query("05_app_stgBank", APPEND).into("stgBank")
        .from("txtBankFeed")
        .value("CDate([txtBankFeed].[F1])", "TxnDate").value("txtBankFeed.F2", "Description").value("CDbl([txtBankFeed].[F3])", "Amount");
    d.query("06_upd_FlipSigns", UPDATE)
        .from("stgJournal").from("mapAccount")
        .join("stgJournal", "mapAccount", INNER, "(stgJournal.Account = mapAccount.Account)")
        .set("stgJournal.Amount", "[stgJournal].[Amount]*[mapAccount].[Sign]");
    d.query("07_qryJournalMapped", SELECT)
        .from("stgJournal").from("mapAccount").from("dbo_CostCenter")
        .join("stgJournal", "mapAccount", LEFT, "(stgJournal.Account = mapAccount.Account)")
        .join("stgJournal", "dbo_CostCenter", LEFT, "(stgJournal.CostCenter = dbo_CostCenter.Code)")
        .col("stgJournal.Period").col("Nz([ReportLine],\"Unmapped\")", "Line").col("dbo_CostCenter.Name", "CostCenter")
        .col("Sum(stgJournal.Amount)", "Total")
        .group("stgJournal.Period").group("Nz([ReportLine],\"Unmapped\")").group("dbo_CostCenter.Name");
    d.query("08_app_factBalance", APPEND).into("factBalance")
        .from("07_qryJournalMapped")
        .value("[07_qryJournalMapped].Period", "Period").value("[07_qryJournalMapped].Line", "ReportLine")
        .value("[07_qryJournalMapped].CostCenter", "CostCenter").value("[07_qryJournalMapped].Total", "Amount");
    d.query("09_app_logLoad", APPEND).into("logLoad")
        .literal("\"factBalance\"", "Step").literal("Now()", "RunAt")
        .literal("DCount(\"*\",\"factBalance\")", "RowsAffected");
    d.query("qryUnmappedAccounts", SELECT)
        .from("stgJournal")
        .col("stgJournal.Account")
        .where("(((stgJournal.Account) Not In (SELECT Account FROM mapAccount)))")
        .group("stgJournal.Account");
    d.query("qryBankRec", SELECT)
        .from("stgBank", "b")
        .col("b.TxnDate").col("b.Amount")
        .col("(SELECT Sum(Amount) FROM stgJournal WHERE Account = \"1010\")", "BookCash");
    d.query("qptGLTrialBalance", PASSTHROUGH)
        .connect(odbc, "EXEC dbo.usp_TrialBalance @Period = '2026-11';");
    d.query("qptOpenPOs", PASSTHROUGH)
        .connect(odbc, "SELECT po.PONumber, po.Vendor, SUM(l.Amount) AS Open\nFROM dbo.PurchaseOrder AS po\n  INNER JOIN dbo.POLine AS l ON l.POID = po.POID\nWHERE po.Status = 'Open'\nGROUP BY po.PONumber, po.Vendor;");
    d.query("qddl_IndexFact", DDL)
        .sql("CREATE INDEX idxPeriodLine ON factBalance (Period, ReportLine);");
    d.query("qryFactVsSQL", SELECT)
        .from("factBalance").from("qptGLTrialBalance")
        .join("factBalance", "qptGLTrialBalance", LEFT, "(factBalance.ReportLine = qptGLTrialBalance.Line)")
        .col("factBalance.ReportLine").col("factBalance.Amount").col("qptGLTrialBalance.Balance");
    d.query("qryBudgetFile", SELECT)
        .fromIn("Budget", "C:\\Finance\\FY2026\\Budget.accdb")
        .col("Budget.*");
    return d;
  }

  /** A front end that grew for years: 40 source tables and 300 queries in layers of reports on reports. */
  static Db large() {
    Db d = new Db("Reporting_Large.accdb", Database.FileFormat.V2016);
    int tables = 40, layers = 6, perLayer = 50;
    for (int t = 0; t < tables; t++) d.table(String.format("tblSource%02d", t), "ID:LONG", "Key:TEXT", "Amount:DOUBLE");
    Random rnd = new Random(31);
    List<String> previous = new ArrayList<>();
    for (int t = 0; t < tables; t++) previous.add(String.format("tblSource%02d", t));
    for (int layer = 1; layer <= layers; layer++) {
      List<String> current = new ArrayList<>();
      for (int i = 0; i < perLayer; i++) {
        String name = String.format("qryL%d_%02d", layer, i);
        String a = previous.get(rnd.nextInt(previous.size()));
        String b = previous.get(rnd.nextInt(previous.size()));
        Q q = d.query(name, SELECT).from(a);
        if (!b.equals(a)) {
          q.from(b).join(a, b, LEFT, "(" + a + ".Key = " + b + ".Key)");
        }
        q.col(a + ".Key").col("Sum(" + a + ".Amount)", "Total").group(a + ".Key");
        current.add(name);
      }
      previous = current;
    }
    return d;
  }

  static Date date(int y, int m, int dd) { return new GregorianCalendar(y, m - 1, dd).getTime(); }

  public static void main(String[] args) throws Exception {
    Path out = Paths.get(args.length > 0 ? args[0] : "tests/fixtures/access");
    Map<String, Db[]> sets = new LinkedHashMap<>();
    sets.put("claims-system", new Db[] { claimsBackEnd(), claimsFrontEnd() });
    sets.put("membership", new Db[] { legacyMembership() });
    sets.put("gl-warehouse", new Db[] { glWarehouse() });
    sets.put("large", new Db[] { large() });
    StringBuilder sql = new StringBuilder();
    for (Map.Entry<String, Db[]> s : sets.entrySet()) {
      Path dir = out.resolve(s.getKey());
      Files.createDirectories(dir);
      for (Db db : s.getValue()) {
        write(dir, db, sql);
        System.out.println(s.getKey() + "/" + db.file + ": " + db.tableColumns.size() + " tables, "
            + (db.accessLinks.size() + db.otherLinks.size()) + " links, " + db.queries.size() + " queries");
      }
    }
    Files.write(out.resolve("expected-sql.txt"), sql.toString().getBytes(StandardCharsets.UTF_8));
  }
}
