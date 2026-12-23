/**
 * WHERE parts of the Cat6 trip queries (the date range, and the factory when `factory` is not null) with their
 * replacements. The queries use their filter twice, so the replacements come twice.
 */
export const buildCat6Filter = (
  dateFrom: string,
  dateTo: string,
  factory: string | null,
) => {
  const replacements: string[] = [];
  let where = '';

  if (dateFrom && dateTo) {
    where += ` AND CONVERT(VARCHAR ,chb.CreatedAt ,23) BETWEEN ? AND ?`;
    replacements.push(dateFrom, dateTo);
  }

  if (factory !== null) {
    where += ` AND chb.DOC_NBR LIKE ?`;
    replacements.push(`%${factory}%`);
  }

  return { where, replacements: [...replacements, ...replacements] };
};

/**
 * SQL of the Cat6 business trips (UOF database): one row per traveler with the merged itinerary.
 * Dept: the HRIS form of LHG / JZS / LVL first, then the BPM / HRIS lookups of #DeptLookup.
 * `where` is appended (twice) to the filters; `orderBy` is the first ORDER BY term (column + direction).
 */
export const buildCat6TripQuery = (
  where: string,
  orderBy = 'tr.CreatedAt ASC',
) => {
  const docNbrPatterns = `(chb.DOC_NBR LIKE 'LYV-HR-BT%'
                 OR chb.DOC_NBR LIKE 'LHG-SUGG%'
                 OR chb.DOC_NBR LIKE 'LVL-HR-BTF%'
                 OR chb.DOC_NBR LIKE 'LVL-ODBT%'
                 OR chb.DOC_NBR LIKE 'LYM-HR-BT%'
                 OR chb.DOC_NBR LIKE 'JZS-SUGG%'
                 OR chb.DOC_NBR LIKE 'JAZ_BizTrip%')`;
  // SQL Server rejects a column that is listed twice in ORDER BY
  const tieBreakers = /^(tr\.)?DOC_NBR\b/i.test(orderBy)
    ? 'tr.TravelerOrder'
    : 'tr.DOC_NBR ,tr.TravelerOrder';
  return `
IF OBJECT_ID('tempdb..#Travelers')    IS NOT NULL DROP TABLE #Travelers;
IF OBJECT_ID('tempdb..#RouteNodes')   IS NOT NULL DROP TABLE #RouteNodes;
IF OBJECT_ID('tempdb..#AccomSeq')     IS NOT NULL DROP TABLE #AccomSeq;
IF OBJECT_ID('tempdb..#StopSeq')      IS NOT NULL DROP TABLE #StopSeq;
IF OBJECT_ID('tempdb..#Legs')         IS NOT NULL DROP TABLE #Legs;
IF OBJECT_ID('tempdb..#Itinerary')    IS NOT NULL DROP TABLE #Itinerary;
IF OBJECT_ID('tempdb..#DeptDistinct') IS NOT NULL DROP TABLE #DeptDistinct;
IF OBJECT_ID('tempdb..#DeptLookup')   IS NOT NULL DROP TABLE #DeptLookup;
IF OBJECT_ID('tempdb..#HrDept')       IS NOT NULL DROP TABLE #HrDept;

SELECT  *
INTO    #Travelers
FROM
(
    SELECT  chb.*
           ,chb.UserCreate          AS TravelerID
           ,0                       AS TravelerOrder
    FROM    CDS_HRBUSS_BusTripData chb
    WHERE   chb.BPMStatus = 'F'
            AND (
                    chb.AssisstedIDs IS NULL
                    OR LTRIM(RTRIM(chb.AssisstedIDs))=''
                )
            AND ${docNbrPatterns}
            ${where}

    UNION ALL

    SELECT  chb.*
           ,LTRIM(RTRIM(t.v.value('.' ,'nvarchar(50)'))) AS TravelerID
           ,ROW_NUMBER() OVER(
                PARTITION BY chb.TripID
                ORDER BY(
                    SELECT NULL
                )
            )  AS TravelerOrder
    FROM    CDS_HRBUSS_BusTripData chb
            CROSS APPLY (
        SELECT CAST(
                    '<x>'
                   +REPLACE(REPLACE(chb.AssisstedIDs ,',' ,'$') ,'$' ,'</x><x>')
                   +'</x>' AS XML
                ) AS DATA
    )         AS s
    CROSS APPLY s.data.nodes('/x') AS t(v)
    WHERE   chb.BPMStatus = 'F'
            AND chb.AssisstedIDs IS NOT NULL
            AND LTRIM(RTRIM(chb.AssisstedIDs))<>''
            AND LTRIM(RTRIM(t.v.value('.' ,'nvarchar(50)')))<>''
            AND ${docNbrPatterns}
            ${where}
) AS trUnion;

CREATE CLUSTERED INDEX IX_Travelers_Key
    ON #Travelers (DOC_NBR, TravelerID, TravelerOrder);

SELECT  tr.DOC_NBR
       ,tr.TravelerID
       ,tr.TravelerOrder
       ,CAST(r.[key] AS INT)                       AS NodeIdx
       ,JSON_VALUE(r.value, '$.AddressName')       AS AddressName
       ,JSON_VALUE(r.value, '$.AddressDetail')     AS AddressDetail
       ,JSON_VALUE(r.value, '$.Transport')         AS Transport
       ,COALESCE(JSON_VALUE(r.value, '$.From'), '') AS AirFrom
       ,COALESCE(JSON_VALUE(r.value, '$.To'), '')   AS AirTo
       ,CASE WHEN LOWER(ISNULL(COALESCE(JSON_VALUE(r.value, '$.isAirport')
                                        ,JSON_VALUE(r.value, '$.IsAirport')), 'false'))
                  IN ('true', '1')
             THEN 1 ELSE 0 END                       AS IsAirport
INTO    #RouteNodes
FROM    #Travelers tr
        CROSS APPLY OPENJSON(NULLIF(LTRIM(RTRIM(tr.Routes)), '')) AS r
WHERE   ISJSON(tr.Routes) = 1;

CREATE CLUSTERED INDEX IX_RouteNodes_Key
    ON #RouteNodes (DOC_NBR, TravelerID, TravelerOrder, NodeIdx);

SELECT  tr.DOC_NBR
       ,tr.TravelerID
       ,tr.TravelerOrder
       ,ROW_NUMBER() OVER (PARTITION BY tr.DOC_NBR, tr.TravelerID, tr.TravelerOrder
                           ORDER BY CAST(a.[key] AS INT))   AS AccomIdx
       ,JSON_VALUE(a.value, '$.type')                       AS StayType
       ,JSON_VALUE(a.value, '$.address')                    AS StayAddress
       ,TRY_CONVERT(INT, JSON_VALUE(a.value, '$.nights'))    AS StayNights
       ,CASE WHEN LOWER(ISNULL(JSON_VALUE(a.value, '$.isSameAsAbove'), 'false')) IN ('true', '1')
             THEN 1 ELSE 0 END                               AS SameAsAbove
INTO    #AccomSeq
FROM    #Travelers tr
        CROSS APPLY OPENJSON(NULLIF(LTRIM(RTRIM(tr.Accommodation)), '')) AS a
WHERE   ISJSON(tr.Accommodation) = 1;

CREATE CLUSTERED INDEX IX_AccomSeq_Key
    ON #AccomSeq (DOC_NBR, TravelerID, TravelerOrder, AccomIdx);

SELECT  s.*
       ,ROW_NUMBER() OVER (PARTITION BY s.DOC_NBR, s.TravelerID, s.TravelerOrder
                           ORDER BY s.NodeIdx, s.SubIdx)    AS StopIdx
INTO    #StopSeq
FROM
(
    SELECT  rn.DOC_NBR, rn.TravelerID, rn.TravelerOrder
           ,rn.NodeIdx
           ,0                                               AS SubIdx
           ,COALESCE(NULLIF(LTRIM(RTRIM(rn.AddressDetail)), ''), rn.AddressName, '') AS StopName
           ,ISNULL(rn.Transport, '')                         AS LeaveBy
    FROM    #RouteNodes rn
    WHERE   rn.IsAirport = 0

    UNION ALL

    SELECT  rn.DOC_NBR, rn.TravelerID, rn.TravelerOrder
           ,rn.NodeIdx
           ,0                                               AS SubIdx
           ,rn.AirFrom                                       AS StopName
           ,N'Flight'                                        AS LeaveBy
    FROM    #RouteNodes rn
    WHERE   rn.IsAirport = 1
            AND NULLIF(LTRIM(RTRIM(rn.AirFrom)), '') IS NOT NULL

    UNION ALL

    SELECT  rn.DOC_NBR, rn.TravelerID, rn.TravelerOrder
           ,rn.NodeIdx
           ,1                                               AS SubIdx
           ,rn.AirTo                                         AS StopName
           ,NULL                                             AS LeaveBy
    FROM    #RouteNodes rn
    WHERE   rn.IsAirport = 1
            AND NULLIF(LTRIM(RTRIM(rn.AirTo)), '') IS NOT NULL
) s;

CREATE CLUSTERED INDEX IX_StopSeq_Key
    ON #StopSeq (DOC_NBR, TravelerID, TravelerOrder, StopIdx);

SELECT  lr.DOC_NBR, lr.TravelerID, lr.TravelerOrder
       ,ROW_NUMBER() OVER (PARTITION BY lr.DOC_NBR, lr.TravelerID, lr.TravelerOrder
                           ORDER BY lr.StopIdx)              AS LegNo
       ,lr.LegFrom
       ,lr.LegTo
       ,lr.LegTransport
INTO    #Legs
FROM
(
    SELECT  cur.DOC_NBR
           ,cur.TravelerID
           ,cur.TravelerOrder
           ,cur.StopIdx
           ,cur.StopName                                    AS LegFrom
           ,nxt.StopName                                    AS LegTo
           ,COALESCE(NULLIF(cur.LeaveBy, ''), NULLIF(nxt.LeaveBy, ''), '') AS LegTransport
    FROM    #StopSeq cur
            JOIN #StopSeq nxt
                 ON  nxt.DOC_NBR       = cur.DOC_NBR
                 AND nxt.TravelerID    = cur.TravelerID
                 AND nxt.TravelerOrder = cur.TravelerOrder
                 AND nxt.StopIdx       = cur.StopIdx + 1
    WHERE   cur.StopName <> nxt.StopName
) lr;

CREATE CLUSTERED INDEX IX_Legs_Key
    ON #Legs (DOC_NBR, TravelerID, TravelerOrder, LegNo);

SELECT  l.DOC_NBR, l.TravelerID, l.TravelerOrder
       ,(
            SELECT  l2.LegNo         AS LegNo
                   ,l2.LegFrom       AS [From]
                   ,l2.LegTo         AS [To]
                   ,l2.LegTransport  AS Transport
                   ,CASE WHEN acc.SameAsAbove = 1 THEN N'sameasabove' ELSE acc.StayType END AS StayType
                   ,acc.StayNights   AS Nights
            FROM    #Legs l2
                    LEFT JOIN #AccomSeq acc
                         ON  acc.DOC_NBR       = l2.DOC_NBR
                         AND acc.TravelerID    = l2.TravelerID
                         AND acc.TravelerOrder = l2.TravelerOrder
                         AND acc.AccomIdx      = l2.LegNo
            WHERE   l2.DOC_NBR       = l.DOC_NBR
                    AND l2.TravelerID    = l.TravelerID
                    AND l2.TravelerOrder = l.TravelerOrder
            ORDER BY l2.LegNo
            FOR JSON PATH, INCLUDE_NULL_VALUES
        )                                                     AS RoutesMerged
INTO    #Itinerary
FROM    #Legs l
GROUP BY l.DOC_NBR, l.TravelerID, l.TravelerOrder;

CREATE CLUSTERED INDEX IX_Itinerary_Key
    ON #Itinerary (DOC_NBR, TravelerID, TravelerOrder);

SELECT DISTINCT
        tr.Factory_User
       ,tr.Departure
       ,tr.TravelerID
INTO    #DeptDistinct
FROM    #Travelers tr;

SELECT  d.Factory_User
       ,d.Departure
       ,d.TravelerID
       ,COALESCE(
            dp.Department_Name COLLATE SQL_Latin1_General_CP1_CI_AS
           ,vwd.GROUP_NAME
           ,(
                SELECT TOP 1 vwd2.GROUP_NAME
                FROM   TB_EB_USER teu2
                        OUTER APPLY (
                    SELECT teed2.GROUP_ID
                    FROM   TB_EB_EMPL_DEP AS teed2
                    WHERE  teed2.USER_GUID = teu2.USER_GUID
                            AND teed2.ORDERS = 0
                ) teed2
                LEFT JOIN vwDepartment_Factory vwd2
                            ON  vwd2.GROUP_ID = teed2.GROUP_ID
                WHERE  teu2.ACCOUNT = ISNULL(d.Factory_User ,'')+d.TravelerID
                        AND vwd2.GROUP_NAME IS NOT NULL
            )
           ,(
                SELECT TOP 1 vwd3.GROUP_NAME
                FROM   TB_EB_USER teu3
                        OUTER APPLY (
                    SELECT teed3.GROUP_ID
                    FROM   TB_EB_EMPL_DEP AS teed3
                    WHERE  teed3.USER_GUID = teu3.USER_GUID
                            AND teed3.ORDERS = 0
                ) teed3
                LEFT JOIN vwDepartment_Factory vwd3
                            ON  vwd3.GROUP_ID = teed3.GROUP_ID
                WHERE  teu3.ACCOUNT = ISNULL(d.Departure ,'')+d.TravelerID
                        AND vwd3.GROUP_NAME IS NOT NULL
            )
           ,(
                SELECT TOP 1 vwd4.GROUP_NAME
                FROM   CDS_FMEval_Employee cfe
                        JOIN TB_EB_USER teu4
                            ON  teu4.ACCOUNT = cfe.BPMAccount
                        OUTER APPLY (
                    SELECT teed4.GROUP_ID
                    FROM   TB_EB_EMPL_DEP AS teed4
                    WHERE  teed4.USER_GUID = teu4.USER_GUID
                            AND teed4.ORDERS = 0
                ) teed4
                LEFT JOIN vwDepartment_Factory vwd4
                            ON  vwd4.GROUP_ID = teed4.GROUP_ID
                WHERE  cfe.EmpID = d.TravelerID
                        AND vwd4.GROUP_NAME IS NOT NULL
            )
           ,(
                SELECT TOP 1 vwd5.GROUP_NAME
                FROM   TB_EB_USER teu5
                        OUTER APPLY (
                    SELECT teed5.GROUP_ID
                    FROM   TB_EB_EMPL_DEP AS teed5
                    WHERE  teed5.USER_GUID = teu5.USER_GUID
                            AND teed5.ORDERS = 0
                ) teed5
                LEFT JOIN vwDepartment_Factory vwd5
                            ON  vwd5.GROUP_ID = teed5.GROUP_ID
                WHERE  teu5.ACCOUNT = d.TravelerID
                        AND vwd5.GROUP_NAME IS NOT NULL
            )
           ,(
                SELECT TOP 1 vwd6.GROUP_NAME
                FROM   TB_EB_USER teu6
                        JOIN TB_EB_EMPL_DEP teed6
                            ON  teed6.USER_GUID = teu6.USER_GUID
                        LEFT JOIN vwDepartment_Factory vwd6
                            ON  vwd6.GROUP_ID = teed6.GROUP_ID
                WHERE  teu6.ACCOUNT = d.TravelerID
                        AND vwd6.GROUP_NAME IS NOT NULL
                ORDER BY
                        teed6.ORDERS
            )
           ,(
                SELECT TOP 1 vwd7.GROUP_NAME
                FROM   TB_EB_USER teu7
                        JOIN TB_EB_EMPL_DEP teed7
                            ON  teed7.USER_GUID = teu7.USER_GUID
                        LEFT JOIN vwDepartment_Factory vwd7
                            ON  vwd7.GROUP_ID = teed7.GROUP_ID
                WHERE  teu7.ACCOUNT LIKE '%'+d.TravelerID
                        AND vwd7.GROUP_NAME IS NOT NULL
                ORDER BY
                        teed7.ORDERS
            )
        )                        AS Dept
INTO    #DeptLookup
FROM    #DeptDistinct d
        OUTER APPLY (
    SELECT TOP 1 teu.USER_GUID
    FROM   TB_EB_USER teu
    WHERE  (
               d.Factory_User IS NOT NULL
               AND teu.ACCOUNT=d.Factory_User+d.TravelerID
           )
           OR (d.Factory_User IS NULL AND teu.ACCOUNT=d.TravelerID)
)                               AS teu
OUTER APPLY (
    SELECT teed.GROUP_ID
    FROM   TB_EB_EMPL_DEP AS teed
    WHERE  teed.USER_GUID = teu.USER_GUID
           AND teed.ORDERS = 0
)                               AS teed
LEFT JOIN vwDepartment_Factory  AS vwd
            ON  vwd.GROUP_ID = teed.GROUP_ID
LEFT JOIN [JZS_HRIS].[HRIS].[dbo].[View_Data_Person] dp
            ON  dp.Person_ID COLLATE SQL_Latin1_General_CP1_CI_AS = d.TravelerID COLLATE SQL_Latin1_General_CP1_CI_AS;

CREATE CLUSTERED INDEX IX_DeptLookup_Key
    ON #DeptLookup (Factory_User, Departure, TravelerID);

-- Department of the traveler as recorded on the form in the HRIS of LHG / JZS / LVL
CREATE TABLE #HrDept (
    DOC_NBR  NVARCHAR(50)  COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL
   ,StaffID  NVARCHAR(50)  COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL
   ,Dept     NVARCHAR(500) COLLATE SQL_Latin1_General_CP1_CI_AS NOT NULL
);

DECLARE @DocFrom NVARCHAR(50) ,@DocTo NVARCHAR(50);

-- LHG-SUGG
SELECT @DocFrom = MIN(DOC_NBR) ,@DocTo = MAX(DOC_NBR) FROM #Travelers WHERE DOC_NBR LIKE 'LHG-SUGG%';
IF @DocFrom IS NOT NULL
    INSERT INTO #HrDept (DOC_NBR ,StaffID ,Dept)
    SELECT LTRIM(RTRIM(s.Bpm_No)) ,LTRIM(RTRIM(s.Employ_ID)) ,LTRIM(RTRIM(s.Employ_Department))
    FROM   [LHG_HRIS].[HRIS].[dbo].[UOF_Suggestion] s
    WHERE  s.Bpm_No BETWEEN @DocFrom AND @DocTo
           AND NULLIF(LTRIM(RTRIM(s.Employ_ID)) ,'') IS NOT NULL
           AND NULLIF(LTRIM(RTRIM(s.Employ_Department)) ,'') IS NOT NULL;

-- JZS-SUGG
SELECT @DocFrom = MIN(DOC_NBR) ,@DocTo = MAX(DOC_NBR) FROM #Travelers WHERE DOC_NBR LIKE 'JZS-SUGG%';
IF @DocFrom IS NOT NULL
    INSERT INTO #HrDept (DOC_NBR ,StaffID ,Dept)
    SELECT LTRIM(RTRIM(s.Bpm_No)) ,LTRIM(RTRIM(s.Employ_ID)) ,LTRIM(RTRIM(s.Employ_Department))
    FROM   [JZS_HRIS].[HRIS].[dbo].[UOF_Suggestion] s
    WHERE  s.Bpm_No BETWEEN @DocFrom AND @DocTo
           AND NULLIF(LTRIM(RTRIM(s.Employ_ID)) ,'') IS NOT NULL
           AND NULLIF(LTRIM(RTRIM(s.Employ_Department)) ,'') IS NOT NULL;

-- LVL-HR-BTF / LVL-ODBT
SELECT @DocFrom = MIN(DOC_NBR) ,@DocTo = MAX(DOC_NBR) FROM #Travelers WHERE DOC_NBR LIKE 'LVL-%';
IF @DocFrom IS NOT NULL
    INSERT INTO #HrDept (DOC_NBR ,StaffID ,Dept)
    SELECT LTRIM(RTRIM(b.FormID)) ,LTRIM(RTRIM(b.StaffID)) ,LTRIM(RTRIM(b.StaffDepartment))
    FROM   [LVL_HRIS].[HRIS_TX2].[dbo].[Data_Business_Travels] b
    WHERE  b.FormID BETWEEN @DocFrom AND @DocTo
           AND NULLIF(LTRIM(RTRIM(b.StaffID)) ,'') IS NOT NULL
           AND NULLIF(LTRIM(RTRIM(b.StaffDepartment)) ,'') IS NOT NULL;

CREATE CLUSTERED INDEX IX_HrDept ON #HrDept (DOC_NBR ,StaffID);

SELECT  tr.TripID
       ,tr.DOC_NBR
       ,tr.Factory
       ,tr.Departure
       ,tr.Destination
       ,tr.TypeTravel
       ,ISNULL(it.RoutesMerged, tr.Routes)  AS Routes
       ,tr.DuringDay
       ,tr.Distance
       ,tr.TotalMoney
       ,tr.Accommodation
       ,tr.CreatedAt
       ,tr.UserCreate
       ,tr.BPMStatus
       ,tr.YN
       ,tr.Factory_User
       ,tr.DateStart
       ,tr.DateEnd
       ,tr.StayNight
       ,tr.AssisstedIDs
       ,tr.TravelerID
       ,tr.TravelerOrder
       ,COALESCE(hd.Dept ,dl.Dept COLLATE SQL_Latin1_General_CP1_CI_AS) AS Dept
       ,COUNT(*) OVER()          AS TotalRow
FROM    #Travelers tr
        LEFT JOIN #Itinerary it
               ON  it.DOC_NBR       = tr.DOC_NBR
               AND it.TravelerID    = tr.TravelerID
               AND it.TravelerOrder = tr.TravelerOrder
        LEFT JOIN #DeptLookup dl
               ON  ISNULL(dl.Factory_User ,'') = ISNULL(tr.Factory_User ,'')
               AND ISNULL(dl.Departure ,'')    = ISNULL(tr.Departure ,'')
               AND dl.TravelerID                = tr.TravelerID
        OUTER APPLY (
     SELECT TOP 1 h.Dept
     FROM   #HrDept h
     WHERE  h.DOC_NBR = tr.DOC_NBR COLLATE SQL_Latin1_General_CP1_CI_AS
            AND (
                    h.StaffID = tr.TravelerID COLLATE SQL_Latin1_General_CP1_CI_AS
                    OR tr.TravelerID COLLATE SQL_Latin1_General_CP1_CI_AS LIKE N'%'+h.StaffID
                )
     ORDER BY
            CASE WHEN h.StaffID = tr.TravelerID COLLATE SQL_Latin1_General_CP1_CI_AS THEN 0 ELSE 1 END
 )                               AS hd
ORDER BY ${orderBy} ,${tieBreakers};

DROP TABLE #Travelers, #RouteNodes, #AccomSeq, #StopSeq, #Legs, #Itinerary, #DeptDistinct, #DeptLookup, #HrDept;`;
};
