async function scrapeTest() {
  await loginAndGetAxios();

  const testSchoolIds = [5300392, 5300322];

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Test Schools");

  sheet.columns = [
    { header: "School ID", key: "schoolId", width: 15 },
    { header: "API Name", key: "apiName", width: 25 },
    { header: "API URL", key: "apiUrl", width: 50 },
    { header: "Full Response (JSON)", key: "response", width: 120 },
  ];

  const fullJson = JSON.stringify(res.data, null, 2);
const safeJson =
  fullJson.length > 30000
    ? fullJson.substring(0, 30000) + " ...TRUNCATED..."
    : fullJson;

sheet.addRow({
  schoolId,
  apiName: apiCall.name,
  apiUrl:
    BASE_URL +
    apiCall.url +
    "?" +
    new URLSearchParams(apiCall.params).toString(),
  response: safeJson,
});


  for (const schoolId of testSchoolIds) {
    console.log(`Fetching school ${schoolId}`);

    const apiCalls = [
      {
        name: "by-year",
        url: `/school/by-year`,
        params: { schoolId, action: 2 },
      },
      {
        name: "report-card",
        url: `/school/report-card`,
        params: { schoolId, yearId: YEAR_ID },
      },
      {
        name: "facility",
        url: `/school/facility`,
        params: { schoolId, yearId: YEAR_ID },
      },
      {
        name: "profile",
        url: `/school/profile`,
        params: { schoolId, yearId: YEAR_ID },
      },
      {
        name: "social-1",
        url: `/getSocialData`,
        params: { flag: 1, schoolId, yearId: YEAR_ID },
      },
      {
        name: "social-2",
        url: `/getSocialData`,
        params: { flag: 2, schoolId, yearId: YEAR_ID },
      },
      {
        name: "social-3",
        url: `/getSocialData`,
        params: { flag: 3, schoolId, yearId: YEAR_ID },
      },
      {
        name: "social-4",
        url: `/getSocialData`,
        params: { flag: 4, schoolId, yearId: YEAR_ID },
      },
      {
        name: "social-5",
        url: `/getSocialData`,
        params: { flag: 5, schoolId, yearId: YEAR_ID },
      },
    ];

    for (const apiCall of apiCalls) {
      try {
        const res = await api.get(apiCall.url, {
          params: apiCall.params,
        });

        sheet.addRow({
          schoolId,
          apiName: apiCall.name,
          apiUrl:
            BASE_URL +
            apiCall.url +
            "?" +
            new URLSearchParams(apiCall.params).toString(),
          response: JSON.stringify(res.data, null, 2),
        });
      } catch (err) {
        sheet.addRow({
          schoolId,
          apiName: apiCall.name,
          apiUrl: "ERROR",
          response: err.message,
        });
      }
    }
  }

  await workbook.xlsx.writeFile("test_two_schools.xlsx");

  console.log("✅ Test file created: test_two_schools.xlsx");
}
