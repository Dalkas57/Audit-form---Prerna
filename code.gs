function doGet() {
  return HtmlService.createHtmlOutputFromFile('new');
}

function submitForm(data) {
  try {
    if (!data) throw new Error("No data received from form");

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Responses");

    const headers = [
      "Timestamp",
      "Interaction Date", "Call Duration", "Quality Score",
      "Staff Email", "Reporting Manager", "User ID", "Interaction ID", "Evaluator Email",
      "Q1 - Introduction & Branding",
      "Q2 - Demonstrated Active Listening",
      "Q3 - Validated Student's Emotions",
      "Q4 - Rate of Speech & Friendly Tone",
      "Q5 - Probed Effectively",
      "Q6 - Established Rapport",
      "Q7 - Smooth Communication",
      "Q8 - Psycho Education & Referrals",
      "Q9 - Structured Session & Set Goals",
      "Q10 - Demonstrated Cultural Humility",
      "Q11 - Summarized Suggestions",
      "Q12 - Documented on NPF",
      "Q13 - Correct Disposition on NPF",
      "Q14 - Reassurance & Confidentiality",
      "Q15 - Ownership & Counselor Competency",
      "Q16 - Follow Closing Script",
      "Q17 - Informed About Survey",
      "T1 - Incorrect/Incomplete Information",
      "T2 - Inappropriate Suggestions",
      "T3 - Routing to Wrong Dept",
      "T4 - Rude Behavior",
      "T5 - Inappropriate/Sarcastic TOV",
      "T6 - Argumentative/Abusive",
      "Areas of Improvement",
      "Key Observations"
    ];

    if (!sheet) {
      sheet = ss.insertSheet("Responses");
      sheet.appendRow(headers);
    }

    sheet.appendRow([
      new Date(),
      data.interactionDate  || "",
      data.callDuration     || "",
      data.qualityScore     || "",
      data.staffEmail       || "",
      data.reportingManager || "",
      data.userId           || "",
      data.interactionId    || "",
      data.evaluatorName    || "",
      data.q1,  data.q2,  data.q3,  data.q4,  data.q5,
      data.q6,  data.q7,  data.q8,  data.q9,  data.q10,
      data.q11, data.q12, data.q13, data.q14, data.q15,
      data.q16, data.q17,
      data.t1, data.t2, data.t3, data.t4, data.t5, data.t6,
      data.areaOfImprovement || "",
      data.keyObservations   || ""
    ]);

    sendAuditEmail(data);

    return "✅ Submitted Successfully!";
  } catch (err) {
    throw new Error(err.message);
  }
}

function sendAuditEmail(data) {

  const staffName     = data.staffEmail    ? capitalize(data.staffEmail.split("@")[0])    : "Team Member";
  const evaluatorName = data.evaluatorName ? capitalize(data.evaluatorName.split("@")[0]) : "Evaluator";

  const auditDate = data.interactionDate
    ? Utilities.formatDate(new Date(data.interactionDate), Session.getScriptTimeZone(), "dd/MM/yyyy")
    : "";

  const subject = "Daily Quality Audit (" + auditDate + ")";

  const ynQuestions = [
    ["Opening",                          "Introduction & Branding in a Welcoming Tone",                                             data.q1  ],
    ["Soft Skills",                      "Demonstrated Active Listening and Acknowledged the Student's Query",                      data.q2  ],
    ["Soft Skills",                      "Validated the Student's Emotions and Demonstrated Empathy",                               data.q3  ],
    ["Soft Skills",                      "Maintained an Appropriate Rate of Speech and Friendly Tone",                              data.q4  ],
    ["Soft Skills",                      "Probed Effectively to Understand and Assist the Student",                                 data.q5  ],
    ["Soft Skills",                      "Effectively Established Rapport during the Call",                                         data.q6  ],
    ["Soft Skills",                      "Ensured Smooth and Uninterrupted Communication",                                          data.q7  ],
    ["Psycho education",                 "Provided Psycho education to the Student about the Issue and Made Appropriate Referrals", data.q8  ],
    ["Psycho education",                 "Structured the Session and Set Clear Goals",                                              data.q9  ],
    ["Psycho education",                 "Demonstrated Cultural Humility",                                                          data.q10 ],
    ["Psycho education",                 "Summarized the Suggestions towards the End of the Call",                                  data.q11 ],
    ["Query Resolution & Documentation", "Accurately Documented Interaction Details on NPF",                                        data.q12 ],
    ["Query Resolution & Documentation", "Selected the Correct Disposition on NPF",                                                 data.q13 ],
    ["Closing",                          "Provided Reassurance and Informed About the Confidentiality Clause",                      data.q14 ],
    ["Closing",                          "Ownership and Counselor Competency",                                                      data.q15 ],
    ["Closing",                          "Followed Closing Script, Offering Further Assistance and Thanking the Student",           data.q16 ],
    ["Closing",                          "Informed the Student about the Survey Effectively",                                       data.q17 ],
  ];

  const tfQuestions = [
    ["Critical to Quality", "Incorrect Information Provided / Incomplete Information Provided", data.t1],
    ["Critical to Quality", "Member did not provide appropriate suggestions as required?",      data.t2],
    ["Zero Tolerance",      "Routing lead to a wrong department",                               data.t3],
    ["Zero Tolerance",      "Rude Behavior displayed",                                          data.t4],
    ["Zero Tolerance",      "Inappropriate/Sarcastic/Negative TOV",                             data.t5],
    ["Zero Tolerance",      "Argumentative / Abusive. (CE)",                                    data.t6],
  ];

  var qRows = "";
  var lastCat = "";
  ynQuestions.forEach(function(row) {
    var cat = row[0], sub = row[1], ans = row[2];
    var catCell = "";
    if (cat !== lastCat) {
      var span = ynQuestions.filter(function(q) { return q[0] === cat; }).length;
      catCell = '<td rowspan="' + span + '" style="font-weight:bold;background:#e8e8e8;padding:6px 10px;border:1px solid #ccc;vertical-align:middle;text-align:center;">' + cat + '</td>';
      lastCat = cat;
    }
    var color = (ans === "Yes") ? "#006600" : "#cc0000";
    qRows += "<tr>" + catCell +
      '<td style="padding:5px 10px;border:1px solid #ccc;">' + sub + "</td>" +
      '<td style="padding:5px 10px;border:1px solid #ccc;text-align:center;font-weight:bold;color:' + color + ';">' + (ans || "-") + "</td></tr>";
  });

  tfQuestions.forEach(function(row) {
    var cat = row[0], sub = row[1], ans = row[2];
    var color = (ans === "TRUE") ? "#cc0000" : "#006600";
    qRows += "<tr>" +
      '<td style="font-weight:bold;background:#ffe8e8;padding:6px 10px;border:1px solid #ccc;text-align:center;">' + cat + "</td>" +
      '<td style="padding:5px 10px;border:1px solid #ccc;background:#fff5f5;">' + sub + "</td>" +
      '<td style="padding:5px 10px;border:1px solid #ccc;text-align:center;font-weight:bold;color:' + color + ';background:#fff5f5;">' + (ans || "-") + "</td></tr>";
  });

  var htmlBody =
    '<div style="font-family:Arial,sans-serif;font-size:13px;color:#222;max-width:700px;">' +
    "<p>Dear <strong>" + staffName + "</strong>,</p>" +
    "<p>Please see below parameter wise Quality Audit for one of the interactions from previous day.</p><br>" +

    '<table style="border-collapse:collapse;width:100%;margin-bottom:16px;background:#f9f9f9;border:1px solid #ddd;">' +
      '<tr style="border-bottom:1px solid #ddd;">' +
        '<td style="padding:7px 12px;font-weight:bold;width:160px;color:#444;">Time Stamp</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss") + "</td>" +
        '<td style="padding:7px 12px;font-weight:bold;width:160px;color:#444;border-left:1px solid #ddd;">Quality Score</td>' +
        '<td style="padding:7px 12px;font-weight:bold;color:#006600;border-left:1px solid #ddd;">' + (data.qualityScore || "") + "</td>" +
      "</tr>" +
      '<tr style="border-bottom:1px solid #ddd;">' +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;">Interaction Date</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + auditDate + "</td>" +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;border-left:1px solid #ddd;">Staff Email</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + (data.staffEmail || "") + "</td>" +
      "</tr>" +
      '<tr style="border-bottom:1px solid #ddd;">' +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;">Evaluator Email</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + (data.evaluatorName || "") + "</td>" +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;border-left:1px solid #ddd;">Reporting Manager</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + (data.reportingManager || "") + "</td>" +
      "</tr>" +
      '<tr>' +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;">Call Duration</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + (data.callDuration || "") + "</td>" +
        '<td style="padding:7px 12px;font-weight:bold;color:#444;border-left:1px solid #ddd;">Interaction ID</td>' +
        '<td style="padding:7px 12px;border-left:1px solid #ddd;">' + (data.interactionId || "") + "</td>" +
      "</tr>" +
    "</table>" +

    '<table style="border-collapse:collapse;width:100%;font-size:12px;">' +
      '<thead><tr style="background:#555;color:#fff;">' +
        '<th style="padding:6px 10px;border:1px solid #ccc;width:130px;">Parameters</th>' +
        '<th style="padding:6px 10px;border:1px solid #ccc;">Sub-Parameter</th>' +
        '<th style="padding:6px 10px;border:1px solid #ccc;width:70px;">Points</th>' +
      "</tr></thead><tbody>" + qRows + "</tbody></table><br>" +

    '<table style="border-collapse:collapse;width:100%;font-size:12px;margin-bottom:16px;">' +
      "<tr>" +
        '<td style="padding:6px 10px;font-weight:bold;width:220px;border:1px solid #ccc;">Areas of Improvement Identified:</td>' +
        '<td style="padding:6px 10px;border:1px solid #ccc;">' + (data.areaOfImprovement || "NA") + "</td>" +
      "</tr><tr>" +
        '<td style="padding:6px 10px;font-weight:bold;border:1px solid #ccc;">Key Observations (What went well?):</td>' +
        '<td style="padding:6px 10px;border:1px solid #ccc;">' + (data.keyObservations || "NA") + "</td>" +
      "</tr>" +
    "</table>" +

    "<p>Should you have any questions, please feel free to contact us. If you wish to dispute, kindly discuss it with your TL within 24 hours of receiving the audit.</p>" +
    "<p>Please confirm receipt of this email. If there is no response within 24 hours, it will be considered that the email has been automatically acknowledged.</p>" +
    "<br><p>Regards,<br><strong>" + evaluatorName + "</strong></p></div>";

  var toList = [];
  if (data.staffEmail       && data.staffEmail.indexOf("@")       > -1) toList.push(data.staffEmail);
  if (data.reportingManager && data.reportingManager.indexOf("@") > -1) toList.push(data.reportingManager);
  if (data.evaluatorName    && data.evaluatorName.indexOf("@")    > -1) toList.push(data.evaluatorName);

  if (toList.length > 0) {
    MailApp.sendEmail({
      to:       toList[0],
      cc:       toList.slice(1).join(","),
      subject:  subject,
      htmlBody: htmlBody,
      name:     evaluatorName
    });
  }
}

function capitalize(str) {
  if (!str) return "";
  var firstName = str.split(".")[0];
  return firstName.charAt(0).toUpperCase() + firstName.slice(1).toLowerCase();
}
