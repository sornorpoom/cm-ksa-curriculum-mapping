// code.gs - Google Apps Script Server Side Code
// Chiang Mai Competency & KSA Framework Web Application

const DOC_ID = '1xQSvjIgdnF3fKRD9YYMRh4fECJdQ1vvFmX6BIonUj_o';
const CACHE_KEY = 'chiangmai_ksa_framework_data';
const CACHE_TTL = 3600; // Cache for 1 hour (in seconds)

const range1 = "ป.1 - ป.3";
const range2 = "ป.4 - ป.6";
const range3 = "ม.1 - ม.3";

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  
  // Pass document URL and ID to client side for reference
  template.docId = DOC_ID;
  template.docUrl = 'https://docs.google.com/document/d/' + DOC_ID + '/edit';
  
  return template.evaluate()
    .setTitle('ระบบสารสนเทศสมรรถนะ KSA - ศธจ.เชียงใหม่')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Fetch and parse data from Google Doc, with Cache Service and Fallback
 * Called via google.script.run
 */
function getDocData(bypassCache) {
  var cache = CacheService.getScriptCache();
  
  if (!bypassCache) {
    var cachedData = cache.get(CACHE_KEY);
    if (cachedData) {
      try {
        return JSON.parse(cachedData);
      } catch (e) {
        Logger.log('Error parsing cached data: ' + e.message);
      }
    }
  }
  
  try {
    var doc = DocumentApp.openById(DOC_ID);
    var body = doc.getBody();
    var text = body.getText();
    
    var parsedData = parseDocText(text);
    
    // Save to Cache
    try {
      cache.put(CACHE_KEY, JSON.stringify(parsedData), CACHE_TTL);
    } catch (cacheErr) {
      Logger.log('Cache save failed (payload might be too large): ' + cacheErr.message);
    }
    
    return parsedData;
  } catch (err) {
    Logger.log('Error reading Google Doc: ' + err.message + '. Returning fallback data.');
    // Return embedded fallback data if live doc is unavailable
    return FALLBACK_DATA;
  }
}

/**
 * Line-by-line parser matching our structure specifications
 */
function parseDocText(text) {
  var lines = text.split('\n');
  var data = {
    introduction: "",
    competencies: {},
    ksaTables: {},
    assessmentTools: {}
  };

  // Pre-initialize competencies
  data.competencies[range1] = [];
  data.competencies[range2] = [];
  data.competencies[range3] = [];

  // Pre-initialize KSA
  const grades = ["ป.1", "ป.2", "ป.3", "ป.4", "ป.5", "ป.6", "ม.1", "ม.2", "ม.3"];
  grades.forEach(function(g) {
    data.ksaTables[g] = [];
  });

  // Pre-initialize Assessment Tools
  data.assessmentTools[range1] = { "ป.1": [], "ป.2": [], "ป.3": [] };
  data.assessmentTools[range2] = { "ป.4": [], "ป.5": [], "ป.6": [] };
  data.assessmentTools[range3] = { "ม.1": [], "ม.2": [], "ม.3": [] };

  var currentSection = "intro";
  var currentGradeRange = range1;
  var currentGrade = "ป.1";
  var introText = [];
  var tempCompetency = null;

  // KSA state
  var subject = "";
  var competencyName = "";
  var K = "", S = "", A = "", indicator = "", reason = "";
  var ksaState = "none";

  // Assessment state
  var assessmentGrade = "ป.1";
  var assessmentRange = range1;

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (line === "") continue;

    if (line.startsWith("Title:") || line.startsWith("Description:") || line.startsWith("Source:")) {
      continue;
    }

    if (line === "สารบัญ") {
      currentSection = "toc";
      continue;
    }

    var isAssessmentHeading = (line.indexOf("ประถมศึกษา") !== -1 || line.indexOf("มัธยมศึกษา") !== -1);
    var isKsaHeading = (line.indexOf("K-S-A") !== -1);

    // Detect Competency Range Heading
    if (!isAssessmentHeading && !isKsaHeading && !line.startsWith("*") && !line.startsWith("-")) {
      if (line.indexOf("ป.1 - ป.3") !== -1) {
        currentSection = "competencies";
        currentGradeRange = range1;
        tempCompetency = null;
        continue;
      }
      if (line.indexOf("ป.4 - ป.6") !== -1) {
        currentSection = "competencies";
        currentGradeRange = range2;
        tempCompetency = null;
        continue;
      }
      if (line.indexOf("ม.1 - ม.3") !== -1) {
        currentSection = "competencies";
        currentGradeRange = range3;
        tempCompetency = null;
        continue;
      }
    }

    // Detect KSA Tables Section
    if (isKsaHeading) {
      if (line.indexOf("ป.1 - ป.3") !== -1) {
        currentSection = "ksa";
        continue;
      }
      if (line.indexOf("ป.4 - ป.6") !== -1) {
        currentSection = "ksa";
        continue;
      }
      if (line.indexOf("ม.1 - ม.3") !== -1) {
        currentSection = "ksa";
        continue;
      }
    }

    // Detect Assessment Range Heading
    if (isAssessmentHeading) {
      if (line.indexOf("ป.1 - ป.3") !== -1) {
        currentSection = "assessment";
        assessmentRange = range1;
        continue;
      }
      if (line.indexOf("ป.4 - ป.6") !== -1) {
        currentSection = "assessment";
        assessmentRange = range2;
        continue;
      }
      if (line.indexOf("ม.1 - ม.3") !== -1) {
        currentSection = "assessment";
        assessmentRange = range3;
        continue;
      }
    }

    // Parse Sections
    if (currentSection === "intro") {
      if (line.startsWith("____") || line.indexOf("TOC") !== -1 || line.indexOf("สารบัญ") !== -1) {
        currentSection = "none";
      } else {
        introText.push(line);
      }
    }
    else if (currentSection === "competencies") {
      if (line.startsWith("____")) {
        if (tempCompetency) {
          data.competencies[currentGradeRange].push(tempCompetency);
          tempCompetency = null;
        }
        currentSection = "none";
        continue;
      }

      // Match: "1. สมรรถนะ..."
      var compMatch = line.match(/^(\d+)\.\s*(สมรรถนะ[^(]+)(?:\(([^)]+)\))?/);
      if (compMatch) {
        if (tempCompetency) {
          data.competencies[currentGradeRange].push(tempCompetency);
        }
        tempCompetency = {
          index: compMatch[1],
          name: compMatch[2].trim(),
          englishName: compMatch[3] ? compMatch[3].trim() : "",
          definition: "",
          expectedBehaviors: []
        };
      }
      else if (line.match(/นิยาม:/)) {
        if (tempCompetency) {
          tempCompetency.definition = line.replace(/^[\*\-\s]*นิยาม:\s*/, "").trim();
        }
      }
      else if (line.startsWith("*") || line.startsWith("-")) {
        if (tempCompetency) {
          var behavior = line.replace(/^[\*\-\s]+/, "").trim();
          if (behavior !== "" && !behavior.includes("พฤติกรรมที่คาดหวัง")) {
            tempCompetency.expectedBehaviors.push(behavior);
          }
        }
      }
    }
    else if (currentSection === "ksa") {
      // Check if grade change: ป.1 to ม.3
      var gradeMatch = line.match(/^(ป\.[1-6]|ม\.[1-3])$/);
      if (gradeMatch) {
        if (ksaState !== "none" && subject !== "") {
          data.ksaTables[currentGrade].push({
            subject: subject,
            competency: competencyName,
            K: K,
            S: S,
            A: A,
            indicator: indicator,
            reason: reason
          });
        }
        currentGrade = gradeMatch[1];
        ksaState = "none";
        subject = "";
        continue;
      }

      // Check if subject starts
      var subMatch = line.match(/^(\d+)\.\s*(.+)$/);
      if (subMatch) {
        if (ksaState !== "none" && subject !== "") {
          data.ksaTables[currentGrade].push({
            subject: subject,
            competency: competencyName,
            K: K,
            S: S,
            A: A,
            indicator: indicator,
            reason: reason
          });
        }
        subject = line;
        competencyName = "";
        K = ""; S = ""; A = ""; indicator = ""; reason = "";
        ksaState = "subject";
        continue;
      }

      if (ksaState === "subject" && line.indexOf("สมรรถนะ:") !== -1) {
        competencyName = line.replace(/^[^\s:]+:\s*/, "").trim();
        ksaState = "ksa";
        continue;
      }

      if (ksaState === "ksa" || ksaState === "subject") {
        if (line.startsWith("K:")) {
          K = line.substring(2).trim();
        }
        else if (line.startsWith("S:")) {
          S = line.substring(2).trim();
        }
        else if (line.startsWith("A:")) {
          A = line.substring(2).trim();
          ksaState = "indicator";
        }
        continue;
      }

      if (ksaState === "indicator") {
        if (line.match(/^[\u0E01-\u0E2E]+\s*\d+\.\d+\s*[\u0E01-\u0E2E\d\.\/]+/)) {
          if (indicator !== "") indicator += "\n";
          indicator += line;
        } else {
          reason = line;
          data.ksaTables[currentGrade].push({
            subject: subject,
            competency: competencyName,
            K: K,
            S: S,
            A: A,
            indicator: indicator,
            reason: reason
          });
          ksaState = "none";
          subject = "";
        }
      }
    }
    else if (currentSection === "assessment") {
      var assGradeMatch = line.match(/ระดับชั้น\s*(ป\.[1-6]|ม\.[1-3])/);
      if (assGradeMatch) {
        assessmentGrade = assGradeMatch[1];
        continue;
      }

      var toolCompMatch = line.match(/^(\d+)\.\s*(.*สมรรถนะ.*)$/);
      if (toolCompMatch) {
        var toolIndex = toolCompMatch[1];
        var toolComp = toolCompMatch[2].trim();
        var toolItem = {
          index: toolIndex,
          competencyName: toolComp,
          tool: "",
          description: "",
          criteria: ""
        };
        data.assessmentTools[assessmentRange][assessmentGrade].push(toolItem);
        continue;
      }

      var list = data.assessmentTools[assessmentRange][assessmentGrade];
      if (list && list.length > 0) {
        var lastTool = list[list.length - 1];
        if (line.indexOf("เครื่องมือ:") !== -1) {
          lastTool.tool = line.replace(/^[\*\-\s]*เครื่องมือ:\s*/, "").trim();
        }
        else if (line.indexOf("ลักษณะ:") !== -1) {
          lastTool.description = line.replace(/^[\*\-\s]*ลักษณะ:\s*/, "").trim();
        }
        else if (line.indexOf("เกณฑ์การแปลผล:") !== -1) {
          lastTool.criteria = line.replace(/^[\*\-\s]*เกณฑ์การแปลผล:\s*/, "").trim();
        }
      }
    }
  }

  if (tempCompetency) {
    data.competencies[currentGradeRange].push(tempCompetency);
  }

  data.introduction = introText.join("\n\n");
  return data;
}



const FALLBACK_DATA = {
    "assessmentTools":  {
                            "ม.1 - ม.3":  {
                                              "ม.2":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการคิดขั้นสูง",
                                                              "tool":  "รายงานวิเคราะห์ข้อมูลเชิงสถิติ (Statistical Analysis Report)",
                                                              "description":  "การรวบรวมข้อมูลจากสถานการณ์จริงและประมวลผลผ่านเครื่องมือทางสถิติ เพื่อการแก้ปัญหา",
                                                              "criteria":  "ระดับสูง (นำเสนอข้อมูลอย่างเป็นระบบ แปลความหมายแม่นยำ และใช้เป็นหลักฐานในการแก้ปัญหาได้จริง) ระดับพื้นฐาน (นำเสนอข้อมูลถูกต้องแต่การวิเคราะห์ความสัมพันธ์ยังทำได้เบื้องต้น)"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                                              "tool":  "บันทึกกระบวนการทำงานโครงงานกลุ่ม (Group Project Process Log)",
                                                              "description":  "รายงานความก้าวหน้าและการจัดการกระบวนการทำงานที่เป็นระบบและตรวจสอบได้",
                                                              "criteria":  "ระดับสูง (กระบวนการมีความโปร่งใส ตรวจสอบได้ และมีการจัดการความขัดแย้งเชิงบวก) ระดับพื้นฐาน (งานสำเร็จตามเป้าหมายแต่การจัดการความขัดแย้งยังต้องอาศัยผู้แนะนำ)"
                                                          }
                                                      ],
                                              "ม.1":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการจัดการตนเอง",
                                                              "tool":  "แผนพัฒนาตนเองเชิงรุก (Personal Development Plan: PDP)",
                                                              "description":  "แบบแผนการกำหนดเป้าหมายส่วนบุคคลและกรอบความคิดแบบเติบโต (Growth Mindset) พร้อมการติดตามผล",
                                                              "criteria":  "ระดับสูง (กำกับตนเองตามแผนและปรับตัวต่ออุปสรรคได้อย่างมีประสิทธิภาพ) ระดับพื้นฐาน (กำหนดเป้าหมายได้แต่ต้องการคำแนะนำในการปฏิบัติ)"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการสื่อสาร",
                                                              "tool":  "การประเมินการนำเสนอเชิงสร้างสรรค์ผ่านสื่อดิจิทัล (Digital Presentation Assessment)",
                                                              "description":  "การนำเสนอแนวคิดต่อประเด็นทางสังคมผ่านคลิปวิดีโอที่มีการรวบรวมเหตุผลประกอบ",
                                                              "criteria":  "ระดับสูง (สื่อสารประเด็นซับซ้อนได้อย่างน่าเชื่อถือและปราศจากอคติ) ระดับพื้นฐาน (สื่อสารเนื้อหาได้ครบถ้วนแต่ขาดการเชื่อมโยงเหตุผลที่ชัดเจน)"
                                                          }
                                                      ],
                                              "ม.3":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                                              "tool":  "การอภิปรายเชิงประชาธิปไตยจำลอง (Mock Democracy Forum)",
                                                              "description":  "การถกแถลงในประเด็นสิทธิมนุษยชนเพื่อหาทางออกด้วยสันติวิธี",
                                                              "criteria":  "ระดับสูง (แสดงออกถึงการให้เกียรติ ยอมรับความแตกต่าง และริเริ่มหาทางออกที่ยุติธรรมต่อทุกฝ่าย) ระดับพื้นฐาน (มีส่วนร่วมแต่เน้นการบรรลุเป้าหมายส่วนตนมากกว่าการหาข้อสรุปร่วมกัน)"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการ",
                                                              "tool":  "นวัตกรรมเชิงสร้างสรรค์เพื่อสิ่งแวดล้อมท้องถิ่น (Local Environment Innovation)",
                                                              "description":  "การออกแบบและสร้างแบบจำลองนวัตกรรมเพื่อแก้ไขปัญหาสิ่งแวดล้อมในชุมชน",
                                                              "criteria":  "ระดับสูง (นวัตกรรมสามารถนำไปประยุกต์ใช้ได้จริง อธิบายหลักการทางวิทยาศาสตร์ได้ชัดเจน และตระหนักถึงผลกระทบต่อสังคม) ระดับพื้นฐาน (เสนอแนวทางแก้ปัญหาได้เหมาะสมแต่ขาดการประเมินความยั่งยืนของนวัตกรรม)"
                                                          }
                                                      ]
                                          },
                            "ป.4 - ป.6":  {
                                              "ป.5":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการคิดขั้นสูง",
                                                              "tool":  "แบบวิเคราะห์แนวโน้มข้อมูลเชิงประจักษ์ (Trend Analysis)",
                                                              "description":  "การวิเคราะห์ข้อมูลจากกราฟเส้นที่แสดงการเปลี่ยนแปลงของทรัพยากร",
                                                              "criteria":  "สามารถอธิบายความสัมพันธ์ระหว่างตัวแปรและคาดการณ์อนาคตบนฐานเหตุผลที่น่าเชื่อถือ"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                                              "tool":  "แบบประเมินผลสะท้อนเพื่อนร่วมทีม (Peer Feedback Assessment)",
                                                              "description":  "การประเมินพฤติกรรมการมีส่วนร่วมระหว่างสมาชิกในกลุ่ม",
                                                              "criteria":  "พิจารณาจากค่าเฉลี่ยความพึงพอใจต่อการมีส่วนร่วมและการสะท้อนกระบวนการแก้ไขความขัดแย้งเชิงบวก"
                                                          }
                                                      ],
                                              "ป.6":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                                              "tool":  "แบบประเมินโครงงานกิจกรรมรณรงค์ทางสังคม (Mini Project Assessment)",
                                                              "description":  "การออกแบบและจัดทำสื่อรณรงค์เพื่อแก้ไขปัญหาภายในสถานศึกษา",
                                                              "criteria":  "ประเมินจากความชัดเจนของเนื้อหาและทักษะการสื่อสารโน้มน้าวใจในประเด็นทางสังคม"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการ",
                                                              "tool":  "แบบรายงานการสำรวจและเฝ้าระวังภัยพิบัติท้องถิ่น (Hazard Report)",
                                                              "description":  "การสำรวจพื้นที่เสี่ยงต่อการเกิดภัยธรรมชาติในชุมชนและเสนอแนวทางบรรเทาผลกระทบ",
                                                              "criteria":  "แนวทางที่นำเสนอมีความเป็นไปได้เชิงปฏิบัติและตั้งอยู่บนหลักการทางวิทยาศาสตร์"
                                                          }
                                                      ],
                                              "ป.4":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการจัดการตนเอง",
                                                              "tool":  "แบบประเมินการจัดการอารมณ์ในสถานการณ์วิกฤต (Scenario-based Assessment)",
                                                              "description":  "การวิเคราะห์สถานการณ์ปัญหาเชิงอารมณ์และให้นักเรียนนำเสนอแนวทางจัดการที่เหมาะสม",
                                                              "criteria":  "สามารถเลือกใช้วิธีการจัดการอารมณ์เชิงบวกและปราศจากการใช้ความรุนแรง"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการสื่อสาร",
                                                              "tool":  "แบบประเมินการวิเคราะห์ข้อมูลข่าวสาร (Fact vs Opinion Analysis)",
                                                              "description":  "การคัดกรองข้อมูลเพื่อแยกแยะระหว่างข้อเท็จจริงและข้อคิดเห็น",
                                                              "criteria":  "ผ่านเกณฑ์การมีวิจารณญาณเมื่อสามารถวิเคราะห์และจำแนกข้อมูลได้ถูกต้องไม่น้อยกว่าร้อยละ 80"
                                                          }
                                                      ]
                                          },
                            "ป.1 - ป.3":  {
                                              "ป.3":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                                              "tool":  "แบบประเมินบทบาทหน้าที่สมาชิกในชั้นเรียน (Role-Function Assessment)",
                                                              "description":  "การประเมินผ่านแผนผังหน้าที่รับผิดชอบที่นักเรียนมีส่วนร่วมในการออกแบบและจัดทำ",
                                                              "criteria":  "สามารถระบุบทบาทหน้าที่ที่สอดคล้องกับความเป็นจริงและสะท้อนถึงสำนึกความรับผิดชอบต่อส่วนรวม"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการ",
                                                              "tool":  "แบบบันทึกการใช้ทรัพยากรอย่างยั่งยืน (Reflective Logbook)",
                                                              "description":  "การจดบันทึกพฤติกรรมการใช้น้ำอย่างประหยัดและรู้คุณค่าในสถานศึกษาหรือที่พักอาศัย",
                                                              "criteria":  "มีการนำเสนอแนวทางการประหยัดทรัพยากรที่ปฏิบัติได้จริงและแสดงถึงความตระหนักรู้ต่อสิ่งแวดล้อม"
                                                          }
                                                      ],
                                              "ป.1":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการจัดการตนเอง",
                                                              "tool":  "แบบตรวจสอบรายการพฤติกรรมวินัยในกิจวัตรประจำวัน (Self-Checklist)",
                                                              "description":  "แบบบันทึกเชิงสัญลักษณ์ที่ให้นักเรียนประเมินตนเองผ่านกิจวัตรประจำวัน อาทิ การจัดเก็บอุปกรณ์การเรียน การดูแลความสะอาดส่วนตน และการจัดเก็บของเล่น",
                                                              "criteria":  "ระดับ 3 (ปฏิบัติได้ด้วยตนเองอย่างสม่ำเสมอ) ระดับ 2 (ปฏิบัติได้โดยมีการชี้แนะ) และระดับ 1 (ต้องได้รับการช่วยเหลือจากผู้ปกครองหรือครู)"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการสื่อสาร",
                                                              "tool":  "แบบประเมินการนำเสนอด้วยวาจา (Oral Presentation Rubric)",
                                                              "description":  "การประเมินความสามารถในการถ่ายทอดเรื่องราวจากสื่อภาพที่กำหนดให้",
                                                              "criteria":  "ระดับดี (สามารถสื่อสารประเด็นสำคัญและถ่ายทอดความรู้สึกได้อย่างชัดเจน) ระดับพอใช้ (สามารถสื่อสารได้เป็นวลีหรือประโยคสั้นๆ ตามลำดับความเข้าใจ)"
                                                          }
                                                      ],
                                              "ป.2":  [
                                                          {
                                                              "index":  "1",
                                                              "competencyName":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                                              "tool":  "แบบสังเกตพฤติกรรมการทำงานกลุ่ม (Observation Checklist)",
                                                              "description":  "ตารางบันทึกพฤติกรรมเชิงประจักษ์ระหว่างการทำกิจกรรมกลุ่ม เช่น การมีส่วนร่วมในการแบ่งปันวัสดุอุปกรณ์ และการปฏิบัติตามข้อตกลงของกลุ่ม",
                                                              "criteria":  "ประเมินตามความถี่ (เป็นประจำ, เป็นบางครั้ง, ไม่ปรากฏพฤติกรรม) ในมิติด้านความร่วมมือและสัมพันธภาพเชิงบวก"
                                                          },
                                                          {
                                                              "index":  "2",
                                                              "competencyName":  "สมรรถนะการคิดขั้นสูง",
                                                              "tool":  "แบบทดสอบสถานการณ์จำลองการจำแนกประเภท (Classification Task)",
                                                              "description":  "การกำหนดสถานการณ์ให้นักเรียนจัดกลุ่มสิ่งของในชีวิตประจำวันพร้อมระบุเกณฑ์หรือเหตุผลประกอบ",
                                                              "criteria":  "ระดับสูง (สามารถให้เหตุผลเชิงตรรกะในการจำแนกประเภทได้ชัดเจน) ระดับพื้นฐาน (สามารถจำแนกประเภทได้แต่ให้เหตุผลประกอบได้จำกัด)"
                                                          }
                                                      ]
                                          }
                        },
    "competencies":  {
                         "ม.1 - ม.3":  [
                                           {
                                               "index":  "1",
                                               "name":  "สมรรถนะการจัดการตนเอง",
                                               "englishName":  "Self-Management",
                                               "definition":  "การรู้จัก รัก เห็นคุณค่า ในตนเองและผู้อื่น ตั้งเป้าหมายในชีวิตและกำกับตนเอง การจัดการอารมณ์และความเครียด รวมถึงการจัดการปัญหาและภาวะวิกฤต สามารถฟื้นคืนสู่สภาวะสมดุล (resilience) เพื่อไปสู่ความสำเร็จของเป้าหมายในชีวิต มีสุขภาวะที่ดี และมีสัมพันธภาพกับผู้อื่นได้ดี",
                                               "expectedBehaviors":  [
                                                                         "มีความภาคภูมิใจในตนเอง และมีกรอบความคิดแบบเติบโต (Growth Mindset)",
                                                                         "สามารถกำกับตนเองให้ลงมือทำตามแผนเกี่ยวกับชีวิตและการเรียนของตนเองได้",
                                                                         "รับรู้และจัดการอารมณ์และความเครียดได้",
                                                                         "กล้าแสดงออกตามความเชื่อและจุดยืนของตัวเอง",
                                                                         "สามารถแก้ไขปัญหา และมีความรับผิดชอบในผลของการกระทำของตนเอง",
                                                                         "สามารถฟื้นคืนจากสภาพปัญหาเมื่อเผชิญภาวะวิกฤตได้ตามคำปรึกษา"
                                                                     ]
                                           },
                                           {
                                               "index":  "2",
                                               "name":  "สมรรถนะการคิดขั้นสูง",
                                               "englishName":  "Higher Order Thinking",
                                               "definition":  "สามารถคิดวิเคราะห์ สังเคราะห์ และตัดสินใจอย่างมีวิจารณญาณบนหลักเหตุผลอย่างรอบด้าน โดยใช้คุณธรรมกำกับการตัดสินใจได้อย่างมีวิจารณญาณ มีความสามารถคิดอย่างเป็นเหตุเป็นผลด้วยความเข้าใจถึงความเชื่อมโยงของสรรพสิ่งที่อยู่ร่วมกันอย่างเป็นระบบ ใช้จินตนาการและความรู้สร้างทางเลือกใหม่ เพื่อแก้ปัญหาที่ซับซ้อนได้อย่างมีเป้าหมาย",
                                               "expectedBehaviors":  [
                                                                         "ตั้งคำถาม ระบุปัญหา หรือสถานการณ์ที่ยากและซับซ้อนจากการสังเกตสิ่งต่างๆ พร้อมระบุสาเหตุและแยกปัญหาเป็นปัญหาย่อยๆ ได้",
                                                                         "วางแผนและดำเนินการสำรวจตรวจสอบโดยใช้เครื่องมือหรือเทคโนโลยี เลือกรวบรวมและวิเคราะห์ข้อมูลเพื่อสร้างข้อสรุปที่แม่นยำและน่าเชื่อถือ",
                                                                         "เปรียบเทียบแหล่งข้อมูล สามารถลงข้อสรุปได้อย่างถูกต้อง และประเมินข้อสรุปที่แตกต่างของผู้อื่นโดยใช้เหตุผลและหลักฐานที่หลากหลาย",
                                                                         "สร้างแบบจำลองเพื่อแสดงโครงสร้างของปัญหาได้",
                                                                         "พัฒนาชิ้นงาน วิธีการ หรือนวัตกรรม โดยใช้ความคิดที่แปลกใหม่ไม่ซ้ำใคร หรือต่อยอดจากของเดิมให้เหมาะสมต่อการใช้งานจริง"
                                                                     ]
                                           },
                                           {
                                               "index":  "3",
                                               "name":  "สมรรถนะการสื่อสาร",
                                               "englishName":  "Communication",
                                               "definition":  "ความสามารถในการรับและส่งสารบนพื้นฐานความเข้าใจและความเคารพในความคิดหรือวัฒนธรรมที่แตกต่าง ตลอดจนสามารถเลือกใช้กลวิธีการสื่อสารทั้งวัจนภาษาและอวัจนภาษา หรือการสื่อความหมายผ่านสื่อในรูปแบบต่าง ๆ อย่างเหมาะสม โดยคำนึงถึงความรับผิดชอบต่อสังคมเพื่อบรรลุเป้าหมายในการสื่อสาร",
                                               "expectedBehaviors":  [
                                                                         "รับและส่งสารผ่านสื่อที่หลากหลาย โดยปราศจากอคติ",
                                                                         "สรุปประเด็น ตีความ วิเคราะห์ และประเมินคุณค่าในมิติความจริง ความดี และความงาม ที่มีความซับซ้อนมากขึ้น",
                                                                         "เข้าใจกฎหมายที่เกี่ยวข้องกับการสื่อสาร",
                                                                         "สามารถออกแบบการสื่อสารที่ซับซ้อนได้อย่างมีศิลปะและสร้างสรรค์ โดยคำนึงถึงประโยชน์ทั้งต่อตนเอง กลุ่ม และสังคม ตามจุดมุ่งหมายที่กำหนดไว้"
                                                                     ]
                                           },
                                           {
                                               "index":  "4",
                                               "name":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                               "englishName":  "Teamwork and Collaboration",
                                               "definition":  "สามารถจัดระบบและกระบวนการทำงาน กิจการ และการประกอบการใด ๆ ทั้งของตนเอง และร่วมกับผู้อื่น โดยใช้การรวมพลังทำงานเป็นทีม มีแผน ขั้นตอน ให้บรรลุผลสำเร็จตามเป้าหมาย มีภาวะผู้นำ มีความโปร่งใส ตรวจสอบได้ รับผิดชอบร่วมกัน สร้างความสัมพันธ์ที่ดีและจัดการความขัดแย้งภายใต้สถานการณ์ที่ยุ่งยาก",
                                               "expectedBehaviors":  [
                                                                         "เป็นผู้นำตนเอง สร้างการมีส่วนร่วมในการตัดสินใจและกระบวนการทำงาน",
                                                                         "ตรวจสอบและพัฒนางานร่วมกับผู้อื่นอย่างเป็นระบบ ด้วยวิธีการทำงานที่โปร่งใสและตรวจสอบได้",
                                                                         "สร้างสัมพันธภาพเชิงบวก และสามารถจัดการความขัดแย้งด้วยความเข้าใจและยอมรับ",
                                                                         "เคารพความแตกต่าง ปฏิบัติต่อทุกคนด้วยความเสมอภาค เท่าเทียม ไม่เลือกปฏิบัติ และเห็นคุณค่าของทุกคนในทีมอย่างเท่าเทียมกัน"
                                                                     ]
                                           },
                                           {
                                               "index":  "5",
                                               "name":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                               "englishName":  "Active Citizen",
                                               "definition":  "การปฏิบัติตนอย่างรับผิดชอบในฐานะพลเมืองไทยและพลโลก รู้เคารพสิทธิเสรีภาพของตนเองและผู้อื่น เคารพในกฎกติกาและกฎหมาย มีส่วนร่วมทางสังคมอย่างมีวิจารณญาณ อยู่ร่วมกับผู้อื่นท่ามกลางความหลากหลาย เห็นคุณค่าของศักดิ์ศรีความเป็นมนุษย์ มีบทบาทในการตัดสินใจและสร้างการเปลี่ยนแปลงทางสังคม โดยยึดมั่นในความเท่าเทียมเป็นธรรม ค่านิยมประชาธิปไตย และสันติวิธี",
                                               "expectedBehaviors":  [
                                                                         "รู้จักและปกป้องสิทธิเสรีภาพของตนเองและผู้อื่น พยายามเห็นอกเห็นใจ ให้เกียรติ และช่วยเหลือผู้อื่นทั้งในโลกจริงและโลกเสมือนโดยไม่เลือกปฏิบัติ",
                                                                         "เคารพและปฏิบัติตนตามกฎ กติกาทางสังคม และมีความรับผิดชอบต่อบทบาทหน้าที่พลเมืองประชาธิปไตย",
                                                                         "ติดตามและประเมินความถูกต้องของข้อมูลที่เกี่ยวข้องกับการเปลี่ยนแปลงทางสังคม เศรษฐกิจ การเมือง และวัฒนธรรม",
                                                                         "ริเริ่มและมีส่วนร่วมทางสังคมในประเด็นที่สนใจระดับท้องถิ่นและประเทศด้วยจิตสาธารณะ",
                                                                         "กระตือรือร้นในการหาทางออกและริเริ่มสร้างการเปลี่ยนแปลงเกี่ยวกับประเด็นปัญหา โดยคำนึงถึงความเท่าเทียมเป็นธรรม ด้วยสันติวิธีและวิถีประชาธิปไตย"
                                                                     ]
                                           },
                                           {
                                               "index":  "6",
                                               "name":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการอย่างยั่งยืน",
                                               "englishName":  "Sustainable coexistence",
                                               "definition":  "มีความเข้าใจพื้นฐานเกี่ยวกับปรากฏการณ์ของโลกและเอกภพและความสัมพันธ์ของคณิตศาสตร์ วิทยาศาสตร์และธรรมชาติในชีวิตประจำวัน ใช้และรู้เท่าทันวิทยาการเทคโนโลยี มีความอยากรู้ อยากเห็น ช่างสังเกต เห็นคุณค่า สามารถแก้ปัญหาหรือสร้างสรรค์นวัตกรรมได้เพื่อการดำรงชีวิตและอยู่ร่วมกับธรรมชาติอย่างยั่งยืน",
                                               "expectedBehaviors":  [
                                                                         "มุ่งมั่น อดทน จดจ่อในการหาสาเหตุของปรากฏการณ์ที่ค่อนข้างซับซ้อน สังเกตและตั้งคำถาม",
                                                                         "ออกแบบ ประเมิน และปรับปรุงวิธีการและเครื่องมือในการเก็บรวบรวมข้อมูล ตลอดจนตรวจสอบความน่าเชื่อถือของข้อมูลเพื่อนำเสนอให้เหมาะสม",
                                                                         "อธิบายสาเหตุและกระบวนการของปรากฏการณ์ ใช้ความรู้ประเมินความสมเหตุสมผลของข้อสรุป และพยากรณ์อย่างสมเหตุสมผลด้วยข้อมูลรอบด้าน",
                                                                         "แก้ปัญหาเฉพาะหน้าที่ไม่คาดคิดเกี่ยวกับการดำเนินชีวิต สิ่งแวดล้อม และธรรมชาติ ด้วยคณิตศาสตร์ วิทยาศาสตร์ และเทคโนโลยี",
                                                                         "มีส่วนร่วมเสนอแนวทาง ปกป้อง หรือฟื้นฟูสิ่งแวดล้อมในโรงเรียนหรือชุมชน",
                                                                         "ใช้เทคโนโลยีโดยคำนึงถึงผลกระทบต่อตนเอง สังคม สิ่งแวดล้อม และสร้าง/แบ่งปันข้อมูลอย่างปลอดภัย"
                                                                     ]
                                           }
                                       ],
                         "ป.4 - ป.6":  [
                                           {
                                               "index":  "1",
                                               "name":  "สมรรถนะการจัดการตนเอง",
                                               "englishName":  "Self-Management",
                                               "definition":  "การรู้จัก รัก เห็นคุณค่า ในตนเองและผู้อื่น ตั้งเป้าหมายในชีวิตและกำกับตนเอง การจัดการอารมณ์และความเครียด รวมถึงการจัดการปัญหาและภาวะวิกฤต สามารถฟื้นคืนสู่สภาวะสมดุล (resilience) เพื่อไปสู่ความสำเร็จของเป้าหมายในชีวิต มีสุขภาวะที่ดี และมีสัมพันธภาพกับผู้อื่นได้ดี",
                                               "expectedBehaviors":  [
                                                                         "มีมโนทัศน์เกี่ยวกับตัวเอง (Self Concept) ที่ถูกต้อง รู้จุดแข็ง ลักษณะนิสัย และสิ่งท้าทายของตนเอง",
                                                                         "สามารถตัดสินใจและมุ่งมั่นที่จะจัดการสิ่งที่จำเป็นสำหรับชีวิตและการเรียนของตนเอง",
                                                                         "รับรู้และจัดการอารมณ์และความเครียด สามารถบอกกลวิธีควบคุมหรือบรรเทาความเครียดได้",
                                                                         "รู้ทันการเปลี่ยนแปลงที่เกิดขึ้น จัดการปัญหาชีวิตประจำวันและการเรียนตามคำแนะนำ",
                                                                         "ละเว้นการกระทำที่ไม่ควรทำ และสามารถสะท้อนผลของทางเลือกที่มีต่อตนเองและผู้อื่น ทั้งในมิติประโยชน์ ความเป็นธรรม หรือผลกระทบ"
                                                                     ]
                                           },
                                           {
                                               "index":  "2",
                                               "name":  "สมรรถนะการคิดขั้นสูง",
                                               "englishName":  "Higher Order Thinking",
                                               "definition":  "สามารถคิดวิเคราะห์ สังเคราะห์ และตัดสินใจอย่างมีวิจารญาณบนหลักเหตุผลอย่างรอบด้าน โดยใช้คุณธรรมกำกับการตัดสินใจได้อย่างมีวิจารณญาณ มีความสามารถคิดอย่างเป็นเหตุเป็นผลด้วยความเข้าใจถึงความเชื่อมโยงของสรรพสิ่งที่อยู่ร่วมกันอย่างเป็นระบบ ใช้จินตนาการและความรู้สร้างทางเลือกใหม่ เพื่อแก้ปัญหาที่ซับซ้อนได้อย่างมีเป้าหมาย",
                                               "expectedBehaviors":  [
                                                                         "ตั้งคำถามหรือระบุปัญหาที่ซับซ้อนจากการสังเกตสิ่งต่าง ๆ หรือปรากฏการณ์ในชีวิตประจำวันโดยละเอียด",
                                                                         "วางแผนและดำเนินการสำรวจตรวจสอบ เลือกวิธีเก็บรวบรวมและวิเคราะห์ข้อมูลเพื่อสร้างข้อสรุปที่แม่นยำและน่าเชื่อถือ",
                                                                         "ประเมินความสำคัญและจัดลำดับสาเหตุของปัญหา เพื่อหาและเลือกวิธีการแก้ปัญหาที่หลากหลาย เป็นไปได้จริง",
                                                                         "นำเสนอและเปรียบเทียบข้อสรุปที่เหมือนหรือแตกต่างกับข้อสรุปของตน",
                                                                         "วิเคราะห์องค์ประกอบของชิ้นงานหรือวิธีการเพื่อสร้างแบบจำลองอย่างง่าย และพัฒนาชิ้นงานโดยใช้ความคิดที่แปลกใหม่หรือต่อยอดจากของเดิม"
                                                                     ]
                                           },
                                           {
                                               "index":  "3",
                                               "name":  "สมรรถนะการสื่อสาร",
                                               "englishName":  "Communication",
                                               "definition":  "ความสามารถในการรับและส่งสารบนพื้นฐานความเข้าใจและความเคารพในความคิดหรือวัฒนธรรมที่แตกต่าง ตลอดจนสามารถเลือกใช้กลวิธีการสื่อสารทั้งวัจนภาษาและอวัจนภาษา หรือการสื่อความหมายผ่านสื่อในรูปแบบต่าง ๆ อย่างเหมาะสมโดยคำนึงถึงความรับผิดชอบต่อสังคมเพื่อบรรลุเป้าหมายในการสื่อสาร",
                                               "expectedBehaviors":  [
                                                                         "รับและส่งสารผ่านสื่อที่หลากหลายโดยปราศจากอคติ",
                                                                         "สรุปประเด็น ตีความ และประเมินคุณค่าในมิติความจริง (ข้อมูลข่าวสาร) ความดี (แก่นแนวคิด) และความงาม (อารมณ์ สุนทรียะ) แบบง่ายได้",
                                                                         "รับฟังเพื่อทำความเข้าใจ (Deep listening) ในเบื้องต้น และตระหนักถึงความสำคัญของการสื่อสารเพื่อการอยู่ร่วมกันท่ามกลางความหลากหลาย",
                                                                         "ประเมินคุณค่า รู้ผลกระทบของสื่อ และมีจริยธรรมในการสื่อสาร ตระหนักถึงผลเสียของการสร้างความขัดแย้งหรือการใช้ประทุษวาจา (Hate speech)",
                                                                         "กำหนดจุดมุ่งหมาย สื่อสารอย่างสร้างสรรค์ และออกแบบการสื่อสารเพื่อให้เกิดประโยชน์ต่อตนเอง กลุ่ม และสังคม"
                                                                     ]
                                           },
                                           {
                                               "index":  "4",
                                               "name":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                               "englishName":  "Teamwork and Collaboration",
                                               "definition":  "สามารถจัดระบบและกระบวนการทำงาน ทั้งของตนเองและร่วมกับผู้อื่น โดยใช้การรวมพลังทำงานเป็นทีม มีแผน ขั้นตอน ให้บรรลุผลสำเร็จตามเป้าหมาย มีภาวะผู้นำ มีความโปร่งใส ตรวจสอบได้ รับผิดชอบร่วมกัน สร้างความสัมพันธ์ที่ดีและจัดการความขัดแย้งภายใต้สถานการณ์ที่ยุ่งยาก",
                                               "expectedBehaviors":  [
                                                                         "เป็นสมาชิกที่ริเริ่มกำหนดเป้าหมายและวิธีการทำงาน ใช้ความคิดสร้างสรรค์ในการวางแผนอย่างเป็นลำดับขั้น และปฏิบัติงานจนสำเร็จ",
                                                                         "ใช้จุดเด่นของตนเองและสมาชิกในทีมในการทำงานในภาระงานที่แตกต่างกัน",
                                                                         "วิเคราะห์ สะท้อนการทำงานของตนเองและทีม พร้อมทั้งชักจูง สนับสนุนสมาชิกในทีมให้บรรลุเป้าหมาย",
                                                                         "เข้าใจและยอมรับความสามารถของสมาชิกที่แตกต่างกัน และร่วมกันเลือกใช้ทรัพยากรอย่างรู้คุณค่า",
                                                                         "มีทักษะพื้นฐานในการแก้ไขความขัดแย้งเชิงบวก เช่น ปฏิเสธความรุนแรง มุ่งเน้นแก้ประเด็นปัญหามากกว่าโจมตีตัวบุคคล และไม่มุ่งเอาชนะ"
                                                                     ]
                                           },
                                           {
                                               "index":  "5",
                                               "name":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                               "englishName":  "Active Citizen",
                                               "definition":  "การปฏิบัติตนอย่างรับผิดชอบในฐานะพลเมืองไทยและพลโลก รู้เคารพสิทธิเสรีภาพของตนเองและผู้อื่น เคารพในกฎกติกาและกฎหมาย มีส่วนร่วมทางสังคมอย่างมีวิจารณญาณ อยู่ร่วมกับผู้อื่นท่ามกลางความหลากหลาย เห็นคุณค่าของศักดิ์ศรีความเป็นมนุษย์ มีบทบาทในการตัดสินใจและสร้างการเปลี่ยนแปลงทางสังคม โดยยึดมั่นในความเท่าเทียมเป็นธรรม ค่านิยมประชาธิปไตย และสันติวิธี",
                                               "expectedBehaviors":  [
                                                                         "รู้จักและปกป้องสิทธิเสรีภาพของตนเองและผู้อื่น พยายามเห็นอกเห็นใจผู้อื่นทั้งในโลกจริงและโลกเสมือน (Digital Empathy)",
                                                                         "ให้เกียรติ ช่วยเหลือผู้อื่นโดยไม่เลือกปฏิบัติ และไม่กลั่นแกล้งผู้อื่นทั้งทางร่างกาย วาจา รวมถึงในโลกไซเบอร์ (Cyber bullying)",
                                                                         "เคารพและปฏิบัติตนตามกฎ กติกาทางสังคม มีความรับผิดชอบต่อบทบาทหน้าที่พลเมืองประชาธิปไตย",
                                                                         "ติดตามและประเมินความถูกต้องและน่าเชื่อถือของข้อมูลที่เกี่ยวข้องกับการเปลี่ยนแปลงทางการเมือง เศรษฐกิจ สังคม และวัฒนธรรม",
                                                                         "กระตือรือร้นริเริ่มและมีส่วนร่วมทางสังคมด้วยจิตสาธารณะ เพื่อหาทางออกและสร้างการเปลี่ยนแปลงของท้องถิ่น ภูมิภาค และประชาคมโลก ด้วยสันติวิธีและวิถีประชาธิปไตย"
                                                                     ]
                                           },
                                           {
                                               "index":  "6",
                                               "name":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการอย่างยั่งยืน",
                                               "englishName":  "Sustainable coexistence",
                                               "definition":  "มีความเข้าใจพื้นฐานเกี่ยวกับปรากฏการณ์ของโลกและเอกภพและความสัมพันธ์ของคณิตศาสตร์ วิทยาศาสตร์และธรรมชาติในชีวิตประจำวัน ใช้และรู้เท่าทันวิทยาการเทคโนโลยี มีความอยากรู้ อยากเห็น ช่างสังเกต เห็นคุณค่า สามารถแก้ปัญหาหรือสร้างสรรค์นวัตกรรมได้เพื่อการดำรงชีวิตและอยู่ร่วมกับธรรมชาติอย่างยั่งยืน",
                                               "expectedBehaviors":  [
                                                                         "ใส่ใจ มีฉันทะในการใฝ่หาความรู้ สังเกต และตั้งคำถามที่นำไปสู่การหาคำตอบเกี่ยวกับปรากฏการณ์ทั่วไป",
                                                                         "ประเมินและเลือกวิธีรวบรวมข้อมูลที่เหมาะสม จัดการและวิเคราะห์ข้อมูลเพื่อประเมินความน่าเชื่อถือของข้อสรุปและข้อกล่าวอ้าง",
                                                                         "อธิบายสาเหตุและกระบวนการของปรากฏการณ์ พร้อมคาดการณ์อย่างมีเหตุผลและปราศจากอคติ เพื่อเชื่อมโยงผลต่อชีวิต สิ่งแวดล้อม และธรรมชาติ",
                                                                         "แก้ปัญหาที่เกี่ยวกับการเปลี่ยนแปลงในธรรมชาติ โดยใช้ความรู้ทางคณิตศาสตร์ วิทยาศาสตร์ และเทคโนโลยี",
                                                                         "ใช้เทคโนโลยีอย่างคุ้มค่า ปลอดภัย เหมาะสม เข้าใจร่องรอยทางดิจิทัล (Digital footprint) ปกป้องอัตลักษณ์และข้อมูลส่วนตัว",
                                                                         "รับรู้และเห็นตัวเองเป็นส่วนหนึ่งของระบบธรรมชาติ เคารพธรรมชาติ ใช้ทรัพยากรตามความจำเป็น และไม่เป็นสาเหตุของความเสียหายต่อสิ่งแวดล้อม"
                                                                     ]
                                           }
                                       ],
                         "ป.1 - ป.3":  [
                                           {
                                               "index":  "1",
                                               "name":  "สมรรถนะการจัดการตนเอง",
                                               "englishName":  "Self-Management",
                                               "definition":  "การรู้จัก รัก เห็นคุณค่า ในตนเองและผู้อื่น ตั้งเป้าหมายในชีวิตและกำกับตนเอง การจัดการอารมณ์และความเครียด รวมถึงการจัดการปัญหาและภาวะวิกฤต สามารถฟื้นคืนสู่สภาวะสมดุลเพื่อไปสู่ความสำเร็จของเป้าหมายในชีวิต มีสุขภาวะที่ดี และมีสัมพันธภาพกับผู้อื่นได้ดี",
                                               "expectedBehaviors":  [
                                                                         "รู้จักความสามารถของตนเอง และมีวินัยในการดูแลจัดการกิจวัตรประจำวันของตนเองได้อย่างสม่ำเสมอ",
                                                                         "สามารถรับรู้และแสดงออกถึงการควบคุมอารมณ์และความรู้สึกพื้นฐานของตนเองได้",
                                                                         "สามารถบอกผลลัพธ์ของทางเลือกที่จะเกิดขึ้นได้ทั้งแง่บวกและแง่ลบ และแยกแยะสิ่งถูกผิดได้",
                                                                         "หลีกเลี่ยงการนำพาตนเองไปสู่ความเสี่ยงตามคำแนะนำ รับรู้สถานการณ์ที่เป็นปัญหา และมีความอดทนต่อปัญหาในชีวิตประจำวันและการเรียน"
                                                                     ]
                                           },
                                           {
                                               "index":  "2",
                                               "name":  "สมรรถนะการคิดขั้นสูง",
                                               "englishName":  "Higher Order Thinking",
                                               "definition":  "ความสามารถในการคิดวิเคราะห์ สังเคราะห์ และตัดสินใจอย่างมีวิจารณญาณบนหลักเหตุผลอย่างรอบด้าน โดยใช้คุณธรรมกำกับการตัดสินใจ ตลอดจนสามารถคิดอย่างเป็นเหตุเป็นผล เข้าใจความเชื่อมโยงของสรรพสิ่งอย่างเป็นระบบ และใช้จินตนาการเพื่อสร้างทางเลือกใหม่ในการแก้ปัญหาที่ซับซ้อนได้อย่างมีเป้าหมาย",
                                               "expectedBehaviors":  [
                                                                         "ตั้งคำถาม สังเกต จำแนก ระบุความสัมพันธ์ของปรากฏการณ์รอบตัว พร้อมทั้งสำรวจ รวบรวมข้อมูล แปลความหมาย และสรุปข้อมูลด้วยหลักฐานเชิงประจักษ์ได้",
                                                                         "สามารถจินตนาการและเสนอความคิดได้อย่างคล่องแคล่ว หลากหลาย และใช้ความคิดแปลกใหม่ที่ไม่ซ้ำใคร หรือดัดแปลงจากของเดิมได้",
                                                                         "สามารถอธิบายเหตุผลและความเหมาะสมในการตัดสินใจแก้ปัญหาเรื่องต่างๆ ในชีวิตประจำวันของตนเองได้",
                                                                         "ออกแบบวิธีการแก้ปัญหาที่มีความเป็นไปได้จริง และลงมือแก้ปัญหาด้วยตนเองจนสำเร็จภายใต้การติดตามของผู้ใหญ่"
                                                                     ]
                                           },
                                           {
                                               "index":  "3",
                                               "name":  "สมรรถนะการสื่อสาร",
                                               "englishName":  "Communication",
                                               "definition":  "ความสามารถในการรับและส่งสารบนพื้นฐานความเข้าใจและความเคารพในความคิดหรือวัฒนธรรมที่แตกต่าง ตลอดจนสามารถเลือกใช้กลวิธีการสื่อสารทั้งวัจนภาษา อวัจนภาษา และสื่อในรูปแบบต่าง ๆ อย่างเหมาะสม โดยคำนึงถึงความรับผิดชอบต่อสังคมเพื่อบรรลุเป้าหมาย",
                                               "expectedBehaviors":  [
                                                                         "รับและส่งสารที่เป็นข้อมูล ข้อเท็จจริง และความรู้สึกที่มีรายละเอียดมากขึ้นในสถานการณ์ใกล้ตัว",
                                                                         "มีความอดทนในการรับสาร แลกเปลี่ยนประสบการณ์ และตระหนักถึงความแตกต่างระหว่างตนเองกับบุคคลใกล้ตัวที่อาจส่งผลต่อการสื่อสาร",
                                                                         "สามารถสื่อสารเรื่องราวใกล้ตัวผ่านภาษา ภาพ เสียง สัญลักษณ์ ท่าทาง หรือการแสดงออกทางศิลปะอย่างง่าย โดยเลือกและผลิตสื่อให้เหมาะกับบุคคลและกาลเทศะ",
                                                                         "รับรู้ วิธีการเข้าถึงสื่อที่หลากหลาย และตระหนักถึงประโยชน์และโทษของสื่อที่มีต่อตนเองในระยะสั้น"
                                                                     ]
                                           },
                                           {
                                               "index":  "4",
                                               "name":  "สมรรถนะการรวมพลังทำงานเป็นทีม",
                                               "englishName":  "Teamwork and Collaboration",
                                               "definition":  "ความสามารถในการจัดระบบและกระบวนการทำงานทั้งของตนเองและร่วมกับผู้อื่น โดยใช้การรวมพลังทำงานเป็นทีม มีแผนและขั้นตอนให้บรรลุผลสำเร็จตามเป้าหมาย มีภาวะผู้นำ มีความโปร่งใส รับผิดชอบร่วมกัน ตลอดจนสร้างความสัมพันธ์ที่ดีและจัดการความขัดแย้งภายใต้สถานการณ์ที่ยุ่งยากได้",
                                               "expectedBehaviors":  [
                                                                         "รู้ความสามารถของตนเอง นำจุดเด่นมาใช้ในการทำงาน และมีความรับผิดชอบต่อบทบาทหน้าที่ที่ได้รับมอบหมายอย่างเต็มความสามารถ",
                                                                         "มีส่วนร่วมกับทีมในการตัดสินใจ กำหนดเป้าหมาย สร้างข้อตกลง และจัดลำดับขั้นตอนการทำงานร่วมกันจนสำเร็จ",
                                                                         "แสดงออกถึงความเข้าใจต่อเพื่อนในทีมด้วยความเป็นมิตร ตลอดจนแสดงความสนใจ ใส่ใจ และห่วงใยผู้อื่น",
                                                                         "รับรู้ความรู้สึกตนเองและผู้อื่น และมีทักษะพื้นฐานในการแก้ไขความขัดแย้งเชิงบวกด้วยเหตุผล เช่น การสร้างความเข้าใจ ปฏิเสธการใช้ความรุนแรง และไม่มุ่งเอาชนะ"
                                                                     ]
                                           },
                                           {
                                               "index":  "5",
                                               "name":  "สมรรถนะการเป็นพลเมืองที่เข้มแข็ง",
                                               "englishName":  "Active Citizen",
                                               "definition":  "การปฏิบัติตนอย่างรับผิดชอบในฐานะพลเมืองไทยและพลโลก รู้เคารพสิทธิเสรีภาพของตนเองและผู้อื่น เคารพในกฎกติกาและกฎหมาย มีส่วนร่วมทางสังคมอย่างมีวิจารณญาณ อยู่ร่วมกับผู้อื่นท่ามกลางความหลากหลาย และมีบทบาทสร้างการเปลี่ยนแปลงทางสังคม โดยยึดมั่นในความเท่าเทียมเป็นธรรม ค่านิยมประชาธิปไตย และสันติวิธี",
                                               "expectedBehaviors":  [
                                                                         "มีอิสระที่จะคิดและแสดงออกอย่างรับผิดชอบโดยไม่ทำให้ผู้อื่นเดือดร้อน ตลอดจนเคารพสิทธิเสรีภาพและช่วยเหลือผู้อื่น",
                                                                         "รับผิดชอบและปฏิบัติตนอย่างเหมาะสมตามบทบาทหน้าที่ในฐานะสมาชิกของครอบครัว ชั้นเรียน และโรงเรียน รวมถึงเคารพสถาบันหลักของชาติที่เหมาะสมตามวัย",
                                                                         "ติดตามข้อมูลข่าวสารที่เกี่ยวข้องกับตนเอง ครอบครัว หรือเพื่อน และมีส่วนร่วมในกิจกรรมส่วนรวมต่าง ๆ ในระดับชั้นเรียนหรือโรงเรียน",
                                                                         "สามารถหาทางออกร่วมกันกับเพื่อนและครู เพื่อแก้ไขปัญหาหรือความขัดแย้งในชั้นเรียนอย่างมีเหตุผล"
                                                                     ]
                                           },
                                           {
                                               "index":  "6",
                                               "name":  "สมรรถนะการอยู่ร่วมกับธรรมชาติและวิทยาการอย่างยั่งยืน",
                                               "englishName":  "Sustainable Coexistence",
                                               "definition":  "ความเข้าใจพื้นฐานเกี่ยวกับปรากฏการณ์ของโลกและเอกภพ และความสัมพันธ์ของคณิตศาสตร์ วิทยาศาสตร์ และธรรมชาติในชีวิตประจำวัน สามารถใช้และรู้เท่าทันวิทยาการเทคโนโลยี ช่างสังเกต เห็นคุณค่า และแก้ปัญหาหรือสร้างสรรค์นวัตกรรมเพื่อการดำรงชีวิตและอยู่ร่วมกับธรรมชาติอย่างยั่งยืน",
                                               "expectedBehaviors":  [
                                                                         "กระตือรือร้นและมีฉันทะในการหาความรู้ ตั้งคำถาม และรวบรวมข้อมูลด้วยเครื่องมืออย่างง่าย เพื่ออธิบายสาเหตุของปรากฏการณ์จากหลักฐานเชิงประจักษ์",
                                                                         "ออกแบบแนวทางและลงมือแก้ปัญหาจากสถานการณ์ใกล้ตัวหรือสิ่งแวดล้อม โดยประยุกต์ใช้ความรู้ทางคณิตศาสตร์ วิทยาศาสตร์ และเทคโนโลยี",
                                                                         "ใช้เทคโนโลยีดิจิทัลอย่างเหมาะสม ปลอดภัย รู้จักปกป้องข้อมูลส่วนตัว และสามารถแยกแยะโลกของความจริงกับโลกของสื่อดิจิทัลและเกมได้",
                                                                         "ใส่ใจดูแลสิ่งแวดล้อมในบริเวณบ้าน โรงเรียน หรือชุมชนของตนเอง และใช้ทรัพยากรธรรมชาติรอบตัวอย่างประหยัดและรู้คุณค่า"
                                                                     ]
                                           }
                                       ]
                     },
    "introduction":  "---\n\n﻿คำนำ\n\nในโลกยุคปัจจุบันที่การเปลี่ยนแปลงเกิดขึ้นอย่างรวดเร็วและมีความซับซ้อนสูง การจัดการศึกษาไม่ได้มุ่งเน้นเพียงการถ่ายทอดเนื้อหาวิชาการให้แก่ผู้เรียนเท่านั้น แต่ภารกิจสำคัญอันดับแรกของระบบการศึกษาคือการพัฒนาผู้เรียนให้มี \"สมรรถนะ\" (Competency) ที่จำเป็นต่อการดำรงชีวิต การเรียนรู้ และการอยู่ร่วมกับผู้อื่นในสังคมได้อย่างเท่าทันและมีความสุข สำนักงานศึกษาธิการจังหวัดเชียงใหม่ ตระหนักถึงความสำคัญในการยกระดับคุณภาพการจัดการเรียนรู้เชิงรุก (Active Learning) เพื่อเปลี่ยนผ่านบทบาทของผู้เรียนจากการเป็นผู้รับความรู้ไปสู่การเป็นผู้สร้างความรู้ด้วยตนเอง โดยมุ่งหวังให้ผู้เรียนทุกคนมีองค์ประกอบสมรรถนะที่ครบถ้วนทั้งด้านความรู้ (Knowledge) ทักษะ (Skill) และเจตคติ (Attitude) อันเป็นรากฐานสำคัญของการพัฒนาตนเองอย่างยั่งยืน\n\nเอกสาร \"แนวทางการวิเคราะห์ K-S-A กับสมรรถนะและการเชื่อมโยงตัวชี้วัด\" ฉบับนี้ ได้รับการเรียบเรียงขึ้นโดยมีวัตถุประสงค์เพื่อเป็นแนวทางเชิงยุทธศาสตร์ให้แก่ผู้บริหารสถานศึกษาและครูผู้สอน ในการบูรณาการสมรรถนะสำคัญ 6 ด้าน เข้าสู่การจัดการเรียนรู้ในระดับชั้น ป.1 ถึง ม.3 อย่างเป็นรูปธรรมและมีประสิทธิภาพ ภายในเล่มได้นำเสนอการวิเคราะห์ความเชื่อมโยงอย่างเป็นระบบระหว่างตัวชี้วัดแกนกลางกับสมรรถนะ โดยจำแนกให้เห็นถึงความคาดหวังในด้านความรู้ ทักษะ และเจตคติในแต่ละช่วงชั้น ซึ่งช่วยให้ครูผู้สอนสามารถออกแบบหน่วยการเรียนรู้ที่สอดคล้องกับพฤติกรรมระดับ \"สามารถ\" ของผู้เรียนได้อย่างแม่นยำ\n\nนอกจากนี้ เอกสารดังกล่าวยังได้นำเสนอตัวอย่างเครื่องมือการประเมินผลที่เน้นความหลากหลายและสอดคล้องกับวิถีชีวิตจริง เพื่อให้ครูผู้สอนสามารถนำไปปรับใช้ในชั้นเรียนได้อย่างคล่องตัว อีกทั้งยังเป็นการส่งเสริมให้เกิดวัฒนธรรมการประเมินเพื่อพัฒนา (Assessment for Learning) มากกว่าการมุ่งเน้นการสอบวัดผลเพียงอย่างเดียว ซึ่งเครื่องมือเหล่านี้ได้รับการออกแบบให้คำนึงถึงบริบทของสถานศึกษาและวัฒนธรรมท้องถิ่นของจังหวัดเชียงใหม่เป็นสำคัญ เพื่อให้สมรรถนะของผู้เรียนเชื่อมโยงกับวิถีชีวิตและชุมชนอย่างแท้จริง\n\nหวังเป็นอย่างยิ่งว่า เอกสารฉบับนี้จะเป็นประโยชน์และเป็นกุญแจสำคัญในการขับเคลื่อนคุณภาพการศึกษา ตลอดจนเป็นจุดเริ่มต้นของการสร้างนวัตกรรมการจัดการเรียนรู้ที่เข้มแข็ง ส่งผลให้ผู้เรียนในจังหวัดเชียงใหม่เติบโตเป็นพลเมืองที่มีคุณภาพ มีทักษะการเรียนรู้ในศตวรรษที่ 21 และมีความพร้อมในการเป็นกำลังสำคัญที่จะสร้างสรรค์สังคมและประเทศชาติให้เจริญก้าวหน้าสืบไป",
    "ksaTables":  {
                      "ป.3":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจรายละเอียดและวัตถุประสงค์ของเรื่องราวในสถานการณ์ใกล้ตัว",
                                      "S":  "รับและส่งสารโดยการพูดสื่อสารได้อย่างชัดเจนและมีเป้าหมาย",
                                      "A":  "ตระหนักถึงความแตกต่างของผู้ฟังและมีมารยาทในการสื่อสาร",
                                      "indicator":  "ท 3.1 ป.3/5 พูดสื่อสารได้ชัดเจนตรงตามวัตถุประสงค์",
                                      "reason":  "การส่งสารที่ดีในระดับ ป.3 ผู้เรียนต้องเริ่มรู้จักการเลือกใช้คำพูดเพื่อสื่อสารให้ \"ชัดเจนและตรงตามวัตถุประสงค์\" ซึ่งตรงกับทักษะ (Skill) ย่อยของการสื่อสารที่ต้องการให้ผู้เรียนส่งสารได้อย่างมีเป้าหมาย"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจวิธีการนำเสนอข้อมูลเชิงประจักษ์ (เช่น แผนภูมิ)",
                                      "S":  "รวบรวม แปลความหมายข้อมูล และใช้ข้อมูลเป็นหลักฐานในการหาคำตอบ",
                                      "A":  "มีความมุ่งมั่น อดทนในการแก้โจทย์ปัญหาให้สำเร็จ",
                                      "indicator":  "ค 3.1 ป.3/1 เขียนแผนภูมิรูปภาพ และใช้ข้อมูลจากแผนภูมิรูปภาพในการหาคำตอบของโจทย์ปัญหา",
                                      "reason":  "การอ่านข้อมูลและนำข้อมูลจากแผนภูมิมาหาคำตอบ ต้องอาศัยทักษะการคิดขั้นสูงในการวิเคราะห์ แปลความหมายของข้อมูลจากหลักฐานเชิงประจักษ์ เพื่อตัดสินใจหรือแก้ปัญหาอย่างเป็นเหตุเป็นผล"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจสาเหตุและผลกระทบของปัญหาสิ่งแวดล้อมใกล้ตัว (เช่น มลพิษทางอากาศ)",
                                      "S":  "นำเสนอแนวทางและลงมือปฏิบัติตนเพื่อลดปัญหา",
                                      "A":  "ตระหนักและใส่ใจดูแลสิ่งแวดล้อมรอบตัวอย่างรู้คุณค่า",
                                      "indicator":  "ว 3.2 ป.3/2 ตระหนักถึงความสำคัญของอากาศ โดยนำเสนอแนวทางการปฏิบัติตนในการลดการเกิดมลพิษทางอากาศ",
                                      "reason":  "ตัวชี้วัดนี้สะท้อนสมรรถนะการอยู่ร่วมกับธรรมชาติได้อย่างสมบูรณ์แบบ ทั้งในด้านความตระหนัก (Attitude) และการออกแบบแนวทางแก้ปัญหาหรือการปฏิบัติตน (Skill) เพื่อรักษาสิ่งแวดล้อมให้ยั่งยืน"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "รู้บทบาทหน้าที่และกติกาของการอยู่ร่วมกันในสังคม",
                                      "S":  "มีส่วนร่วมในกิจกรรมส่วนรวมผ่านกระบวนการประชาธิปไตย",
                                      "A":  "เคารพสิทธิของผู้อื่น และกระตือรือร้นในการมีส่วนร่วม",
                                      "indicator":  "ส 2.2 ป.3/1 ระบุบทบาทหน้าที่ของสมาชิกของชุมชนในการมีส่วนร่วมในกิจกรรมต่าง ๆ ตามกระบวนการประชาธิปไตย",
                                      "reason":  "การระบุบทบาทหน้าที่และมีส่วนร่วมในกระบวนการประชาธิปไตย เป็นพื้นฐานสำคัญของความเป็นพลเมือง (Active Citizen) ที่รับผิดชอบต่อหน้าที่ของตนเองในระดับชุมชนและโรงเรียน"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้จักอันตรายและวิธีการจัดการความปลอดภัยในกิจวัตรประจำวัน",
                                      "S":  "ดูแล ป้องกัน และหลีกเลี่ยงตนเองจากสถานการณ์ที่เสี่ยงต่ออุบัติเหตุ",
                                      "A":  "มีวินัยและรับผิดชอบในการปกป้องสวัสดิภาพของตนเอง",
                                      "indicator":  "พ 5.1 ป.3/1 ปฏิบัติตนเพื่อความปลอดภัยจากอุบัติเหตุในบ้าน โรงเรียน และการเดินทาง",
                                      "reason":  "การปฏิบัติตนเพื่อความปลอดภัย สะท้อนถึงสมรรถนะย่อยด้าน \"การจัดการปัญหาและภาวะวิกฤต\" ของการจัดการตนเอง ซึ่งผู้เรียนต้องหลีกเลี่ยงความเสี่ยงและดูแลชีวิตประจำวันของตนเองให้ปลอดภัย"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง และ การสื่อสาร",
                                      "K":  "เข้าใจการใช้ทัศนธาตุ (เส้น รูปร่าง สี) เป็นเครื่องมือในการสื่อสาร",
                                      "S":  "ดัดแปลงจินตนาการและถ่ายทอดความรู้สึกจากชีวิตจริงออกมาเป็นผลงาน",
                                      "A":  "กล้าคิดสร้างสรรค์ นำเสนอผลงานอย่างอิสระและแปลกใหม่",
                                      "indicator":  "ศ 1.1 ป.3/6 วาดภาพถ่ายทอดความคิดความรู้สึกจากเหตุการณ์ชีวิตจริง โดยใช้เส้น รูปร่าง รูปทรง สี และพื้นผิว",
                                      "reason":  "การถ่ายทอด \"ความคิดความรู้สึกจากเหตุการณ์จริง\" ผ่านงานศิลปะ เป็นการใช้การคิดสร้างสรรค์ (HOT) เพื่อผลิตสื่อในการส่งสาร (Communication) ให้ผู้อื่นรับรู้และเข้าใจรายละเอียดในมุมมองของตน"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "รู้กระบวนการและขั้นตอนการทำงานอย่างเป็นระบบ",
                                      "S":  "ปฏิบัติงานตามขั้นตอนอย่างรอบคอบ (สามารถเชื่อมโยงกับการทำงานกลุ่มได้)",
                                      "A":  "มีความรับผิดชอบต่องาน รักษาความสะอาด และใส่ใจสิ่งแวดล้อม",
                                      "indicator":  "ง 1.1 ป.3/3 ทำงานอย่างเป็นขั้นตอนตามกระบวนการทำงานด้วยความสะอาด ความรอบคอบ และอนุรักษ์สิ่งแวดล้อม",
                                      "reason":  "การทำงานให้เป็นขั้นตอนด้วยความรอบคอบ เป็นทักษะ (Skill) พื้นฐานที่จำเป็นอย่างยิ่งในการจัดระบบการทำงาน ก่อนที่จะนำทักษะนี้ไปประยุกต์ใช้ในการรวมพลังทำงานกลุ่มหรือช่วยเหลือส่วนรวมต่อไป"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "รู้คำศัพท์และประโยคคำสั่งในสถานการณ์ที่เกิดขึ้นในห้องเรียน",
                                      "S":  "รับสาร (ฟัง) และส่งสาร (พูด) เพื่อโต้ตอบในสถานการณ์จำลองหรือจริง",
                                      "A":  "อดทนในการรับฟัง กล้าแสดงออกและสื่อสารด้วยความมั่นใจ",
                                      "indicator":  "ต 4.1 ป.3/1 ฟัง/พูดในสถานการณ์ง่าย ๆ ที่เกิดขึ้นในห้องเรียน",
                                      "reason":  "พฤติกรรมการกล้าฟังและพูดในสถานการณ์จริงที่เกิดขึ้นในห้องเรียน เป็นข้อพิสูจน์ของการเปิดใจรับและส่งสาร โดยพยายามทำความเข้าใจความหมายผ่านสถานการณ์ใกล้ตัวที่สุด"
                                  }
                              ],
                      "ป.5":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจจุดมุ่งหมาย ความน่าเชื่อถือของข้อมูล และผลกระทบของสื่อ",
                                      "S":  "ตีความ วิเคราะห์ และประเมินความน่าเชื่อถือของเรื่องที่ฟังและดูอย่างมีเหตุผล",
                                      "A":  "เปิดใจกว้าง ปราศจากอคติในการรับสาร และตระหนักถึงผลกระทบของสื่อ",
                                      "indicator":  "ท 3.1 ป.5/3 วิเคราะห์ความน่าเชื่อถือจากเรื่องที่ฟังและดูอย่างมีเหตุผล",
                                      "reason":  "พฤติกรรมสำคัญของการสื่อสารในระดับ ป.5 คือการรับสารอย่างมีสติ ผู้เรียนต้องสามารถแยกแยะข้อเท็จจริง ตีความ และ \"ประเมินความน่าเชื่อถือ\" ของข้อมูลข่าวสารหรือสื่อที่ได้รับอย่างมีวิจารณญาณและเป็นเหตุเป็นผล"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจวิธีการนำเสนอข้อมูลเชิงประจักษ์ที่มีความซับซ้อน (เช่น กราฟเส้น) และความสัมพันธ์ของข้อมูล",
                                      "S":  "วิเคราะห์ข้อมูล แปลความหมายจากกราฟเพื่อใช้เป็นหลักฐานในการหาข้อสรุปหรือแก้ปัญหา",
                                      "A":  "มุ่งมั่น พยายามในการคิดแก้ปัญหาอย่างเป็นระบบ",
                                      "indicator":  "ค 3.1 ป.5/1 ใช้ข้อมูลจากกราฟเส้นในการหาคำตอบของโจทย์ปัญหา",
                                      "reason":  "การอ่านกราฟเส้นแล้วนำข้อมูลมาแก้ปัญหา ต้องอาศัยทักษะการคิดเชิงระบบ (System Thinking) และการวิเคราะห์ข้อมูลเพื่อสร้างข้อสรุปที่แม่นยำ ซึ่งเป็นพฤติกรรมบ่งชี้ของการคิดขั้นสูงในการรวบรวมและแปลความหมายข้อมูล"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจความสำคัญของทรัพยากรธรรมชาติและผลกระทบจากการใช้งาน",
                                      "S":  "ออกแบบและนำเสนอแนวทางการอนุรักษ์หรือแก้ปัญหาทรัพยากรอย่างยั่งยืน",
                                      "A":  "ตระหนักถึงคุณค่าของทรัพยากรธรรมชาติและใส่ใจดูแลสิ่งแวดล้อมรอบตัว",
                                      "indicator":  "ว 3.2 ป.5/2 ตระหนักถึงคุณค่าของน้ำโดยนำเสนอแนวทางการใช้น้ำอย่างประหยัดและการอนุรักษ์น้ำ",
                                      "reason":  "ตัวชี้วัดนี้สะท้อนพฤติกรรมการเป็นผู้ที่ \"ใส่ใจและดูแลสิ่งแวดล้อม\" อย่างชัดเจน ผู้เรียนไม่เพียงแต่รู้คุณค่าของน้ำ (Attitude) แต่ยังต้องสามารถหาแนวทางและลงมือแก้ปัญหาเพื่อการใช้ทรัพยากรอย่างประหยัดและยั่งยืน (Skill)"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "รู้จักสิทธิมนุษยชน สิทธิเด็ก และวิธีการปกป้องคุ้มครองสิทธิ",
                                      "S":  "เสนอวิธีการและมีส่วนร่วมในการปกป้องสิทธิของตนเองและผู้อื่น",
                                      "A":  "เห็นอกเห็นใจ เคารพสิทธิเสรีภาพผู้อื่น และไม่เพิกเฉยเมื่อเห็นการละเมิดสิทธิ",
                                      "indicator":  "ส 2.1 ป.5/2 เสนอวิธีการปกป้องคุ้มครองตนเอง หรือผู้อื่นจากการละเมิดสิทธิเด็ก",
                                      "reason":  "ตรงกับนิยามการเป็นพลเมืองที่เข้มแข็งในระดับ ป.4-6 ที่คาดหวังให้ผู้เรียน \"รู้จักและปกป้องสิทธิเสรีภาพของตนเองและผู้อื่น\" ตลอดจนพยายามให้เกียรติและช่วยเหลือผู้อื่นในสังคมให้พ้นจากการถูกละเมิด"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การรวมพลังทำงานเป็นทีม (บูรณาการการจัดการตนเอง)",
                                      "K":  "เข้าใจสาเหตุและพฤติกรรมที่เหมาะสมในการเกิดความขัดแย้ง",
                                      "S":  "จัดการความขัดแย้งเชิงบวกด้วยเหตุผล และสื่อสารความรู้สึกอย่างเหมาะสม",
                                      "A":  "ยอมรับความแตกต่าง ไม่ใช้ความรุนแรง และมุ่งเน้นการแก้ปัญหามากกว่าเอาชนะ",
                                      "indicator":  "พ 2.1 ป.5/3 ระบุพฤติกรรมที่พึงประสงค์และไม่พึงประสงค์ในการแก้ไขปัญหาความขัดแย้งในครอบครัวและกลุ่มเพื่อน",
                                      "reason":  "การระบุพฤติกรรมเพื่อแก้ไขปัญหาความขัดแย้ง สอดคล้องกับทักษะการทำงานเป็นทีม (Teamwork) ในด้าน \"การมีทักษะพื้นฐานในการแก้ไขความขัดแย้งเชิงบวก\" โดยปฏิเสธความรุนแรงและมุ่งเน้นความสัมพันธ์อันดีระหว่างกัน"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจองค์ประกอบศิลป์ การจัดวาง และการสื่อความหมาย",
                                      "S":  "วิเคราะห์ชิ้นงาน ระบุข้อบกพร่อง และออกแบบวิธีปรับปรุงผลงานให้ดีขึ้น",
                                      "A":  "ยอมรับข้อบกพร่อง มีความคิดยืดหยุ่นเพื่อต่อยอดและพัฒนาผลงาน",
                                      "indicator":  "ศ 1.1 ป.5/6 ระบุปัญหาในการจัดองค์ประกอบศิลป์และการสื่อความหมายในงานทัศนศิลป์ของตนเอง และบอกวิธีการปรับปรุงงานให้ดีขึ้น",
                                      "reason":  "การระบุปัญหาในงานตนเองแล้วหาทางปรับปรุงให้ดีขึ้น สะท้อนการประยุกต์ใช้การคิดขั้นสูง (HOT) ในมิติของการ \"วิเคราะห์องค์ประกอบของชิ้นงานหรือวิธีการ และพัฒนาชิ้นงานโดยต่อยอดจากของเดิม\""
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "รู้กระบวนการจัดการและการทำงานอย่างเป็นระบบ",
                                      "S":  "วางแผน จัดระบบการทำงานอย่างเป็นลำดับขั้น และนำความคิดสร้างสรรค์มาพัฒนางาน",
                                      "A":  "มีความรับผิดชอบ ประณีต และมุ่งมั่นทำงานให้บรรลุเป้าหมาย",
                                      "indicator":  "ง 1.1 ป.5/2 ใช้ทักษะการจัดการในการทำงานอย่างเป็นระบบ ประณีต และมีความคิดสร้างสรรค์",
                                      "reason":  "ทักษะการจัดการอย่างเป็นระบบและสร้างสรรค์ เป็นสมรรถนะพื้นฐานหลักก่อนนำไปสู่ \"การรวมพลังทำงานเป็นทีม\" เพราะผู้เรียนต้องรู้จักวางแผนการทำงานอย่างเป็นลำดับขั้น เพื่อนำไปสู่การบรรลุผลสำเร็จตามเป้าหมายของทั้งตนเองและทีม"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจคำศัพท์ โครงสร้างประโยคเพื่อการแสดงความรู้สึกและให้เหตุผล",
                                      "S":  "สื่อสาร (พูด/เขียน) เพื่อถ่ายทอดความรู้สึกพร้อมแสดงเหตุผลประกอบที่ชัดเจน",
                                      "A":  "มีความมั่นใจ กล้าสื่อสาร และรับผิดชอบต่อสารหรือเหตุผลที่ส่งออกไป",
                                      "indicator":  "ต 1.2 ป.5/5 พูด/เขียนแสดงความรู้สึกของตนเองเกี่ยวกับเรื่องต่าง ๆ ใกล้ตัวและกิจกรรมต่าง ๆ พร้อมทั้งให้เหตุผลสั้น ๆ ประกอบ",
                                      "reason":  "การสื่อสารในระดับ ป.5 ผู้เรียนไม่ได้แค่ส่งสารโต้ตอบธรรมดา แต่ต้องเพิ่มการ \"ให้เหตุผลประกอบ\" ซึ่งตรงกับสมรรถนะการสื่อสารที่เน้นการกำหนดจุดมุ่งหมาย และอธิบายแนวคิดเพื่อสร้างความเข้าใจที่ลึกซึ้งขึ้นแก่ผู้ฟัง"
                                  }
                              ],
                      "ม.2":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจการประเมินคุณค่าสารในมิติความจริง ความดี ความงาม และกฎหมายที่เกี่ยวข้องกับสื่อ",
                                      "S":  "สรุปประเด็น ตีความ วิเคราะห์ และออกแบบการสื่อสารที่ซับซ้อนได้อย่างมีศิลปะ",
                                      "A":  "ปราศจากอคติ และคำนึงถึงประโยชน์ของการสื่อสารต่อตนเองและสังคม",
                                      "indicator":  "ท 3.1 ม.2/3 วิเคราะห์และวิจารณ์เรื่องที่ฟังและดูอย่างมีเหตุผลเพื่อนำข้อคิดมาประยุกต์ใช้ในการดำเนินชีวิต",
                                      "reason":  "การวิเคราะห์และวิจารณ์เรื่องที่ฟังและดู สอดคล้องกับการรับและส่งสารที่ผู้เรียนต้อง \"ตีความ วิเคราะห์ และประเมินคุณค่า ในมิติความจริง ความดี ความงาม\" เพื่อนำข้อคิดไปใช้ให้เกิดประโยชน์ต่อชีวิตประจำวันอย่างปราศจากอคติ"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจโครงสร้างของปัญหาและความสัมพันธ์ของข้อมูลที่ซับซ้อน",
                                      "S":  "วางแผน เลือกรวบรวม วิเคราะห์ แปลความหมายข้อมูล และเปรียบเทียบแหล่งข้อมูลเพื่อลงข้อสรุป",
                                      "A":  "ยอมรับและปรับปรุงข้อสรุปตามข้อมูลและหลักฐานเชิงประจักษ์ใหม่อย่างมีเหตุผล",
                                      "indicator":  "ค 3.1 ม.2/1 เข้าใจและใช้ความรู้ทางสถิติในการนำเสนอข้อมูลและวิเคราะห์ข้อมูลจากแผนภาพจุด แผนภาพต้น-ใบ ฮิสโทแกรม และค่ากลางของข้อมูล และแปลความหมายผลลัพธ์...",
                                      "reason":  "การนำเสนอและวิเคราะห์ข้อมูลทางสถิติ ต้องอาศัยทักษะการคิดขั้นสูงในการ \"วางแผนและดำเนินการสำรวจตรวจสอบ เลือกวิธีการเก็บรวบรวมข้อมูล วิเคราะห์ข้อมูลเพื่อสร้างข้อสรุปที่แม่นยำและน่าเชื่อถือ\""
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจสาเหตุ กระบวนการ และปัจจัยของปรากฏการณ์ที่มีผลต่อชีวิตและสิ่งแวดล้อม",
                                      "S":  "ตั้งคำถาม รวบรวมข้อมูล อธิบายสาเหตุ และแก้ปัญหาที่เกี่ยวข้องกับระบบธรรมชาติด้วยเทคโนโลยี",
                                      "A":  "มุ่งมั่น หาสาเหตุ และตระหนักถึงผลกระทบจากการใช้ทรัพยากรต่อสังคมและสิ่งแวดล้อม",
                                      "indicator":  "ว 3.2 ม.2/2 ประเมินการปฏิบัติตนในการใช้เชื้อเพลิงซากดึกดำบรรพ์ โดยคำนึงถึงผลกระทบต่อสิ่งแวดล้อมและธรรมชาติ",
                                      "reason":  "ตัวชี้วัดนี้สะท้อนพฤติกรรมการอยู่ร่วมกับธรรมชาติอย่างยั่งยืน โดยผู้เรียนต้องสามารถ \"อธิบายความเชื่อมโยงกันอย่างเป็นระบบ\" ของการใช้ทรัพยากร และตระหนักถึงผลกระทบที่เกิดขึ้นต่อสิ่งแวดล้อม เพื่อแก้ปัญหาหรือเสนอแนวทางฟื้นฟูธรรมชาติ"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "เข้าใจสิทธิเสรีภาพ บทบาทหน้าที่ กฎกติกาทางสังคม และวิถีประชาธิปไตย",
                                      "S":  "ติดตามข้อมูลข่าวสาร ปกป้องสิทธิ และมีส่วนร่วมในการหาทางออกด้วยสันติวิธี",
                                      "A":  "เห็นอกเห็นใจ (Empathy) เคารพความหลากหลาย และช่วยเหลือผู้อื่นโดยไม่เลือกปฏิบัติ",
                                      "indicator":  "ส 2.1 ม.2/2 เห็นคุณค่าในการปฏิบัติตนตามสถานภาพ บทบาท สิทธิ เสรีภาพ หน้าที่ในฐานะพลเมืองดีตามวิถีประชาธิปไตย",
                                      "reason":  "พฤติกรรมหลักของการเป็นพลเมืองที่เข้มแข็งคือการ \"รู้จักและปกป้องสิทธิเสรีภาพของตนเอง และผู้อื่น... เคารพและปฏิบัติตนตามกฎ กติกาทางสังคม มีความรับผิดชอบต่อบทบาทหน้าที่พลเมืองประชาธิปไตย\" อย่างเป็นรูปธรรม"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รับรู้และเข้าใจอารมณ์ ความรู้สึก ความเครียด และผลของการกระทำของตนเอง",
                                      "S":  "กำกับตนเอง จัดการความเครียด และฟื้นคืนจากสภาพปัญหาเมื่อเผชิญภาวะวิกฤต",
                                      "A":  "มีความภาคภูมิใจในตนเอง มีกรอบความคิดแบบเติบโต (Growth Mindset) และรับผิดชอบต่อตนเอง",
                                      "indicator":  "พ 4.1 ม.2/5 อธิบายวิธีจัดการกับอารมณ์และความเครียด",
                                      "reason":  "สอดคล้องโดยตรงกับองค์ประกอบการจัดการตนเองด้าน \"การจัดการอารมณ์และความเครียด\" โดยผู้เรียน ม.ต้น ต้องสามารถ \"รับรู้และจัดการอารมณ์และความเครียด\" ของตนเองได้เมื่อเผชิญปัญหาในชีวิตประจำวันหรือการเรียน"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจองค์ประกอบและรูปแบบในการสื่อความหมายหรือสร้างสรรค์ชิ้นงาน",
                                      "S":  "พัฒนาชิ้นงานโดยนำความคิดที่แปลกใหม่หรือดัดแปลงความคิดเดิมมาใช้สร้างสรรค์ผลงาน",
                                      "A":  "กล้าคิดสร้างสรรค์ มีความยืดหยุ่น และมีอิสระในการนำเสนอแนวคิด",
                                      "indicator":  "ศ 1.1 ม.2/3 วาดภาพด้วยเทคนิคที่หลากหลาย ในการสื่อความหมายและเรื่องราวต่าง ๆ",
                                      "reason":  "การประยุกต์ใช้เทคนิคที่หลากหลายเพื่อวาดภาพสื่อความหมาย ต้องใช้การคิดสร้างสรรค์ระดับขั้นสูงเพื่อ \"พัฒนาชิ้นงาน หรือวิธีการ โดยใช้ความคิดที่แปลกใหม่ ที่ไม่ซ้ำใคร หรือพัฒนาต่อยอดจากของเดิม\" ให้สื่อสารถึงแนวคิดได้ชัดเจน"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "เข้าใจเป้าหมาย ขั้นตอนการทำงาน และบทบาทหน้าที่ในการทำงานร่วมกับผู้อื่น",
                                      "S":  "เป็นผู้นำและผู้ตามที่ดี มีส่วนร่วมตัดสินใจ ตรวจสอบงานอย่างเป็นระบบ และจัดการความขัดแย้ง",
                                      "A":  "เคารพความแตกต่าง เห็นคุณค่าของทุกคน โปร่งใส และรับผิดชอบต่อเป้าหมายร่วมกัน",
                                      "indicator":  "ง 1.1 ม.2/2 ทำงานอย่างมีกระบวนการ ตามขั้นตอนและมีประสิทธิภาพ",
                                      "reason":  "กระบวนการทำงานที่มีประสิทธิภาพในระดับมัธยม มักบูรณาการอยู่ในรูปแบบโครงงานหรือกลุ่ม ซึ่งผู้เรียนจะต้อง \"ตรวจสอบและพัฒนางานร่วมกับผู้อื่นอย่างเป็นระบบ มีวิธีการทำงานที่โปร่งใสตรวจสอบได้\" เพื่อขับเคลื่อนทีมและชิ้นงานให้ลุล่วง"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจความหมาย ข้อเท็จจริง และเจตนาในการสื่อสารผ่านภาษาที่หลากหลาย",
                                      "S":  "รับและส่งสาร ตีความ และออกแบบการสื่อสารที่ซับซ้อนได้อย่างมีศิลปะและตรงเป้าหมาย",
                                      "A":  "ปราศจากอคติ เคารพความคิดเห็นและวัฒนธรรมที่แตกต่างของผู้รับสาร",
                                      "indicator":  "ต 1.2 ม.2/5 พูดและเขียนแสดงความรู้สึกและความคิดเห็นของตนเองเกี่ยวกับเรื่องต่าง ๆ กิจกรรม และประสบการณ์ พร้อมทั้งให้เหตุผลประกอบอย่างเหมาะสม",
                                      "reason":  "การให้เหตุผลประกอบการแสดงความรู้สึกและความคิดเห็นข้ามวัฒนธรรม สอดคล้องกับพฤติกรรมการสื่อสารที่ต้อง \"วิเคราะห์ และประเมินคุณค่า... สามารถออกแบบการสื่อสารที่ซับซ้อนได้อย่างมีศิลปะ และสร้างสรรค์\" เพื่อส่งสารให้ผู้อื่นเข้าใจแนวคิดอย่างมีวิจารณญาณ"
                                  }
                              ],
                      "ม.3":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจการประเมินคุณค่าสารในมิติความจริง ความดี ความงาม และรู้กฎหมายที่เกี่ยวข้องกับการสื่อสาร",
                                      "S":  "รับและส่งสาร ตีความ วิเคราะห์ และออกแบบการสื่อสารที่ซับซ้อนได้อย่างมีศิลปะและสร้างสรรค์",
                                      "A":  "ปราศจากอคติ และคำนึงถึงประโยชน์ทั้งต่อตนเอง กลุ่ม และสังคม",
                                      "indicator":  "ท 3.1 ม.3/5 พูดโน้มน้าวโดยนำเสนอเหตุผลและเรื่องราวอย่างมีวิจารณญาณ",
                                      "reason":  "การพูดโน้มน้าวอย่างมีวิจารณญาณ สอดคล้องกับพฤติกรรมการสื่อสารใน ม.ต้น ที่ผู้เรียนต้องสามารถวิเคราะห์ ประเมินคุณค่า และออกแบบการสื่อสารที่ซับซ้อนเพื่อส่งสารและโน้มน้าวใจผู้อื่นอย่างสร้างสรรค์และปราศจากอคติ"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจความสัมพันธ์เชิงโครงสร้างและสาเหตุของปัญหาหรือสถานการณ์ที่ซับซ้อน",
                                      "S":  "รวบรวม เปรียบเทียบข้อมูล วิเคราะห์ แปลความหมาย และสร้างแบบจำลองเพื่อแสดงโครงสร้างของปัญหา",
                                      "A":  "ยอมรับและปรับปรุงข้อสรุปตามข้อมูลและหลักฐานใหม่ๆ อย่างมีเหตุผล",
                                      "indicator":  "ค 5.1 ม.3/2 หาความน่าจะเป็นของเหตุการณ์จากการทดลองสุ่มที่ผลแต่ละตัวมีโอกาสเกิดขึ้นเท่า ๆ กัน และใช้ความรู้เกี่ยวกับความน่าจะเป็นในการคาดการณ์ได้อย่างสมเหตุสมผล",
                                      "reason":  "การใช้ความน่าจะเป็นในการคาดการณ์ ต้องอาศัยทักษะการคิดขั้นสูงในการรวบรวม วิเคราะห์ข้อมูล และเปรียบเทียบหลักฐานเชิงประจักษ์ เพื่อนำมาลงข้อสรุปและคาดการณ์สถานการณ์ที่ซับซ้อนได้อย่างสมเหตุสมผล"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจสาเหตุ กระบวนการของปรากฏการณ์ที่ซับซ้อน และหลักการของเทคโนโลยีที่เกี่ยวข้อง",
                                      "S":  "ประเมินความน่าเชื่อถือของข้อมูล แก้ปัญหาเฉพาะหน้าที่ไม่คาดคิด และใช้เทคโนโลยีสร้าง/แบ่งปันข้อมูลอย่างปลอดภัย",
                                      "A":  "มุ่งมั่น อดทน จดจ่อในการหาสาเหตุ และคำนึงถึงผลกระทบต่อสังคมและสิ่งแวดล้อม",
                                      "indicator":  "ว 2.2 ม.3/1 วิเคราะห์สภาพปัญหาสิ่งแวดล้อม ทรัพยากรธรรมชาติในท้องถิ่น และเสนอแนวทางในการแก้ไขปัญหา",
                                      "reason":  "สอดคล้องกับสมรรถนะที่มุ่งเน้นให้ผู้เรียนวิเคราะห์หาสาเหตุของปรากฏการณ์ที่ซับซ้อน และสามารถเสนอแนวทางในการปกป้อง หรือฟื้นฟูสิ่งแวดล้อมในชุมชนได้อย่างเป็นระบบ"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "เข้าใจสิทธิเสรีภาพ กฎกติกาทางสังคม และวิถีประชาธิปไตย",
                                      "S":  "ปกป้องสิทธิเสรีภาพ ริเริ่มมีส่วนร่วมทางสังคม และหาทางออกของปัญหาด้วยสันติวิธี",
                                      "A":  "เห็นอกเห็นใจผู้อื่น (Empathy) ทั้งในโลกจริงและโลกเสมือน ให้เกียรติและไม่เลือกปฏิบัติ",
                                      "indicator":  "ส 2.1 ม.3/2 มีส่วนร่วมในการปกป้องคุ้มครองผู้อื่นตามหลักสิทธิมนุษยชน",
                                      "reason":  "พฤติกรรมหลักของการเป็นพลเมืองที่เข้มแข็งในระดับ ม.ต้น คือการรู้จักและปกป้องสิทธิเสรีภาพของตนเองและผู้อื่น ตลอดจนให้เกียรติและช่วยเหลือผู้อื่นโดยไม่เลือกปฏิบัติ ซึ่งตรงกับหลักสิทธิมนุษยชน"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้จักตนเอง เข้าใจอารมณ์ และตระหนักถึงผลของการกระทำ",
                                      "S":  "กำกับตนเองให้ลงมือทำตามแผน จัดการความเครียด และฟื้นคืนจากสภาพปัญหาเมื่อเผชิญภาวะวิกฤต",
                                      "A":  "มีความภาคภูมิใจในตนเอง มีกรอบความคิดแบบเติบโต (Growth Mindset) และกล้าแสดงออกตามจุดยืน",
                                      "indicator":  "พ 5.1 ม.3/2 วิเคราะห์ปัจจัยเสี่ยง และพฤติกรรมเสี่ยงที่มีผลต่อสุขภาพและแนวทางป้องกัน",
                                      "reason":  "การวิเคราะห์ปัจจัยเสี่ยงและหาแนวทางป้องกัน ตรงกับทักษะการจัดการตนเองด้านการ \"แก้ไขปัญหา มีความรับผิดชอบในผลของการกระทำของตนเอง และฟื้นคืนจากสภาพปัญหาเมื่อเผชิญภาวะวิกฤต\" เพื่อรักษาสุขภาวะของตนเอง"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจองค์ประกอบและเทคนิคในการสร้างสรรค์นวัตกรรมหรือชิ้นงาน",
                                      "S":  "พัฒนาชิ้นงานหรือวิธีการโดยใช้ความคิดแปลกใหม่ที่ไม่ซ้ำใคร หรือต่อยอดจากของเดิม",
                                      "A":  "มีความคิดสร้างสรรค์ และมีอิสระในการนำเสนอความคิดเห็น",
                                      "indicator":  "ศ 1.1 ม.3/6 สร้างสรรค์งานทัศนศิลป์ทั้ง 2 มิติ และ 3 มิติ เพื่อถ่ายทอดประสบการณ์และจินตนาการ",
                                      "reason":  "การสร้างสรรค์งาน 3 มิติเพื่อถ่ายทอดจินตนาการ ต้องประยุกต์ใช้การคิดขั้นสูงในการ \"พัฒนาชิ้นงานหรือวิธีการ โดยใช้ความคิดที่แปลกใหม่ที่ไม่ซ้ำใคร หรือพัฒนาต่อยอดจากของเดิมให้เหมาะสมต่อการใช้งานจริง\""
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "เข้าใจกระบวนการทำงานร่วมกับผู้อื่นอย่างเป็นระบบและโปร่งใส",
                                      "S":  "เป็นผู้นำตนเอง มีส่วนร่วมในการตัดสินใจ และจัดการความขัดแย้งด้วยความเข้าใจ",
                                      "A":  "เคารพความแตกต่าง ยอมรับความเสมอภาค และเห็นคุณค่าของทุกคนอย่างเท่าเทียมกันโดยไม่เลือกปฏิบัติ",
                                      "indicator":  "ง 1.1 ม.3/2 สร้างชิ้นงานหรือจัดผลงานอย่างมีขั้นตอน ผ่านการประยุกต์ใช้ความรู้ และการทำงานเป็นกลุ่ม",
                                      "reason":  "การทำงานเป็นกลุ่มเพื่อสร้างชิ้นงาน เป็นเวทีที่ผู้เรียนต้อง \"สร้างการมีส่วนร่วมในการตัดสินใจและกระบวนการทำงาน ตรวจสอบและพัฒนางานร่วมกับผู้อื่นอย่างเป็นระบบ มีวิธีการทำงานที่โปร่งใสตรวจสอบได้\" เพื่อให้ชิ้นงานสำเร็จลุล่วง"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจข้อมูลข่าวสาร ความรู้สึก และแก่นแนวคิดในภาษาต่างประเทศ",
                                      "S":  "รับและส่งสาร สรุปประเด็น ตีความ และประเมินคุณค่าผ่านสื่อที่หลากหลาย",
                                      "A":  "ปราศจากอคติ และเคารพความแตกต่างทางความคิดและวัฒนธรรม",
                                      "indicator":  "ต 1.2 ม.3/5 พูดและเขียนบรรยายความรู้สึก และความคิดเห็นของตนเองเกี่ยวกับเรื่องต่าง ๆ กิจกรรม ประสบการณ์ และข่าว/เหตุการณ์ พร้อมทั้งให้เหตุผลประกอบอย่างเหมาะสม",
                                      "reason":  "การให้เหตุผลประกอบในการพูด/เขียนแสดงความคิดเห็นข้ามวัฒนธรรม สอดคล้องกับพฤติกรรมการสื่อสารที่ต้อง \"สรุปประเด็น ตีความ วิเคราะห์ และประเมินคุณค่า ในมิติความจริง ความดี ความงาม ที่มีความซับซ้อนมากขึ้น\" อย่างสร้างสรรค์"
                                  }
                              ],
                      "ป.2":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจข้อเท็จจริงและเจตนาของการสื่อสารในสถานการณ์ใกล้ตัว",
                                      "S":  "สื่อสารเรื่องราว ความรู้สึก และรับส่งสารได้อย่างมีเป้าหมายและรายละเอียดที่ชัดเจนขึ้น",
                                      "A":  "เคารพผู้ฟังและมีมารยาทในการสื่อสาร",
                                      "indicator":  "ท 3.1 ป.2/6 พูดสื่อสารได้ชัดเจนตรงตามวัตถุประสงค์",
                                      "reason":  "การพูดสื่อสารให้ชัดเจนตรงตามวัตถุประสงค์ สอดคล้องกับทักษะ (Skill) การส่งสารที่มีรายละเอียดและการเลือกใช้กลวิธีการสื่อสารเพื่อให้บรรลุเป้าหมายได้อย่างมีประสิทธิภาพ"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจความเชื่อมโยงและเหตุผลของปัญหาที่พบในชีวิตประจำวัน",
                                      "S":  "ออกแบบวิธีแก้ปัญหา นำข้อมูลที่มีมาจัดกระบวนการแก้ปัญหาอย่างเป็นลำดับขั้นตอน",
                                      "A":  "มุ่งมั่นและพยายามในการแก้ปัญหาด้วยตนเอง",
                                      "indicator":  "ค 1.1 ป.2/4 แสดงวิธีหาคำตอบของโจทย์ปัญหา 2 ขั้นตอนของจำนวนนับไม่เกิน 1,000 และ 0",
                                      "reason":  "การแก้โจทย์ปัญหาคณิตศาสตร์แบบ \"2 ขั้นตอน\" ต้องอาศัยทักษะการคิดขั้นสูง (Higher Order Thinking) ในการเชื่อมโยงความสัมพันธ์ของข้อมูล วางแผน และลงมือแก้ปัญหาอย่างเป็นระบบ"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจคุณสมบัติของทรัพยากรรอบตัวและผลกระทบจากการใช้งาน",
                                      "S":  "นำความรู้ทางวิทยาศาสตร์มาประยุกต์ใช้เพื่อแก้ปัญหาเรื่องสิ่งแวดล้อมใกล้ตัว",
                                      "A":  "ใส่ใจดูแลสิ่งแวดล้อม และใช้ทรัพยากรอย่างรู้คุณค่า",
                                      "indicator":  "ว 2.1 ป.2/4 ตระหนักถึงประโยชน์ของการนำวัสดุที่ใช้แล้วกลับมาใช้ใหม่ โดยการนำวัสดุที่ใช้แล้วกลับมาใช้ใหม่",
                                      "reason":  "การนำวัสดุที่ใช้แล้วกลับมาใช้ใหม่สะท้อนถึงเจตคติ (Attitude) ในการตระหนักรู้คุณค่าของทรัพยากรและการลงมือดูแลสิ่งแวดล้อมอย่างยั่งยืนตามสมรรถนะโดยตรง"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "เข้าใจสิทธิ เสรีภาพ และความหลากหลายของบุคคลในสังคม",
                                      "S":  "ปฏิบัติตนตามกฎกติกา และอยู่ร่วมกับผู้อื่นได้",
                                      "A":  "เคารพความแตกต่าง ยอมรับผู้อื่นโดยปราศจากอคติ",
                                      "indicator":  "ส 2.1 ป.2/3 แสดงพฤติกรรมในการยอมรับความคิด ความเชื่อ และการปฏิบัติของบุคคลอื่นที่แตกต่างกันโดยปราศจากอคติส",
                                      "reason":  ""
                                  },
                                  {
                                      "subject":  "2.1 ป.2/4 เคารพในสิทธิ เสรีภาพของตนเองและผู้อื่น",
                                      "competency":  "",
                                      "K":  "",
                                      "S":  "",
                                      "A":  "",
                                      "indicator":  "",
                                      "reason":  ""
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้จักสิ่งถูก-ผิด และแยกแยะสถานการณ์ที่เป็นความเสี่ยงหรืออันตรายต่อตนเองได้",
                                      "S":  "หลีกเลี่ยงการพาตนเองไปสู่ความเสี่ยง และจัดการดูแลความปลอดภัยของตนเอง",
                                      "A":  "มีความรับผิดชอบในการปกป้องชีวิตและร่างกายของตนเอง",
                                      "indicator":  "พ 5.1 ป.2/1 ปฏิบัติตนในการป้องกันอุบัติเหตุที่อาจเกิดขึ้นทางน้ำ และทางบก",
                                      "reason":  "การรู้จักปฏิบัติตนเพื่อป้องกันอุบัติเหตุ เป็นการแสดงพฤติกรรมบ่งชี้ของการจัดการตนเอง (Self-Management) ในด้านการจัดการปัญหาและหลีกเลี่ยงความเสี่ยงในชีวิตประจำวัน"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การสื่อสาร และ การคิดขั้นสูง",
                                      "K":  "รู้จักรูปแบบการสื่อความหมายผ่านผลงานศิลปะ",
                                      "S":  "ถ่ายทอดเรื่องราว จินตนาการ และความคิดสร้างสรรค์ออกมาเป็นชิ้นงาน",
                                      "A":  "มีความเป็นอิสระในการนำเสนอความคิด",
                                      "indicator":  "ศ 1.1 ป.2/6 วาดภาพเพื่อถ่ายทอดเรื่องราวเกี่ยวกับครอบครัวของตนเองและเพื่อนบ้าน",
                                      "reason":  "การใช้ศิลปะวาดภาพเพื่อเล่าเรื่องราว เป็นการบูรณาการทั้งทักษะการคิด (จินตนาการ/ดัดแปลง) และทักษะการสื่อสาร (ส่งสารผ่านภาพ) เพื่อถ่ายทอดเรื่องราวใกล้ตัวให้ผู้อื่นเข้าใจ"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "รู้บทบาทหน้าที่และความสามารถของตนเองที่เป็นประโยชน์ต่อส่วนรวม",
                                      "S":  "ลงมือปฏิบัติงานเพื่อเป้าหมายร่วมกันของทีม (ในที่นี้คือครอบครัว)",
                                      "A":  "มีจิตสาธารณะ เสียสละ และช่วยเหลือเพื่อนร่วมทีมด้วยความเต็มใจ",
                                      "indicator":  "ง 1.1 ป.2/3 ทำงานเพื่อช่วยเหลือตนเองและครอบครัวอย่างปลอดภัย",
                                      "reason":  "\"ครอบครัว\" คือทีมแรกของนักเรียน การทำงานเพื่อช่วยเหลือครอบครัวสะท้อนถึงการรู้บทบาทหน้าที่ของตนเอง การมีส่วนร่วม และการลงมือทำเพื่อบรรลุเป้าหมายของทีม (Teamwork)"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "รู้คำศัพท์และประโยคที่ใช้ในการสื่อสารแบบง่ายๆ",
                                      "S":  "สามารถรับและส่งสารผ่านภาษาโต้ตอบในสถานการณ์จริงได้",
                                      "A":  "อดทนในการรับฟังและกล้าที่จะแลกเปลี่ยนข้อมูลกับบุคคลอื่น",
                                      "indicator":  "ต 1.2 ป.2/1 โต้ตอบด้วยคำสั้น ๆ ง่าย ๆ ในการสื่อสารระหว่างบุคคลตามแบบที่ฟัง",
                                      "reason":  "การกล้าโต้ตอบระหว่างบุคคล สะท้อนพฤติกรรมการรับและส่งสารในสถานการณ์ใกล้ตัว ซึ่งเป็นรากฐานของการสื่อสารข้ามวัฒนธรรมและการรับฟังอย่างตั้งใจ"
                                  }
                              ],
                      "ม.1":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจจุดมุ่งหมาย ประเด็นสำคัญ และการประเมินคุณค่าจากเรื่องที่รับสาร",
                                      "S":  "สื่อสาร แสดงความคิดเห็น และสรุปประเด็นได้อย่างสร้างสรรค์และมีศิลปะ",
                                      "A":  "ปราศจากอคติ และคำนึงถึงประโยชน์ต่อส่วนรวม",
                                      "indicator":  "ท 3.1 ม.1/3 พูดแสดงความคิดเห็นอย่างสร้างสรรค์เกี่ยวกับเรื่องที่ฟังและดู",
                                      "reason":  "การพูดแสดงความคิดเห็นอย่างสร้างสรรค์ สอดคล้องกับพฤติกรรมการสื่อสารที่คาดหวังให้ผู้เรียนระดับ ม.ต้น สามารถประเมินคุณค่าสาร สรุปประเด็น และ \"ออกแบบการสื่อสารได้อย่างมีศิลปะและสร้างสรรค์\" เพื่อแลกเปลี่ยนความคิดเห็นกับผู้อื่น"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจความสัมพันธ์เชิงโครงสร้างของปัญหาและหลักการทางคณิตศาสตร์",
                                      "S":  "วิเคราะห์ปัญหา ระบุตัวแปร และประยุกต์ใช้สมการหรือแบบจำลองเพื่อหาคำตอบ",
                                      "A":  "มีความพยายาม มุ่งมั่นแก้ปัญหาอย่างเป็นระบบและยอมรับหลักฐาน",
                                      "indicator":  "ค 1.3 ม.1/1 เข้าใจและใช้สมบัติของการเท่ากันและสมบัติของจำนวนเพื่อวิเคราะห์และแก้ปัญหาโดยใช้สมการเชิงเส้นตัวแปรเดียว",
                                      "reason":  "การใช้สมการเชิงเส้นตัวแปรเดียวเพื่อแก้ปัญหา เป็นการฝึกทักษะการคิดเชิงระบบ (System Thinking) ในการ \"ระบุปัญหา วิเคราะห์และจัดหมวดหมู่หรือกำหนดตัวแปรที่เกี่ยวข้อง\" เพื่อสร้างข้อสรุปหรือหาคำตอบที่เป็นรูปธรรม"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจสาเหตุและผลกระทบของการเปลี่ยนแปลงในระบบธรรมชาติ",
                                      "S":  "รวบรวมข้อมูล อธิบายสาเหตุ และนำเสนอแนวทางเพื่อรับมือกับการเปลี่ยนแปลง",
                                      "A":  "ตระหนักถึงผลกระทบต่อสิ่งแวดล้อม และมีส่วนร่วมในการปกป้องฟื้นฟู",
                                      "indicator":  "ว 3.2 ม.1/7 ตระหนักถึงผลกระทบของการเปลี่ยนแปลงภูมิอากาศโลก โดยนำเสนอแนวทางการปฏิบัติตนภายใต้การเปลี่ยนแปลงภูมิอากาศโลก",
                                      "reason":  "ตรงกับคุณลักษณะสำคัญของการอยู่ร่วมกับธรรมชาติอย่างยั่งยืน ที่ผู้เรียนต้องสามารถ \"เชื่อมโยงผลต่อชีวิต ธรรมชาติและสิ่งแวดล้อม\" พร้อมทั้ง \"มีส่วนร่วมในการปกป้องหรือฟื้นฟูสิ่งแวดล้อม\" โดยเสนอแนวทางการปฏิบัติตนที่เหมาะสม"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "เข้าใจสิทธิเสรีภาพ บทบาทหน้าที่ และกติกาการอยู่ร่วมกันในสังคม",
                                      "S":  "ปฏิบัติตนตามกฎหมาย เคารพสิทธิผู้อื่น และปกป้องสิทธิของตนเอง",
                                      "A":  "ให้เกียรติ เห็นอกเห็นใจ (Empathy) และไม่เลือกปฏิบัติ",
                                      "indicator":  "ส 2.1 ม.1/4 แสดงออกถึงการเคารพในสิทธิเสรีภาพของตนเองและผู้อื่น",
                                      "reason":  "การเคารพสิทธิเสรีภาพเป็นหัวใจหลักของพลเมืองที่เข้มแข็ง (Active Citizen) ซึ่งผู้เรียนในระดับ ม.ต้น ต้อง \"รู้จักและปกป้องสิทธิเสรีภาพของตนเอง และผู้อื่น\" รวมถึงการให้เกียรติและช่วยเหลือผู้อื่นโดยปราศจากอคติ"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รับรู้และเข้าใจการเปลี่ยนแปลงทางร่างกาย จิตใจ และอารมณ์ของตนเอง",
                                      "S":  "สามารถปรับตัว กำกับตนเอง และจัดการอารมณ์ให้เหมาะสมกับวัย",
                                      "A":  "มีความภาคภูมิใจในตนเอง และมีกรอบความคิดแบบเติบโต (Growth Mindset)",
                                      "indicator":  "พ 2.1 ม.1/1 อธิบายวิธีการปรับตัวต่อการเปลี่ยนแปลงทางร่างกาย จิตใจ อารมณ์ และพัฒนาการทางเพศอย่างเหมาะสม",
                                      "reason":  "การรู้จักวิธีการปรับตัวต่อการเปลี่ยนแปลงในวัยรุ่น สอดคล้องกับองค์ประกอบของการจัดการตนเองในด้าน \"การรับรู้ เข้าใจ รู้เท่าทัน อารมณ์ ความรู้สึก\" และการ \"กำกับตนเอง\" เพื่อให้สามารถดำรงชีวิตร่วมกับผู้อื่นได้ดีและมีสุขภาวะที่เหมาะสม"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง และ การสื่อสาร",
                                      "K":  "เข้าใจหลักการออกแบบและองค์ประกอบที่ใช้สื่อความหมาย",
                                      "S":  "สร้างสรรค์ผลงานหรือสัญลักษณ์ที่แปลกใหม่เพื่อการนำเสนอ",
                                      "A":  "มีความเป็นอิสระในการคิดและกล้าแสดงความคิดสร้างสรรค์",
                                      "indicator":  "ศ 1.1 ม.1/5 ออกแบบรูปภาพ สัญลักษณ์หรือกราฟิกอื่นในการนำเสนอ",
                                      "reason":  "การออกแบบรูปภาพหรือสัญลักษณ์เพื่อนำเสนอ ต้องบูรณาการทักษะด้านการคิดสร้างสรรค์ (HOT) ในการ \"พัฒนาชิ้นงานหรือวิธีการโดยใช้ความคิดที่แปลกใหม่\" ควบคู่กับการใช้เป็นสื่อเพื่อส่งสารให้ผู้อื่นเข้าใจ (Communication)"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "เข้าใจบทบาทหน้าที่ของตนเองและกระบวนการทำงานกลุ่มอย่างเป็นระบบ",
                                      "S":  "ปฏิบัติงานตามขั้นตอน แบ่งหน้าที่ และสนับสนุนเพื่อนร่วมทีม",
                                      "A":  "มีความเสียสละ รับผิดชอบ และเห็นคุณค่าของสมาชิกในทีม",
                                      "indicator":  "ง 1.1 ม.1/2 ใช้กระบวนการกลุ่มในการทำงานด้วยความเสียสละ",
                                      "reason":  "การทำงานด้วยกระบวนการกลุ่มสะท้อนพฤติกรรมหลักของการทำงานเป็นทีม ที่คาดหวังให้ผู้เรียน \"สร้างการมีส่วนร่วมในการตัดสินใจและกระบวนการทำงาน\" และมีความเสียสละเพื่อให้งานบรรลุเป้าหมายของทีม"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจคำศัพท์ โครงสร้างภาษา และบริบทในการแสดงความรู้สึก",
                                      "S":  "ส่งสารเพื่อบรรยายความรู้สึกและความคิดเห็น พร้อมทั้งให้เหตุผลประกอบ",
                                      "A":  "มีความมั่นใจ กล้าสื่อสาร และเคารพความแตกต่างทางความคิดเห็น",
                                      "indicator":  "ต 1.2 ม.1/5 พูดและเขียนแสดงความรู้สึกและความคิดเห็นของตนเองเกี่ยวกับเรื่องต่าง ๆ ใกล้ตัว กิจกรรมต่าง ๆ พร้อมทั้งให้เหตุผลสั้น ๆ ประกอบอย่างเหมาะสม",
                                      "reason":  "พฤติกรรมที่ระบุว่าต้อง \"ให้เหตุผลสั้น ๆ ประกอบ\" สอดคล้องกับการสื่อสารในระดับที่คาดหวังว่าผู้เรียนต้องสามารถวิเคราะห์ ประเมิน และ \"สื่อสารอย่างสร้างสรรค์เพื่อการอยู่ร่วมกัน\" โดยมีการแสดงหลักฐานหรือเหตุผลเพื่อสร้างความเข้าใจที่ชัดเจน"
                                  }
                              ],
                      "ป.4":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร และ การคิดขั้นสูง",
                                      "K":  "เข้าใจความแตกต่างระหว่างข้อเท็จจริงและข้อคิดเห็นในสื่อที่ได้รับ",
                                      "S":  "รับและส่งสารโดยสามารถจำแนก แยกแยะข้อเท็จจริงและข้อคิดเห็นจากการฟังและดูสื่อได้",
                                      "A":  "รับสารอย่างมีสติ มีวิจารณญาณ และปราศจากอคติในการประเมินข้อมูล",
                                      "indicator":  "ท 3.1 ป.4/1 จำแนกข้อเท็จจริงและข้อคิดเห็นจากเรื่องที่ฟังและดู\nท 1.1 ป.4/4 แยกข้อเท็จจริงและข้อคิดเห็นจากเรื่องที่อ่าน",
                                      "reason":  "พฤติกรรมสำคัญของการสื่อสารและการคิดในระดับประถมปลาย คือผู้เรียนต้องเริ่ม \"ประเมินคุณค่าในมิติความจริง\" และสรุปประเด็นได้ การฝึกแยกแยะข้อเท็จจริงและข้อคิดเห็นจึงเป็นทักษะตั้งต้นที่สำคัญที่สุดของ ป.4 ในการรับสารอย่างมีสติ"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจวิธีการนำเสนอข้อมูลเชิงประจักษ์ เช่น ตารางสองทางหรือแผนภูมิแท่ง",
                                      "S":  "รวบรวม แปลความหมายข้อมูล และใช้หลักฐานจากแผนภูมิ/ตารางในการหาคำตอบ",
                                      "A":  "มีความพยายาม มุ่งมั่นในการแก้ปัญหาอย่างเป็นระบบและสมเหตุสมผล",
                                      "indicator":  "ค 3.1 ป.4/1 ใช้ข้อมูลจากแผนภูมิแท่ง ตารางสองทางในการหาคำตอบของโจทย์ปัญหา",
                                      "reason":  "การใช้ข้อมูลจากแผนภูมิและตารางสองทาง ต้องอาศัยทักษะการคิดเชิงระบบ (System Thinking) ในการเชื่อมโยงความสัมพันธ์ของข้อมูลหลายมิติ เพื่อเป็นหลักฐานเชิงประจักษ์ในการลงข้อสรุปและแก้ปัญหา"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ (ความฉลาดทางดิจิทัล)",
                                      "K":  "เข้าใจสิทธิ หน้าที่ และประเมินความน่าเชื่อถือของข้อมูลบนอินเทอร์เน็ตได้",
                                      "S":  "ใช้อินเทอร์เน็ตค้นหาความรู้และประเมินข้อมูล ใช้เทคโนโลยีอย่างปลอดภัย",
                                      "A":  "เคารพสิทธิของผู้อื่น มีจริยธรรม และตระหนักถึงผลกระทบจากการใช้เทคโนโลยี",
                                      "indicator":  "ว 4.2 ป.4/3 ใช้อินเทอร์เน็ตค้นหาความรู้ และประเมินความน่าเชื่อถือของข้อมูล\nว 4.2 ป.4/5 ใช้เทคโนโลยีสารสนเทศอย่างปลอดภัย เข้าใจสิทธิและหน้าที่ของตน เคารพในสิทธิของผู้อื่น",
                                      "reason":  "ตัวชี้วัดนี้สอดคล้องกับองค์ประกอบสมรรถนะด้าน \"การสร้าง ใช้ และรู้เท่าทันวิทยาการเทคโนโลยี\" อย่างชัดเจน ผู้เรียน ป.4 ต้องรู้จักประเมินข้อมูล (Digital Literacy) และเคารพสิทธิผู้อื่น (Digital Rights) เพื่ออยู่ร่วมในสังคมออนไลน์อย่างปลอดภัย"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "รู้บทบาทหน้าที่ สิทธิพื้นฐาน และกติกาของการอยู่ร่วมกันตามวิถีประชาธิปไตย",
                                      "S":  "ปฏิบัติตนเป็นสมาชิกที่ดี เป็นผู้นำและผู้ตาม และเสนอวิธีอยู่ร่วมกันอย่างสันติ",
                                      "A":  "เคารพความหลากหลาย อดทนอดกลั้น และเห็นอกเห็นใจผู้อื่น",
                                      "indicator":  "ส 2.1 ป.4/1 ปฏิบัติตนเป็นพลเมืองดีตามวิถีประชาธิปไตยในฐานะสมาชิกที่ดีของชุมชน\nส 2.1 ป.4/5 เสนอวิธีการที่จะอยู่ร่วมกัน อย่างสันติสุขในชีวิตประจำวัน",
                                      "reason":  "สะท้อนนิยามของ \"พลเมืองที่เข้มแข็ง\" ในการรับผิดชอบต่อหน้าที่พลเมือง เคารพสิทธิเสรีภาพผู้อื่น และรู้จักหาทางออกเพื่อการอยู่ร่วมกันท่ามกลางความหลากหลายด้วยความสันติสุข"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้เท่าทันการเปลี่ยนแปลงของร่างกาย/อารมณ์ และรับรู้สถานการณ์ที่เป็นความเสี่ยง",
                                      "S":  "ปฏิเสธการกระทำที่อันตราย จัดการสภาวะอารมณ์ของตนเองได้",
                                      "A":  "เห็นคุณค่าในตนเอง (Self-esteem) และรับผิดชอบในการปกป้องสวัสดิภาพของตนเอง",
                                      "indicator":  "พ 2.1 ป.4/3 ยกตัวอย่างวิธีการปฏิเสธการกระทำที่เป็นอันตรายและไม่เหมาะสมในเรื่องเพศ\nพ 4.1 ป.4/2 อธิบายสภาวะอารมณ์ ความรู้สึกที่มีผลต่อสุขภาพ",
                                      "reason":  "การรู้จักรับรู้อารมณ์ความรู้สึกที่มีผลต่อสุขภาพ และทักษะการปฏิเสธพฤติกรรมเสี่ยง ตรงกับสมรรถนะด้านการจัดการอารมณ์และการจัดการปัญหา/ภาวะวิกฤต ซึ่งเน้นการละเว้นการกระทำที่ไม่ควรทำเพื่อความปลอดภัย"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การสื่อสาร และ การคิดขั้นสูง",
                                      "K":  "เข้าใจการใช้ทัศนธาตุ (เช่น วรรณะสี) เพื่อสื่ออารมณ์ความรู้สึก",
                                      "S":  "ถ่ายทอดความรู้สึกและจินตนาการผ่านผลงานศิลปะ และเปรียบเทียบผลงานได้",
                                      "A":  "เคารพ รับฟัง และเข้าใจความแตกต่างทางความรู้สึกของผู้อื่นผ่านงานศิลปะ",
                                      "indicator":  "ศ 1.1 ป.4/2 วาดภาพระบายสีโดยใช้สีวรรณะอุ่นและสีวรรณะเย็น ถ่ายทอดความรู้สึกและจินตนาการ\nศ 1.1 ป.4/8 เปรียบเทียบความคิดความรู้สึก ที่ถ่ายทอดผ่านงานทัศนศิลป์ของตนเองและบุคคลอื่น",
                                      "reason":  "การเปรียบเทียบความรู้สึกจากงานทัศนศิลป์ สอดคล้องกับการสื่อสารระดับประถมปลายในมิติ \"ความงาม (สุนทรียะ)\" ผู้เรียนจะได้ประเมินคุณค่าและทำความเข้าใจอารมณ์ความรู้สึกทั้งของตนเองและผู้อื่น (Empathy) ผ่านสื่อศิลปะอย่างสร้างสรรค์"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "เข้าใจเป้าหมาย ขั้นตอน และบทบาทหน้าที่ในการทำงาน",
                                      "S":  "วางแผน จัดลำดับขั้นตอนการทำงาน และทำงานร่วมกับผู้อื่นอย่างเป็นระบบ",
                                      "A":  "ขยัน อดทน ซื่อสัตย์ มีมารยาท และรับผิดชอบต่องานเพื่อบรรลุเป้าหมาย",
                                      "indicator":  "ง 1.1 ป.4/2 ทำงานบรรลุเป้าหมายที่วางไว้ อย่างเป็นขั้นตอน ด้วยความขยัน อดทน รับผิดชอบ และซื่อสัตย์\nง 1.1 ป.4/3 ปฏิบัติตนอย่างมีมารยาท ในการทำงาน",
                                      "reason":  "ทักษะพื้นฐานของการทำงานเป็นทีม คือการที่สมาชิกในทีมสามารถ \"จัดระบบความคิดก่อนลงมือทำงานอย่างเป็นลำดับขั้นและปฏิบัติงานจนสำเร็จ\" ควบคู่ไปกับการมีมารยาทและความเป็นมิตรต่อผู้ร่วมงาน เพื่อรักษาสัมพันธภาพที่ดี"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "รู้คำศัพท์ โครงสร้างประโยค และมารยาททางสังคมตามวัฒนธรรมเจ้าของภาษา",
                                      "S":  "พูด/เขียน สื่อสารแสดงความต้องการและขอความช่วยเหลือในสถานการณ์ง่ายๆ ได้",
                                      "A":  "มีความมั่นใจ กล้าสื่อสาร และตระหนักถึงความเหมาะสมตามกาลเทศะ",
                                      "indicator":  "ต 1.2 ป.4/3 พูด/เขียนแสดงความต้องการของตนเองและขอความช่วยเหลือในสถานการณ์ง่าย ๆ\nต 2.1 ป.4/1 พูดและทำท่าประกอบอย่างสุภาพ ตามมารยาทสังคมและวัฒนธรรมของเจ้าของภาษา",
                                      "reason":  "พฤติกรรมสำคัญของการสื่อสารคือการเลือกใช้ \"วัจนภาษาและอวัจนภาษาอย่างเหมาะสม\" การพูดขอความช่วยเหลือพร้อมทำท่าประกอบตามมารยาท สะท้อนการประยุกต์ใช้กลวิธีการสื่อสารเพื่อให้บรรลุวัตถุประสงค์โดยเคารพความแตกต่างทางวัฒนธรรม"
                                  }
                              ],
                      "ป.1":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจเรื่องราวใกล้ตัว ข้อมูล และข้อเท็จจริง",
                                      "S":  "รับและส่งสารด้วยภาษา ภาพ เสียง ท่าทาง เลือกสื่อให้เหมาะกับบุคคล",
                                      "A":  "อดทนในการรับฟัง แลกเปลี่ยนประสบการณ์ ตระหนักถึงความต่างของบุคคล",
                                      "indicator":  "ท 3.1 ป.1/2 ตอบคำถามและเล่าเรื่องที่ฟังและดู ทั้งที่เป็นความรู้และความบันเทิง\nท 3.1 ป.1/5 มีมารยาทในการฟัง การดู และการพูด",
                                      "reason":  "การใช้ภาษาเพื่อแลกเปลี่ยนประสบการณ์เรื่องราวใกล้ตัวและการมีมารยาทในการสื่อสาร สอดคล้องกับเจตคติด้านความอดทนในการรับสารและเคารพผู้ที่สื่อสารด้วย"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจปรากฏการณ์รอบตัวและวิธีการรวบรวมข้อมูลเชิงประจักษ์",
                                      "S":  "ตั้งคำถาม สังเกต จำแนก ระบุความสัมพันธ์ สรุปข้อมูลเพื่อเปรียบเทียบ",
                                      "A":  "มีความอิสระทางความคิด เสนอความคิดแปลกใหม่",
                                      "indicator":  "ค 1.1 ป.1/1 บอกจำนวนของสิ่งต่าง ๆ แสดงสิ่งต่าง ๆ ตามจำนวนที่กำหนด อ่านและเขียนตัวเลขฮินดูอารบิกและตัวเลขไทย",
                                      "reason":  "ทักษะพื้นฐานในการระบุจำนวน ต้องอาศัยการคิดขั้นสูงในส่วนของการจำแนก สังเกต และระบุความสัมพันธ์ของสิ่งรอบตัวเพื่อสรุปข้อมูลให้ถูกต้อง"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "รู้สาเหตุของปรากฏการณ์จากหลักฐาน เข้าใจหลักการใช้เทคโนโลยีเบื้องต้น",
                                      "S":  "ตั้งคำถาม รวบรวมข้อมูลด้วยเครื่องมือง่ายๆ อธิบาย นำเสนอ แก้ปัญหา",
                                      "A":  "กระตือรือร้น ใฝ่รู้ ใส่ใจดูแลสิ่งแวดล้อมใกล้ตัว",
                                      "indicator":  "ว 1.1 ป.1/1 ระบุชื่อพืชและสัตว์ที่อาศัยอยู่บริเวณต่าง ๆ จากข้อมูลที่รวบรวมได้",
                                      "reason":  "การกระตือรือร้นตั้งคำถาม รวบรวมข้อมูลด้วยตนเอง และความใส่ใจสิ่งแวดล้อมใกล้ตัว เป็นหัวใจหลักของการสำรวจเพื่อระบุชนิดของพืชและสัตว์ในธรรมชาติ"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "รู้บทบาทหน้าที่ตนเองในชั้นเรียนและโรงเรียน",
                                      "S":  "มีส่วนร่วมในกิจกรรมส่วนรวม แก้ปัญหาความขัดแย้งในชั้นเรียนอย่างมีเหตุผล",
                                      "A":  "เคารพสิทธิผู้อื่น มีจิตสาธารณะ ช่วยเหลือผู้อื่น",
                                      "indicator":  "ส 2.1 ป.1/1 บอกประโยชน์และปฏิบัติตนเป็นสมาชิกที่ดีของครอบครัวและโรงเรียน",
                                      "reason":  "พฤติกรรมการรู้หน้าที่และการมีส่วนร่วมในชั้นเรียนโดยไม่ทำให้ผู้อื่นเดือดร้อน คือพื้นฐานที่ตรงกับตัวชี้วัดการเป็นพลเมือง/สมาชิกที่ดีของครอบครัวและสังคม"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้จักความสามารถของตนเอง รู้จักสิ่งถูก-ผิด ภาวะเสี่ยง",
                                      "S":  "มีวินัยดูแลจัดการชีวิตประจำวัน จัดการอารมณ์",
                                      "A":  "อดทนต่อปัญหา เห็นคุณค่าในตนเอง",
                                      "indicator":  "พ 4.1 ป.1/1 ปฏิบัติตนตามหลักสุขบัญญัติแห่งชาติ\nพ 5.1 ป.1/1 ระบุสิ่งที่ทำให้เกิดอันตรายที่บ้าน โรงเรียน",
                                      "reason":  "การดูแลจัดการตนเองในชีวิตประจำวันอย่างมีวินัย และการรู้ว่าอะไรคือความเสี่ยงเพื่อหลีกเลี่ยง ตรงกับการปฏิบัติตามสุขบัญญัติและการป้องกันอันตราย"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง และ การสื่อสาร",
                                      "K":  "รู้จักเครื่องมือ รูปแบบศิลปะอย่างง่าย",
                                      "S":  "จินตนาการ เสนอความคิด ผลิตผลงานตามต้นแบบ",
                                      "A":  "กล้าคิดคล่องแคล่วหลากหลาย ไม่ซ้ำใคร",
                                      "indicator":  "ศ 1.1 ป.1/3 มีทักษะพื้นฐานในการใช้วัสดุ อุปกรณ์สร้างงานทัศนศิลป์",
                                      "reason":  "การใช้จินตนาการเพื่อต่อยอดหรือผลิตผลงาน (HOT) และนำมาใช้สื่อสารความรู้สึก (CM) ต้องใช้ทักษะพื้นฐานด้านการใช้วัสดุศิลปะอย่างคล่องแคล่ว"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "รู้เป้าหมาย ข้อตกลง และบทบาทหน้าที่ของตน",
                                      "S":  "จัดระบบการทำงานตามขั้นตอน ทำงานร่วมกับผู้อื่น",
                                      "A":  "รับผิดชอบต่องาน แสดงความเป็นมิตรและช่วยเหลือเพื่อน",
                                      "indicator":  "ง 1.1 ป.1/2 ใช้วัสดุ อุปกรณ์ และเครื่องมืออย่างง่ายในการทำงานอย่างปลอดภัย\nง 1.1 ป.1/3 ทำงานเพื่อช่วยเหลือตนเองอย่างกระตือรือร้นและตรงเวลา",
                                      "reason":  "การทำงานตามขั้นตอน การรับผิดชอบหน้าที่ และการดูแลจัดระเบียบเครื่องมือในการทำงาน เป็นรากฐานสำคัญของการรวมพลังทำงานและการช่วยเหลือตนเอง"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "รู้คำศัพท์ ข้อมูล ข้อเท็จจริงในสถานการณ์ใกล้ตัว",
                                      "S":  "รับและส่งสารโดยใช้ภาษา เสียง ท่าทาง",
                                      "A":  "ตระหนักถึงความแตกต่างระหว่างบุคคล กล้าสื่อสาร",
                                      "indicator":  "ต 1.2 ป.1/1 พูดโต้ตอบด้วยคำสั้นๆ ง่ายๆ ในการสื่อสารระหว่างบุคคลตามแบบที่ฟัง",
                                      "reason":  "การเปิดใจรับสารและพยายามส่งสารผ่านภาษาหรือท่าทางแบบง่ายๆ ในสถานการณ์ใกล้ตัว คือพฤติกรรมตั้งต้นของการกล้าสื่อสารโต้ตอบด้วยคำสั้นๆ ในภาษาอังกฤษ"
                                  }
                              ],
                      "ป.6":  [
                                  {
                                      "subject":  "1. ภาษาไทย",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจการประเมินคุณค่าสาร รู้จุดมุ่งหมายและผลกระทบของสื่อ",
                                      "S":  "สื่อสารอย่างสร้างสรรค์เพื่อประโยชน์ส่วนรวม ผลิตสื่อและใช้กลวิธีในการโน้มน้าวใจ",
                                      "A":  "ปราศจากอคติ มีจริยธรรม และตระหนักถึงผลเสียของประทุษวาจา (Hate speech)",
                                      "indicator":  "ท 3.1 ป.6/5 พูดโน้มน้าวอย่างมีเหตุผลและน่าเชื่อถือ",
                                      "reason":  "การ \"พูดโน้มน้าวอย่างมีเหตุผล\" ตรงกับสมรรถนะการสื่อสารระดับ ป.6 ที่คาดหวังให้ผู้เรียนสามารถกำหนดจุดมุ่งหมาย สื่อสารอย่างสร้างสรรค์ และรู้จักใช้หลักเหตุผลในการส่งสารเพื่อโน้มน้าวให้ผู้อื่นคล้อยตามอย่างมีจริยธรรม"
                                  },
                                  {
                                      "subject":  "2. คณิตศาสตร์",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจความสัมพันธ์ของข้อมูลที่ซับซ้อนและการแปลงข้อมูลเชิงประจักษ์",
                                      "S":  "วางแผน เลือกรวบรวมข้อมูล วิเคราะห์และแปลความหมายข้อมูลเพื่อแก้ปัญหาหรือหาข้อสรุป",
                                      "A":  "ยอมรับหลักฐานเชิงประจักษ์ มีความพยายามในการคิดแก้ปัญหาอย่างเป็นระบบ",
                                      "indicator":  "ค 3.1 ป.6/1 ใช้ข้อมูลจากแผนภูมิรูปวงกลมในการหาคำตอบของโจทย์ปัญหา",
                                      "reason":  "การนำข้อมูลจาก \"แผนภูมิรูปวงกลม\" มาใช้หาคำตอบ ต้องอาศัยทักษะการคิดเชิงระบบ (System Thinking) และการวิเคราะห์ข้อมูลขั้นสูง เพื่อดึงความสัมพันธ์ของสัดส่วนมาใช้ประเมินและแก้ปัญหาที่ซับซ้อน"
                                  },
                                  {
                                      "subject":  "3. วิทยาศาสตร์และเทคโนโลยี",
                                      "competency":  "การอยู่ร่วมกับธรรมชาติฯ",
                                      "K":  "เข้าใจสาเหตุ กระบวนการเกิดปรากฏการณ์ธรรมชาติและผลกระทบ",
                                      "S":  "คาดการณ์ รวบรวมข้อมูล แก้ปัญหาธรรมชาติและใช้เทคโนโลยีอย่างปลอดภัย",
                                      "A":  "ใส่ใจและตระหนักถึงผลกระทบต่อสิ่งแวดล้อม เห็นตนเองเป็นส่วนหนึ่งของธรรมชาติ",
                                      "indicator":  "ว 3.2 ป.6/7 ตระหนักถึงผลกระทบของภัยธรรมชาติและธรณีพิบัติภัย โดยนำเสนอแนวทางในการเฝ้าระวังและปฏิบัติตนให้ปลอดภัยจากภัยธรรมชาติและธรณีพิบัติภัยที่อาจเกิดในท้องถิ่น",
                                      "reason":  "ตัวชี้วัดนี้สะท้อนพฤติกรรมระดับสามารถอย่างสมบูรณ์แบบ ทั้งในด้านเจตคติ (ตระหนักถึงผลกระทบ) และทักษะการแก้ปัญหา (นำเสนอแนวทางเฝ้าระวังและปฏิบัติตน) จากปรากฏการณ์การเปลี่ยนแปลงในระบบธรรมชาติ"
                                  },
                                  {
                                      "subject":  "4. สังคมศึกษาฯ",
                                      "competency":  "การเป็นพลเมืองที่เข้มแข็ง",
                                      "K":  "เข้าใจสิทธิเสรีภาพ บทบาทหน้าที่ และวิธีการแยกแยะความน่าเชื่อถือของข้อมูล",
                                      "S":  "ติดตาม ตรวจสอบข้อมูลข่าวสาร และมีส่วนร่วมในการหาทางออกแก่สังคม",
                                      "A":  "เคารพกฎกติกา ยอมรับความหลากหลาย และมีจิตสาธารณะ",
                                      "indicator":  "ส 2.1 ป.6/5 ติดตามข้อมูลข่าวสารเหตุการณ์ต่าง ๆ ในชีวิตประจำวัน เลือกรับและใช้ข้อมูลข่าวสารในการเรียนรู้ได้เหมาะสม",
                                      "reason":  "พฤติกรรมสำคัญของพลเมืองที่เข้มแข็ง คือการเป็นผู้ที่ \"ติดตามและประเมินความถูกต้องของข้อมูลข่าวสาร\" เพื่อให้รู้เท่าทันการเปลี่ยนแปลงของสังคม และใช้ข้อมูลนั้นประกอบการตัดสินใจอย่างมีวิจารณญาณ"
                                  },
                                  {
                                      "subject":  "5. สุขศึกษาและพลศึกษา",
                                      "competency":  "การจัดการตนเอง",
                                      "K":  "รู้ทันการเปลี่ยนแปลงที่เกิดขึ้น แยกแยะสิ่งที่เป็นภัยหรือความเสี่ยงต่อชีวิต",
                                      "S":  "ตัดสินใจและจัดการกับปัญหาชีวิตประจำวัน ละเว้นการกระทำที่ไม่ควรทำ",
                                      "A":  "มีความภาคภูมิใจในตนเอง มุ่งมั่นจัดการสิ่งที่จำเป็นเพื่อสุขภาวะที่ดี",
                                      "indicator":  "พ 5.1 ป.6/3 วิเคราะห์สาเหตุของการติดสารเสพติดและชักชวนให้ผู้อื่นหลีกเลี่ยงสารเสพติด",
                                      "reason":  "การหลีกเลี่ยงสารเสพติดคือพฤติกรรมบ่งชี้ของการจัดการตนเองด้านการ \"ละเว้นการกระทำที่ไม่ควรทำ\" และสามารถสะท้อนผลกระทบเชิงลบทั้งต่อตนเองและผู้อื่น รวมถึงนำไปสู่การจัดการปัญหาหรือความเสี่ยง"
                                  },
                                  {
                                      "subject":  "6. ศิลปะ",
                                      "competency":  "การคิดขั้นสูง",
                                      "K":  "เข้าใจองค์ประกอบศิลป์และการจัดโครงสร้างรูปแบบ (Model) ในการสื่อสาร",
                                      "S":  "พัฒนาชิ้นงานโดยนำความคิดที่แปลกใหม่หรือจินตนาการมาสร้างเป็นแบบจำลอง",
                                      "A":  "กล้าคิดคล่องแคล่ว มีอิสระและมีความคิดสร้างสรรค์ที่แปลกใหม่",
                                      "indicator":  "ศ 1.1 ป.6/7 สร้างงานทัศนศิลป์เป็นแผนภาพ แผนผัง และภาพประกอบ เพื่อถ่ายทอดความคิดหรือเรื่องราวเกี่ยวกับเหตุการณ์ต่าง ๆ",
                                      "reason":  "การสร้างแผนภาพหรือแผนผังเพื่ออธิบายเหตุการณ์ เป็นส่วนหนึ่งของทักษะการคิดเชิงระบบ (สร้างแบบจำลองเพื่อแสดงโครงสร้างปัญหา) และสะท้อนความคิดสร้างสรรค์ในการจัดการข้อมูลให้ผู้อื่นเข้าใจง่าย"
                                  },
                                  {
                                      "subject":  "7. การงานอาชีพ",
                                      "competency":  "การรวมพลังทำงานเป็นทีม",
                                      "K":  "รู้ขั้นตอนการทำงานอย่างเป็นระบบและวิธีการบริหารจัดการทรัพยากร",
                                      "S":  "เป็นผู้นำและผู้ตามที่ดี แบ่งหน้าที่ สนับสนุนสมาชิกในทีม และจัดการข้อขัดแย้ง",
                                      "A":  "เสียสละ รับผิดชอบต่องานของทีม และเห็นคุณค่าของความแตกต่างหลากหลาย",
                                      "indicator":  "ง 1.1 ป.6/2 ใช้ทักษะการจัดการในการทำงาน และมีทักษะการทำงานร่วมกัน",
                                      "reason":  "ตัวชี้วัดนี้มุ่งเน้นการลงมือปฏิบัติงานร่วมกัน (Collaboration) ซึ่งผู้เรียนในวัยนี้ต้องเริ่มริเริ่มกำหนดเป้าหมาย วางแผนการทำงานร่วมกันอย่างเป็นลำดับขั้น และนำจุดเด่นของแต่ละคนมาใช้ในการทำงานทีมให้บรรลุผลสำเร็จ"
                                  },
                                  {
                                      "subject":  "8. ภาษาต่างประเทศ",
                                      "competency":  "การสื่อสาร",
                                      "K":  "เข้าใจความหมาย ข้อเท็จจริง และบริบททางวัฒนธรรมในภาษาต่างประเทศ",
                                      "S":  "รับและส่งสารโดยการพูด/เขียนเพื่ออธิบายเหตุผลและประเมินคุณค่าเรื่องใกล้ตัว",
                                      "A":  "เคารพและเข้าใจความรู้สึกของผู้อื่น (Empathy) รับฟังเพื่อทำความเข้าใจ",
                                      "indicator":  "ต 1.2 ป.6/5 พูด/เขียนแสดงความรู้สึกของตนเองเกี่ยวกับเรื่องต่าง ๆ ใกล้ตัว กิจกรรมต่าง ๆ พร้อมทั้งให้เหตุผลสั้น ๆ ประกอบ",
                                      "reason":  "การแสดงความรู้สึก \"พร้อมทั้งให้เหตุผลประกอบ\" สอดคล้องกับการสื่อสารระดับ ป.6 ที่คาดหวังให้ผู้เรียนตีความและสะท้อนข้อมูลในมิติของอารมณ์ความรู้สึก พร้อมทั้งชี้แจงเจตนาและแนวคิดเชิงบวกให้ผู้อื่นเข้าใจได้"
                                  }
                              ]
                  }
}
;
