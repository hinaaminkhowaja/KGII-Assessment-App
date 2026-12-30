const CONFIG = {
  USERS_SHEET: 'APP_Users',
  ACCESS_SHEET: 'APP_Access',
  STUDENT_SURVEYS_SHEET: 'APP_Student_Surveys',
  TEACHER_SURVEYS_SHEET: 'APP_Teacher_Surveys',
  CONFIG_SHEET: 'APP_Config',
  RESOURCES_SHEET: 'APP_Resources',
  RESOURCES_FOLDER_ID: '11C7JI6RQ5PGOT1nE1wy7snefEvdhuRGD'
};


/* =========================================================
   API ENTRY
========================================================= */

function doGet(e) {
  try {
    const action = e && e.parameter
      ? String(e.parameter.action || '').trim().toLowerCase()
      : '';

    let result;

    switch (action) {
      case 'directory':
        result = getRecDirectoryData();
        break;

      case 'surveyclassification':
        result = handleSurveyClassification_(e);
        break;
      case 'surveysummary':
        result = handlePublicSurveySummary_(e);
        break;

      case 'login':
        result = handleApiLogin(e);
        break;

      case 'dashboard':
        result = handleApiDashboard(e);
        break;

      case 'users':
        result = handleApiUsers(e);
        break;

      case 'access':
        result = handleApiAccess(e);
        break;

      case 'loginactivity':
        result = handleApiLoginActivity(e);
        break;
      
      case 'pushsubscriptions':
        result = handleListPushSubscriptions(e);
        break;


      case 'resources':
        result = handleListResources(e);
        break;

      default:
        result = {
          success: true,
          service: 'KG II Assessment API',
          status: 'running',
          availableActions: [
            'directory',
            'login',
            'dashboard',
            'users',
            'access',
            'resources'
          ]
        };
    }

    return jsonResponse(result);

  } catch (error) {
    return jsonResponse({
      success: false,
      error: error.message
    });
  }
}


/* =========================================================
   POST API
========================================================= */

function doPost(e) {
  try {
    const action = e && e.parameter
      ? String(e.parameter.action || '').trim().toLowerCase()
      : '';

    const body = parsePostBody(e);

    let result;

    switch (action) {

      case 'studentsurvey':
        result = handleStudentSurvey(body);
        break;

      case 'teachersurvey':
        if (
        clean(body.cycleID).toLowerCase() === 'cycle 2' ||
        clean(body.cycleID).toUpperCase() === 'C2'
        ) {
        result = handleTeacherSurveyCycle2_(body);
        } else {
        result = handleTeacherSurvey(body);
        }
        break;

      case 'createuser':
        result = handleCreateUser(body);
        break;
      
      case 'createloginrequest':
        result = handleCreateLoginRequest(body);
        break;
      
      case 'registerpushsubscription':
        result = handleRegisterPushSubscription(body);
        break;

      case 'updateuser':
        result = handleUpdateUser(body);
        break;

      case 'saveaccess':
        result = handleSaveAccess(body);
        break;

      case 'uploadresource':
        result = handleUploadResource(body);
        break;

      case 'updateresource':
        result = handleUpdateResource(body);
        break;

      case 'deleteresource':
        result = handleDeleteResource(body);
        break;

        
      case 'lookupsurvey':
        result = handleSurveyLookup(body);
        break;


      default:
  result = {
    success: false,
    message: 'Unknown POST action received: [' + action + ']'
  };
  break;
    }

    return jsonResponse(result);

  } catch (error) {
    return jsonResponse({
      success: false,
      error: error.message
    });
  }
}


/* =========================================================
   COMMON HELPERS
========================================================= */

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


function parsePostBody(e) {

  if (!e || !e.postData || !e.postData.contents) {
    return {};
  }

  const raw = String(e.postData.contents || '').trim();

  if (!raw) {
    return {};
  }

  try {
    return JSON.parse(raw);
  } catch (error) {
    throw new Error('Invalid JSON request.');
  }
}


function getApiEmail(e) {

  if (!e || !e.parameter) {
    return '';
  }

  return String(e.parameter.email || '')
    .trim()
    .toLowerCase();
}


function normalizeEmail(email) {
  return String(email || '').trim().toLowerCase();
}


function clean(value) {
  return String(value == null ? '' : value).trim();
}


function newSubmissionId(prefix) {
  return prefix + '-' +
    Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'yyyyMMdd-HHmmss'
    ) +
    '-' +
    Utilities.getUuid().substring(0, 8);
}


/* =========================================================
   USERS
========================================================= */

function getUserByEmail(email) {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.USERS_SHEET);

  if (!sheet) {
    throw new Error('APP_Users sheet not found.');
  }

  const data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    return {
      success: false,
      message: 'No users are registered yet.'
    };
  }

  const headers = data[0];
  const emailCol = headers.indexOf('Email');
  const nameCol = headers.indexOf('Name');
  const roleCol = headers.indexOf('Role');
  const statusCol = headers.indexOf('Status');

  if ([emailCol, nameCol, roleCol, statusCol].some(i => i < 0)) {
    throw new Error('APP_Users headers are incorrect.');
  }

  const searchEmail = normalizeEmail(email);
  const matches = data.slice(1)
    .filter(row => normalizeEmail(row[emailCol]) === searchEmail);

  if (!matches.length) {
    return { success: false, message: 'User not found.' };
  }

  // An email can appear more than once if old test/user rows were retained.
  // Prefer an approved Admin row so an administrator is never silently
  // downgraded to a restricted user scope by an earlier duplicate row.
  const approvedAdmin = matches.find(row =>
    clean(row[roleCol]).toLowerCase() === 'admin' &&
    clean(row[statusCol]).toLowerCase() === 'approved'
  );
  const approvedMatch = matches.find(row =>
    clean(row[statusCol]).toLowerCase() === 'approved'
  );
  const row = approvedAdmin || approvedMatch || matches[0];

  return {
    success: true,
    user: {
      name: row[nameCol],
      email: row[emailCol],
      role: row[roleCol],
      status: row[statusCol]
    }
  };
}


function getAllUsers() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.USERS_SHEET);

  if (!sheet) {
    throw new Error('APP_Users sheet not found.');
  }

  const values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    return [];
  }

  const headers = values[0];

  const idCol = headers.indexOf('ID');
  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const roleCol = headers.indexOf('Role');
  const statusCol = headers.indexOf('Status');
  const createdCol = headers.indexOf('CreatedAt');

  return values.slice(1)
    .filter(row => clean(row[emailCol]))
    .map(row => ({
      id: idCol >= 0 ? row[idCol] : '',
      name: row[nameCol],
      email: row[emailCol],
      role: row[roleCol],
      status: row[statusCol],
      createdAt: createdCol >= 0 ? row[createdCol] : ''
    }));
}


/* =========================================================
   ACCESS
========================================================= */

function getUserAccess(email) {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.ACCESS_SHEET);

  if (!sheet) {
    throw new Error('APP_Access sheet not found.');
  }

  const data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    return [];
  }

  const headers = data[0];

  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const regionCol = headers.indexOf('Region');
  const lbCol = headers.indexOf('LocalBoard');
  const recCol = headers.indexOf('REC');
  const activeCol = headers.indexOf('Active');

  if (
    nameCol === -1 ||
    emailCol === -1 ||
    regionCol === -1 ||
    lbCol === -1 ||
    recCol === -1 ||
    activeCol === -1
  ) {
    throw new Error('APP_Access headers are incorrect.');
  }

  const searchEmail = normalizeEmail(email);

  const access = [];

  for (let i = 1; i < data.length; i++) {

    const rowEmail = normalizeEmail(data[i][emailCol]);
    const active = clean(data[i][activeCol]).toLowerCase();

    if (
      rowEmail === searchEmail &&
      (active === 'true' || active === 'yes' || active === '1')
    ) {

      access.push({
        name: data[i][nameCol],
        email: data[i][emailCol],
        region: data[i][regionCol],
        localBoard: data[i][lbCol],
        rec: data[i][recCol]
      });
    }
  }

  return access;
}


function getAllAccess() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.ACCESS_SHEET);

  if (!sheet) {
    throw new Error('APP_Access sheet not found.');
  }

  const values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    return [];
  }

  const headers = values[0];

  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const regionCol = headers.indexOf('Region');
  const lbCol = headers.indexOf('LocalBoard');
  const recCol = headers.indexOf('REC');
  const activeCol = headers.indexOf('Active');

  return values.slice(1)
    .filter(row => clean(row[emailCol]))
    .map(row => ({
      name: row[nameCol],
      email: row[emailCol],
      region: row[regionCol],
      localBoard: row[lbCol],
      rec: row[recCol],
      active: row[activeCol]
    }));
}


/* =========================================================
   LOGIN
========================================================= */


function updateLastLogin(email) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_Users');

  if (!sheet) {
    throw new Error('APP_Users sheet was not found.');
  }

  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2 || lastColumn < 1) {
    throw new Error('APP_Users has no user records.');
  }

  const headers = sheet
    .getRange(1, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(h => String(h).trim());

  const emailCol = headers.indexOf('Email') + 1;
  const lastLoginCol = headers.indexOf('LastLogin') + 1;

  if (!emailCol) {
    throw new Error('Email column was not found.');
  }

  if (!lastLoginCol) {
    throw new Error('LastLogin column was not found.');
  }

  const emails = sheet
    .getRange(2, emailCol, lastRow - 1, 1)
    .getDisplayValues();

  const targetEmail = String(email).trim().toLowerCase();

  for (let i = 0; i < emails.length; i++) {
    if (String(emails[i][0]).trim().toLowerCase() === targetEmail) {
      sheet.getRange(i + 2, lastLoginCol)
        .setValue(new Date())
        .setNumberFormat('dd/MM/yyyy hh:mm:ss AM/PM');
      SpreadsheetApp.flush();
      return;
    }
  }

  throw new Error('User email was not found in APP_Users.');
}


function login(email) {
  const userResult = getUserByEmail(email);

  if (!userResult.success) {
    return userResult;
  }

  const user = userResult.user;

  if (clean(user.status).toLowerCase() !== 'approved') {
    return {
      success: false,
      message: 'Your account has not been approved.'
    };
  }

  let access = 'ALL';

  if (clean(user.role).toLowerCase() !== 'admin') {
    access = getUserAccess(user.email);

    if (access.length === 0) {
      return {
        success: false,
        message: 'No active access has been assigned to this account.'
      };
    }
  }

  // Update LastLogin and append a separate audit event only after all login checks pass.
  try {
    updateLastLogin(user.email);
  } catch (error) {
    console.error('LastLogin update failed: ' + error.message);
    return {
      success: false,
      message: 'Login could not be completed because the last-login timestamp could not be saved. Please contact the administrator.'
    };
  }
  try {
    recordLoginActivity_(user);
  } catch (error) {
    // Keep a valid sign-in available even if the audit sheet is temporarily unavailable.
    console.error('Login activity could not be recorded: ' + error.message);
  }

  return {
    success: true,
    user: user,
    access: access
  };
}


function handleApiLogin(e) {
  const email = getApiEmail(e);

  if (!email) {
    return {
      success: false,
      message: 'Email is required.'
    };
  }

  return login(email);
}



/* =========================================================
   REFERENCE
========================================================= */


function getRecDirectoryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('RECs_list_Phase_Wise');
  if (!sheet) throw new Error('RECs_list_Phase_Wise sheet not found.');

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) throw new Error('RECs_list_Phase_Wise has no REC rows.');

  const headers = values[0].map(h => String(h).trim());
  const requiredHeaders = ['Region', 'LocalBoard', 'REC', 'StartingYear', 'Status'];
  const indexes = {};
  requiredHeaders.forEach(header => {
    indexes[header] = headers.indexOf(header);
    if (indexes[header] < 0) throw new Error('Missing header in RECs_list_Phase_Wise: ' + header);
  });

  const targetRecs = values.slice(1)
    .filter(row => clean(row[indexes.Region]) && clean(row[indexes.LocalBoard]) && clean(row[indexes.REC]))
    .map(row => ({
      Region: clean(row[indexes.Region]).replace(/_\d+$/, ''),
      LocalBoard: clean(row[indexes.LocalBoard]),
      REC: clean(row[indexes.REC]),
      StartingYear: Number(clean(row[indexes.StartingYear])) || '',
      Status: clean(row[indexes.Status])
    }));

  const refs = targetRecs.map(row => ({
    Region: row.Region, LocalBoard: row.LocalBoard, REC: row.REC
  }));
  return { success: true, refs: refs, targetRecs: targetRecs };
}

/* =========================================================
   DASHBOARD
========================================================= */


/**
 * Legacy dashboard implementation retained for compatibility; the active
 * getDashboardData implementation below reads the six live source sheets
 * directly and does not depend on normalized records store or indicator mapping sheet.
 */
function handlePublicSurveySummary_(e) {
  const p = e && e.parameter ? e.parameter : {};
  const region = clean(p.region), board = clean(p.board), rec = clean(p.rec);
  const participant = clean(p.participantType);
  if (!region || !board || !rec || !['Student','Teacher'].includes(participant)) {
    throw new Error('Region, Local Board, REC and participant type are required.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sources = participant === 'Student'
    ? ['Students Pre Assessment','Students Post Assessment','APP_Student_Surveys']
    : ['Teachers Assessment','APP_Teacher_Surveys','APP_Teacher_Surveys_Cycle2'];
  const norm = v => clean(v).toLowerCase().replace(/[_-]+/g,' ').replace(/\s+/g,' ').trim();
  const regionNorm = v => norm(v).replace(/\s+\d+$/,'');
  const themeNum = v => {
    const s=norm(v);
    if (/^(t)?1$/.test(s)||s.includes('authority and leadership')) return '1';
    if (/^(t)?2$/.test(s)||s.includes('intellectual traditions')||s.includes('ismaili muslim traditions')) return '2';
    if (/^(t)?3$/.test(s)||s.includes('role in family')) return '3';
    if (/^(t)?4$/.test(s)||s.includes('two aspects of life')) return '4';
    return '';
  };
  const totals = {};
  const add = (id, assessment, score, max, count) => {
    if (score === '' || score == null || !Number.isFinite(Number(score))) return;
    const stage = clean(assessment) || 'Post';
    const key=[id,stage].join('|');
    if(!totals[key]) totals[key]={themeID:id,assessment:stage,score:0,maxScore:0,indicatorResponses:0};
    totals[key].score+=Number(score);
    totals[key].maxScore+=Number(max)||0;
    totals[key].indicatorResponses+=Number(count)||1;
  };
  sources.forEach(sourceName => {
    const sh=ss.getSheetByName(sourceName);
    if(!sh||sh.getLastRow()<2) return;
    const data=sh.getDataRange().getValues(), h=data[0].map(clean);
    const find=(...names)=>h.findIndex(x=>names.some(n=>norm(x)===norm(n)));
    const ri=find('Region','1. Select your region','Select your region');
    const bi=find('LocalBoard','Local Board','Local Board (Standardized)','Name of Local Board');
    const ci=find('REC','REC (Standardized)','Name of RECs');
    const ai=find('Assessment','Select when this assessment conducted','AssessmentStage');
    const ti=find('ThemeName','Select the themes','Theme Name','ThemeID','Theme');
    const ratingCols=[];
    h.forEach((header,j)=>{const m=header.match(/^Theme([1-4]):(UA|A)\d+$/i);if(m)ratingCols.push({j,id:'T'+m[1]});});
    data.slice(1).forEach(row=>{
      if(ri<0||bi<0||ci<0||regionNorm(row[ri])!==regionNorm(region)||norm(row[bi])!==norm(board)||norm(row[ci])!==norm(rec)) return;
      let stage=ai>=0?clean(row[ai]):'';
      if(sourceName==='Students Pre Assessment') stage='Pre';
      if(sourceName==='Students Post Assessment'&&!stage) stage='Post';
      if(sourceName==='APP_Student_Surveys'&&!stage) stage='Post 2';
      if(participant==='Student'){
        const selectedTheme=ti>=0?themeNum(row[ti]):'';
        ratingCols.forEach(col=>{
          if(selectedTheme&&selectedTheme!==col.id.slice(1))return;
          const value=row[col.j];
          if(value===''||value==null||typeof value==='boolean')return;
          const n=Number(value);if(!Number.isFinite(n)||n<0||n>3)return;
          add(col.id,stage,n,3,1);
        });
      } else if(sourceName==='Teachers Assessment'){
        for(let n=1;n<=4;n++){
          ['Pre','Post'].forEach(st=>{
            const j=find(st+' Theme '+n+' Score');
            if(j>=0&&row[j]!==''&&row[j]!=null){
              const score=Number(row[j]);if(Number.isFinite(score)&&score>=1&&score<=4)add('T'+n,st,score,4,1);
            }
          });
        }
      } else if(sourceName==='APP_Teacher_Surveys'){
        const n=themeNum(ti>=0?row[ti]:'');
        if(n){
          const pre=find('PreRating'),post=find('PostRating');
          if(pre>=0)add('T'+n,'Pre',row[pre],4,1);
          if(post>=0)add('T'+n,'Post',row[post],4,1);
        }
      } else {
        // Teacher skills: each row contains three skill domains and their four indicator ratings.
        const skills=[
          {id:'S1',prefix:'Instructional'},
          {id:'S2',prefix:'Questioning'},
          {id:'S3',prefix:'Feedback'}
        ];
        skills.forEach(skill=>{
          const cols=[1,2,3,4].map(k=>find(skill.prefix+'_Indicator'+k)).filter(j=>j>=0);
          let score=0,count=0;
          cols.forEach(j=>{const v=row[j];if(v!==''&&v!=null&&Number.isFinite(Number(v))){score+=Number(v);count++;}});
          if(count)add(skill.id,stage,score,4*count,count);
        });
      }
    });
  });
  const groups=Object.values(totals).map(x=>Object.assign(x,{percent:x.maxScore?Math.round(x.score/x.maxScore*1000)/10:null}));
  return {success:true,region,board,rec,participantType:participant,groups};
}

function handleApiDashboard(e) {

  const email = getApiEmail(e);

  if (!email) {
    return {
      success: false,
      message: 'Email is required.'
    };
  }

  return getDashboardData(email);
}


/* =========================================================
   ADMIN API
========================================================= */

function requireAdmin(email) {

  const result = getUserByEmail(email);

  if (!result.success) {
    return {
      success: false,
      message: 'Administrator account not found.'
    };
  }

  const user = result.user;

  if (
    clean(user.status).toLowerCase() !== 'approved' ||
    clean(user.role).toLowerCase() !== 'admin'
  ) {
    return {
      success: false,
      message: 'Administrator authorization required.'
    };
  }

  return {
    success: true,
    user: user
  };
}


function handleApiUsers(e) {

  const email = getApiEmail(e);

  const admin = requireAdmin(email);

  if (!admin.success) {
    return admin;
  }

  return {
    success: true,
    users: getAllUsers()
  };
}


function handleApiAccess(e) {

  const email = getApiEmail(e);

  const admin = requireAdmin(email);

  if (!admin.success) {
    return admin;
  }

  return {
    success: true,
    access: getAllAccess()
  };
}

function recordLoginActivity_(user) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = 'APP_Login_Activity';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(['LoginAt', 'Name', 'Email', 'Role']);
    sheet.setFrozenRows(1);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['LoginAt', 'Name', 'Email', 'Role']);
    sheet.setFrozenRows(1);
  }
  sheet.appendRow([new Date(), clean(user.name), normalizeEmail(user.email), clean(user.role)]);
  const row = sheet.getLastRow();
  sheet.getRange(row, 1).setNumberFormat('dd/MM/yyyy hh:mm:ss AM/PM');
  SpreadsheetApp.flush();
}

function handleApiLoginActivity(e) {
  const email = getApiEmail(e);
  const admin = requireAdmin(email);
  if (!admin.success) return admin;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('APP_Login_Activity');
  if (!sheet || sheet.getLastRow() < 2) return {success:true, activity:[]};
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(value => String(value || '').trim());
  const col = name => headers.indexOf(name);
  const dateCol = col('LoginAt'), nameCol = col('Name'), emailCol = col('Email'), roleCol = col('Role');
  if ([dateCol,nameCol,emailCol,roleCol].some(index => index < 0)) {
    throw new Error('APP_Login_Activity headers are incorrect. Expected LoginAt, Name, Email and Role.');
  }
  const activity = values.slice(1).filter(row => row[emailCol]).map(row => ({
    loginAt: row[dateCol] instanceof Date ? row[dateCol].toISOString() : String(row[dateCol] || ''),
    name: String(row[nameCol] || ''),
    email: String(row[emailCol] || ''),
    role: String(row[roleCol] || '')
  })).sort((a,b) => new Date(b.loginAt).getTime() - new Date(a.loginAt).getTime());
  return {success:true, activity};
}


/* =========================================================
   CREATE USER
========================================================= */

function handleCreateUser(body) {

  const adminEmail = normalizeEmail(body.adminEmail);

  const admin = requireAdmin(adminEmail);

  if (!admin.success) {
    return admin;
  }

  const name = clean(body.name);
  const email = normalizeEmail(body.email);
  const role = clean(body.role) || 'Regional user';
  const status = clean(body.status) || 'Pending';

  if (!name || !email) {
    return {
      success: false,
      message: 'Name and email are required.'
    };
  }

  const existing = getUserByEmail(email);

  if (existing.success) {
    return {
      success: false,
      message: 'A user with this email already exists.'
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.USERS_SHEET);

  if (!sheet) {
    throw new Error('APP_Users sheet not found.');
  }

  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  const row = new Array(headers.length).fill('');

  const idCol = headers.indexOf('ID');
  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const roleCol = headers.indexOf('Role');
  const statusCol = headers.indexOf('Status');
  const createdCol = headers.indexOf('CreatedAt');

  if (nameCol === -1 || emailCol === -1 ||
      roleCol === -1 || statusCol === -1) {
    throw new Error('APP_Users headers are incorrect.');
  }

  if (idCol >= 0) {
    row[idCol] = 'USR-' + Utilities.getUuid().substring(0, 8);
  }

  row[nameCol] = name;
  row[emailCol] = email;
  row[roleCol] = role;
  row[statusCol] = status;

  if (createdCol >= 0) {
    row[createdCol] = new Date();
  }

  sheet.appendRow(row);

  return {
    success: true,
    message: 'User created successfully.'
  };
}


/* =========================================================
   UPDATE USER
========================================================= */


function handleUpdateUser(body) {
  const adminEmail = normalizeEmail(body.adminEmail || body.updatedBy);
  const admin = requireAdmin(adminEmail);

  if (!admin.success) return admin;

  const email = normalizeEmail(body.email);
  if (!email) {
    return { success: false, message: 'User email is required.' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.USERS_SHEET);
  if (!sheet) throw new Error('APP_Users sheet not found.');

  const values = sheet.getDataRange().getValues();
  if (values.length < 1) {
    throw new Error('APP_Users has no header row.');
  }

  const headers = values[0];
  const emailCol = headers.indexOf('Email');
  const nameCol = headers.indexOf('Name');
  const roleCol = headers.indexOf('Role');
  const statusCol = headers.indexOf('Status');

  if ([emailCol, nameCol, roleCol, statusCol].includes(-1)) {
    throw new Error('APP_Users headers are incorrect.');
  }

  for (let i = 1; i < values.length; i++) {
    if (normalizeEmail(values[i][emailCol]) === email) {
      if (body.name !== undefined) {
        sheet.getRange(i + 1, nameCol + 1)
          .setValue(clean(body.name));
      }

      if (body.role !== undefined) {
        sheet.getRange(i + 1, roleCol + 1)
          .setValue(clean(body.role));
      }

      if (body.status !== undefined) {
        sheet.getRange(i + 1, statusCol + 1)
          .setValue(clean(body.status));
      }

      return {
        success: true,
        message: 'User updated successfully.'
      };
    }
  }

  return { success: false, message: 'User not found.' };
}



/* =========================================================
   SAVE ACCESS
========================================================= */


function handleSaveAccess(body) {
  const adminEmail = normalizeEmail(body.adminEmail || body.updatedBy);
  const admin = requireAdmin(adminEmail);

  if (!admin.success) return admin;

  const email = normalizeEmail(body.email);
  if (!email) {
    return { success: false, message: 'User email is required.' };
  }

  const userResult = getUserByEmail(email);
  if (!userResult.success) {
    return { success: false, message: 'User not found.' };
  }

  const user = userResult.user;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.ACCESS_SHEET);
  if (!sheet) throw new Error('APP_Access sheet not found.');

  const values = sheet.getDataRange().getValues();
  if (values.length < 1) {
    throw new Error('APP_Access has no header row.');
  }

  const headers = values[0];
  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const regionCol = headers.indexOf('Region');
  const lbCol = headers.indexOf('LocalBoard');
  const recCol = headers.indexOf('REC');
  const activeCol = headers.indexOf('Active');

  if ([nameCol, emailCol, regionCol, lbCol, recCol, activeCol].includes(-1)) {
    throw new Error('APP_Access headers are incorrect.');
  }

  // Support either an array of scopes or the single scope
  // sent by the current React app.
  const scopes = Array.isArray(body.access)
    ? body.access
    : [{
        region: body.region,
        localBoard: body.localBoard,
        rec: body.rec,
        active: body.active !== false
      }];

  const newlyGranted = [];

  for (const scope of scopes) {
    const region = clean(scope.region);
    const board = clean(scope.localBoard || scope.board);
    const rec = clean(scope.rec);
    const active = scope.active !== false;

    if (!region && (board || rec)) {
      return { success: false, message: 'When Region is All, Local Board and REC must also be All.' };
    }

    let found = false;
    let wasActive = false;

    // Find this exact assignment without changing the user's other scopes.
    for (let i = 1; i < values.length; i++) {
      const sameUser =
        normalizeEmail(values[i][emailCol]) === email;
      const sameScope =
        clean(values[i][regionCol]) === region &&
        clean(values[i][lbCol]) === board &&
        clean(values[i][recCol]) === rec;

      if (sameUser && sameScope) {
        found = true;
        const currentActive = clean(values[i][activeCol]).toLowerCase();
        wasActive = wasActive ||
          currentActive === 'true' ||
          currentActive === 'yes' ||
          currentActive === '1';
        sheet.getRange(i + 1, activeCol + 1).setValue(active);
      }
    }

    // A notification is due only when an active permission is newly granted.
    if (active && (!found || !wasActive)) {
      newlyGranted.push({
        region: region,
        localBoard: board,
        rec: rec
      });
    }

    // Add the scope if it does not already exist and is being enabled.
    if (!found && active) {
      const row = new Array(headers.length).fill('');
      row[nameCol] = user.name;
      row[emailCol] = email;
      row[regionCol] = region;
      row[lbCol] = board;
      row[recCol] = rec;
      row[activeCol] = true;
      sheet.appendRow(row);
    }
  }

  // Permissions are saved first. Email failure must not undo a valid assignment.
  let notification = {
    attempted: false,
    sent: false
  };

  if (newlyGranted.length) {
    notification = sendAccessGrantedEmail_(user, newlyGranted);
  }

  return {
    success: true,
    message: 'Access updated successfully.',
    notification: notification
  };
}


/**
 * Sends a notification only after a new or re-enabled access scope is saved.
 * Set the optional APP_URL script property to include the application link.
 */
function sendAccessGrantedEmail_(user, accessScopes) {
  const recipient = normalizeEmail(user && user.email);
  if (!recipient) {
    return {
      attempted: true,
      sent: false,
      error: 'The user does not have a valid email address.'
    };
  }

  try {
    const appUrl = PropertiesService.getScriptProperties().getProperty('APP_URL') || '';
    const scopeLines = accessScopes.map(function(scope) {
      return [
        'Region: ' + scope.region,
        'Local Board: ' + (scope.localBoard || 'All Local Boards'),
        'REC: ' + (scope.rec || 'All RECs under the selected level')
      ].join('\n');
    });

    const subject = 'KG II Assessment App — Access Granted';
    const greeting = clean(user.name) || 'User';
    let bodyText =
      'Dear ' + greeting + ',\n\n' +
      'Your access to the KG II Assessment App has been successfully granted.\n\n' +
      'Your assigned access:\n\n' + scopeLines.join('\n\n') + '\n\n';

    if (appUrl) {
      bodyText += 'Open the application: ' + appUrl + '\n\n';
    } else {
      bodyText += 'Please open the KG II Assessment App using the application link shared by your administrator.\n\n';
    }

    bodyText +=
      'Please sign in using this registered email address: ' + recipient + '\n\n' +
      'For assistance, please contact the application administrator.\n\n' +
      'Regards,\nKG II Assessment App Administration';

    const escapeHtml = function(value) {
      return String(value == null ? '' : value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    };

    const scopeHtml = accessScopes.map(function(scope) {
      return '<li><strong>Region:</strong> ' + escapeHtml(scope.region) +
        '<br><strong>Local Board:</strong> ' + escapeHtml(scope.localBoard || 'All Local Boards') +
        '<br><strong>REC:</strong> ' + escapeHtml(scope.rec || 'All RECs under the selected level') +
        '</li>';
    }).join('');

    const linkHtml = appUrl
      ? '<p><a href="' + escapeHtml(appUrl) + '">Open KG II Assessment App</a></p>'
      : '<p>Please use the application link shared by your administrator.</p>';

    const htmlBody =
      '<p>Dear ' + escapeHtml(greeting) + ',</p>' +
      '<p>Your access to the <strong>KG II Assessment App</strong> has been successfully granted.</p>' +
      '<p><strong>Your assigned access:</strong></p><ul>' + scopeHtml + '</ul>' +
      linkHtml +
      '<p>Please sign in using this registered email address: ' + escapeHtml(recipient) + '</p>' +
      '<p>For assistance, please contact the application administrator.</p>' +
      '<p>Regards,<br>KG II Assessment App Administration</p>';

    MailApp.sendEmail({
      to: recipient,
      subject: subject,
      body: bodyText,
      htmlBody: htmlBody,
      name: 'KG II Assessment App'
    });

    return {
      attempted: true,
      sent: true,
      recipient: recipient
    };
  } catch (error) {
    console.error('Access notification email failed for ' + recipient + ': ' + error.message);
    return {
      attempted: true,
      sent: false,
      recipient: recipient,
      error: error.message || 'Email could not be sent.'
    };
  }
}


/**
 * Run this function once from the Apps Script editor as the script owner.
 * It prompts for the MailApp permission required by access notifications.
 */
function authorizeAccessNotificationEmail_() {
  const remainingQuota = MailApp.getRemainingDailyQuota();
  console.log('MailApp authorization checked. Remaining daily recipient quota: ' + remainingQuota);
}



/* =========================================================
   AUTHORIZATION FOR SURVEYS
========================================================= */

function verifyApprovedUser(email) {

  const result = getUserByEmail(email);

  if (!result.success) {
    return result;
  }

  const user = result.user;

  if (
    clean(user.status).toLowerCase() !== 'approved'
  ) {
    return {
      success: false,
      message: 'Your account has not been approved.'
    };
  }

  return {
    success: true,
    user: user
  };
}


function userCanAccessLocation(
  email,
  region,
  localBoard,
  rec
) {

  const userResult = verifyApprovedUser(email);

  if (!userResult.success) {
    return userResult;
  }

  const user = userResult.user;

  if (
    clean(user.role).toLowerCase() === 'admin'
  ) {
    return {
      success: true
    };
  }

  const access = getUserAccess(email);

  const allowed = access.some(scope => {

    const scopeRegion = clean(scope.region);
    const scopeLB = clean(scope.localBoard);
    const scopeREC = clean(scope.rec);

    if (
      scopeRegion &&
      clean(region) !== scopeRegion
    ) {
      return false;
    }

    if (
      scopeLB &&
      clean(localBoard) !== scopeLB
    ) {
      return false;
    }

    if (
      scopeREC &&
      clean(rec) !== scopeREC
    ) {
      return false;
    }

    return true;
  });

  if (!allowed) {
    return {
      success: false,
      message: 'You do not have access to this location.'
    };
  }

  return {
    success: true
  };
}


/* =========================================================
   SURVEY HELPERS — NEW NORMALIZED RECORDS
========================================================= */

function surveyConfigValue_(settingName, fallback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.CONFIG_SHEET);

  if (!sheet) return fallback;

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return fallback;

  const headers = data[0];
  const settingCol = headers.indexOf('Setting');
  const valueCol = headers.indexOf('Value');

  if (settingCol < 0 || valueCol < 0) return fallback;

  for (let i = 1; i < data.length; i++) {
    if (clean(data[i][settingCol]) === settingName) {
      return data[i][valueCol] === '' ? fallback : data[i][valueCol];
    }
  }

  return fallback;
}


function getRecStartingYear_(region, localBoard, rec) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('RECs_list_Phase_Wise');
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => clean(h).toLowerCase());
  const col = name => headers.indexOf(name.toLowerCase());
  const ri=col('Region'), bi=col('LocalBoard'), ci=col('REC'), yi=col('StartingYear'), si=col('Status');
  if ([ri,bi,ci,yi].some(i=>i<0)) throw new Error('REC directory requires Region, LocalBoard, REC and StartingYear.');
  const key = v => clean(v).toLowerCase().replace(/[_-]+/g,' ').replace(/\s+/g,' ').trim();
  const compact = v => key(v).replace(/[^a-z0-9]/g,'');
  const same = (a,b) => key(a)===key(b) || compact(a)===compact(b);
  for (const row of values.slice(1)) {
    const status=si>=0?clean(row[si]).toLowerCase():'active';
    if (status && !['active','yes','true','1'].includes(status)) continue;
    if (same(row[ri],region) && same(row[bi],localBoard) && same(row[ci],rec)) {
      return Number(row[yi])||0;
    }
  }
  return 0;
}

function handleSurveyClassification_(e) {
  const p = e && e.parameter ? e.parameter : {};
  const participantType = clean(p.participantType || 'Student');
  const themeID = clean(p.themeID);
  if (!clean(p.region) || !clean(p.localBoard) || !clean(p.rec)) {
    throw new Error('Region, Local Board and REC are required for classification.');
  }
  const startingYear = getRecStartingYear_(p.region, p.localBoard, p.rec);
  if (!startingYear) throw new Error('REC StartingYear was not found in RECs_list_Phase_Wise.');

  if (participantType.toLowerCase() === 'student') {
    if (startingYear === 2025) {
      if (!themeID) throw new Error('Theme is required for 2025 student assessment classification.');
      const postReceived = recThemeHasAssessmentSubmission_(p.region,p.localBoard,p.rec,themeID,'Post');
      const assessment = postReceived ? 'Post 2' : 'Post';
      return {success:true,assessment,startingYear,completedAssessments:{Post:postReceived},
        classificationBasis:'2025 REC + selected theme: an earlier Post submission advances later submissions for this same theme to Post 2'};
    }
    if (!themeID) throw new Error('Theme is required for student assessment classification.');
    const completed = {
      Pre: recThemeHasAssessmentSubmission_(p.region,p.localBoard,p.rec,themeID,'Pre'),
      Post: recThemeHasAssessmentSubmission_(p.region,p.localBoard,p.rec,themeID,'Post'),
      'Post 2': recThemeHasAssessmentSubmission_(p.region,p.localBoard,p.rec,themeID,'Post 2')
    };
    const sequence = ['Pre','Post','Post 2'];
    const assessment = sequence.find(stage=>!completed[stage]) || 'Post 2';
    return {success:true,assessment,startingYear,completedAssessments:completed,
      classificationBasis:'REC StartingYear + received submissions for selected theme'};
  }

  if (participantType.toLowerCase() === 'teacher') {
    return {success:true, startingYear, availableAssessments: startingYear === 2025
      ? ['Content Assessment', 'Teacher Skills Assessment']
      : ['Content Assessment'], classificationBasis:'REC StartingYear'};
  }
  return {success:true, startingYear, classificationBasis:'REC StartingYear'};
}

function recThemeHasAssessmentSubmission_(region, localBoard, rec, themeID, requestedStage) {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const sourceStages={
    'Students Pre Assessment':'Pre',
    'Students Post Assessment':'Post',
    'APP_Student_Surveys':null
  };
  const key=value=>clean(value).toLowerCase().replace(/[_-]+/g,' ').replace(/\s+/g,' ').trim();
  const compact=value=>key(value).replace(/[^a-z0-9]/g,'');
  const same=(a,b)=>key(a)===key(b)||compact(a)===compact(b);
  const canonicalTheme=value=>{
    const raw=key(value);
    const match=raw.match(/(?:theme\s*|^t)([1-4])\b/i)||raw.match(/([1-4])/);
    if(match)return 'theme'+match[1];
    const normalized=raw.replace(/[^a-z]/g,'');
    const aliases={
      authorityandleadership:'theme1',authorityleadership:'theme1',
      intellectualtraditions:'theme2',ismailimuslimtraditions:'theme2',
      roleinfamilycommunityandsociety:'theme3',twoaspectsoflife:'theme4'
    };
    return aliases[normalized]||normalized;
  };
  const wantedTheme=canonicalTheme(themeID);
  const themeNumber=(wantedTheme.match(/theme([1-4])/)||[])[1];
  if(!themeNumber)return false;

  for(const name of Object.keys(sourceStages)){
    const sheet=ss.getSheetByName(name);
    if(!sheet||sheet.getLastRow()<2)continue;
    const values=sheet.getDataRange().getValues();
    const headers=values[0].map(h=>clean(h));
    const col=(...names)=>headers.findIndex(h=>names.some(n=>key(h)===key(n)));
    const ri=col('1. Select your region','Select your region','Region');
    const bi=col('LocalBoard','Local Board','Local Board (Standardized)','Name of Local Board');
    const ci=col('REC','REC (Standardized)','Name of RECs');
    const ti=col('ThemeName','Theme Name','Select the themes','ThemeID','Theme');
    const ai=col('Assessment','AssessmentStage','Select when this assessment conducted');
    if([ri,bi,ci].some(i=>i<0))continue;
    const ratingCols=headers.map((header,index)=>({header,index}))
      .filter(item=>new RegExp('^theme\s*'+themeNumber+'\s*:', 'i').test(item.header))
      .map(item=>item.index);

    const found=values.slice(1).some(row=>{
      if(!same(row[ri],region)||!same(row[bi],localBoard)||!same(row[ci],rec))return false;
      let rowStage=sourceStages[name];
      if(ai>=0){
        const raw=key(row[ai]).replace(/[\s_-]+/g,'');
        rowStage=raw==='pre'||raw==='preassessment'?'Pre':
          raw==='post'||raw==='postassessment'?'Post':
          raw==='post2'||raw==='post2assessment'?'Post 2':null;
      }
      if(rowStage!==requestedStage)return false;
      if(ti>=0)return canonicalTheme(row[ti])===wantedTheme;
      return ratingCols.length>0&&ratingCols.some(index=>row[index]!==''&&row[index]!==null&&row[index]!==undefined);
    });
    if(found)return true;
  }
  return false;
}

function surveyAssessment_(value) {
  const v = clean(value).toLowerCase().replace(/[\s_-]+/g, '');

  if (v === 'pre' || v === 'preassessment') return 'Pre';
  if (v === 'post' || v === 'postassessment') return 'Post';
  if (v === 'post2' || v === 'post2assessment') return 'Post 2';

  throw new Error('Assessment must be Pre, Post, or Post 2.');
}

function surveyCycleId_(value) {
  const v = clean(value).toLowerCase().replace(/[\s_-]+/g, '');
  if (v === 'cycle2' || v === 'c2' || v === '2') return 'C2';
  if (v === 'cycle1' || v === 'c1' || v === '1') return 'C1';
  return clean(surveyConfigValue_('CycleID', 'C1'));
}


function surveyScore_(value, participantType) {
  if (value === '' || value === null || value === undefined) {
    return null;
  }

  const studentRatings = {
    'very well': 3,
    'to some extent': 2,
    'face difficulty': 1
  };

  const teacherRatings = {
    'exemplary': 4,
    'proficient': 3,
    'developing': 2,
    'emerging': 1
  };

  const ratingText = clean(value).toLowerCase();
  const ratingMap = participantType === 'Student'
    ? studentRatings
    : teacherRatings;

  if (Object.prototype.hasOwnProperty.call(ratingMap, ratingText)) {
    return ratingMap[ratingText];
  }

  const numeric = Number(value);
  const max = participantType === 'Student' ? 3 : 4;

  if (
    Number.isInteger(numeric) &&
    numeric >= 1 &&
    numeric <= max
  ) {
    return numeric;
  }

  throw new Error(
    'Invalid ' + participantType + ' rating: "' + value + '".'
  );
}


function surveyHeaders_(sheet) {
  if (!sheet || sheet.getLastColumn() < 1) {
    throw new Error('Survey sheet is missing its header row.');
  }

  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0]
    .map(h => clean(h));

  if (headers.every(h => !h)) {
    throw new Error('Survey sheet header row is empty.');
  }

  return headers;
}


/**
 * Run this function once from the Apps Script editor to add the RECStartingYear
 * header immediately after REC in all three assessment survey sheets.
 * Existing assessment rows are left unchanged; new submissions populate the value.
 */
function addRECStartingYearColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    'APP_Student_Surveys',
    'APP_Teacher_Surveys',
    'APP_Teacher_Surveys_Cycle2'
  ];
  const results = [];

  sheetNames.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      results.push(name + ': sheet not found');
      return;
    }

    const lastColumn = Math.max(sheet.getLastColumn(), 1);
    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(h => clean(h));
    if (headers.includes('RECStartingYear')) {
      results.push(name + ': column already exists');
      return;
    }

    const recIndex = headers.indexOf('REC');
    if (recIndex < 0) {
      results.push(name + ': REC header not found');
      return;
    }

    sheet.insertColumnAfter(recIndex + 1);
    sheet.getRange(1, recIndex + 2).setValue('RECStartingYear');
    results.push(name + ': RECStartingYear added');
  });

  Logger.log(results.join('\\n'));
  return results;
}


/**
 * Backfill RECStartingYear for existing assessment submissions.
 * Matches each row using Region + LocalBoard + REC against
 * RECs_list_Phase_Wise and only fills blank RECStartingYear cells.
 */
function backfillRECStartingYearExistingRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    'APP_Student_Surveys',
    'APP_Teacher_Surveys',
    'APP_Teacher_Surveys_Cycle2'
  ];
  const results = [];

  sheetNames.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      results.push(name + ': sheet not found');
      return;
    }

    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    if (lastRow < 2 || lastColumn < 1) {
      results.push(name + ': no existing data rows');
      return;
    }

    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(h => clean(h));
    const regionCol = headers.indexOf('Region');
    const boardCol = headers.indexOf('LocalBoard');
    const recCol = headers.indexOf('REC');
    const yearCol = headers.indexOf('RECStartingYear');

    if ([regionCol, boardCol, recCol, yearCol].some(i => i < 0)) {
      results.push(name + ': required Region, LocalBoard, REC or RECStartingYear header missing');
      return;
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
    const yearValues = rows.map(row => {
      const existing = row[yearCol];
      if (existing !== '' && existing !== null) return [existing];

      const region = row[regionCol];
      const board = row[boardCol];
      const rec = row[recCol];
      if (!clean(region) || !clean(board) || !clean(rec)) return [''];

      const startingYear = getRecStartingYear_(region, board, rec);
      return [startingYear || ''];
    });

    sheet.getRange(2, yearCol + 1, yearValues.length, 1).setValues(yearValues);
    const filled = yearValues.filter(v => v[0] !== '' && v[0] !== null).length;
    const blank = yearValues.length - filled;
    results.push(name + ': ' + filled + ' rows have a year; ' + blank + ' remain blank (missing REC match or location data)');
  });

  Logger.log(results.join('\\n'));
  return results;
}


function ensureSurveyColumns_(sheet, requiredColumns) {
  let headers = surveyHeaders_(sheet);
  const missing = requiredColumns.filter(name => headers.indexOf(name) < 0);
  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
    headers = headers.concat(missing);
  }
  return headers;
}


function surveyRowFromObject_(headers, values) {
  const row = new Array(headers.length).fill('');

  headers.forEach((header, index) => {
    if (Object.prototype.hasOwnProperty.call(values, header)) {
      row[index] = values[header];
    }
  });

  return row;
}


function findSurveyIndicator_(
  referenceRows,
  cycleId,
  participantType,
  assessment,
  themeName,
  indicatorId
) {
  const match = referenceRows.find(item =>
    clean(item.CycleID) === clean(cycleId) &&
    clean(item.ParticipantType).toLowerCase() ===
      participantType.toLowerCase() &&
    surveyAssessment_(item.Assessment) === assessment &&
    clean(item.ThemeName).toLowerCase() ===
      clean(themeName).toLowerCase() &&
    clean(item.IndicatorID) === clean(indicatorId)
  );

  if (!match) {
    throw new Error(
      'No matching built-in survey indicator mapping for ' +
      participantType + ', ' + assessment + ', ' +
      themeName + ', ' + indicatorId + '.'
    );
  }

  return match;
}


/* =========================================================
   STUDENT SURVEY — WIDE SURVEY ROW TO NORMALIZED RECORDS
========================================================= */

function handleStudentSurvey(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.STUDENT_SURVEYS_SHEET);

  if (!sheet) {
    throw new Error('APP_Student_Surveys sheet not found.');
  }

  const headers = ensureSurveyColumns_(sheet, ['AssessorName', 'CycleID', 'RECStartingYear']);
  if (!clean(body.region) || !clean(body.localBoard) || !clean(body.rec) ||
      !clean(body.childName) || !clean(body.assessorName) ||
      !clean(body.assessorDesignation) ||
      (clean(body.assessorDesignation) === 'Other' && !clean(body.otherDesignation))) {
    throw new Error('Enter the location, child name, survey filler name and designation.');
  }
  // Assessment is classified by the REC + theme survey lookup before
  // submission. Trust that selected stage; do not infer it from CycleID or
  // indicator mapping sheet. Cohort year is resolved from RECs_list_Phase_Wise.
  const assessment = surveyAssessment_(body.assessment);
  const recStartingYear = getRecStartingYear_(body.region, body.localBoard, body.rec);
  if (!recStartingYear) throw new Error('REC StartingYear was not found in RECs_list_Phase_Wise.');
  const cycleId = '';
  const themeName = clean(body.themeName);

  if (!themeName) {
    throw new Error('ThemeName is required.');
  }

  // New app sends indicatorRatings as an object.
  // Temporary fallback supports the old single-indicator payload.
  let ratings = body.indicatorRatings;

  if (!ratings || typeof ratings !== 'object' || Array.isArray(ratings)) {
    ratings = {};

    if (body.indicatorId) {
      ratings[clean(body.indicatorId)] = body.rating;
    }
  }

  const ratingEntries = Object.keys(ratings)
    .filter(id => ratings[id] !== '' &&
                  ratings[id] !== null &&
                  ratings[id] !== undefined)
    .map(id => ({
      indicatorId: clean(id),
      score: surveyScore_(ratings[id], 'Student')
    }));

  if (!ratingEntries.length) {
    throw new Error('Enter at least one student indicator rating.');
  }

  // Survey ratings are stored using their own fixed ThemeN:UA/A headers.
  // Do not consult indicator mapping sheet: the survey schema is the source of truth.
  const themeNumber = ({
    'authority and leadership': '1',
    'intellectual traditions': '2',
    'ismaili muslim traditions': '2',
    'role in family, community and society': '3',
    'two aspects of life': '4'
  })[themeName.toLowerCase()];
  if (!themeNumber) throw new Error('Unrecognized student theme: ' + themeName);
  const indicatorEntries = ratingEntries.map(entry => {
    const sourceIndex = headers.indexOf(entry.indicatorId);
    if (sourceIndex < 0) throw new Error('Student survey sheet has no rating column: ' + entry.indicatorId);
    const match = entry.indicatorId.match(/^Theme(\d+):(UA|A)(\d+)$/);
    if (!match || match[1] !== themeNumber) throw new Error('Invalid indicator for ' + themeName + ': ' + entry.indicatorId);
    return {
      meta: {ThemeID:'T'+themeNumber,DimensionID:match[2],IndicatorID:entry.indicatorId,MaxScore:3},
      score: entry.score,
      appSourceColumn: sourceIndex + 1,
      appSourceHeader: headers[sourceIndex]
    };
  });

  const submissionId = newSubmissionId('STU');
  const values = {
    SubmissionID: submissionId,
    SubmittedAt: new Date(),
    CycleID: cycleId,
    Region: clean(body.region),
    LocalBoard: clean(body.localBoard),
    REC: clean(body.rec),
    RECStartingYear: recStartingYear,
    ChildName: clean(body.childName),
    ChildGender: clean(body.childGender),
    AssessorName: clean(body.assessorName),
    AssessorDesignation: clean(body.assessorDesignation),
    OtherDesignation: clean(body.otherDesignation),
    ThemeName: themeName,
    Assessment: assessment,
    Activity: clean(body.activity),
    OtherActivity: clean(body.otherActivity),
    Remarks: clean(body.remarks)
  };

  // Store ratings in the actual UA/A columns from the survey header.
  indicatorEntries.forEach(entry => {
    values[entry.appSourceHeader] = entry.score;
  });

  const sourceRow = sheet.getLastRow() + 1;
  const surveyRow = surveyRowFromObject_(headers, values);

  sheet.getRange(sourceRow, 1, 1, headers.length).setValues([surveyRow]);

  const recordCount = appendNormalizedRecords_(
    sheet,
    sourceRow,
    submissionId,
    'Student',
    assessment,
    Object.assign({}, body, { cycleID: cycleId }),
    indicatorEntries
  );

  return {
    success: true,
    message: 'Student assessment submitted successfully.',
    submissionId: submissionId,
    normalizedRecordsCreated: recordCount
  };
}


/* =========================================================
   TEACHER SURVEY — PRE AND POST IN ONE SURVEY ROW
========================================================= */

function handleTeacherSurvey(body) {
  // Public survey submission: no email/login is collected.
  const email = '';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.TEACHER_SURVEYS_SHEET);

  if (!sheet) {
    throw new Error('APP_Teacher_Surveys sheet not found.');
  }

  const headers = ensureSurveyColumns_(sheet, ['FillerName', 'FillerDesignation', 'RECStartingYear']);
  if (!clean(body.region) || !clean(body.localBoard) || !clean(body.rec) ||
      !clean(body.teacherName) || !clean(body.fillerName) ||
      !clean(body.fillerDesignation)) {
    throw new Error('Enter the location, teacher name, survey filler name and designation.');
  }
  const themeName = clean(body.themeName);

  if (!themeName) {
    throw new Error('ThemeName is required.');
  }

  // New app sends both values.
  // Temporary fallback supports the old Assessment/RubricRating payload.
  let preValue = body.preRating;
  let postValue = body.postRating;

  if (preValue === undefined && postValue === undefined &&
      body.assessment && body.rubricRating !== undefined) {
    const oldAssessment = surveyAssessment_(body.assessment);

    if (oldAssessment === 'Pre') {
      preValue = body.rubricRating;
    } else {
      postValue = body.rubricRating;
    }
  }

  const preScore = preValue === '' || preValue == null
    ? null
    : surveyScore_(preValue, 'Teacher');

  const postScore = postValue === '' || postValue == null
    ? null
    : surveyScore_(postValue, 'Teacher');

  if (preScore === null && postScore === null) {
    throw new Error('Enter a teacher PreRating, PostRating, or both.');
  }

  const cycleId = clean(surveyConfigValue_('CycleID', 'C1'));
  // Teacher content survey has one rubric score per theme and assessment.
  // Keep this fixed mapping local to the survey; indicator mapping sheet is not required.
  const teacherThemeMap = {
    'authority and leadership':'T1',
    'intellectual traditions':'T2',
    'ismaili muslim traditions':'T2',
    'role in family, community and society':'T3',
    'two aspects of life':'T4'
  };
  const teacherThemeID = teacherThemeMap[themeName.toLowerCase()];
  if (!teacherThemeID) throw new Error('Unrecognized teacher theme: ' + themeName);
  const indicatorEntries = [];
  if (preScore !== null) indicatorEntries.push({
    meta:{ThemeID:teacherThemeID,DimensionID:'Content',IndicatorID:teacherThemeID+'_PRE',MaxScore:4},
    score:preScore,assessment:'Pre'
  });
  if (postScore !== null) indicatorEntries.push({
    meta:{ThemeID:teacherThemeID,DimensionID:'Content',IndicatorID:teacherThemeID+'_POST',MaxScore:4},
    score:postScore,assessment:'Post'
  });

  const submissionId = newSubmissionId('TCH');
  const values = {
    SubmissionID: submissionId,
    SubmittedAt: new Date(),
    UserEmail: '',
    Region: clean(body.region),
    LocalBoard: clean(body.localBoard),
    REC: clean(body.rec),
    RECStartingYear: getRecStartingYear_(body.region, body.localBoard, body.rec),
    TeacherName: clean(body.teacherName),
    TeacherPosition: clean(body.teacherPosition),
    OtherPosition: clean(body.otherPosition),
    YearsTeaching: clean(body.yearsTeaching),
    TrainingAttended: clean(body.trainingAttended),
    OtherTraining: clean(body.otherTraining),
    AssessmentContext: clean(body.assessmentContext),
    ThemeName: themeName,
    PreRating: preScore === null ? '' : preScore,
    PostRating: postScore === null ? '' : postScore,
    FillerName: clean(body.fillerName),
    FillerDesignation: clean(body.fillerDesignation)
  };

  const sourceRow = sheet.getLastRow() + 1;
  const surveyRow = surveyRowFromObject_(headers, values);

  sheet.getRange(sourceRow, 1, 1, headers.length).setValues([surveyRow]);

  // Pre and Post need separate normalized records because Assessment
  // is stored per row in normalized records store.
  let recordCount = 0;

  indicatorEntries.forEach(entry => {
    recordCount += appendNormalizedRecords_(
      sheet,
      sourceRow,
      submissionId,
      'Teacher',
      entry.assessment,
      body,
      [entry]
    );
  });

  return {
    success: true,
    message: 'Teacher assessment submitted successfully.',
    submissionId: submissionId,
    normalizedRecordsCreated: recordCount
  };
}


function handleTeacherSurveyCycle2_(body) {
  // Public survey submission: no email/login is collected.
  const email = '';

  const assessment = surveyAssessment_(body.assessment);

  if (assessment !== 'Pre' && assessment !== 'Post') {
    throw new Error('Assessment must be Pre or Post.');
  }

  const skills = [
    { key: 'instructional', themeID: 'S1', themeName: 'Instructional Skills' },
    { key: 'questioning', themeID: 'S2', themeName: 'Questioning Skills' },
    { key: 'feedback', themeID: 'S3', themeName: 'Feedback Skills' }
  ];

  const ratings = body.skillRatings || {};
  const skillTotals = {};
  const skillLevels = {};

  skills.forEach(skill => {
    const scores = ratings[skill.key];

    if (
      !Array.isArray(scores) ||
      scores.length !== 4 ||
      scores.some(score => ![1, 2, 3, 4].includes(Number(score)))
    ) {
      throw new Error(
        'Please provide all four valid ratings for ' + skill.themeName + '.'
      );
    }

    skillTotals[skill.key] = scores.reduce(
      (sum, score) => sum + Number(score), 0
    );

    const total = skillTotals[skill.key];
    skillLevels[skill.key] =
      total >= 14 ? 'Flourishing' :
      total >= 11 ? 'Maturing' :
      total >= 8 ? 'Growing' : 'Seeding';
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_Teacher_Surveys_Cycle2');

  if (!sheet) {
    throw new Error('APP_Teacher_Surveys_Cycle2 sheet not found.');
  }

  const headers = ensureSurveyColumns_(sheet, ['FillerName', 'FillerDesignation', 'RECStartingYear']);
  if (!clean(body.region) || !clean(body.localBoard) || !clean(body.rec) ||
      !clean(body.teacherName) || !clean(body.fillerName) ||
      !clean(body.fillerDesignation)) {
    throw new Error('Enter the location, teacher name, survey filler name and designation.');
  }
  const recStartingYear = getRecStartingYear_(body.region, body.localBoard, body.rec);
  if (!recStartingYear) throw new Error('REC StartingYear was not found in RECs_list_Phase_Wise.');
  const submissionId = newSubmissionId('TCHC2');
  const sourceRow = sheet.getLastRow() + 1;
  const year = Number(surveyConfigValue_('AssessmentYear', 2026));

  const values = {
    SubmissionID: submissionId,
    SubmittedAt: new Date(),
    UserEmail: email,
    CycleID: 'C2',
    Year: year,
    Region: clean(body.region),
    LocalBoard: clean(body.localBoard),
    REC: clean(body.rec),
    RECStartingYear: recStartingYear,
    TeacherName: clean(body.teacherName),
    TeacherPosition: clean(body.teacherPosition),
    OtherPosition: clean(body.otherPosition),
    YearsTeaching: clean(body.yearsTeaching),
    TrainingAttended: clean(body.trainingAttended),
    OtherTraining: clean(body.otherTraining),
    AssessmentContext: clean(body.assessmentTool),
    Assessment: assessment,
    AssessmentDate: clean(body.assessmentDate),
    MentorName: clean(body.mentorName),
    FillerName: clean(body.fillerName),
    FillerDesignation: clean(body.fillerDesignation),
    Instructional_Indicator1: Number(ratings.instructional[0]),
    Instructional_Indicator2: Number(ratings.instructional[1]),
    Instructional_Indicator3: Number(ratings.instructional[2]),
    Instructional_Indicator4: Number(ratings.instructional[3]),
    Instructional_Total: skillTotals.instructional,
    Instructional_Level: skillLevels.instructional,
    Questioning_Indicator1: Number(ratings.questioning[0]),
    Questioning_Indicator2: Number(ratings.questioning[1]),
    Questioning_Indicator3: Number(ratings.questioning[2]),
    Questioning_Indicator4: Number(ratings.questioning[3]),
    Questioning_Total: skillTotals.questioning,
    Questioning_Level: skillLevels.questioning,
    Feedback_Indicator1: Number(ratings.feedback[0]),
    Feedback_Indicator2: Number(ratings.feedback[1]),
    Feedback_Indicator3: Number(ratings.feedback[2]),
    Feedback_Indicator4: Number(ratings.feedback[3]),
    Feedback_Total: skillTotals.feedback,
    Feedback_Level: skillLevels.feedback,
    Instructional_Notes: clean((body.mentorNotes || {}).instructional),
    Questioning_Notes: clean((body.mentorNotes || {}).questioning),
    Feedback_Notes: clean((body.mentorNotes || {}).feedback)
  };

  const surveyRow = surveyRowFromObject_(headers, values);

  // Save the original survey response only. The dashboard reads this source
  // sheet directly and expands the 12 skill indicators in memory; no normalized records store
  // or indicator mapping sheet dependency is required.
  sheet.getRange(sourceRow, 1, 1, headers.length).setValues([surveyRow]);

  return {
    success: true,
    message: 'Cycle 2 teacher assessment submitted successfully.',
    submissionId: submissionId,
    normalizedRecordsCreated: 0
  };
}




function findTeacherThemeIndicator_(
  referenceRows,
  cycleId,
  assessment,
  themeName
) {
  const matches = referenceRows.filter(item =>
    clean(item.CycleID) === clean(cycleId) &&
    clean(item.ParticipantType).toLowerCase() === 'teacher' &&
    surveyAssessment_(item.Assessment) === assessment &&
    clean(item.ThemeName).toLowerCase() ===
      clean(themeName).toLowerCase()
  );

  if (!matches.length) {
    throw new Error(
      'No built-in teacher survey indicator mapping found for ' +
      themeName + ' (' + assessment + ').'
    );
  }

  // Teacher reference uses one score indicator per theme and stage.
  const expectedSheet = 'APP_Teacher_Surveys';
  const expectedColumn = assessment === 'Pre' ? 15 : 16;
  const scoreIndicator = matches.find(item =>
    clean(item.IndicatorID).endsWith(':Score') &&
    clean(item.AppSourceSheet) === expectedSheet &&
    Number(item.AppSourceColumn) === expectedColumn
  );

  if (!scoreIndicator) {
    throw new Error(
      'Teacher App mapping was not found for ' +
      themeName + ' (' + assessment + '). Check AppSourceSheet and AppSourceColumn.'
    );
  }

  return scoreIndicator;
}


function handleSurveyLookup(body) {
  const email = normalizeEmail(body.userEmail);

  const participantType = clean(body.participantType).toLowerCase();
  const name = clean(
    participantType === 'student' ? body.childName : body.teacherName
  );
  const region = clean(body.region).replace(/_\d+$/, '');
  const localBoard = clean(body.localBoard);
  const rec = clean(body.rec);

  if (!['student', 'teacher'].includes(participantType)) {
    return { success: false, message: 'Participant type must be Student or Teacher.' };
  }
  if (!name || !region || !localBoard || !rec) {
    return {
      success: false,
      message: 'Enter the participant name, region, local board and REC.'
    };
  }

  
  if (email) {
  const access = userCanAccessLocation(
    email,
    region,
    localBoard,
    rec
  );

  if (!access.success) return access;
  }


  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = participantType === 'student'
    ? CONFIG.STUDENT_SURVEYS_SHEET
    : CONFIG.TEACHER_SURVEYS_SHEET;

  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(sheetName + ' sheet not found.');

  const values = sheet.getDataRange().getValues();

if (values.length < 2) {
    // Previous-submission history is limited to the current app survey sheets.
    // Do not repopulate cleared survey history from legacy Kobo assessment sheets.
    return { success: true, matches: [] };
  }

  const headers = values[0].map(h => clean(h));
  const col = {};
  headers.forEach((h, i) => { col[h] = i; });

  const required = ['Region', 'LocalBoard', 'REC',
    participantType === 'student' ? 'ChildName' : 'TeacherName'];

  required.forEach(h => {
    if (col[h] === undefined) throw new Error('Missing column: ' + h);
  });

  const same = (a, b) =>
    clean(a).toLowerCase() === clean(b).toLowerCase();

  const matches = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    if (
      same(row[col.Region], region) &&
      same(row[col.LocalBoard], localBoard) &&
      same(row[col.REC], rec) &&
      same(row[col[required[3]]], name)
    ) {
      const item = {
        submissionId: col.SubmissionID === undefined ? '' : clean(row[col.SubmissionID]),
        name: clean(row[col[required[3]]]),
        region: clean(row[col.Region]),
        localBoard: clean(row[col.LocalBoard]),
        rec: clean(row[col.REC]),
        themeName: col.ThemeName === undefined ? '' : clean(row[col.ThemeName]),
        assessment: col.Assessment === undefined ? '' : clean(row[col.Assessment]),
        submittedAt: col.SubmittedAt === undefined ? '' :
          (row[col.SubmittedAt] instanceof Date
            ? row[col.SubmittedAt].toISOString()
            : clean(row[col.SubmittedAt]))
      };

      if (participantType === 'student') {
        item.childGender = col.ChildGender === undefined ? '' : clean(row[col.ChildGender]);
        item.assessorDesignation = col.AssessorDesignation === undefined ? '' : clean(row[col.AssessorDesignation]);
        item.otherDesignation = col.OtherDesignation === undefined ? '' : clean(row[col.OtherDesignation]);

        
item.ratings = {};

// Map the saved theme name to its theme number.
const themeMap = {
  'authority and leadership': '1',
  'ismaili muslim traditions': '2',
  'role in family, community and society': '3',
  'two aspects of life': '4'
};

const themeKey = clean(item.themeName).toLowerCase();
const themeNumber = themeMap[themeKey] || '';

headers.forEach((h, j) => {
  if (
    /^Theme\d+:(UA|A)\d+$/.test(h) &&
    themeNumber &&
    h.startsWith(`Theme${themeNumber}:`) &&
    row[j] !== '' &&
    row[j] != null
  ) {
    item.ratings[h] = row[j];
  }
});

      } else {
        item.teacherPosition = col.TeacherPosition === undefined ? '' : clean(row[col.TeacherPosition]);
        item.otherPosition = col.OtherPosition === undefined ? '' : clean(row[col.OtherPosition]);
        item.yearsTeaching = col.YearsTeaching === undefined ? '' : row[col.YearsTeaching];
        item.trainingAttended = col.TrainingAttended === undefined ? '' : clean(row[col.TrainingAttended]);
        item.otherTraining = col.OtherTraining === undefined ? '' : clean(row[col.OtherTraining]);
        item.assessmentContext = col.AssessmentContext === undefined ? '' : clean(row[col.AssessmentContext]);
        item.preRating = col.PreRating === undefined ? '' : row[col.PreRating];
        item.postRating = col.PostRating === undefined ? '' : row[col.PostRating];
      }

      matches.push(item);
    }
  }

  
  return { success: true, matches: matches };
}




/* Obsolete normalized records store import, matching, and synchronization utilities removed. The active dashboard reads the six original source sheets. */

// Kept as a compatibility entry point. It removes the old normalized records store
// automation and deliberately does not create a replacement trigger.
function handleCreateLoginRequest(body) {
  const name = clean(body.name);
  const email = normalizeEmail(body.email);
  const requestedAccessLevel = clean(body.requestedRole);

  // Validate required fields
  if (!name || !email || !requestedAccessLevel) {
    return {
      success: false,
      message: 'Full name, email and requested access level are required.'
    };
  }

  // Validate email format on the server
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return {
      success: false,
      message: 'Please enter a valid email address.'
    };
  }

  // Only allow the three requested access levels
  const allowedLevels = ['Region', 'Local Board', 'REC'];

  if (!allowedLevels.includes(requestedAccessLevel)) {
    return {
      success: false,
      message: 'Invalid requested access level.'
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.USERS_SHEET);

  if (!sheet) {
    throw new Error('APP_Users sheet not found.');
  }

  const lastColumn = sheet.getLastColumn();

  if (lastColumn < 1) {
    throw new Error('APP_Users sheet has no headers.');
  }

  const headers = sheet
    .getRange(1, 1, 1, lastColumn)
    .getValues()[0]
    .map(h => clean(h));

  const idCol = headers.indexOf('ID');
  const nameCol = headers.indexOf('Name');
  const emailCol = headers.indexOf('Email');
  const roleCol = headers.indexOf('Role');
  const statusCol = headers.indexOf('Status');
  const createdCol = headers.indexOf('CreatedAt');
  const requestedCol = headers.indexOf('RequestedAccessLevel');

  if (
    nameCol === -1 ||
    emailCol === -1 ||
    roleCol === -1 ||
    statusCol === -1 ||
    requestedCol === -1
  ) {
    throw new Error(
      'APP_Users is missing a required header. Check Name, Email, Role, Status and RequestedAccessLevel.'
    );
  }

  // Prevent duplicate requests or duplicate accounts
  const existing = getUserByEmail(email);

  if (existing.success) {
    return {
      success: false,
      message: 'An account or request with this email already exists. Please contact the administrator.'
    };
  }

  const row = new Array(headers.length).fill('');

  if (idCol >= 0) {
    row[idCol] = 'USR-' + Utilities.getUuid().substring(0, 8);
  }

  row[nameCol] = name;
  row[emailCol] = email;
  row[roleCol] = 'user';
  row[statusCol] = 'Pending';
  row[requestedCol] = requestedAccessLevel;

  if (createdCol >= 0) {
    row[createdCol] = new Date();
  }

  sheet.appendRow(row);

  try {
  notifyAdminsOfAccessRequest();
} catch (error) {
  console.error('Push notification failed: ' + error.message);
}

  return {
    success: true,
    message: 'Your login request has been submitted successfully. Access is subject to administrator approval. You will be notified once your request has been reviewed.'
  };
}


/* =========================================================
   RESOURCE LIBRARY
========================================================= */

function handleListResources(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.RESOURCES_SHEET);

  if (!sheet) {
    return {
      success: false,
      message: 'APP_Resources sheet was not found.'
    };
  }

  const data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    return { success: true, resources: [] };
  }

  const headers = data[0].map(h => String(h).trim());
  const index = {};
  headers.forEach((header, i) => index[header] = i);

  const required = [
    'ResourceID', 'Title', 'Description', 'Category',
    'FileName', 'FileURL', 'MimeType', 'UploadedBy',
    'UploadedAt', 'Active'
  ];

  const missing = required.filter(h => index[h] === undefined);
  if (missing.length) {
    return {
      success: false,
      message: 'Missing APP_Resources columns: ' + missing.join(', ')
    };
  }

  const resources = data.slice(1)
    .filter(row =>
      String(row[index.Active]).trim().toLowerCase() === 'true'
    )
    .map(row => ({
      resourceID: String(row[index.ResourceID] || ''),
      title: String(row[index.Title] || ''),
      description: String(row[index.Description] || ''),
      category: String(row[index.Category] || ''),
      fileName: String(row[index.FileName] || ''),
      fileURL: String(row[index.FileURL] || ''),
      mimeType: String(row[index.MimeType] || ''),
      uploadedBy: String(row[index.UploadedBy] || ''),
      uploadedAt: row[index.UploadedAt] instanceof Date
        ? row[index.UploadedAt].toISOString()
        : String(row[index.UploadedAt] || '')
    }));

  return { success: true, resources: resources };
}



function handleUploadResource(body) {
  const email = clean(body.adminEmail || body.uploadedBy || body.updatedBy);

  // Only approved administrators can upload resources.
  const authorization = requireAdmin(email);

  if (!authorization.success) {
    return {
      success: false,
      message: authorization.message ||
        'Administrator authorization required.'
    };
  }

  const title = clean(body.title);
  const description = clean(body.description);
  const category = clean(body.category);
  const fileName = clean(body.fileName);
  const mimeType = clean(body.mimeType) ||
    'application/octet-stream';

  let base64Data = String(body.fileBase64 || '').trim();
  base64Data = base64Data.replace(/^data:[^,]*;base64,/, '');

  if (!title || !category || !fileName || !base64Data) {
    return {
      success: false,
      message: 'Title, category, file name, and file data are required.'
    };
  }

  if (title.length > 180 || description.length > 1000) {
    return {
      success: false,
      message: 'Title or description exceeds the allowed length.'
    };
  }

  // Allow admins to use existing categories or enter new ones.
if (!category) {
  return {
    success: false,
    message: 'Please select or enter a resource category.'
  };
}

if (category.length > 100) {
  return {
    success: false,
    message: 'Category must not exceed 100 characters.'
  };
}

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.RESOURCES_SHEET);

  if (!sheet) {
    return {
      success: false,
      message: 'APP_Resources sheet was not found.'
    };
  }

  const lastColumn = sheet.getLastColumn();

  if (lastColumn < 1) {
    return {
      success: false,
      message: 'APP_Resources has no header row.'
    };
  }

  const headers = sheet
    .getRange(1, 1, 1, lastColumn)
    .getValues()[0]
    .map(h => String(h).trim());

  const required = [
    'ResourceID', 'Title', 'Description', 'Category',
    'FileName', 'FileURL', 'MimeType', 'UploadedBy',
    'UploadedAt', 'Active'
  ];

  const missing = required.filter(h => !headers.includes(h));

  if (missing.length) {
    return {
      success: false,
      message: 'Missing APP_Resources columns: ' +
        missing.join(', ')
    };
  }

  let file;

  try {
    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, mimeType, fileName);

    const folder = DriveApp.getFolderById(
      CONFIG.RESOURCES_FOLDER_ID
    );

    file = folder.createFile(blob);

    // Allow users with the link to view/download.
    file.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

  } catch (error) {
    // Clean up a file created before a later upload step failed.
    if (file) {
      try {
        file.setTrashed(true);
      } catch (ignored) {}
    }

    return {
      success: false,
      message: 'File upload failed: ' + error.message
    };
  }

  const valuesByHeader = {
    ResourceID: Utilities.getUuid(),
    Title: title,
    Description: description,
    Category: category,
    FileName: file.getName(),
    FileURL: file.getUrl(),
    MimeType: mimeType,
    UploadedBy: email,
    UploadedAt: new Date(),
    Active: true
  };

  const newRow = headers.map(header =>
    valuesByHeader[header] !== undefined
      ? valuesByHeader[header]
      : ''
  );

  try {
    sheet.appendRow(newRow);

  } catch (error) {
    try {
      file.setTrashed(true);
    } catch (ignored) {}

    return {
      success: false,
      message: 'Could not save resource details: ' +
        error.message
    };
  }

  return {
    success: true,
    message: 'Resource uploaded successfully.',
    resourceID: valuesByHeader.ResourceID,
    fileURL: valuesByHeader.FileURL
  };
}


function authorizeDriveAccess() {
  const folder = DriveApp.getFolderById(
    '11C7JI6RQ5PGOT1nE1wy7snefEvdhuRGD'
  );

  const testFile = folder.createFile(
    'drive-authorization-test.txt',
    'Temporary test file'
  );

  Logger.log('File created: ' + testFile.getName());

  testFile.setTrashed(true);
  Logger.log('Test file moved to trash.');
}


function handleUpdateResource(body) {
  const email = clean(body.adminEmail);
  const auth = requireAdmin(email);
  if (!auth.success) {
    return {
      success: false,
      message: auth.message || 'Administrator access required.'
    };
  }

  const id = clean(body.resourceID);
  const title = clean(body.title);
  const description = clean(body.description);
  const category = clean(body.category);

  if (!id || !title || !category) {
    return {
      success: false,
      message: 'Resource ID, title and category are required.'
    };
  }

  if (title.length > 180 || description.length > 1000) {
    return { success: false, message: 'Text exceeds the allowed length.' };
  }

  if (!['Mentoring Strategies', 'Assessment Strategies']
      .includes(category)) {
    return { success: false, message: 'Invalid resource category.' };
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.RESOURCES_SHEET);
  if (!sheet) {
    return { success: false, message: 'Resources sheet not found.' };
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const col = {};
  headers.forEach((h, i) => col[h] = i);

  for (const h of ['ResourceID', 'Title', 'Description', 'Category', 'Active']) {
    if (col[h] === undefined) {
      return { success: false, message: 'Missing column: ' + h };
    }
  }

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][col.ResourceID]).trim() !== id) continue;

    if (String(data[i][col.Active]).trim().toLowerCase() !== 'true') {
      return { success: false, message: 'Resource is no longer active.' };
    }

    sheet.getRange(i + 1, col.Title + 1).setValue(title);
    sheet.getRange(i + 1, col.Description + 1).setValue(description);
    sheet.getRange(i + 1, col.Category + 1).setValue(category);

    return { success: true, message: 'Resource updated successfully.' };
  }

  return { success: false, message: 'Resource not found.' };
}


function handleDeleteResource(body) {
  const email = clean(body.adminEmail);
  const auth = requireAdmin(email);
  if (!auth.success) {
    return {
      success: false,
      message: auth.message || 'Administrator access required.'
    };
  }

  const id = clean(body.resourceID);
  if (!id) {
    return { success: false, message: 'Resource ID is required.' };
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.RESOURCES_SHEET);
  if (!sheet) {
    return { success: false, message: 'Resources sheet not found.' };
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const idCol = headers.indexOf('ResourceID');
  const activeCol = headers.indexOf('Active');

  if (idCol < 0 || activeCol < 0) {
    return { success: false, message: 'ResourceID or Active column is missing.' };
  }

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idCol]).trim() !== id) continue;

    if (String(data[i][activeCol]).trim().toLowerCase() !== 'true') {
      return { success: false, message: 'Resource is already inactive.' };
    }

    // Soft-delete: preserve the Drive file and catalogue history.
    sheet.getRange(i + 1, activeCol + 1).setValue(false);

    return { success: true, message: 'Resource deleted from the library.' };
  }

  return { success: false, message: 'Resource not found.' };
}


/**
 * Audits teacher geography directly in the agreed original source sheet.
 * normalized records store is a normalized destination and is intentionally not read here.
 * Read-only: no spreadsheet cells are changed.
 */
function auditTeacherGeography() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const SOURCE_SHEET = 'Teachers Assessment';
  const source = ss.getSheetByName(SOURCE_SHEET);
  if (!source) throw new Error('Original source sheet not found: ' + SOURCE_SHEET);

  const values = source.getDataRange().getValues();
  if (values.length < 2) {
    throw new Error(SOURCE_SHEET + ' has no assessment rows.');
  }

  const headers = values[0].map(h =>
    String(h == null ? '' : h).replace(/\\u00a0/g, ' ').trim()
  );
  const normHeader = h => String(h || '')
    .replace(/\\u00a0/g, ' ')
    .replace(/[^a-z0-9]/gi, '')
    .toLowerCase();
  const findColumn = candidates => {
    const wanted = candidates.map(normHeader);
    return headers.findIndex(h => wanted.includes(normHeader(h)));
  };

  const boardCol = findColumn(['LocalBoard', 'Local Board (Standardized)']);
  const recCol = findColumn(['REC', 'REC (Standardized)']);
  const regionCol = findColumn([
    'Select your region', '1. Select your region', 'Region'
  ]);
  const nameCol = findColumn([
    'Name of participant', 'Your Name', 'TeacherName'
  ]);
  const idCol = findColumn(['_uuid', '_id', 'meta/rootUuid']);

  const missingHeaders = [];
  if (boardCol < 0) missingHeaders.push('LocalBoard');
  if (recCol < 0) missingHeaders.push('REC');
  if (missingHeaders.length) {
    throw new Error(
      SOURCE_SHEET + ' is missing standardized geography header(s): ' +
      missingHeaders.join(', ') +
      '. Expected LocalBoard and REC (or legacy standardized header names).'
    );
  }

  let totalRows = 0;
  let rowsWithGeography = 0;
  let rowsMissingBoard = 0;
  let rowsMissingREC = 0;
  let rowsWithBothGeographyFields = 0;
  const samples = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const hasAnyData = row.some(v => String(v == null ? '' : v).trim() !== '');
    if (!hasAnyData) continue;

    totalRows++;
    const board = String(row[boardCol] || '').trim();
    const rec = String(row[recCol] || '').trim();

    if (board) rowsWithGeography++;
    else rowsMissingBoard++;

    if (!rec) rowsMissingREC++;
    if (board && rec) rowsWithBothGeographyFields++;

    if ((!board || !rec) && samples.length < 20) {
      samples.push({
        sourceSheet: SOURCE_SHEET,
        sourceRow: i + 1,
        submissionID: idCol >= 0 ? row[idCol] : '',
        teacherName: nameCol >= 0 ? row[nameCol] : '',
        region: regionCol >= 0 ? row[regionCol] : '',
        LocalBoard: board,
        REC: rec
      });
    }
  }

  const report = {
    status: 'AUDIT ONLY — ORIGINAL SOURCE SHEET; NO CELLS CHANGED',
    sourceSheet: SOURCE_SHEET,
    totalNonblankSubmissions: totalRows,
    rowsWithLocalBoard: totalRows - rowsMissingBoard,
    rowsMissingLocalBoard: rowsMissingBoard,
    rowsWithREC: totalRows - rowsMissingREC,
    rowsMissingREC: rowsMissingREC,
    rowsWithBothGeographyFields: rowsWithBothGeographyFields,
    samplesMissingGeography: samples,
    appRecordsRead: false
  };

  Logger.log(JSON.stringify(report, null, 2));
  return report;
}


function handleRegisterPushSubscription(body) {
  const email = normalizeEmail(body.email);
  const auth = requireAdmin(email);

  if (!auth.success) {
    return auth;
  }

  const subscription = body.subscription;

  if (
    !subscription ||
    typeof subscription.endpoint !== 'string' ||
    !subscription.endpoint.startsWith('https://') ||
    !subscription.keys ||
    !subscription.keys.p256dh ||
    !subscription.keys.auth
  ) {
    return {
      success: false,
      message: 'A valid browser push subscription is required.'
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_PushSubscriptions');

  if (!sheet) {
    throw new Error('APP_PushSubscriptions sheet not found.');
  }

  const values = sheet.getDataRange().getValues();

  if (values.length === 0) {
    throw new Error('APP_PushSubscriptions must have a header row.');
  }

  const headers = values[0].map(h => clean(h));
  const emailCol = headers.indexOf('Email');
  const subscriptionCol = headers.indexOf('SubscriptionJSON');
  const deviceCol = headers.indexOf('DeviceLabel');
  const createdCol = headers.indexOf('CreatedAt');
  const activeCol = headers.indexOf('Active');

  if ([emailCol, subscriptionCol, deviceCol, createdCol, activeCol].some(i => i < 0)) {
    throw new Error('APP_PushSubscriptions is missing one or more required headers.');
  }

  const endpoint = subscription.endpoint;
  const serialized = JSON.stringify(subscription);
  let targetRow = -1;

  // Update an existing subscription for this device, or add a new one.
  for (let i = 1; i < values.length; i++) {
    if (
      normalizeEmail(values[i][emailCol]) === email &&
      String(values[i][subscriptionCol]).includes(endpoint)
    ) {
      targetRow = i + 1;
      break;
    }
  }

  const row = new Array(headers.length).fill('');
  row[emailCol] = email;
  row[subscriptionCol] = serialized;
  row[deviceCol] = clean(body.deviceLabel || 'Administrator device');
  row[createdCol] = new Date();
  row[activeCol] = true;

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, headers.length).setValues([row]);
  } else {
    sheet.appendRow(row);
  }

  return {
    success: true,
    message: 'Push subscription registered successfully.'
  };
}


function handleListPushSubscriptions(e) {
  const email = normalizeEmail(
    e && e.parameter ? e.parameter.email : ''
  );

  if (!email) {
    return {
      success: false,
      message: 'Administrator email is required.'
    };
  }

  const auth = requireAdmin(email);
  if (!auth.success) {
    return auth;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_PushSubscriptions');

  if (!sheet) {
    throw new Error('APP_PushSubscriptions sheet not found.');
  }

  const values = sheet.getDataRange().getValues();

  if (values.length < 1) {
    return { success: true, subscriptions: [] };
  }

  const headers = values[0].map(h => clean(h));
  const emailCol = headers.indexOf('Email');
  const deviceCol = headers.indexOf('DeviceLabel');
  const createdCol = headers.indexOf('CreatedAt');
  const activeCol = headers.indexOf('Active');

  if ([emailCol, deviceCol, createdCol, activeCol].some(i => i < 0)) {
    throw new Error(
      'APP_PushSubscriptions is missing required headers.'
    );
  }

  const subscriptions = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    // Only return devices registered to this administrator.
    if (normalizeEmail(row[emailCol]) !== email) continue;

    subscriptions.push({
      email: email,
      deviceLabel: clean(row[deviceCol]) || 'Administrator device',
      createdAt: row[createdCol] instanceof Date
        ? row[createdCol].toISOString()
        : String(row[createdCol] || ''),
      active:
        row[activeCol] === true ||
        String(row[activeCol]).toLowerCase() === 'true' ||
        String(row[activeCol]) === '1' ||
        String(row[activeCol]).toLowerCase() === 'yes'
    });
  }

  return {
    success: true,
    subscriptions: subscriptions
  };
}


function notifyAdminsOfAccessRequest() {
  const workerUrl =
    'https://kgii-push-worker.hinaamin-khowaja.workers.dev';

  const secret = PropertiesService
    .getScriptProperties()
    .getProperty('PUSH_API_SECRET');

  if (!secret) {
    throw new Error('PUSH_API_SECRET is missing from Script Properties.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_PushSubscriptions');

  if (!sheet) {
    throw new Error('APP_PushSubscriptions sheet not found.');
  }

  const values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    console.log('No push subscriptions registered yet.');
    return;
  }

  const headers = values[0].map(h => clean(h));
  const subscriptionCol = headers.indexOf('SubscriptionJSON');
  const activeCol = headers.indexOf('Active');

  if (subscriptionCol < 0 || activeCol < 0) {
    throw new Error('Required push subscription headers are missing.');
  }

  const subscriptions = [];

  for (let i = 1; i < values.length; i++) {
    const active = String(values[i][activeCol]).toLowerCase();

    if (active !== 'true') continue;

    try {
      const subscription = JSON.parse(values[i][subscriptionCol]);

      if (subscription.endpoint && subscription.keys) {
        subscriptions.push(subscription);
      }
    } catch (error) {
      console.error('Invalid subscription in row ' + (i + 1));
    }
  }

  if (subscriptions.length === 0) {
    console.log('No active push subscriptions found.');
    return;
  }

  const response = UrlFetchApp.fetch(workerUrl, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + secret
    },
    payload: JSON.stringify({
      title: 'KGII Assessment',
      body: 'A new access request is waiting for review.',
      url: '/',
      subscriptions: subscriptions
    }),
    muteHttpExceptions: true
  });

  console.log(
    'Push Worker response: ' +
    response.getResponseCode() +
    ' ' +
    response.getContentText()
  );
}




/* DIRECT-SOURCE DASHBOARD (no normalized records store / indicator mapping sheet dependency) */
function getDashboardData(email) {
  const auth = getUserByEmail(email);
  if (!auth || !auth.success) return auth || {success:false,message:'User not found.'};
  const user = auth.user;
  if (String(user.status||'').toLowerCase()!=='approved' && String(user.role||'').toLowerCase()!=='admin')
    return {success:false,message:'Your account has not been approved.'};
  const isAdmin = String(user.role||'').toLowerCase()==='admin';
  const access = isAdmin ? [] : getUserAccess(user.email);
  if (!isAdmin && !access.length) return {success:false,message:'No active access has been assigned to this account.'};

  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const norm=v=>String(v==null?'':v).replace(/\u00a0/g,' ').trim().replace(/\s+/g,' ').toLowerCase();
  const clean=v=>String(v==null?'':v).replace(/\u00a0/g,' ').trim();
  // Build each source sheet's normalized header index once; row processing reuses it.
  const headerIndexCache=new WeakMap();
  const headerIndex_=(h)=>{
    let map=headerIndexCache.get(h);
    if(!map){
      map=new Map();
      h.forEach((name,i)=>{const key=headerKey_(name);if(key&&!map.has(key))map.set(key,i);});
      headerIndexCache.set(h,map);
    }
    return map;
  };
  const headerKey_=v=>norm(v).replace(/[^a-z0-9]/g,'');
  const idx=(h,names)=>{const map=headerIndex_(h);for(const n of names){const i=map.get(headerKey_(n));if(i!==undefined)return i;}return -1;};
  const val=(r,h,names)=>{const i=idx(h,names);return i<0?'':r[i];};
  // Teacher Kobo rubric columns are also resolved once per header set.
  const teacherRubricCache=new WeakMap();
  const teacherRubricCol_=(h,stage,themeNo)=>{
    let map=teacherRubricCache.get(h);
    if(!map){map=new Map();teacherRubricCache.set(h,map);}
    const key=stage+'|'+themeNo;
    if(!map.has(key)){
      const column=h.findIndex(name=>{
        const n=norm(name);
        return n.includes(stage.toLowerCase()+'-assessment rubrics for theme '+themeNo) ||
          n.includes(stage.toLowerCase()+' assessment rubrics for theme '+themeNo);
      });
      map.set(key,column);
    }
    return map.get(key);
  };
  const yearOf=v=>{if(v instanceof Date&&!isNaN(v))return String(v.getFullYear());const m=clean(v).match(/(?:19|20)\d{2}/);return m?m[0]:'';};
  const dateOf=v=>{if(v instanceof Date&&!isNaN(v))return v;const d=new Date(v);return isNaN(d)?null:d;};
  const geoKey=v=>norm(v).replace(/[_-]+/g,' ').replace(/\s+\d+$/,'').replace(/\s+/g,' ').trim();
  const master=ss.getSheetByName('RECs_list_Phase_Wise');
  const masterRows=master&&master.getLastRow()>1?master.getDataRange().getValues():[];
  const mh=masterRows.length?masterRows[0].map(clean):[];
  const directory=[];
  masterRows.slice(1).forEach(r=>{
    const Region=clean(val(r,mh,['Region'])).replace(/_\d+$/,'');
    const LocalBoard=clean(val(r,mh,['LocalBoard','Local Board']));
    const REC=clean(val(r,mh,['REC']));
    const StartingYear=Number(val(r,mh,['StartingYear','Starting Year']))||'';
    const Status=clean(val(r,mh,['Status']));
    if(Region&&LocalBoard&&REC)directory.push({Region,LocalBoard,REC,StartingYear,Status});
  });
  const active=directory.filter(x=>!x.Status||['active','yes','true','1'].includes(norm(x.Status)));
  const recCode_=v=>{const m=clean(v).match(/^\s*(\d{3,})\s*\|/);return m?m[1]:'';};
  const masterMap=new Map(active.map(x=>[[geoKey(x.Region),geoKey(x.LocalBoard),geoKey(x.REC)].join('|'),x]));
  // Kobo and app exports sometimes vary in board/REC display punctuation.
  // Use the stable numeric REC code as a guarded fallback when the full key differs.
  const masterByRecCode=new Map();
  const masterByRecName=new Map();
  active.forEach(x=>{
    const code=recCode_(x.REC);if(code&&!masterByRecCode.has(code))masterByRecCode.set(code,x);
    const name=geoKey(clean(x.REC).replace(/^\s*\d+\s*\|\s*/,''));
    const keys=[geoKey(x.Region)+'|'+geoKey(x.LocalBoard)+'|'+name,geoKey(x.Region)+'|'+name];
    keys.forEach(key=>{if(name&&!masterByRecName.has(key))masterByRecName.set(key,x);});
  });
  const allowed=(region,board,rec)=>{
    // Admin dashboard reads the source sheets as the system of record.
    // Do not discard valid source submissions just because a REC is missing
    // or inactive in the reference directory.
    if(isAdmin)return true;
    return access.some(a=>{
      const ar=geoKey(a.Region||a.region),ab=geoKey(a.LocalBoard||a.localBoard),ac=geoKey(a.REC||a.rec);
      return (!ar||ar===geoKey(region))&&(!ab||ab===geoKey(board))&&(!ac||ac===geoKey(rec));
    });
  };
  const isStudentAppSource = kind => kind==='student-app' || kind==='student-app-c2';
  const sources=[
    {name:'Students Pre Assessment',kind:'student-kobo',stage:'pre'},
    {name:'Students Post Assessment',kind:'student-kobo',stage:'auto'},
    {name:'Teachers Assessment',kind:'teacher-kobo'},
    {name:'APP_Student_Surveys',kind:'student-app'},
    {name:'APP_Student_Surveys_Cycle2',kind:'student-app-c2'},
    {name:'APP_Teacher_Surveys',kind:'teacher-app'},
    {name:'APP_Teacher_Surveys_Cycle2',kind:'teacher-c2'}
  ];
  const loaded=[];
  sources.forEach(s=>{
    const sh=ss.getSheetByName(s.name);if(!sh||sh.getLastRow()<2)return;
    const v=sh.getDataRange().getValues();loaded.push({source:s,headers:v[0].map(clean),rows:v.slice(1)});
  });
  // Student assessment stages follow the agreed source-sheet design.
  // Kobo Pre and Post sheets each represent one fixed stage. The app survey
  // carries its own explicit Assessment selection (Pre or Post 2).
  // Temporary assessment helper columns are no longer written to source sheets.
  const headers=['RecordID','CycleID','Year','CohortYear','ParticipantType','Assessment','Region','LocalBoard','REC','ParticipantCount','Phase','ThemeID','DimensionID','IndicatorID','Score','MaxScore','SourceSheet','SourceRow','SourceRecordID','ChildName','TeacherName'];
  const records=[];
  loaded.forEach(x=>{
    const s=x.source,h=x.headers;
    x.rows.forEach((r,i)=>{
      if(!r.some(v=>v!==''&&v!==null))return;
      const region=clean(val(r,h,['1. Select your region','Select your region','Region']));
      const board=clean(val(r,h,['LocalBoard','Local Board (Standardized)','Local Board','Name of Local Board']));
      const rec=clean(val(r,h,['REC','REC (Standardized)','Name of RECs','Name of REC']));
      if(!region||!board||!rec||!allowed(region,board,rec))return;
      const submitted=val(r,h,['_submission_time','SubmissionTime','Submission Timestamp','Timestamp','SubmittedAt','SubmissionDate','AssessmentDate','CreatedAt','end','End','start','Start']);
      const date=dateOf(submitted);const submissionYear=yearOf(submitted)||yearOf(val(r,h,['end','End']))||yearOf(val(r,h,['Year']));
      const recName=geoKey(rec.replace(/^\s*\d+\s*\|\s*/,''));
      const masterRec=masterMap.get([geoKey(region),geoKey(board),geoKey(rec)].join('|')) ||
        masterByRecCode.get(recCode_(rec)) ||
        masterByRecName.get([geoKey(region),geoKey(board),recName].join('|')) ||
        masterByRecName.get([geoKey(region),recName].join('|'));
      const storedAssessment=clean(val(r,h,['Assessment','AssessmentStage','Select when this assessment conducted']));
      // Accept the app's Post 2 label even when the exported cell includes an
      // added word such as “Assessment” or non-standard spacing/punctuation.
      const storedStageKey=storedAssessment.toLowerCase().replace(/[^a-z0-9]/g,'');
      const isStoredPost2=storedStageKey==='post2'||storedStageKey==='post2assessment';
      let cohort=masterRec?masterRec.StartingYear:'';
      // An explicitly selected Post 2 is always part of the 2025 follow-up
      // cohort. Do not let a stale or incorrectly assigned REC StartingYear
      // move these records into 2026, where the dashboard excludes Cycle 2.
      if(isStudentAppSource(s.kind) && isStoredPost2){
        cohort=2025;
      } else if(!cohort && (isStudentAppSource(s.kind)||s.kind==='teacher-app'||s.kind==='teacher-c2')){
        // Explicit app stage is a fallback when REC directory matching fails.
        // Post is the 2025 follow-up; Pre is the 2026 baseline.
        if(/^post$/i.test(storedAssessment))cohort=2025;
        else if(/^pre(?:\s*assessment)?$/i.test(storedAssessment))cohort=2026;
      }
      // Year is the actual assessment/submission year. CohortYear separately stores the REC's programme intake year.
      const year=submissionYear;
      const id=clean(val(r,h,['_uuid','_id','SubmissionID','meta/rootUuid']))||s.name+'-'+(i+2);
      const child=clean(val(r,h,['Name of a child:','Name of a child','ChildName']));
      const teacher=clean(val(r,h,['Name of participant','TeacherName','Teacher Name','Name of Teacher','Name of the Teacher','Your Name','Teacher']));
      // Kobo student sheets use long descriptive rubric headers. Their 29
      // indicator columns follow "Specify the phase" in the programme's defined
      // order. Map each source column to its real UA/A indicator ID; do not use
      // APP_Indicators, synthetic I-numbers, or the old incorrect 10/6/5/8 split.
      const koboRubricCols = (s.kind === 'student-kobo')
        ? (() => {
            const phaseIndex = h.findIndex(name => norm(name) === 'specify the phase');
            if (phaseIndex < 0) throw new Error(s.name + ': cannot find "Specify the phase".');
            const indicatorCodesByTheme = [
              ['UA1','A1','UA2','A2','A3','UA3','UA4','A4','A5','A6'],
              ['UA1','UA2','A1','A2','UA3','UA4','A3'],
              ['UA1','A1','UA2','A2'],
              ['UA1','UA2','A1','A2','A3','A4','A5','A6']
            ];
            const cols = [];
            let offset = 0;
            indicatorCodesByTheme.forEach((indicatorCodes, themeIndex) => {
              indicatorCodes.forEach(indicatorCode => {
                const j = phaseIndex + 1 + offset;
                if (j >= h.length || !clean(h[j])) {
                  throw new Error(s.name + ': missing student indicator column ' + (offset + 1) + ' after "Specify the phase".');
                }
                const themeNo = themeIndex + 1;
                const dimension = indicatorCode.match(/^(UA|A)/)[1];
                cols.push({
                  name:h[j],
                  j,
                  themeNo,
                  dimension,
                  indicatorId:'Theme'+themeNo+':'+indicatorCode
                });
                offset++;
              });
            });
            if (offset !== 29) throw new Error(s.name + ': expected 29 student indicators; mapped ' + offset + '.');
            return cols;
          })()
        : [];
      // APP_Student_Surveys retains its own explicit ThemeN:UA/A indicator
      // headers; this mapping is separate from the original Kobo sheets.
      const appNumericCols = isStudentAppSource(s.kind)
        ? h.map((name,j)=>{
            const normalized=String(name||'').replace(/[^a-z0-9]/gi,'').toLowerCase();
            const match=normalized.match(/^theme([1-4])(ua|a)(\d+)$/);
            return match?{name,j,themeNo:Number(match[1]),dimension:match[2].toUpperCase(),indicatorNo:Number(match[3])}:null;
          }).filter(Boolean)
        : [];
      const studentRatingScore_ = value => {
        const label=norm(value);
        if(label==='very well')return 3;
        if(label==='to some extent')return 2;
        if(label==='face difficulty')return 1;
        if(value===''||value===null||value===undefined)return null;
        const numeric=Number(value);
        return Number.isFinite(numeric)&&numeric>=0&&numeric<=3?numeric:null;
      };
      if(s.kind==='student-kobo'||isStudentAppSource(s.kind)){
        // Original student pre-assessment is the fixed four-theme baseline.
        // Keep every indicator in its denominator, including unanswered indicators.
        const isStudentPre = s.name === 'Students Pre Assessment';
        const themeNames = isStudentPre
          ? ['Theme 1','Theme 2','Theme 3','Theme 4']
          : isStudentAppSource(s.kind)
            ? [...new Set(appNumericCols.filter(c=>r[c.j]!==''&&r[c.j]!==null&&r[c.j]!==undefined)
                .map(c=>'Theme '+c.themeNo))]
            : [...new Set(koboRubricCols.filter(c=>r[c.j]!==''&&r[c.j]!==null&&r[c.j]!==undefined).map(c=>'Theme '+c.themeNo))];
        themeNames.filter(Boolean).forEach(theme=>{
          // Assessment stages are determined from the source sheet and its explicit
          // survey selection; no deleted helper-column event sequence is used.
          // The app student survey explicitly records its intended stage:
          // 2025 cohort submissions are Post 2 (or later), while 2026 cohort
          // submissions can be Pre. Never overwrite that value with a
          // date-sequence inference. Kobo post rows continue to be sequenced
          // independently for each REC + theme.
          const appStageRaw = isStudentAppSource(s.kind)
            ? clean(val(r,h,['Assessment','AssessmentStage','Select when this assessment conducted']))
            : '';
          const selectedThemeNumber = Number((theme.match(/[1-4]/) || [])[0]);
          // Honour an explicit Post 2 selection. Otherwise retain the agreed
          // cohort rules: 2025 Themes 1-2 Post 2, Themes 3-4 Post; 2026 all Pre.
          const appStageKey = appStageRaw.toLowerCase().replace(/[^a-z0-9]/g,'');
          let assessment = s.name === 'Students Pre Assessment'
            ? 'Pre'
            : isStudentAppSource(s.kind)
              ? Number(cohort) === 2026
                ? 'Pre'
                : Number(cohort) === 2025
                  // 2025 Theme 1–2 follow-up submissions are Post 2;
                  // Theme 3–4 submissions are always Post, even if an old
                  // app row is labelled Pre or Post 2.
                  ? (selectedThemeNumber >= 3 ? 'Post' : 'Post 2')
                  : (['post2','post2assessment'].includes(appStageKey)
                      ? 'Post 2'
                      : /^pre(?:\s*assessment)?$/i.test(appStageRaw) ? 'Pre'
                      : /^post$/i.test(appStageRaw) ? 'Post' : '')
              : 'Post';
          if (!assessment) return;
          const isExplicitAppPost2 = isStudentAppSource(s.kind) && assessment === 'Post 2';
          const cycle = isStudentAppSource(s.kind) && isExplicitAppPost2 ? 'C2' : 'C1';
          const columnsForTheme = s.kind === 'student-kobo'
            ? koboRubricCols.filter(c=>c.themeNo===selectedThemeNumber)
            : appNumericCols.filter(c=>c.themeNo===selectedThemeNumber);
          columnsForTheme.forEach((c,columnIndex)=>{
            const raw=r[c.j];
            const isBlank=raw===''||raw===null||raw===undefined;
            // Keep the established fixed Pre denominator (unanswered baseline
            // indicators score zero); Post and app surveys count answered items.
            if(isBlank&&!isStudentPre)return;
            const score=s.kind==='student-kobo'
              ? (isBlank?0:studentRatingScore_(raw))
              : (isBlank?0:studentRatingScore_(raw));
            if(score===null||!Number.isFinite(score))return;
            if(s.kind==='student-kobo'){
              const themeNo=c.themeNo;
              const indicatorNo=koboRubricCols.filter(x=>x.themeNo===themeNo&&x.j<=c.j).length;
              const indicatorId=c.indicatorId||('Theme'+themeNo+':I'+indicatorNo);
              records.push([id+'-'+themeNo+'-'+indicatorId,cycle,year,cohort,'Student',assessment,region,board,rec,1,'','T'+themeNo,c.dimension,indicatorId,score,3,s.name,i+2,id,child,'']);
            }else{
              records.push([id+'-'+c.themeNo+'-'+c.dimension+'-'+c.indicatorNo,cycle,year,cohort,'Student',assessment,region,board,rec,1,'','T'+c.themeNo,c.dimension,'Theme'+c.themeNo+':'+c.dimension+c.indicatorNo,score,3,s.name,i+2,id,child,'']);
            }
          });
        });
      } else if(s.kind==='teacher-kobo'){
        // Teacher content Kobo form stores one rubric response per theme and
        // assessment stage in descriptive columns, not normalized indicator columns.
        // Expand every received theme/stage response into its own dashboard record.
        for(let themeNo=1;themeNo<=4;themeNo++){
          for(const stage of ['Pre','Post']){
            const col=teacherRubricCol_(h,stage,themeNo);
            if(col<0)continue;
            const raw=r[col];
            if(raw===''||raw===null||raw===undefined)continue;
            const textValue=clean(raw);
            const rubricMatch=textValue.match(/\(([1-4])\)/);
            const score=rubricMatch?Number(rubricMatch[1]):Number(textValue);
            if(!Number.isFinite(score)||score<1||score>4)continue;
            const themeId='T'+themeNo;
            records.push([id+'-'+themeId+'-'+stage,'C1',year,cohort,'Teacher',stage,region,board,rec,1,'',themeId,'Overall',themeId+':'+stage,score,4,s.name,i+2,id,'',teacher]);
          }
        }
      } else if(s.kind==='teacher-app'){
        const themeLabel=directThemeId_(clean(val(r,h,['ThemeName']))||'Authority and Leadership');
        const themeMatch=String(themeLabel).match(/([1-4])/);
        const theme=themeMatch?'T'+themeMatch[1]:themeLabel;
        ['PreRating','PostRating'].forEach(k=>{const raw=val(r,h,[k]);if(raw===''||raw===null)return;const score=Number(raw);if(!Number.isFinite(score))return;records.push([id+'-'+k,'C1',year,cohort,'Teacher',k==='PreRating'?'Pre':'Post',region,board,rec,1,'',theme,'Overall',theme+':'+k,score,4,s.name,i+2,id,'',teacher]);});
      } else if(s.kind==='teacher-c2'){
        const assessment=clean(val(r,h,['Assessment']))||'Pre';
        ['Instructional','Questioning','Feedback'].forEach(dim=>{for(let n=1;n<=4;n++){const key=dim+'_Indicator'+n,raw=val(r,h,[key]);if(raw===''||raw===null)return;const score=Number(raw);if(!Number.isFinite(score))return;records.push([id+'-'+key,'C2',year||clean(val(r,h,['Year'])),cohort,'Teacher',assessment,region,board,rec,1,'',({Instructional:'S1',Questioning:'S2',Feedback:'S3'})[dim]||'S1',dim,dim+n,score,4,s.name,i+2,id,'',teacher]);}});
      }
    });
  });
  // Classify student Post rounds by REC + theme + the actual submission timestamp.
  // Kobo's _submission_time is preferred over interview start/end timestamps.
  // The earliest submission month for each REC/theme is Post; a later month
  // is Post 2, regardless of child count or how many days the round spans.
  const studentPostMonthsByGroup = new Map();
  const submissionMonthBySourceRow = new Map();
  loaded.forEach(item => {
    const h = item.headers;
    // Try every supported submission-date field per row. Some Kobo exports
    // contain a blank start value but a valid end value; choosing one column
    // for the whole sheet silently left those submissions unclassified.
    const dateIndexes = ['_submission_time','submissiontime','submission timestamp','timestamp','submittedat','submissiondate','assessmentdate','createdat','end','start']
      .map(name => h.findIndex(header => norm(header) === name))
      .filter(index => index >= 0);
    if (!dateIndexes.length) return;
    item.rows.forEach((row, index) => {
      let parsed = null;
      for (const dateIndex of dateIndexes) {
        const rawDate = row[dateIndex];
        if (!rawDate) continue;
        const candidate = rawDate instanceof Date ? rawDate : new Date(rawDate);
        if (!isNaN(candidate.getTime())) { parsed = candidate; break; }
      }
      if (!parsed) return;
      const month = Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM');
      submissionMonthBySourceRow.set(item.source.name + '|' + (index + 2), month);
    });
  });
  const studentPostGroupKey = record =>
    [geoKey(record[6]), geoKey(record[7]), geoKey(record[8]), norm(record[11])].join('|');
  records.forEach(record => {
    if (norm(record[4]).toLowerCase() !== 'student' ||
        !/^post(?:\s*2)?$/i.test(norm(record[5]))) return;
    const month = submissionMonthBySourceRow.get(norm(record[16]) + '|' + norm(record[17]));
    if (!month) return;
    const key = studentPostGroupKey(record);
    if (!studentPostMonthsByGroup.has(key)) studentPostMonthsByGroup.set(key, new Set());
    studentPostMonthsByGroup.get(key).add(month);
  });
  const firstPostMonthByGroup = new Map();
  studentPostMonthsByGroup.forEach((months, key) => {
    firstPostMonthByGroup.set(key, [...months].sort()[0]);
  });
  records.forEach(record => {
    if (norm(record[4]).toLowerCase() !== 'student' ||
        !/^post(?:\s*2)?$/i.test(norm(record[5]))) return;
    // APP_Student_Surveys has an explicit Assessment dropdown. Preserve an
    // explicitly selected Post 2 stage: date sequencing is a fallback for
    // Kobo Post submissions and must never downgrade a confirmed app stage.
    if (String(record[16] || '').indexOf('APP_Student_Surveys') === 0) {
      // Both app student survey sheets carry explicit stage/theme selections.
      // Preserve those classifications; timestamp sequencing is only a
      // fallback for the original Kobo Post sheet, not either app source.
      record[1] = record[5] === 'Post 2' ? 'C2' : 'C1';
      return;
    }
    const month = submissionMonthBySourceRow.get(norm(record[16]) + '|' + norm(record[17]));
    if (!month) return;
    const firstMonth = firstPostMonthByGroup.get(studentPostGroupKey(record));
    if (!firstMonth) return;
    record[5] = month > firstMonth ? 'Post 2' : 'Post';
    record[1] = record[5] === 'Post 2' ? 'C2' : 'C1';
    // Timestamp classification is authoritative for the follow-up round.
    // Do not let a missing or incorrect REC StartingYear hide Post 2.
    if (record[5] === 'Post 2') record[3] = 2025;
  });

  // Per-source diagnostics make it possible to verify that each app survey
  // sheet is read and expanded into dashboard rows without exposing names.
  const recordsBySource=Object.create(null);
  records.forEach(record=>{
    const sourceName=String(record[16]||'');
    if(!recordsBySource[sourceName])recordsBySource[sourceName]=[];
    recordsBySource[sourceName].push(record);
  });
  const sourceDiagnostics={};
  sources.forEach(source=>{
    const loadedSource=loaded.find(item=>item.source.name===source.name);
    const sourceRecords=recordsBySource[source.name]||[];
    sourceDiagnostics[source.name]={
      sourceSheetFound:!!ss.getSheetByName(source.name),
      sourceRows:loadedSource?loadedSource.rows.filter(row=>row.some(value=>value!==''&&value!==null&&value!==undefined)).length:0,
      headers:loadedSource?loadedSource.headers:[],
      emittedIndicatorRecords:sourceRecords.length,
      assessments:[...new Set(sourceRecords.map(record=>String(record[5]||'')))],
      submissionYears:[...new Set(sourceRecords.map(record=>String(record[2]||'')))],
      cohortYears:[...new Set(sourceRecords.map(record=>String(record[3]||'')))],
      stageCohortBreakdown:sourceRecords.reduce((out,record)=>{const key=String(record[3]||'Unclassified')+' / '+String(record[5]||'No stage');out[key]=(out[key]||0)+1;return out;},{}),
      themes:[...new Set(sourceRecords.map(record=>String(record[11]||'')))],
      studentRubricColumnsByTheme:loadedSource&&['Students Pre Assessment','Students Post Assessment'].includes(source.name)
        ? (() => {
            const phaseIndex = loadedSource.headers.findIndex(header => norm(header) === 'specify the phase');
            const sizes = [10, 6, 5, 8];
            let offset = 0;
            const counts = {};
            sizes.forEach((size,index) => {
              counts['Theme '+(index+1)] = phaseIndex < 0 ? 0 :
                loadedSource.headers.slice(phaseIndex+1+offset,phaseIndex+1+offset+size).filter(header=>!!clean(header)).length;
              offset += size;
            });
            return counts;
          })()
        : {}

    };
  });
  const studentSurveyDiagnostics=sourceDiagnostics['APP_Student_Surveys'];
  return {success:true,user,access:isAdmin?'ALL':access,headers,records,targetRecs:directory,refs:directory.map(x=>({Region:x.Region,LocalBoard:x.LocalBoard,REC:x.REC})),indicators:[],studentSurveyDiagnostics,sourceDiagnostics};
}

/**
 * Temporary diagnostic for the missing 2025 Post 2 records at REC 7602.
 * Run from the Apps Script editor and inspect the execution log.
 * Reports counts and field values only; no child names or personal data.
 */
function diagnoseStudentPost2_7602() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('APP_Student_Surveys');
  if (!sheet) throw new Error('APP_Student_Surveys sheet was not found.');
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) throw new Error('APP_Student_Surveys has no data rows.');
  const headers = values[0].map(v => String(v == null ? '' : v).trim());
  const headerKey = v => String(v == null ? '' : v).replace(/\u00a0/g, ' ').trim().replace(/\s+/g, ' ').toLowerCase();
  const index = names => {
    for (const name of names) {
      const i = headers.findIndex(h => headerKey(h) === headerKey(name));
      if (i >= 0) return i;
    }
    return -1;
  };
  const get = (row, names) => {
    const i = index(names);
    return i < 0 ? '' : row[i];
  };
  const recIndex = index(['REC']);
  const assessmentIndex = index(['Assessment','AssessmentStage','Select when this assessment conducted']);
  const themeIndex = index(['ThemeName']);
  const indicatorColumns = headers.map((name, i) => ({name, i}))
    .filter(x => /^Theme\s*[1-4]\s*:\s*(UA|A)\s*\d+$/i.test(x.name));
  const matchingRows = values.slice(1).map((row, i) => ({row, sheetRow:i+2}))
    .filter(x => /^7602\s*\|/i.test(String(recIndex < 0 ? '' : x.row[recIndex] || '').trim()));
  const rawStageCounts = {};
  const rawThemeCounts = {};
  let rowsWithPost2 = 0;
  let post2NonblankRatings = 0;
  let post2NumericRatings = 0;
  matchingRows.forEach(({row}) => {
    const stage = String(get(row,['Assessment','AssessmentStage','Select when this assessment conducted']) || '').trim();
    const theme = String(get(row,['ThemeName']) || '').trim();
    rawStageCounts[stage || '(blank)'] = (rawStageCounts[stage || '(blank)'] || 0) + 1;
    rawThemeCounts[theme || '(blank)'] = (rawThemeCounts[theme || '(blank)'] || 0) + 1;
    if (/^post\s*2$/i.test(stage)) {
      rowsWithPost2++;
      indicatorColumns.forEach(col => {
        const v = row[col.i];
        if (v !== '' && v !== null && v !== undefined) {
          post2NonblankRatings++;
          if (Number.isFinite(Number(v)) && Number(v) >= 0 && Number(v) <= 3) post2NumericRatings++;
        }
      });
    }
  });
  let emitted = {count:0, stages:{}, cycles:{}, cohorts:{}, themes:{}, sampleRows:[]};
  try {
    const users = ss.getSheetByName(CONFIG.USERS_SHEET);
    if (users) {
      const u = users.getDataRange().getValues();
      const uh = (u[0] || []).map(v => String(v || '').trim().toLowerCase());
      const emailCol = uh.indexOf('email'), roleCol = uh.indexOf('role');
      const adminRow = u.slice(1).find(r => String(roleCol < 0 ? '' : r[roleCol]).trim().toLowerCase() === 'admin');
      const adminEmail = adminRow && emailCol >= 0 ? String(adminRow[emailCol] || '').trim() : '';
      if (adminEmail) {
        const dashboard = getDashboardData(adminEmail);
        if (dashboard && dashboard.success && Array.isArray(dashboard.records)) {
          const dh = dashboard.headers || [];
          const di = name => dh.findIndex(h => String(h || '').replace(/[^a-z0-9]/gi,'').toLowerCase() === String(name).replace(/[^a-z0-9]/gi,'').toLowerCase());
          const recCol = di('REC'), sourceCol = di('SourceSheet'), stageCol = di('Assessment'), cycleCol = di('CycleID'), cohortCol = di('CohortYear'), themeCol = di('ThemeID'), rowCol = di('SourceRow');
          dashboard.records.forEach(record => {
            const rec = String(recCol < 0 ? '' : record[recCol] || '').trim();
            const source = String(sourceCol < 0 ? '' : record[sourceCol] || '').trim();
            if (source !== 'APP_Student_Surveys' || !/^7602\s*\|/i.test(rec)) return;
            emitted.count++;
            const add = (obj, key) => { key = String(key || '(blank)'); obj[key] = (obj[key] || 0) + 1; };
            add(emitted.stages, stageCol < 0 ? '' : record[stageCol]);
            add(emitted.cycles, cycleCol < 0 ? '' : record[cycleCol]);
            add(emitted.cohorts, cohortCol < 0 ? '' : record[cohortCol]);
            add(emitted.themes, themeCol < 0 ? '' : record[themeCol]);
            if (emitted.sampleRows.length < 5) emitted.sampleRows.push({
              sourceRow: rowCol < 0 ? '' : record[rowCol],
              assessment: stageCol < 0 ? '' : record[stageCol],
              cycle: cycleCol < 0 ? '' : record[cycleCol],
              cohortYear: cohortCol < 0 ? '' : record[cohortCol],
              theme: themeCol < 0 ? '' : record[themeCol]
            });
          });
        } else {
          emitted.dashboardError = dashboard && dashboard.message ? dashboard.message : 'Dashboard records were not returned.';
        }
      } else {
        emitted.dashboardError = 'No Admin account was found in APP_Users; raw-sheet checks are still valid.';
      }
    }
  } catch (err) {
    emitted.dashboardError = String(err && err.message ? err.message : err);
  }
  const report = {
    sheetFound: true,
    totalDataRows: values.length - 1,
    RECFieldFound: recIndex >= 0,
    assessmentFieldFound: assessmentIndex >= 0,
    themeFieldFound: themeIndex >= 0,
    matchingREC7602Rows: matchingRows.length,
    rawAssessmentCounts: rawStageCounts,
    rawThemeCounts: rawThemeCounts,
    indicatorHeaderCount: indicatorColumns.length,
    indicatorHeaders: indicatorColumns.map(x => x.name),
    matchingPost2Rows: rowsWithPost2,
    post2NonblankIndicatorRatings: post2NonblankRatings,
    post2NumericIndicatorRatings: post2NumericRatings,
    emittedDashboardRecordsForREC7602: emitted
  };
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * Diagnostic: trace student Post/Post 2 counts from the live source sheets
 * through getDashboardData(). Logs aggregate counts only; no child names.
 * Run diagnoseStudentStagePipeline() from the Apps Script editor.
 */
function diagnoseStudentStagePipeline() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const users = ss.getSheetByName(CONFIG.USERS_SHEET);
  if (!users) throw new Error('APP_Users sheet was not found.');
  const userValues = users.getDataRange().getValues();
  const userHeaders = (userValues[0] || []).map(v => String(v || '').trim().toLowerCase());
  const emailCol = userHeaders.indexOf('email');
  const roleCol = userHeaders.indexOf('role');
  const admin = userValues.slice(1).find(row =>
    String(roleCol < 0 ? '' : row[roleCol] || '').trim().toLowerCase() === 'admin'
  );
  const email = admin && emailCol >= 0 ? String(admin[emailCol] || '').trim() : '';
  if (!email) throw new Error('Could not find an Admin email in APP_Users.');

  const data = getDashboardData(email);
  if (!data || !data.success || !Array.isArray(data.records)) {
    throw new Error(data && data.message ? data.message : 'getDashboardData did not return records.');
  }
  const headers = data.headers || [];
  const col = name => headers.findIndex(h =>
    String(h || '').replace(/[^a-z0-9]/gi, '').toLowerCase() ===
    String(name).replace(/[^a-z0-9]/gi, '').toLowerCase()
  );
  const ix = {
    participant:col('ParticipantType'), stage:col('Assessment'), cohort:col('CohortYear'),
    source:col('SourceSheet'), sourceRow:col('SourceRow'), child:col('ChildName'),
    region:col('Region'), board:col('LocalBoard'), rec:col('REC')
  };
  const get = (row, key) => ix[key] < 0 ? '' : String(row[ix[key]] == null ? '' : row[ix[key]]).trim();
  const groups = {};
  const stageSets = {};
  const allStudentRecs = {Post:new Set(), Post2:new Set()};
  const allStudentSubmissions = {Post:new Set(), Post2:new Set()};
  data.records.forEach(row => {
    if (get(row,'participant').toLowerCase() !== 'student') return;
    const stageRaw = get(row,'stage').toLowerCase().replace(/[^a-z0-9]/g,'');
    const stage = stageRaw === 'post2' || stageRaw === 'post2assessment' ? 'Post2' :
      stageRaw === 'post' ? 'Post' : '';
    if (!stage) return;
    const cohort = get(row,'cohort') || '(blank)';
    const source = get(row,'source') || '(blank)';
    const key = [source,cohort,stage].join(' | ');
    if (!groups[key]) groups[key] = {expandedIndicatorRows:0, sourceRows:new Set(), children:new Set(), recs:new Set()};
    const g = groups[key];
    g.expandedIndicatorRows++;
    const sourceRow = get(row,'sourceRow');
    if (sourceRow) g.sourceRows.add(sourceRow);
    const child = get(row,'child').toLowerCase();
    if (child) g.children.add([get(row,'region'),get(row,'board'),get(row,'rec'),child].join('|').toLowerCase());
    const recKey = [get(row,'region'),get(row,'board'),get(row,'rec')].join('|').toLowerCase();
    if (recKey.replace(/\|/g,'').trim()) g.recs.add(recKey);
    if (cohort === '2025') {
      if (stage === 'Post') { allStudentRecs.Post.add(recKey); allStudentSubmissions.Post.add(source+'|'+sourceRow); }
      else { allStudentRecs.Post2.add(recKey); allStudentSubmissions.Post2.add(source+'|'+sourceRow); }
    }
  });
  const summary = {};
  Object.keys(groups).sort().forEach(key => {
    const g = groups[key];
    summary[key] = {
      expandedIndicatorRows:g.expandedIndicatorRows,
      distinctSourceRows:g.sourceRows.size,
      distinctNamedChildren:g.children.size,
      distinctRECs:g.recs.size
    };
  });
  const report = {
    apiRecordCount:data.records.length,
    sourceDiagnostics:Object.fromEntries(Object.entries(data.sourceDiagnostics || {}).map(([name, item]) => [name, {
      sourceSheetFound:item.sourceSheetFound,
      sourceRows:item.sourceRows,
      emittedIndicatorRecords:item.emittedIndicatorRecords,
      assessments:item.assessments,
      cohortYears:item.cohortYears,
      stageCohortBreakdown:item.stageCohortBreakdown,
      themes:item.themes
    }])),
    studentStageGroups:summary,
    cohort2025Totals:{
      postSourceSubmissions:allStudentSubmissions.Post.size,
      postRECs:allStudentRecs.Post.size,
      post2SourceSubmissions:allStudentSubmissions.Post2.size,
      post2RECs:allStudentRecs.Post2.size
    }
  };
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}

/**
 * One-time cleanup: remove temporary assessment helper columns from source sheets.
 * Safe to run repeatedly; original assessment data columns are preserved.
 */
function removeAssessmentHelperColumnsFromSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const remove = new Set([
    'AssessmentDate', 'RECKey', 'AssessmentStage', 'AssessmentSequence',
    'Theme1AssessmentStage', 'Theme2AssessmentStage', 'Theme3AssessmentStage', 'Theme4AssessmentStage',
    'Theme1Sequence', 'Theme2Sequence', 'Theme3Sequence', 'Theme4Sequence'
  ]);
  const report = [];
  ss.getSheets().forEach(sh => {
    if (sh.getLastColumn() < 1) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    const cols = [];
    headers.forEach((header, i) => { if (remove.has(String(header || '').trim())) cols.push(i + 1); });
    cols.sort((a, b) => b - a).forEach(col => sh.deleteColumn(col));
    if (cols.length) report.push({sheet: sh.getName(), removedColumns: cols.length});
  });
  return {success: true, message: 'Temporary assessment helper columns removed.', sheets: report};
}

function directThemeId_(name){
  const raw=String(name||'').trim();
  const numbered=raw.match(/^theme\s*([1-4])\b/i);
  if(numbered)return 'Theme '+numbered[1];
  const n=raw.toLowerCase().replace(/[^a-z]/g,'');
  const map={
    authorityandleadership:'Theme 1', authorityleadership:'Theme 1',
    intellectualtraditions:'Theme 2', ismailimuslimtraditions:'Theme 2',
    roleinfamilycommunityandsociety:'Theme 3', roleinfamilycommunity:'Theme 3',
    twoaspectsoflife:'Theme 4'
  };
  return map[n] || raw;
}


/* Runtime compatibility for legacy survey handlers: mappings are generated
   from the fixed source headers; normalized records are no longer written. */
function indicatorReferenceRows_(){
  const themes=[
    {id:'Theme 1',name:'Authority and Leadership',ua:4,a:6},
    {id:'Theme 2',name:'Ismaili Muslim Traditions',ua:4,a:3},
    {id:'Theme 3',name:'Role in family, community and society',ua:2,a:2},
    {id:'Theme 4',name:'Two aspects of life',ua:2,a:6}
  ];
  const out=[];
  themes.forEach(t=>{
    ['Pre','Post','Post 2'].forEach(stage=>{
      for(let n=1;n<=t.ua;n++)out.push({CycleID:'C1',ParticipantType:'Student',Assessment:stage,ThemeID:t.id,ThemeName:t.name,DimensionID:'UA',IndicatorID:t.id.replace(' ','')+':UA'+n,MaxScore:3,AppSourceSheet:'APP_Student_Surveys'});
      for(let n=1;n<=t.a;n++)out.push({CycleID:'C1',ParticipantType:'Student',Assessment:stage,ThemeID:t.id,ThemeName:t.name,DimensionID:'A',IndicatorID:t.id.replace(' ','')+':A'+n,MaxScore:3,AppSourceSheet:'APP_Student_Surveys'});
    });
    ['Pre','Post'].forEach(stage=>out.push({CycleID:'C1',ParticipantType:'Teacher',Assessment:stage,ThemeID:t.id,ThemeName:t.name,DimensionID:'Overall',IndicatorID:stage+'Rating',MaxScore:5,AppSourceSheet:'APP_Teacher_Surveys'}));
  });
  return out;
}
function appendNormalizedRecords_(){return 0;}
