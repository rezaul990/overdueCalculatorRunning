// Firebase Configuration
// Remove console.log for production

const firebaseConfig = {
  apiKey: "AIzaSyDo-EoKpXaJg0Ik1ASvvIkxfsfNIzgsZps",
  authDomain: "overdue-c6f74.firebaseapp.com",
  projectId: "overdue-c6f74",
  storageBucket: "overdue-c6f74.firebasestorage.app",
  messagingSenderId: "182209709064",
  appId: "1:182209709064:web:df001c5822108e8fdb7dbd"
};

// Note: If hosting on a custom domain, you may need to add your domain to Firebase authorized domains
// in the Firebase Console under Authentication > Sign-in method > Authorized domains

// Initialize Firebase
firebase.initializeApp(firebaseConfig);
const db = firebase.firestore();

// App Data
let summaryData = [];
let accountsData = [];
let personSummaryData = [];
let currentUser = null;

setTimeout(() => {
  // DOM Elements (initialized inside DOMContentLoaded)
  let masterInput;
  let dailyInput;
  let compareBtn;
  let downloadBtn;
  // downloadAccountsBtn removed as it doesn't exist in HTML
  let screenshotBtn;
  let clearBtn;
  let resultDiv;
  let loadingDiv;
  let notificationBox;

  // Auth Elements (initialized inside DOMContentLoaded)
  let loginContainer;
  let googleSignInBtn;
  let userProfile;
  let userAvatar;
  let userName;
  let logoutBtn;
  let userCreditsEl;
  let upgradeBtn;

  // Credits state
  let userPlan = "free";
  let userCreditsCount = 0;

  // ---- Helper: Notifications
  function showNotification(msg,type){
    notificationBox.innerText=msg;
    notificationBox.className="notification "+type;
    notificationBox.style.display="block";
  }
  function hideNotification(){
  notificationBox.style.display="none";
}

// ---- Helper: force number
function forceToNumber(val) {
  if (!val) return 0;
  return Number(val.toString().replace(/,/g,"").trim()) || 0;
}

// ---- Detect header row + Normalize
function readExcel(file, fileType = "default") {
  return new Promise((resolve) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];

      let range = XLSX.utils.decode_range(sheet["!ref"]);
      let headerRowIndex = null;
      for (let R = range.s.r; R <= range.e.r; ++R) {
        let cellAddr = XLSX.utils.encode_cell({ r: R, c: 4 });
        let cell = sheet[cellAddr];
        if (cell && cell.v && cell.v.toString().trim() !== "") {
          headerRowIndex = R;
          break;
        }
      }

      if (headerRowIndex === null) {
        showNotification("⚠ Header row not found in Column E!", "error");
        resolve([]);
        return;
      }

      const jsonData = XLSX.utils.sheet_to_json(sheet, { defval:"", raw:true, range: headerRowIndex });

      // Process all files with Person ID detection
      jsonData.forEach(row => {
        row.__id = null;
        row.__overdue = 0;
        row.__branch = null;
        row.__account = null;
        row.__customer = null;
        row.__personId = null;

        for (let key in row) {
          let normKey = key.trim().toLowerCase().replace(/_/g," ");
          if (normKey === "sale mst id") row.__id = forceToNumber(row[key]);
          if (normKey.includes("overdue") || normKey.includes("over due")) row.__overdue = forceToNumber(row[key]);
          if (normKey === "plaza") row.__branch = row[key] ? row[key].toString().trim().toUpperCase() : null;
          if (["account no","account number","account"].includes(normKey)) row.__account = row[key] ? row[key].toString().trim() : "";
          if (normKey.includes("customer")) row.__customer = row[key] ? row[key].toString().trim() : "";
          // Detect Person ID in any file
          if (normKey.includes("person") && normKey.includes("id")) row.__personId = row[key] ? row[key].toString().trim() : null;
        }
      });

      resolve(jsonData);
    };
    reader.readAsArrayBuffer(file);
  });
}

// ---- Compare Files
async function processFiles() {
  // Check if user is logged in
  if (!currentUser) {
    showNotification("⚠ Please sign in to use this feature!", "error");
    return;
  }
  // Check credits for free plan
  try {
    const userRef = db.collection("users").doc(firebase.auth().currentUser.uid);
    const snap = await userRef.get();
    const data = snap.exists ? (snap.data()||{}) : {};
    const plan = data.plan || "free";
    const credits = Number(data.credits || 0);
    userPlan = plan; userCreditsCount = credits; updateCreditsUI();
    if (plan === "free" && credits <= 0) {
      showNotification("⚠ You have 0 credits left. Please upgrade to Pro to continue.", "error");
      return;
    }
  } catch (e) {
    console.error("credit check failed", e);
  }
  
  if (!masterInput.files[0] || !dailyInput.files[0]) {
    showNotification("⚠ Please select/upload both files!", "error");
    return;
  }

  loadingDiv.style.display="block"; resultDiv.innerHTML=""; hideNotification();

  const masterData=await readExcel(masterInput.files[0]);
  const dailyData=await readExcel(dailyInput.files[0]);

  let dailyMap={};
  dailyData.forEach(r=>{
    if(r.__id) dailyMap[r.__id] = { overdue: r.__overdue, account: r.__account, customer: r.__customer, personId: r.__personId };
  });

  let summary={}; accountsData=[];

  masterData.forEach(r=>{
    if(!r.__id || !r.__branch || r.__branch==="PLAZA") return;

    let m = r.__overdue || 0;
    let dailyEntry = dailyMap[r.__id];
    let d = dailyEntry ? dailyEntry.overdue : 0;
    let diff = d - m;

    if(!summary[r.__branch]) summary[r.__branch]={ "Branch Name":r.__branch, masterTotal:0,dailyTotal:0,change:0 };
    summary[r.__branch].masterTotal += m;
    summary[r.__branch].dailyTotal  += d;
    summary[r.__branch].change      += diff;

    accountsData.push({
      "Sale Mst ID": r.__id,
      "Branch Name": r.__branch,
      "Account Number": r.__account || (dailyEntry ? dailyEntry.account : ""),
      "Customer Name": r.__customer || (dailyEntry ? dailyEntry.customer : ""),
      "Assign Person ID": dailyEntry ? (dailyEntry.personId || "Unassigned") : "Unassigned",
      "Overdue (Master)": m,
      "Overdue (Daily)": d,
      "Change (+/-)": diff
    });
  });

  summaryData=Object.values(summary).sort((a,b)=>a["Branch Name"].localeCompare(b["Branch Name"]));
  summaryData.push(summaryData.reduce((acc,r)=>{
    acc.masterTotal+=r.masterTotal;
    acc.dailyTotal +=r.dailyTotal;
    acc.change     +=r.change;
    return acc;
  }, { "Branch Name":"TOTAL", masterTotal:0,dailyTotal:0,change:0 }));

  // Process Person ID data for all matching Sale Mst ID rows
  personSummaryData = [];
  let personSummary = {};
  let unassignedPerson = {
    "Person ID": "Unassigned",
    "Account Count": 0,
    "Master Overdue": 0,
    "Daily Overdue": 0,
    "Change (+/-)": 0
  };
  
  // Create a map of Master data for quick lookup
  let masterMap = {};
  masterData.forEach(masterRow => {
    if (masterRow.__id) {
      masterMap[masterRow.__id] = masterRow.__overdue || 0;
    }
  });
  
  // Process all Daily file rows that have matching Sale Mst ID in Master file
  dailyData.forEach(r => {
    if (!r.__id) return;
    
    // Check if this Sale Mst ID exists in Master file
    if (!masterMap.hasOwnProperty(r.__id)) return;
    
    let personId = r.__personId;
    
    // If no Person ID or "Assign Person ID", treat as unassigned
    if (!personId || personId.toString().toLowerCase().includes("assign person id")) {
      personId = "Unassigned";
    }
    
    if (!personSummary[personId]) {
      personSummary[personId] = {
        "Person ID": personId,
        "Account Count": 0,
        "Master Overdue": 0,
        "Daily Overdue": 0,
        "Change (+/-)": 0
      };
    }
    
    personSummary[personId]["Account Count"]++;
    personSummary[personId]["Master Overdue"] += masterMap[r.__id];
    personSummary[personId]["Daily Overdue"] += r.__overdue || 0;
  });
  
  // Calculate change for each Person ID
  Object.values(personSummary).forEach(person => {
    person["Change (+/-)"] = person["Daily Overdue"] - person["Master Overdue"];
  });
  
  personSummaryData = Object.values(personSummary).sort((a,b) => {
    // Put "Unassigned" at the end
    if (a["Person ID"] === "Unassigned") return 1;
    if (b["Person ID"] === "Unassigned") return -1;
    return a["Person ID"].localeCompare(b["Person ID"]);
  });
  
  // Add total row if we have Person ID data
  if (personSummaryData.length > 0) {
    personSummaryData.push(personSummaryData.reduce((acc, r) => {
      acc["Account Count"] += r["Account Count"];
      acc["Master Overdue"] += r["Master Overdue"];
      acc["Daily Overdue"] += r["Daily Overdue"];
      acc["Change (+/-)"] += r["Change (+/-)"];
      return acc;
    }, { "Person ID": "TOTAL", "Account Count": 0, "Master Overdue": 0, "Daily Overdue": 0, "Change (+/-)": 0 }));
  }

  renderTable(summaryData); 
  loadingDiv.style.display="none";
  showNotification("✅ Comparison complete!", "success");
  // Decrement credit after successful compare for free users
  if (userPlan === "free") {
    decrementOneCredit();
  }
}

// ---- Render summary table
function renderTable(data){
  let html = `<h2 style="color: var(--primary); margin-top: 30px; margin-bottom: 15px; font-size: 20px;">
    <i class="material-icons" style="vertical-align: middle; margin-right: 8px;">business</i>
    Branch-wise Overdue Summary
  </h2>
  <table id="summaryTable">
    <thead><tr>
      <th>Branch Name ⬍</th>
      <th>Overdue (Master)</th>
      <th>Overdue (Daily)</th>
      <th>Change (+/-)</th>
    </tr></thead><tbody>`;
  
  data.forEach(r=>{
    let cls="neutral";
    if(r["Branch Name"]!=="TOTAL") cls=r.change>0?"increase":r.change<0?"decrease":"neutral";
    html+=`<tr style="${r["Branch Name"]==="TOTAL"?"font-weight:bold;background:#f2f2f2":""}">
    <td>${r["Branch Name"]}</td>
    <td>${r.masterTotal.toLocaleString("en-IN")}</td>
    <td>${r.dailyTotal.toLocaleString("en-IN")}</td>
    <td class="${cls}">${r.change.toLocaleString("en-IN")}</td></tr>`;
  });
  html+="</tbody></table>"; 
  
  // Add Person ID summary if available
  if (personSummaryData.length > 0) {
    html += `<h2 style="color: var(--primary); margin-top: 40px; margin-bottom: 15px; font-size: 20px;">
      <i class="material-icons" style="vertical-align: middle; margin-right: 8px;">person</i>
      Assign Person ID Summary (Overdue File Wise)
    </h2>
    <table id="personSummaryTable">
      <thead><tr>
        <th>Person ID ⬍</th>
        <th>Account Count</th>
        <th>Master Overdue</th>
        <th>Daily Overdue</th>
        <th>Change (+/-)</th>
      </tr></thead><tbody>`;
    
    personSummaryData.forEach(r => {
      let cls = "neutral";
      if (r["Person ID"] !== "TOTAL") {
        cls = r["Change (+/-)"] > 0 ? "increase" : r["Change (+/-)"] < 0 ? "decrease" : "neutral";
      }
      
      html += `<tr style="${r["Person ID"]==="TOTAL"?"font-weight:bold;background:#f2f2f2":""}">
        <td>${r["Person ID"]}</td>
        <td>${r["Account Count"].toLocaleString("en-IN")}</td>
        <td>${r["Master Overdue"].toLocaleString("en-IN")}</td>
        <td>${r["Daily Overdue"].toLocaleString("en-IN")}</td>
        <td class="${cls}">${r["Change (+/-)"].toLocaleString("en-IN")}</td>
      </tr>`;
    });
    
    html += "</tbody></table>";
  }
  
  resultDiv.innerHTML=html;

  // Sort by clicking headers
  document.querySelectorAll("#summaryTable th").forEach((th,i)=>{
    th.addEventListener("click", ()=>sortTable(i));
  });
  
  // Sort by clicking headers for person summary table
  document.querySelectorAll("#personSummaryTable th").forEach((th,i)=>{
    th.addEventListener("click", ()=>sortPersonTable(i));
  });
}

function sortTable(colIndex){
  const table = document.getElementById("summaryTable");
  let rows = Array.from(table.tBodies[0].rows);
  rows.pop(); // remove TOTAL
  let asc = table.dataset.sortCol==colIndex && table.dataset.sortDir==="asc" ? false : true;
  rows.sort((a,b)=>{
    let valA=a.cells[colIndex].innerText.replace(/,/g,'');
    let valB=b.cells[colIndex].innerText.replace(/,/g,'');
    let numA=Number(valA), numB=Number(valB);
    if(!isNaN(numA) && !isNaN(numB)) return asc ? numA-numB : numB-numA;
    return asc ? valA.localeCompare(valB) : valB.localeCompare(valA);
  });
  rows.forEach(r=>table.tBodies[0].appendChild(r));
  table.dataset.sortCol=colIndex;
  table.dataset.sortDir=asc?"asc":"desc";
}

function sortPersonTable(colIndex){
  const table = document.getElementById("personSummaryTable");
  let rows = Array.from(table.tBodies[0].rows);
  rows.pop(); // remove TOTAL
  let asc = table.dataset.sortCol==colIndex && table.dataset.sortDir==="asc" ? false : true;
  rows.sort((a,b)=>{
    let valA=a.cells[colIndex].innerText.replace(/,/g,'');
    let valB=b.cells[colIndex].innerText.replace(/,/g,'');
    let numA=Number(valA), numB=Number(valB);
    if(!isNaN(numA) && !isNaN(numB)) return asc ? numA-numB : numB-numA;
    return asc ? valA.localeCompare(valB) : valB.localeCompare(valA);
  });
  rows.forEach(r=>table.tBodies[0].appendChild(r));
  table.dataset.sortCol=colIndex;
  table.dataset.sortDir=asc?"asc":"desc";
}

// ---- Download both Summary + Accounts
function downloadCombined(){
  // Check if user is logged in
  if (!currentUser) {
    showNotification("⚠ Please sign in to use this feature!", "error");
    return;
  }
  
  if(!summaryData.length || !accountsData.length){ 
    showNotification("⚠ Run comparison first!","error"); 
    return; 
  }
  
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(summaryData),"Summary");
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(accountsData),"AllAccounts");
  
  // Add Person ID summary if available
  if (personSummaryData.length > 0) {
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(personSummaryData),"PersonSummary");
  }
  
  XLSX.writeFile(wb,"Overdue_Report.xlsx");
}

// ---- Screenshot
function takeScreenshot() {
  // Check if user is logged in
  if (!currentUser) {
    showNotification("⚠ Please sign in to use this feature!", "error");
    return;
  }
  
  if (!resultDiv.innerHTML.trim()) {
    showNotification("⚠ No results to capture!", "error");
    return;
  }
  
  html2canvas(resultDiv, { backgroundColor: "#ffffff", scale: 2 }).then(canvas => {
    const link = document.createElement("a");
    link.download = "Overdue_Report.png";
    link.href = canvas.toDataURL("image/png");
    link.click();
  });
}

// ---- Clear
function clearFiles(){
  // Check if user is logged in
  if (!currentUser) {
    showNotification("⚠ Please sign in to use this feature!", "error");
    return;
  }
  
  masterInput.value=""; dailyInput.value="";
  document.getElementById("masterFileName").innerText="No file chosen...";
  document.getElementById("dailyFileName").innerText="No file chosen...";
  resultDiv.innerHTML=""; summaryData=[]; accountsData=[]; personSummaryData=[];
  hideNotification();
}

// ---- Authentication Functions
function initAuth() {
  // Check if user is already signed in
  firebase.auth().onAuthStateChanged(function(user) {
    if (user) {
      // User is signed in
      currentUser = user;
      showUserProfile(user);
      hideLoginContainer();
    } else {
      // No user is signed in
      showLoginContainer();
      hideUserProfile();
    }
  });
}

function signInWithGoogle() {
  const provider = new firebase.auth.GoogleAuthProvider();
  firebase.auth().signInWithPopup(provider)
    .then((result) => {
      // This gives you a Google Access Token
      const credential = result.credential;
      // The signed-in user info
      currentUser = result.user;
      showUserProfile(currentUser);
      hideLoginContainer();
      showNotification("✅ Successfully signed in!", "success");
    })
    .catch((error) => {
      console.error("Google Sign-In Error:", error);
      showNotification("⚠ Sign-in failed: " + error.message, "error");
    });
}

function signOut() {
  firebase.auth().signOut()
    .then(() => {
      currentUser = null;
      hideUserProfile();
      showLoginContainer();
      showNotification("You have been signed out", "success");
    })
    .catch((error) => {
      console.error("Sign-Out Error:", error);
      showNotification("⚠ Sign-out failed: " + error.message, "error");
    });
}

function showUserProfile(user) {
  userProfile.style.display = "flex";
  userAvatar.src = user.photoURL || "https://ui-avatars.com/api/?name=" + encodeURIComponent(user.displayName);
  userName.textContent = user.displayName || user.email;
  // fetch or init credits
  ensureUserCredits(user);
}

function hideUserProfile() {
  userProfile.style.display = "none";
}

function showLoginContainer() {
  loginContainer.style.display = "flex";
}

function hideLoginContainer() {
  loginContainer.style.display = "none";
}

// ---- Event bindings
// Get DOM elements
masterInput = document.getElementById("masterFile");
dailyInput = document.getElementById("dailyFile");
compareBtn = document.getElementById("compareBtn");
downloadBtn = document.getElementById("downloadBtn");
// downloadAccountsBtn removed as it doesn't exist in HTML
screenshotBtn = document.getElementById("screenshotBtn");
clearBtn = document.getElementById("clearBtn");
resultDiv = document.getElementById("result");
loadingDiv = document.getElementById("loading");
notificationBox = document.getElementById("notificationBox");

loginContainer = document.getElementById("loginContainer");
googleSignInBtn = document.getElementById("googleSignInBtn");
userProfile = document.getElementById("userProfile");
userAvatar = document.getElementById("userAvatar");
userName = document.getElementById("userName");
logoutBtn = document.getElementById("logoutBtn");
userCreditsEl = document.getElementById("userCredits");
upgradeBtn = document.getElementById("upgradeBtn");

// Event bindings with try-catch blocks to prevent errors
  console.log("compareBtn:", compareBtn);
  try {
    if (compareBtn) compareBtn.addEventListener("click", processFiles);
    else console.error("compareBtn is null");
  } catch (e) { console.error("Error with compareBtn:", e); }
  
  console.log("downloadBtn:", downloadBtn);
  try {
    if (downloadBtn) downloadBtn.addEventListener("click", downloadCombined);
    else console.error("downloadBtn is null");
  } catch (e) { console.error("Error with downloadBtn:", e); }
  
  // downloadAccountsBtn removed as it doesn't exist in HTML
  
  console.log("screenshotBtn:", screenshotBtn);
  try {
    if (screenshotBtn) screenshotBtn.addEventListener("click", takeScreenshot);
    else console.error("screenshotBtn is null");
  } catch (e) { console.error("Error with screenshotBtn:", e); }
  
  console.log("clearBtn:", clearBtn);
  try {
    if (clearBtn) clearBtn.addEventListener("click", clearFiles);
    else console.error("clearBtn is null");
  } catch (e) { console.error("Error with clearBtn:", e); }

  // Auth event bindings
  console.log("googleSignInBtn:", googleSignInBtn);
  try {
    if (googleSignInBtn) googleSignInBtn.addEventListener("click", signInWithGoogle);
    else console.error("googleSignInBtn is null");
  } catch (e) { console.error("Error with googleSignInBtn:", e); }
  
  console.log("logoutBtn:", logoutBtn);
  try {
    if (logoutBtn) logoutBtn.addEventListener("click", signOut);
    else console.error("logoutBtn is null");
  } catch (e) { console.error("Error with logoutBtn:", e); }

// Initialize authentication
initAuth();

// Setup Dropzones
function setupDropzone(dropEl, inputEl, fileNameEl) {
  dropEl.addEventListener("click", () => inputEl.click());
  dropEl.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropEl.classList.add("dragover");
  });
  dropEl.addEventListener("dragleave", () => dropEl.classList.remove("dragover"));
  dropEl.addEventListener("drop", (e) => {
    e.preventDefault();
    dropEl.classList.remove("dragover");
    if (e.dataTransfer.files.length) {
      inputEl.files = e.dataTransfer.files;
      fileNameEl.innerText = e.dataTransfer.files[0].name;
    }
  });
  inputEl.addEventListener("change", () => {
    fileNameEl.innerText = inputEl.files[0]?.name || "No file chosen...";
  });
}
setupDropzone(
  document.getElementById("dropMaster"),
  document.getElementById("masterFile"),
  document.getElementById("masterFileName")
);
setupDropzone(
  document.getElementById("dropDaily"),
  document.getElementById("dailyFile"),
  document.getElementById("dailyFileName")
);
}, 100);

// ---- Credits helpers
async function ensureUserCredits(user) {
  try {
    const userRef = db.collection("users").doc(user.uid);
    const snap = await userRef.get();
    if (!snap.exists) {
      await userRef.set({
        email: user.email || null,
        displayName: user.displayName || null,
        plan: "free",
        credits: 30,
        createdAt: firebase.firestore.FieldValue.serverTimestamp(),
        updatedAt: firebase.firestore.FieldValue.serverTimestamp()
      });
      userPlan = "free";
      userCreditsCount = 30;
    } else {
      const data = snap.data();
      userPlan = data.plan || "free";
      userCreditsCount = Number(data.credits || 0);
    }
    if (typeof updateCreditsUI === "function") updateCreditsUI();
  } catch (e) {
    console.error("ensureUserCredits error", e);
  }
}

function updateCreditsUI() {
  try {
    const el = document.getElementById("userCredits");
    const btn = document.getElementById("compareBtn");
    if (el) el.textContent = `${userCreditsCount} left`;
    if (btn) btn.disabled = (userPlan === "free" && userCreditsCount <= 0);
  } catch (_) {}
}

async function decrementOneCredit() {
  if (!firebase.auth().currentUser) return;
  try {
    const userRef = db.collection("users").doc(firebase.auth().currentUser.uid);
    await userRef.update({
      credits: firebase.firestore.FieldValue.increment(-1),
      updatedAt: firebase.firestore.FieldValue.serverTimestamp()
    });
    const doc = await userRef.get();
    const data = doc.data() || {};
    userPlan = data.plan || userPlan;
    userCreditsCount = Number(data.credits || 0);
    updateCreditsUI();
  } catch (e) {
    console.error("decrementOneCredit error", e);
  }
}