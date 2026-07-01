(function(){

  /* =========================================================
     CONFIG — set your Google Apps Script Web App URL here.
     See the docstring at the bottom of this file for the
     5-minute setup script to paste into Google Sheets.
  ========================================================== */
  const SHEET_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbwHpVuIBlpOse5o5nbZLUARZXO7IawbVDqsBxrWIiqRqWqlIqS4TpBIGHT-uyrbGjBV/exec"; // e.g. "https://script.google.com/macros/s/XXXXX/exec"
  const TEST_DURATION_SECONDS = 60 * 60; // 1 hour
  const MAX_TAB_WARNINGS = 2; // warnings allowed before auto-submit

  /* =========================================================
     QUESTION BANK
  ========================================================== */
  const QUESTIONS = [
    {q:"What is a workbook in spreadsheet software?", opts:["A collection of worksheets in a single Excel file","A single sheet used for data entry","A formula used for calculations","A chart used for data visualization"], a:0},
    {q:"Which of the following is the correct keyboard shortcut to create a new blank workbook in Excel?", opts:["Ctrl + B","Ctrl + N","Ctrl + W","Ctrl + S"], a:1},
    {q:'In Excel, what does a cell reference like "A1" represent?', opts:["The entire column A","The entire row 1","The intersection of column A and row 1","A named range in the workbook"], a:2},
    {q:"Which of the following is a common formula used to find the sum of a range of numbers in Excel?", opts:["=AVERAGE(A1:A10)","=SUM(A1:A10)","=COUNT(A1:A10)","=MAX(A1:A10)"], a:1},
    {q:"What does the formula =TODAY() return in Excel?", opts:["The current date","The current time","The current date and time","The day of the week"], a:0},
    {q:"Which error code appears in Excel when you divide a number by zero?", opts:["#VALUE!","#REF!","#DIV/0!","#NAME?"], a:2},
    {q:"How can you use the SUM function to calculate the total sales for a product in a spreadsheet?", opts:["=SUM(A1:A10) where A1:A10 contains the sales figures","=TOTAL(A1:A10)","=ADD(A1:A10)","=CALCULATE(A1:A10)"], a:0},
    {q:"Explain the difference between relative cell referencing (A1) and absolute cell referencing ($A$1).", opts:["Relative references change when copied; absolute references remain fixed","Absolute references change when copied; relative references remain fixed","Both change when copied","Neither changes when copied"], a:0},
    {q:"You are creating a formula that calculates the difference between two sales figures in cells B2 and C2. Which formula is correct?", opts:["=B2 - C2","=B2 + C2","=B2 * C2","=B2 / C2"], a:0},
    {q:"Which chart type is most appropriate for showing the percentage distribution of sales across different product categories?", opts:["Line chart","Bar chart","Pie chart","Scatter plot"], a:2},
    {q:"When creating a chart in Excel, which of the following steps should you follow first?", opts:["Click INSERT and select Chart Type","Select the data range you want to graph","Choose the chart format","Add chart titles and labels"], a:1},
    {q:"What is the purpose of using the AVERAGE function in a spreadsheet?", opts:["To find the highest value in a range","To calculate the mean of a range of numbers","To count the number of cells in a range","To find the lowest value in a range"], a:1},
    {q:"A spreadsheet contains data on monthly sales figures for 6 products over the past year. Which chart type would you choose to display this data and why?", opts:["Pie chart – to show the percentage of each product's sales","Line chart – to show trends in sales over time for each product","Bar chart – to compare sales figures across products for a specific month","Scatter plot – to show the relationship between products and months"], a:1},
    {q:"You encounter a #VALUE! error in your Excel formula. What is the most likely cause?", opts:["Division by zero","Invalid cell reference due to deletion","Incorrect data type used in the formula (e.g., text instead of a number)","Unrecognised function name"], a:2},
    {q:"When using relative cell references in a formula, what happens when you copy the formula to another cell?", opts:["The references remain exactly the same","The references adjust based on the new cell location","The formula becomes an absolute reference","The formula is deleted"], a:1},
    {q:"You are given a large dataset of student grades in different subjects. How can you use a combination of formulas and functions to calculate the average grade for each student and identify which students are above the class average?", opts:["Use AVERAGE function for each student, then manually compare with class average","Create a helper column with AVERAGE function for each student, then use IF function to identify students above class average","Use only the SUM function to add all grades","Create a pivot table without using any formulas"], a:1},
    {q:"Evaluate the effectiveness of using named ranges in spreadsheet software compared to traditional cell references. Which statement is most accurate?", opts:["Named ranges are less effective because they are harder to remember","Named ranges improve formula readability and reduce errors, making complex spreadsheets easier to maintain","Named ranges and traditional references have no difference in functionality","Named ranges can only be used in simple formulas"], a:1},
    {q:"A company tracks sales data for different regions. You need to create a formula to calculate the percentage change in sales from one quarter to the next for each region. Which approach would be most appropriate?", opts:["Use a simple SUM formula for each quarter","Create a formula: =(Q2 Sales - Q1 Sales) / Q1 Sales * 100 for each region","Use only the AVERAGE function","Manually calculate the percentage change without formulas"], a:1},
    {q:"Design a comprehensive guide for organising and managing large datasets across multiple worksheets within a single workbook. Which of the following best describes the most effective approach?", opts:["Keep all data in a single worksheet regardless of size","Use separate worksheets for different data categories, use consistent naming conventions, and create a summary worksheet with links to other sheets","Create a new workbook for each worksheet","Use only external links to other files"], a:1},
    {q:"True or False: A worksheet is a single sheet within a workbook where you can input and organise data.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: The formula =COUNT(A1:A10) is used to find the sum of all numbers in the range A1:A10.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: In Excel, the #REF! error occurs when you divide a number by zero.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: When you copy a formula with relative cell references to another cell, the references automatically adjust to the new location.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: A pie chart is the most appropriate chart type for showing trends in data over time.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: The IFERROR function can be used to handle errors in Excel formulas gracefully by returning a specified value if an error occurs.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: Using absolute cell references ($A$1) is always better than using relative cell references (A1) in all spreadsheet situations.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: Named ranges in Excel can improve formula readability and reduce the likelihood of errors in complex spreadsheets.", opts:["TRUE","FALSE"], a:0},
    {q:"What is the purpose of sorting data in a table?", opts:["To hide unnecessary rows","To arrange data in a specific order (alphabetical, numerical, or by date)","To delete unwanted data","To create a chart"], a:1},
    {q:"Which of the following is a basic step to apply a filter in an Excel table?", opts:["Click on any cell within the data range and go to the Data tab, then click Filter","Select the entire workbook and click Filter","Right-click on a cell and select Filter","Use the keyboard shortcut Ctrl + F"], a:0},
    {q:"What is the main benefit of filtering data in a table?", opts:["It permanently removes rows from the dataset","It displays only the rows that meet certain criteria, hiding other rows without removing them","It creates a new workbook","It sorts data alphabetically"], a:1},
    {q:"Which of the following is an example of technology used in education?", opts:["Robotic surgery","Learning Management Systems (LMS) like Google Classroom","Electronic voting systems","RFID tracking in manufacturing"], a:1},
    {q:"What is telemedicine?", opts:["A type of medical device used in hospitals","Remote medical consultations and patient management using technology","A method of storing patient records","A type of surgery performed by robots"], a:1},
    {q:"Which technology is used in manufacturing to track and manage supply chains?", opts:["Artificial Intelligence","Cloud storage","Radio Frequency Identification (RFID) and Internet of Things (IoT)","Social media platforms"], a:2},
    {q:"How do governments use technology to improve citizen participation?", opts:["By restricting access to government services","Through online portals for services, electronic voting systems, and digital identity management","By eliminating all paper-based processes","By reducing transparency in government operations"], a:1},
    {q:"What is one benefit of using 3D printing technology in manufacturing?", opts:["It increases production costs","It allows for the creation of prototypes and custom products with reduced waste","It eliminates the need for quality control","It requires more manual labour"], a:1},
    {q:"Which of the following is a wearable device used in healthcare?", opts:["A desktop computer","A smartwatch that monitors heart rate and activity","A printer","A keyboard"], a:1},
    {q:"What is the primary purpose of electronic health records (EHR)?", opts:["To replace doctors with computers","To improve patient data accessibility, accuracy, and care coordination","To eliminate the need for hospitals","To reduce the cost of healthcare by eliminating staff"], a:1},
    {q:"Which file format is commonly used to save an Excel workbook for easy sharing and printing while ensuring data integrity?", opts:[".txt",".docx",".pdf",".jpg"], a:2},
    {q:"What is the first step in the process of printing a worksheet in Excel?", opts:["Click Print and select the number of copies","Explore print options and page layout settings (orientation, margins, paper size)","Add headers and footers","Click OK to print"], a:1},
    {q:"Which of the following describes the benefit of saving a workbook to cloud storage like OneDrive?", opts:["It provides complete control over data with no internet dependency","It enables accessibility from any device with internet connection, facilitates collaboration, and provides automatic backup","It is faster than saving locally","It eliminates the need for version control"], a:1},
    {q:'What does the "Save As" option allow you to do in Excel?', opts:["Save the file with the same name and location","Save the file in a different format or location with a new name","Delete the current file","Create a backup automatically"], a:1},
    {q:"Explain the difference between sorting data in ascending order and descending order.", opts:["Ascending: Z to A; Descending: A to Z","Ascending: A to Z or smallest to largest; Descending: Z to A or largest to smallest","Ascending: newest to oldest; Descending: oldest to newest","There is no difference between the two"], a:1},
    {q:"How does filtering data in a table help in data analysis?", opts:["It permanently deletes unwanted data","It allows you to focus on specific data points that meet certain criteria, making analysis easier without modifying the original dataset","It creates a new workbook","It sorts data automatically"], a:1},
    {q:"How can combining multiple filters help narrow down data to meet specific criteria?", opts:["It is not possible to combine multiple filters","You can use logical operators (AND, OR) to combine multiple filter criteria, allowing for more precise data selection","Multiple filters always conflict with each other","Combining filters deletes data"], a:1},
    {q:"How can teachers use interactive whiteboards to enhance student learning?", opts:["By replacing textbooks completely","By displaying multimedia content, facilitating interactive discussions, and allowing real-time collaboration with students","By eliminating the need for student participation","By reducing classroom engagement"], a:1},
    {q:"How can online voter registration increase voter participation?", opts:["By making voting mandatory","By making the registration process more accessible and convenient, reducing barriers to participation","By eliminating the need for voting","By restricting who can vote"], a:1},
    {q:"How can 3D printing technology be used to create prototypes of new products?", opts:["It cannot be used for prototyping","It allows designers to quickly create physical models from digital designs, test functionality, and make iterations","It is only used for mass production","It eliminates the need for design"], a:1},
    {q:"How do mobile payment apps work?", opts:["They store physical cash in a digital format","They use encryption and secure connections to transfer money between accounts, reducing the need for physical cash","They eliminate banks entirely","They are not secure"], a:1},
    {q:"Explain the benefits of using automation in manufacturing.", opts:["It increases production costs","It increases efficiency, streamlines manufacturing processes, and reduces human error","It eliminates all jobs in manufacturing","It reduces product quality"], a:1},
    {q:"How can you adjust the page layout settings before printing an Excel worksheet to ensure it fits on one page?", opts:["You cannot adjust page layout settings","Adjust orientation (portrait/landscape), margins, paper size, and scaling to fit the data appropriately on the page","Print the worksheet without any adjustments","Use only the default settings"], a:1},
    {q:"What is the benefit of using big data and analytics in healthcare?", opts:["It slows down medical research","It accelerates medical research and drug development by identifying patterns and insights in large datasets","It eliminates the need for doctors","It increases healthcare costs"], a:1},
    {q:"How can electronic health records improve patient care coordination?", opts:["They eliminate the need for doctors","They provide healthcare providers with immediate access to complete patient information, improving communication and reducing medical errors","They are not useful for patient care","They increase healthcare costs"], a:1},
    {q:"Explain the impact of automation on manufacturing jobs.", opts:["Automation has no impact on jobs","Automation reduces the need for manual labour but creates new opportunities in machine operation, maintenance, and technical roles","Automation eliminates all manufacturing jobs","Automation only increases job opportunities"], a:1},
    {q:"Given a dataset of sales transactions, you need to apply a filter to show only transactions where the sales amount exceeds GHC500 and sort the results by date in descending order. Which approach is most appropriate?", opts:["Sort first, then apply filter","Apply filter first to show transactions > GHC500, then sort by date in descending order","Use only sorting without filtering","Manually identify transactions without using Excel tools"], a:1},
    {q:'Analyse a dataset with multiple columns including "Region," "Sales Amount," and "Date." You need to extract records where Region = "Northern Region" AND Sales Amount is between GHC1,000 and GHC5,000. Which filtering method would you use?', opts:["Simple filter on Region only","Advanced filter using logical operators (AND) to combine multiple criteria","Sort the data without filtering","Delete unwanted rows manually"], a:1},
    {q:"Discuss how electronic health records can improve patient care coordination.", opts:["EHRs have no impact on care coordination","EHRs enable healthcare providers to access complete patient information instantly, reducing duplication of tests, improving medication management, and facilitating better communication between providers","EHRs make patient care worse","EHRs are not used in modern healthcare"], a:1},
    {q:"How can technology be used to personalise learning for learners with different needs?", opts:["Technology cannot personalise learning","Using AI-driven tools, adaptive learning platforms, and data analytics to tailor content, pace, and delivery to individual learner needs and preferences","All learners should receive identical instruction","Technology reduces personalisation"], a:1},
    {q:"How can businesses use big data analytics to gain insights into customer behaviour and improve their marketing strategies?", opts:["Big data is not useful for marketing","Analyse customer purchase patterns, preferences, and trends to segment audiences, personalise marketing messages, and optimise campaigns for better ROI","Businesses should ignore customer data","Big data increases marketing costs without benefits"], a:1},
    {q:"True or False: Filtering data in Excel permanently removes rows from the dataset.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: Telemedicine allows patients to receive medical consultations remotely using technology.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: RFID and IoT are technologies used in manufacturing to track and manage supply chains.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: Electronic voting systems are used by governments to improve citizen participation.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: 3D printing technology can only be used for mass production and not for prototyping.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: When you sort data in ascending order, numbers are arranged from largest to smallest.", opts:["TRUE","FALSE"], a:1},
    {q:"True or False: Combining multiple filters in Excel allows for more precise data selection using logical operators like AND and OR.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: Saving a workbook to cloud storage like OneDrive provides automatic backup and enables real-time collaboration.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: The PDF format is suitable for saving Excel workbooks when you want to ensure data integrity and fixed formatting for sharing and printing.", opts:["TRUE","FALSE"], a:0},
    {q:"True or False: Automation in manufacturing always eliminates all job opportunities in the industry.", opts:["TRUE","FALSE"], a:1},
    {q:"You have sales data for 6 products over 12 months. Which chart type best shows how sales change over time?", opts:["Pie chart","Line chart","Bar chart","Scatter plot"], a:1},
    {q:"Your Excel formula shows #VALUE! error. What is the most likely problem?", opts:["You divided by zero","You used text where numbers should be","You deleted a cell","You used a wrong function name"], a:1}
  ];

  /* =========================================================
     SHUFFLE HELPERS
  ========================================================== */

  // Fisher-Yates in-place shuffle — returns a NEW shuffled copy
  function shuffle(arr){
    const a = arr.slice();
    for(let i = a.length - 1; i > 0; i--){
      const j = Math.floor(Math.random() * (i + 1));
      [a[i], a[j]] = [a[j], a[i]];
    }
    return a;
  }

  // Shuffles question order AND option order for each question.
  // Tracks where the correct answer lands after the option shuffle.
  function buildSession(bank){
    return shuffle(bank).map(item => {
      const pairs = item.opts.map((o, i) => ({ text: o, correct: i === item.a }));
      const sp = shuffle(pairs);
      return { q: item.q, opts: sp.map(p => p.text), a: sp.findIndex(p => p.correct) };
    });
  }

  /* =========================================================
     STATE
  ========================================================== */
  let studentName = "", studentClass = "";
  let SESSION_QUESTIONS = []; // populated fresh at test start
  let answers = [];
  let current = 0;
  let timeRemaining = TEST_DURATION_SECONDS;
  let timerInterval = null;
  let testStartedAt = null;
  let tabWarnings = 0;
  let submitted = false;
  let letters = ["A","B","C","D"];

  const gateScreen = document.getElementById('gateScreen');
  const examScreen = document.getElementById('examScreen');
  const resultScreen = document.getElementById('resultScreen');
  const timerBadge = document.getElementById('timerBadge');
  const timerText = document.getElementById('timerText');
  const lockOverlay = document.getElementById('lockOverlay');

  /* =========================================================
     GATE
  ========================================================== */
  document.getElementById('startBtn').addEventListener('click', () => {
    const nameVal = document.getElementById('studentName').value.trim();
    const classVal = document.getElementById('studentClass').value.trim();
    const errEl = document.getElementById('gateError');
    if(!nameVal || !classVal){
      errEl.style.display = 'block';
      return;
    }
    errEl.style.display = 'none';
    studentName = nameVal;
    studentClass = classVal;
    beginTest();
  });

  function beginTest(){
    // Build a uniquely shuffled question + option set for this student
    SESSION_QUESTIONS = buildSession(QUESTIONS);
    answers = new Array(SESSION_QUESTIONS.length).fill(null);

    gateScreen.style.display = 'none';
    examScreen.style.display = 'block';
    timerBadge.classList.add('show');
    testStartedAt = Date.now();
    buildJumpGrid();
    renderQuestion();
    startTimer();
    attachIntegrityGuards();
    // attempt fullscreen for stronger lock (best effort, ignore failure)
    if(document.documentElement.requestFullscreen){
      document.documentElement.requestFullscreen().catch(()=>{});
    }
  }

  /* =========================================================
     TIMER
  ========================================================== */
  function startTimer(){
    updateTimerDisplay();
    timerInterval = setInterval(() => {
      timeRemaining--;
      updateTimerDisplay();
      if(timeRemaining <= 0){
        clearInterval(timerInterval);
        finishTest("time");
      }
    }, 1000);
  }

  function updateTimerDisplay(){
    const m = Math.floor(timeRemaining/60);
    const s = timeRemaining % 60;
    timerText.textContent = String(m).padStart(2,'0') + ":" + String(s).padStart(2,'0');
    timerBadge.classList.toggle('low', timeRemaining <= 300);
  }

  /* =========================================================
     RENDERING
  ========================================================== */
  function renderQuestion(){
    const item = SESSION_QUESTIONS[current];
    document.getElementById('qNumber').textContent = `Question ${current+1} of ${SESSION_QUESTIONS.length}`;
    document.getElementById('qText').textContent = item.q;
    const wrap = document.getElementById('optionsWrap');
    wrap.innerHTML = '';
    item.opts.forEach((opt, idx) => {
      const div = document.createElement('div');
      div.className = 'option' + (answers[current] === idx ? ' selected' : '');
      div.innerHTML = `<span class="letter">${letters[idx]}</span><span>${escapeHtml(opt)}</span>`;
      div.addEventListener('click', () => {
        answers[current] = idx;
        renderQuestion();
        updateProgress();
        updateJumpGrid();
      });
      wrap.appendChild(div);
    });
    document.getElementById('prevBtn').disabled = (current === 0);
    document.getElementById('prevBtn').style.opacity = (current === 0) ? '0.4' : '1';
    document.getElementById('nextBtn').textContent = (current === SESSION_QUESTIONS.length-1) ? 'Review →' : 'Next →';
    updateJumpGrid();
  }

  function escapeHtml(str){
    const d = document.createElement('div');
    d.textContent = str;
    return d.innerHTML;
  }

  function updateProgress(){
    const answeredCount = answers.filter(a => a !== null).length;
    const total = SESSION_QUESTIONS.length;
    document.getElementById('progressLabel').textContent = `${answeredCount} / ${total} answered`;
    document.getElementById('progressFill').style.width = (answeredCount / total * 100) + '%';
  }

  function buildJumpGrid(){
    const grid = document.getElementById('jumpGrid');
    grid.innerHTML = '';
    SESSION_QUESTIONS.forEach((_, idx) => {
      const b = document.createElement('button');
      b.textContent = idx+1;
      b.addEventListener('click', () => { current = idx; renderQuestion(); });
      grid.appendChild(b);
    });
    updateProgress();
  }

  function updateJumpGrid(){
    const grid = document.getElementById('jumpGrid');
    Array.from(grid.children).forEach((btn, idx) => {
      btn.classList.toggle('answered', answers[idx] !== null);
      btn.classList.toggle('current', idx === current);
    });
  }

  document.getElementById('prevBtn').addEventListener('click', () => {
    if(current > 0){ current--; renderQuestion(); }
  });
  document.getElementById('nextBtn').addEventListener('click', () => {
    if(current < SESSION_QUESTIONS.length-1){ current++; renderQuestion(); }
  });

  document.getElementById('submitBtn').addEventListener('click', () => {
    const unanswered = answers.filter(a => a === null).length;
    if(unanswered > 0){
      const ok = confirm(`You have ${unanswered} unanswered question(s). Submit anyway?`);
      if(!ok) return;
    } else {
      const ok = confirm('Submit your test now? This cannot be undone.');
      if(!ok) return;
    }
    finishTest("manual");
  });

  /* =========================================================
     TAB-SWITCH / INTEGRITY GUARDS
  ========================================================== */
  function attachIntegrityGuards(){
    document.addEventListener('visibilitychange', onVisibilityChange);
    window.addEventListener('blur', onWindowBlur);
    document.addEventListener('contextmenu', e => e.preventDefault());
    document.addEventListener('keydown', blockShortcuts);
  }

  function detachIntegrityGuards(){
    document.removeEventListener('visibilitychange', onVisibilityChange);
    window.removeEventListener('blur', onWindowBlur);
    document.removeEventListener('keydown', blockShortcuts);
  }

  function blockShortcuts(e){
    // Block common copy/devtools/new-tab shortcuts during the test
    const blocked =
      (e.ctrlKey || e.metaKey) && ['c','x','v','p','u','s','t','n'].includes(e.key.toLowerCase());
    const devtools = e.key === 'F12' || ((e.ctrlKey||e.metaKey) && e.shiftKey && ['i','j','c'].includes(e.key.toLowerCase()));
    if(blocked || devtools){ e.preventDefault(); }
  }

  function onWindowBlur(){
    if(submitted) return;
    registerTabWarning();
  }

  function onVisibilityChange(){
    if(submitted) return;
    if(document.hidden){
      registerTabWarning();
    }
  }

  function registerTabWarning(){
    tabWarnings++;
    if(tabWarnings > MAX_TAB_WARNINGS){
      showLock(true);
      finishTest("integrity");
    } else {
      showLock(false, MAX_TAB_WARNINGS - tabWarnings + 1);
    }
  }

  function showLock(isFinal, attemptsLeft){
    lockOverlay.style.display = 'flex';
    if(isFinal){
      document.getElementById('lockTitle').textContent = 'Test ended';
      document.getElementById('lockText').textContent = 'Repeated tab switching was detected. Your test has been submitted automatically with answers recorded up to this point.';
      document.getElementById('lockReturnBtn').style.display = 'none';
    } else {
      document.getElementById('lockTitle').textContent = 'Tab switch detected';
      document.getElementById('lockText').textContent = `Leaving this tab or window is not allowed during the test. This attempt has been recorded. You have ${attemptsLeft} warning(s) remaining before your test is submitted automatically.`;
      document.getElementById('lockReturnBtn').style.display = 'inline-block';
    }
  }

  document.getElementById('lockReturnBtn').addEventListener('click', () => {
    lockOverlay.style.display = 'none';
  });

  /* =========================================================
     FINISH / SCORE / SUBMIT
  ========================================================== */
  function finishTest(reason){
    if(submitted) return;
    submitted = true;
    clearInterval(timerInterval);
    detachIntegrityGuards();
    if(reason !== "integrity") lockOverlay.style.display = 'none';
    if(document.fullscreenElement){ document.exitFullscreen().catch(()=>{}); }

    let correct = 0;
    answers.forEach((ans, idx) => { if(ans === SESSION_QUESTIONS[idx].a) correct++; });
    const wrong = SESSION_QUESTIONS.length - correct;
    const pct = Math.round((correct / SESSION_QUESTIONS.length) * 100);
    const timeUsedSec = TEST_DURATION_SECONDS - timeRemaining;
    const tm = Math.floor(timeUsedSec/60), ts = timeUsedSec%60;

    examScreen.style.display = 'none';
    resultScreen.style.display = 'block';

    document.getElementById('resultName').textContent = `Well done, ${studentName.split(' ')[0]}`;
    document.getElementById('scorePct').textContent = pct + '%';
    document.getElementById('scoreRing').style.setProperty('--pct', pct);
    document.getElementById('resultCorrect').textContent = correct;
    document.getElementById('resultWrong').textContent = wrong;
    document.getElementById('resultTime').textContent = String(tm).padStart(2,'0') + ':' + String(ts).padStart(2,'0');

    if(reason === "integrity"){
      document.getElementById('reviewHint').textContent = 'Your test was submitted automatically due to repeated tab switching.';
    } else if(reason === "time"){
      document.getElementById('reviewHint').textContent = 'Time was up — your test was submitted automatically.';
    } else {
      document.getElementById('reviewHint').textContent = 'You may close this window. Good luck!';
    }

    sendToSheet({
      name: studentName,
      className: studentClass,
      correct, wrong, total: SESSION_QUESTIONS.length, percent: pct,
      timeUsedSeconds: timeUsedSec,
      submittedReason: reason,
      timestamp: new Date().toISOString()
    });
  }

  function sendToSheet(payload){
    const statusEl = document.getElementById('syncStatus');
    if(!SHEET_WEBHOOK_URL){
      statusEl.textContent = 'Result recorded locally. (Teacher sync not configured — see setup notes.)';
      statusEl.classList.add('fail');
      return;
    }
    statusEl.textContent = 'Sending your result to your teacher…';
    fetch(SHEET_WEBHOOK_URL, {
      method: 'POST',
      mode: 'no-cors', // Apps Script web apps generally require no-cors from the browser
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    }).then(() => {
      statusEl.textContent = 'Result sent to your teacher successfully.';
      statusEl.classList.add('ok');
    }).catch(() => {
      statusEl.textContent = 'Could not reach the teacher sheet — please tell your teacher your score shown above.';
      statusEl.classList.add('fail');
    });
  }

  // Warn before accidental close while test is in progress
  window.addEventListener('beforeunload', (e) => {
    if(!submitted && testStartedAt){
      e.preventDefault();
      e.returnValue = '';
    }
  });

})();
