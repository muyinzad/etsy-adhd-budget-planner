/**
 * ADHD-Friendly Budget Planner Spreadsheet Generator
 * 
 * Designed specifically for neurodivergent brains:
 * - Visual progress indicators (not just numbers)
 * - Color-coded for emotional connection
 * - Gamification elements (streaks, rewards)
 * - Minimal cognitive load
 * - Dopamine-triggering visuals
 * - Simple, clear categories
 */

function createADHDBudgetPlanner() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // ADHD-friendly color palette - high contrast, emotionally engaging
  const COLORS = {
    primary: '#6C5CE7',       // Purple - creativity, calm
    secondary: '#A29BFE',     // Light purple
    success: '#00B894',       // Green - dopamine hit!
    warning: '#FDCB6E',       // Yellow - attention
    danger: '#E17055',        // Coral - urgent
    calm: '#74B9FF',          // Blue - peace
    background: '#FAFAFA',    // Clean white
    text: '#2D3436',          // Dark gray - readable
    accent: '#FD79A8',        // Pink - fun!
    headerBg: '#6C5CE7',
    headerText: '#FFFFFF',
    progress: '#00B894'
  };
  
  // Create all sheets
  const sheets = {
    dashboard: createDashboardSheet(ss, COLORS),
    income: createIncomeSheet(ss, COLORS),
    expenses: createExpensesSheet(ss, COLORS),
    debtPayoff: createDebtPayoffSheet(ss, COLORS),
    savingsGoals: createSavingsGoalsSheet(ss, COLORS),
    dailyCheckIn: createDailyCheckInSheet(ss, COLORS),
    streaks: createStreaksSheet(ss, COLORS),
    categories: createCategoriesSheet(ss, COLORS)
  };
  
  // Link sheets with formulas
  linkSheets(ss, sheets, COLORS);
  
  // Set Dashboard as active
  ss.setActiveSheet(sheets.dashboard);
  
  SpreadsheetApp.getActive().toast('ADHD Budget Planner created! 💜 Let\'s make money management fun!', 'Success', 5);
}

/**
 * DASHBOARD - Visual, encouraging, at-a-glance overview
 */
function createDashboardSheet(ss, COLORS) {
  const sheet = ss.insertSheet('🏠 Dashboard');
  
  // Set column widths
  sheet.setColumnWidth(1, 25);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 25);
  
  // Header with emoji
  sheet.getRange('A1:G1').merge()
    .setValue('💜 ADHD-FRIENDLY BUDGET PLANNER')
    .setFontFamily('Poppins')
    .setFontSize(24)
    .setFontColor(COLORS.headerText)
    .setBackground(COLORS.primary)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 50);
  
  // Motivational message
  sheet.getRange('A2:G2').merge()
    .setValue('✨ Making money management visual & fun! ✨')
    .setFontStyle('italic')
    .setFontSize(12)
    .setFontColor(COLORS.secondary)
    .setHorizontalAlignment('center');
  
  // Month selector
  sheet.getRange('B4').setValue('📅 Current Month:');
  sheet.getRange('C4').setValue(new Date()).setNumberFormat('MMMM yyyy');
  
  // Current Streak (gamification!)
  sheet.getRange('B6:C6').merge()
    .setValue('🔥 YOUR STREAK')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.warning)
    .setFontColor(COLORS.text)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B7').setValue('Days Tracked:');
  sheet.getRange('C7').setFormula('=Streaks!B2')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor(COLORS.success);
  
  sheet.getRange('B8').setValue('Current Streak:');
  sheet.getRange('C8').setFormula('=Streaks!D2')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor(COLORS.primary);
  
  // Quick Stats (visual progress bars)
  sheet.getRange('E6:G6').merge()
    .setValue('📊 QUICK STATS')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.calm)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  // Income vs Expenses
  sheet.getRange('E7').setValue('💰 Income:');
  sheet.getRange('F7').setFormula('=Income!D2').setNumberFormat('$#,##0');
  sheet.getRange('E8').setValue('💸 Expenses:');
  sheet.getRange('F8').setFormula('=Expenses!F2').setNumberFormat('$#,##0');
  sheet.getRange('E9').setValue('✅ Leftover:');
  sheet.getRange('F9').setFormula('=F7-F8').setNumberFormat('$#,##0');
  
  // Visual indicator
  sheet.getRange('G9').setFormula('=IF(F9>0,"🎉","⚠️")')
    .setFontSize(24)
    .setHorizontalAlignment('center');
  
  // Debt Progress Section
  sheet.getRange('B11:G11').merge()
    .setValue('📉 DEBT PAYOFF PROGRESS')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.danger)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B12').setValue('Total Debt:');
  sheet.getRange('C12').setFormula('=DebtPayoff!E2').setNumberFormat('$#,##0');
  sheet.getRange('D12').setValue('Paid Off:');
  sheet.getRange('E12').setFormula('=DebtPayoff!F2').setNumberFormat('$#,##0');
  sheet.getRange('F12').setValue('Progress:');
  sheet.getRange('G12').setFormula('=IF(C12>0,E12/C12,0)').setNumberFormat('0%');
  
  // Visual progress bar using conditional formatting
  sheet.getRange('B13:G13').merge()
    .setFormula('=IF(G12>0,REPT("▓",ROUND(G12*20))&REPT("░",20-ROUND(G12*20)),"░░░░░░░░░░░░░░░░░░░░")')
    .setFontFamily('Courier New')
    .setFontSize(14)
    .setHorizontalAlignment('center')
    .setFontColor(COLORS.success);
  
  // Savings Goals Progress
  sheet.getRange('B15:G15').merge()
    .setValue('🎯 SAVINGS GOALS')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.success)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B16').setValue('Active Goals:');
  sheet.getRange('C16').setFormula('=COUNTIF(SavingsGoals!D:D,">0")');
  sheet.getRange('D16').setValue('Total Saved:');
  sheet.getRange('E16').setFormula('=SavingsGoals!F2').setNumberFormat('$#,##0');
  
  // Visual emoji indicators for goals
  sheet.getRange('F16').setFormula('=IF(E16>0,"🌟💪🎯","💭 Set goals!")')
    .setFontSize(12);
  
  // Weekly Win Section (celebration!)
  sheet.getRange('B18:G18').merge()
    .setValue('🏆 THIS WEEK\'S WINS')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.accent)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B19').setValue('Days Under Budget:');
  sheet.getRange('C19').setFormula('=COUNTIF(DailyCheckIn!E:E,"✅ Yes!")');
  sheet.getRange('D19').setValue('No-Spend Days:');
  sheet.getRange('E19').setFormula('=COUNTIF(DailyCheckIn!F:F,"🌟")');
  
  // Encouraging message based on performance
  sheet.getRange('B20:G20').merge()
    .setFormula('=IF(C19>=5,"🎉 AMAZING! You\'re crushing it!",IF(C19>=3,"👍 Good progress! Keep going!","💪 Every day is a new chance!"))')
    .setFontStyle('italic')
    .setFontSize(12)
    .setHorizontalAlignment('center');
  
  // Action Items (reduces overwhelm)
  sheet.getRange('B22:G22').merge()
    .setValue('📝 TODAY\'S FOCUS (Just 3 things!)')
    .setFontWeight('bold')
    .setFontSize(14)
    .setBackground(COLORS.secondary)
    .setFontColor(COLORS.text)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B23').setValue('1️⃣');
  sheet.getRange('C23:G23').merge().setValue('Log today\'s expenses');
  sheet.getRange('B24').setValue('2️⃣');
  sheet.getRange('C24:G24').merge().setValue('Check your daily spending limit');
  sheet.getRange('B25').setValue('3️⃣');
  sheet.getRange('C25:G25').merge().setValue('Celebrate one win from this week!');
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * INCOME TRACKER - Simple, visual income logging
 */
function createIncomeSheet(ss, COLORS) {
  const sheet = ss.insertSheet('💰 Income');
  
  // Header
  sheet.getRange('A1:F1').merge()
    .setValue('💰 INCOME TRACKER')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.success)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:F2').merge()
    .setValue('Track all money coming in - celebrate every dollar! 🎉')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Summary at top
  sheet.getRange('A3').setValue('Total Income This Month:');
  sheet.getRange('D3').setFormula('=SUM(D5:D)').setNumberFormat('$#,##0')
    .setFontSize(16)
    .setFontWeight('bold')
    .setFontColor(COLORS.success);
  
  // Headers
  const headers = ['Date', 'Source', 'Category', 'Amount', 'Notes', 'Celebrate!'];
  sheet.getRange('A4:F4').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  // Category dropdown
  const categoryValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["💼 Job", "💰 Side Hustle", "🎁 Gift", "💵 Refund", "📈 Investment", "🏠 Rental", "Other"])
    .build();
  
  for (let i = 5; i <= 105; i++) {
    sheet.getRange(`C${i}`).setDataValidation(categoryValidation);
    // Celebration emoji formula
    sheet.getRange(`F${i}`).setFormula(`=IF(D${i}>0,"🎉","")`);
  }
  
  // Column widths
  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 200);
  sheet.setColumnWidth(6, 80);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * EXPENSES - Visual, categorized spending
 */
function createExpensesSheet(ss, COLORS) {
  const sheet = ss.insertSheet('💸 Expenses');
  
  // Header
  sheet.getRange('A1:G1').merge()
    .setValue('💸 EXPENSE TRACKER')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.danger)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:G2').merge()
    .setValue('Track spending - awareness is power! 💪')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Daily spending limit
  sheet.getRange('A3').setValue('🎯 Daily Limit:');
  sheet.getRange('B3').setValue(50).setNumberFormat('$#,##0');
  sheet.getRange('C3').setValue('Today\'s Total:');
  sheet.getRange('D3').setFormula('=SUMIF(A:A,TODAY(),F:F)').setNumberFormat('$#,##0');
  sheet.getRange('E3').setFormula('=IF(D3<=B3,"✅ On track!","⚠️ Over budget!")')
    .setFontWeight('bold');
  
  // Headers
  const headers = ['Date', 'What', 'Category', 'Need/Want', 'Amount', 'Notes', 'Feelings'];
  sheet.getRange('A4:G4').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  // Category dropdown
  const categoryValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["🏠 Housing", "🍕 Food", "🚗 Transport", "💊 Health", "🎮 Fun", "👕 Shopping", "📱 Bills", "📚 Learning", "💝 Gifts", "Other"])
    .build();
  
  const needWantValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["✅ Need", "💭 Want", "🤔 Both"])
    .build();
  
  const feelingsValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["😊 Happy", "😐 Neutral", "😔 Regret", "🎉 Worth it!", "💸 Impulse"])
    .build();
  
  for (let i = 5; i <= 505; i++) {
    sheet.getRange(`C${i}`).setDataValidation(categoryValidation);
    sheet.getRange(`D${i}`).setDataValidation(needWantValidation);
    sheet.getRange(`G${i}`).setDataValidation(feelingsValidation);
  }
  
  // Column widths
  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 150);
  sheet.setColumnWidth(7, 100);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * DEBT PAYOFF TRACKER - Visual progress, snowball method
 */
function createDebtPayoffSheet(ss, COLORS) {
  const sheet = ss.insertSheet('📉 Debt Payoff');
  
  // Header
  sheet.getRange('A1:H1').merge()
    .setValue('📉 DEBT PAYOFF TRACKER - Snowball Method')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.primary)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:H2').merge()
    .setValue('💜 Start with smallest debt for quick wins! Each payoff = dopamine hit!')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Summary
  sheet.getRange('A3').setValue('Total Debt:');
  sheet.getRange('E3').setFormula('=SUM(E5:E)').setNumberFormat('$#,##0').setFontWeight('bold');
  sheet.getRange('A4').setValue('Total Paid:');
  sheet.getRange('E4').setFormula('=SUM(F5:F)').setNumberFormat('$#,##0').setFontColor(COLORS.success);
  
  // Headers
  const headers = ['Debt Name', 'Type', 'Interest Rate', 'Min Payment', 'Total Owed', 'Paid So Far', 'Remaining', 'Progress Bar'];
  sheet.getRange('A5:H5').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  // Type dropdown
  const typeValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["💳 Credit Card", "🎓 Student Loan", "🚗 Car Loan", "🏠 Mortgage", "🏥 Medical", "Other"])
    .build();
  
  for (let i = 6; i <= 25; i++) {
    sheet.getRange(`B${i}`).setDataValidation(typeValidation);
    sheet.getRange(`G${i}`).setFormula(`=IF(E${i}>0,E${i}-F${i},"")`).setNumberFormat('$#,##0');
    // Visual progress bar
    sheet.getRange(`H${i}`).setFormula(`=IF(E${i}>0,REPT("▓",ROUND((F${i}/E${i})*10))&REPT("░",10-ROUND((F${i}/E${i})*10)),"")`)
      .setFontFamily('Courier New')
      .setFontColor(COLORS.success);
  }
  
  // Column widths
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 150);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * SAVINGS GOALS - Visual goal tracking with pictures
 */
function createSavingsGoalsSheet(ss, COLORS) {
  const sheet = ss.insertSheet('🎯 Savings Goals');
  
  // Header
  sheet.getRange('A1:H1').merge()
    .setValue('🎯 SAVINGS GOALS - Dream Big!')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.success)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:H2').merge()
    .setValue('Visual goals = more motivation! Every dollar gets you closer! 🌟')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Summary
  sheet.getRange('A3').setValue('Total Saved:');
  sheet.getRange('F3').setFormula('=SUM(F5:F)').setNumberFormat('$#,##0')
    .setFontSize(16)
    .setFontWeight('bold')
    .setFontColor(COLORS.success);
  
  // Headers
  const headers = ['Goal', 'Emoji', 'Target Amount', 'Saved So Far', 'Remaining', 'Monthly Goal', 'Progress', 'Visual'];
  sheet.getRange('A5:H5').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  // Common goals as examples
  const sampleGoals = [
    ['Emergency Fund', '🛡️', 1000, 0, '=C6-D6', 100, '=IF(C6>0,D6/C6,0)', ''],
    ['Vacation', '✈️', 2000, 0, '=C7-D7', 150, '=IF(C7>0,D7/C7,0)', ''],
    ['New Car', '🚗', 5000, 0, '=C8-D8', 200, '=IF(C8>0,D8/C8,0)', ''],
    ['Home Down Payment', '🏠', 20000, 0, '=C9-D9', 500, '=IF(C9>0,D9/C9,0)', ''],
    ['Fun Money', '🎮', 500, 0, '=C10-D10', 50, '=IF(C10>0,D10/C10,0)', '']
  ];
  
  sheet.getRange('A6:E10').setValues(sampleGoals);
  
  for (let i = 6; i <= 25; i++) {
    // Progress bar
    sheet.getRange(`H${i}`).setFormula(`=IF(C${i}>0,REPT("⭐",ROUND(G${i}*10))&REPT("☆",10-ROUND(G${i}*10)),"")`)
      .setFontFamily('Arial')
      .setFontSize(12);
    sheet.getRange(`G${i}`).setNumberFormat('0%');
    sheet.getRange(`E${i}`).setNumberFormat('$#,##0');
  }
  
  // Celebration message
  sheet.getRange('A27:H27').merge()
    .setFormula('=IF(COUNTIF(G6:G25,">=1")>0,"🎉 CONGRATULATIONS! Goal(s) achieved! 🎉","")')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor(COLORS.success)
    .setHorizontalAlignment('center');
  
  // Column widths
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 50);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 80);
  sheet.setColumnWidth(8, 150);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * DAILY CHECK-IN - Quick, gamified daily tracking
 */
function createDailyCheckInSheet(ss, COLORS) {
  const sheet = ss.insertSheet('✅ Daily Check-In');
  
  // Header
  sheet.getRange('A1:G1').merge()
    .setValue('✅ DAILY CHECK-IN - Quick & Easy!')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.warning)
    .setFontColor(COLORS.text)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:G2').merge()
    .setValue('⏱️ Takes 30 seconds! Track daily to build your streak! 🔥')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Headers
  const headers = ['Date', 'Spent Today', 'Under Budget?', 'No-Spend Day?', 'Mood', 'Win Today', 'Tomorrow\'s Goal'];
  sheet.getRange('A3:G3').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  // Dropdowns for easy input
  const yesNoValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["✅ Yes!", "❌ No", "🤔 Close"])
    .build();
  
  const noSpendValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["🌟 Yes!", "💸 Spent"])
    .build();
  
  const moodValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(["😊 Great", "🙂 Good", "😐 Okay", "😔 Rough", "💪 Determined"])
    .build();
  
  for (let i = 4; i <= 364; i++) {
    sheet.getRange(`C${i}`).setDataValidation(yesNoValidation);
    sheet.getRange(`D${i}`).setDataValidation(noSpendValidation);
    sheet.getRange(`E${i}`).setDataValidation(moodValidation);
  }
  
  // Pre-fill dates for next 30 days
  for (let i = 0; i < 30; i++) {
    const date = new Date();
    date.setDate(date.getDate() + i);
    sheet.getRange(4 + i, 1).setValue(date).setNumberFormat('MM/dd');
  }
  
  // Column widths
  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 200);
  sheet.setColumnWidth(7, 200);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * STREAKS & REWARDS - Gamification tracker
 */
function createStreaksSheet(ss, COLORS) {
  const sheet = ss.insertSheet('🔥 Streaks');
  
  // Header
  sheet.getRange('A1:E1').merge()
    .setValue('🔥 STREAKS & REWARDS')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.primary)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  sheet.getRange('A2:E2').merge()
    .setValue('Build habits, earn rewards! 🏆')
    .setFontStyle('italic')
    .setFontColor(COLORS.secondary);
  
  // Streak Stats
  sheet.getRange('A4:B4').merge()
    .setValue('📊 Your Stats')
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  sheet.getRange('A5').setValue('Days Tracked:');
  sheet.getRange('B5').setFormula('=COUNTA(DailyCheckIn!A4:A)');
  sheet.getRange('A6').setValue('Current Streak:');
  sheet.getRange('B6').setFormula('=IF(DailyCheckIn!C4="✅ Yes!",1,0)'); // Simplified
  sheet.getRange('A7').setValue('Best Streak:');
  sheet.getRange('B7').setValue(0);
  sheet.getRange('A8').setValue('No-Spend Days:');
  sheet.getRange('B8').setFormula('=COUNTIF(DailyCheckIn!D:D,"🌟 Yes!")');
  
  // Rewards System
  sheet.getRange('A10:E10').merge()
    .setValue('🎁 REWARDS (Celebrate wins!)')
    .setFontWeight('bold')
    .setBackground(COLORS.accent)
    .setFontColor(COLORS.headerText);
  
  const rewards = [
    ['🏆 Milestone', '🎯 Goal', '🎁 Reward'],
    ['7-Day Streak', 'Track for 7 days in a row', 'Treat yourself to $10 fun!'],
    ['14-Day Streak', 'Two weeks of tracking', 'Movie night!'],
    ['30-Day Streak', 'Full month tracked', '$30 guilt-free spending!'],
    ['No-Spend Master', '5 no-spend days in a month', 'Special reward of choice!'],
    ['Debt Crusher', 'Pay off one debt completely', 'Celebration dinner!'],
    ['Goal Getter', 'Reach a savings goal', 'Reward matching amount!']
  ];
  
  sheet.getRange('A11:C17').setValues(rewards);
  sheet.getRange('A11:C11').setFontWeight('bold').setBackground(COLORS.secondary);
  
  // Badges
  sheet.getRange('A19:E19').merge()
    .setValue('🏅 BADGES EARNED')
    .setFontWeight('bold')
    .setBackground(COLORS.success)
    .setFontColor(COLORS.headerText);
  
  sheet.getRange('A20:E20').merge()
    .setValue('🌟 First Check-In  |  🔥 7-Day Streak  |  💰 First $100 Saved  |  📉 First Debt Paid')
    .setHorizontalAlignment('center');
  
  // Column widths
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 250);
  sheet.setColumnWidth(3, 250);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * CATEGORIES - Simple expense categories
 */
function createCategoriesSheet(ss, COLORS) {
  const sheet = ss.insertSheet('📂 Categories');
  
  // Header
  sheet.getRange('A1:D1').merge()
    .setValue('📂 SPENDING CATEGORIES')
    .setFontWeight('bold')
    .setFontSize(20)
    .setBackground(COLORS.calm)
    .setFontColor(COLORS.headerText)
    .setHorizontalAlignment('center');
  
  // Headers
  const headers = ['Category', 'Emoji', 'Monthly Budget', 'Spent'];
  sheet.getRange('A3:D3').setValues([headers])
    .setFontWeight('bold')
    .setBackground(COLORS.secondary);
  
  const categories = [
    ['Housing', '🏠', 1200, '=SUMIF(Expenses!C:C,"🏠 Housing",Expenses!E:E)'],
    ['Food', '🍕', 400, '=SUMIF(Expenses!C:C,"🍕 Food",Expenses!E:E)'],
    ['Transport', '🚗', 200, '=SUMIF(Expenses!C:C,"🚗 Transport",Expenses!E:E)'],
    ['Health', '💊', 100, '=SUMIF(Expenses!C:C,"💊 Health",Expenses!E:E)'],
    ['Fun', '🎮', 150, '=SUMIF(Expenses!C:C,"🎮 Fun",Expenses!E:E)'],
    ['Shopping', '👕', 100, '=SUMIF(Expenses!C:C,"👕 Shopping",Expenses!E:E)'],
    ['Bills', '📱', 150, '=SUMIF(Expenses!C:C,"📱 Bills",Expenses!E:E)'],
    ['Learning', '📚', 50, '=SUMIF(Expenses!C:C,"📚 Learning",Expenses!E:E)'],
    ['Gifts', '💝', 50, '=SUMIF(Expenses!C:C,"💝 Gifts",Expenses!E:E)'],
    ['Other', '📦', 50, '=SUMIF(Expenses!C:C,"Other",Expenses!E:E)']
  ];
  
  sheet.getRange('A4:D13').setValues(categories);
  sheet.getRange('C4:D13').setNumberFormat('$#,##0');
  
  // Total row
  sheet.getRange('A14').setValue('TOTAL');
  sheet.getRange('C14').setFormula('=SUM(C4:C13)').setFontWeight('bold');
  sheet.getRange('D14').setFormula('=SUM(D4:D13)').setFontWeight('bold');
  
  // Column widths
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 50);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 120);
  
  styleSheet(sheet, COLORS);
  
  return sheet;
}

/**
 * LINK SHEETS WITH CROSS-REFERENCES
 */
function linkSheets(ss, sheets, COLORS) {
  // Most formulas are already embedded
  // Add any additional cross-sheet logic here
}

/**
 * APPLY GENERAL STYLING
 */
function styleSheet(sheet, COLORS) {
  // Freeze headers
  sheet.setFrozenRows(sheet.getName() === '🏠 Dashboard' ? 0 : 3);
  
  // Set text styling
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
    .setFontFamily('Arial')
    .setFontSize(11)
    .setFontColor(COLORS.text);
  
  // Alternate row colors
  const lastRow = sheet.getLastRow();
  for (let i = 5; i <= lastRow; i++) {
    if (i % 2 === 0) {
      sheet.getRange(i, 1, 1, sheet.getLastColumn())
        .setBackground('#F8F9FA');
    }
  }
}

/**
 * MENU ITEM
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('💜 ADHD Budget')
    .addItem('Reset Planner', 'createADHDBudgetPlanner')
    .addItem('Add Sample Data', 'addSampleBudgetData')
    .addItem('Clear All Data', 'clearBudgetData')
    .addToUi();
}

/**
 * ADD SAMPLE DATA
 */
function addSampleBudgetData() {
  const ss = SpreadsheetApp.getActive();
  
  // Add sample income
  const incomeSheet = ss.getSheetByName('💰 Income');
  const incomeData = [
    [new Date(), 'Paycheck', '💼 Job', 3500, 'Bi-weekly salary', '🎉'],
    [new Date(), 'Freelance project', '💰 Side Hustle', 500, 'Website design', '🎉']
  ];
  incomeSheet.getRange('A5:F6').setValues(incomeData);
  
  // Add sample expenses
  const expensesSheet = ss.getSheetByName('💸 Expenses');
  const expenseData = [
    [new Date(), 'Groceries', '🍕 Food', '✅ Need', 85, 'Weekly shopping', '😊 Happy'],
    [new Date(), 'Gas', '🚗 Transport', '✅ Need', 45, 'Fill up', '😐 Neutral'],
    [new Date(), 'Coffee', '🍕 Food', '💭 Want', 6, 'Latte', '😊 Happy'],
    [new Date(), 'Netflix', '📱 Bills', '💭 Want', 15, 'Monthly', '😊 Happy']
  ];
  expensesSheet.getRange('A5:G8').setValues(expenseData);
  
  // Add sample debt
  const debtSheet = ss.getSheetByName('📉 Debt Payoff');
  const debtData = [
    ['Credit Card 1', '💳 Credit Card', '18.9%', 50, 800, 200, '', ''],
    ['Credit Card 2', '💳 Credit Card', '22.9%', 75, 1500, 300, '', ''],
    ['Student Loan', '🎓 Student Loan', '5.5%', 200, 5000, 1000, '', '']
  ];
  debtSheet.getRange('A6:H8').setValues(debtData);
  
  ss.toast('Sample data added! 💜', 'Success', 3);
}

/**
 * CLEAR ALL DATA
 */
function clearBudgetData() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  
  const response = ui.alert('Clear All Data?', 
    'This will delete all your budget data. Continue?', 
    ui.ButtonSet.YES_NO);
  
  if (response === ui.Button.YES) {
    ['💰 Income', '💸 Expenses', '📉 Debt Payoff', '🎯 Savings Goals', '✅ Daily Check-In'].forEach(name => {
      const sheet = ss.getSheetByName(name);
      if (sheet) {
        const lastRow = sheet.getLastRow();
        if (lastRow > 3) {
          sheet.getRange(4, 1, lastRow - 3, sheet.getLastColumn()).clearContent();
        }
      }
    });
    ss.toast('All data cleared! Fresh start! 🌟', 'Done', 3);
  }
}
