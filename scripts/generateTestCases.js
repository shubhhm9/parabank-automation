const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

const testCases = [
  {
    'Test Case ID': 'TC_001',
    'Feature': 'User Registration',
    'Scenario': 'Successfully register a new account',
    'Given': 'I navigate to the ParaBank homepage',
    'When': 'I click on the Register link AND fill in the registration form with valid details AND submit the form',
    'Then': 'I should see a registration success message',
    'Test Data': 'firstName=Test, lastName=Automation, address=123 Main St, city=New York, state=NY, zip=10001, phone=5551234567, ssn=123456789, username=testuser_<timestamp>, password=Test@1234',
    'Expected Result': 'Account created successfully message is displayed',
    'Priority': 'High',
    'Status': 'Automated'
  },
  {
    'Test Case ID': 'TC_002',
    'Feature': 'User Login',
    'Scenario': 'Successfully sign in with a registered account',
    'Given': 'A registered account exists',
    'When': 'I enter valid username and password AND click Log In',
    'Then': 'I should be redirected to the account overview page',
    'Test Data': 'username=testuser_<timestamp>, password=Test@1234',
    'Expected Result': 'User is logged in and Account Services panel is visible',
    'Priority': 'High',
    'Status': 'Automated'
  },
  {
    'Test Case ID': 'TC_003',
    'Feature': 'Account Balance',
    'Scenario': 'Verify account balance is displayed after login',
    'Given': 'User is logged in',
    'When': 'I navigate to Account Overview page',
    'Then': 'Account balance should be displayed and printed to console',
    'Test Data': 'N/A (uses registered account)',
    'Expected Result': 'Account balance table is visible with amount values',
    'Priority': 'High',
    'Status': 'Automated'
  },
  {
    'Test Case ID': 'TC_004',
    'Feature': 'User Registration',
    'Scenario': 'Register with missing required fields',
    'Given': 'I navigate to the ParaBank homepage',
    'When': 'I click Register and submit the form with empty fields',
    'Then': 'Validation error messages should be displayed',
    'Test Data': 'All fields empty',
    'Expected Result': 'Required field errors are shown for each mandatory field',
    'Priority': 'Medium',
    'Status': 'Manual'
  },
  {
    'Test Case ID': 'TC_005',
    'Feature': 'User Login',
    'Scenario': 'Login with invalid credentials',
    'Given': 'I navigate to the ParaBank homepage',
    'When': 'I enter invalid username and password AND click Log In',
    'Then': 'An error message should be displayed',
    'Test Data': 'username=invalid_user, password=WrongPass',
    'Expected Result': 'Error: "The username and password could not be verified"',
    'Priority': 'High',
    'Status': 'Manual'
  },
  {
    'Test Case ID': 'TC_006',
    'Feature': 'User Registration',
    'Scenario': 'Register with an already existing username',
    'Given': 'A user with the username already exists',
    'When': 'I attempt to register with the same username',
    'Then': 'An error message about duplicate username should appear',
    'Test Data': 'Duplicate username',
    'Expected Result': 'Error message: "This username already exists"',
    'Priority': 'Medium',
    'Status': 'Manual'
  },
  {
    'Test Case ID': 'TC_007',
    'Feature': 'User Login',
    'Scenario': 'Logout from the application',
    'Given': 'User is logged in',
    'When': 'I click on the Log Out link',
    'Then': 'User should be redirected to the homepage and session ended',
    'Test Data': 'N/A',
    'Expected Result': 'User is on the homepage and the Log Out link is no longer visible',
    'Priority': 'Medium',
    'Status': 'Automated'
  },
  {
    'Test Case ID': 'TC_008',
    'Feature': 'User Registration',
    'Scenario': 'Password and confirm password mismatch',
    'Given': 'I navigate to the registration page',
    'When': 'I enter different values in Password and Confirm Password fields',
    'Then': 'Validation error should be shown',
    'Test Data': 'password=Test@1234, confirmPassword=Different@1234',
    'Expected Result': 'Error: "Passwords did not match"',
    'Priority': 'Medium',
    'Status': 'Manual'
  }
];

function generateExcel() {
  const reportsDir = path.join(__dirname, '..', 'reports');
  if (!fs.existsSync(reportsDir)) {
    fs.mkdirSync(reportsDir, { recursive: true });
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(testCases);

  // Column widths
  ws['!cols'] = [
    { wch: 12 }, { wch: 22 }, { wch: 45 }, { wch: 40 },
    { wch: 70 }, { wch: 55 }, { wch: 60 }, { wch: 50 },
    { wch: 12 }, { wch: 12 }
  ];

  XLSX.utils.book_append_sheet(wb, ws, 'Test Cases');

  const outputPath = path.join(reportsDir, 'ParaBank_Test_Cases.xlsx');
  XLSX.writeFile(wb, outputPath);
  console.log(`Test cases Excel file generated: ${outputPath}`);
}

generateExcel();
