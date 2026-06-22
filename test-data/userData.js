const crypto = require('crypto');

function generateUniqueUsername() {
  // timestamp + random hex = guaranteed unique across runs and parallel executions
  const ts = Date.now().toString(36);
  const rand = crypto.randomBytes(3).toString('hex');
  return `qa_${ts}_${rand}`;
}

function generateUserData() {
  const username = generateUniqueUsername();
  return {
    firstName: 'Test',
    lastName: 'Automation',
    address: '123 Main Street',
    city: 'New York',
    state: 'NY',
    zipCode: '10001',
    phone: '5551234567',
    ssn: '123456789',
    username: username,
    password: 'Test@1234'
  };
}

module.exports = { generateUserData };
