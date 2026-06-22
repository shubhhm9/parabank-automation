@auth
Feature: ParaBank Account Registration and Login

  Background:
    Given I navigate to the ParaBank homepage

  @signup
  Scenario: Successfully register a new account
    When I click on the "Register" link
    And I fill in the registration form with valid details
    And I submit the registration form
    Then I should see a registration success message

  @signin
  Scenario: Successfully sign in with a registered account
    When I click on the "Register" link
    And I fill in the registration form with valid details
    And I submit the registration form
    And I log out of the application
    And I sign in with the registered credentials
    Then I should be logged in successfully
    And I should see the account balance on the overview page

  @balance
  Scenario: Verify account balance is displayed after login
    When I click on the "Register" link
    And I fill in the registration form with valid details
    And I submit the registration form
    And I log out of the application
    And I sign in with the registered credentials
    Then I should see the account balance on the overview page
    And I print the account balance to the console
