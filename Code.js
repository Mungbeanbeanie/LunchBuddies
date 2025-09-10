/**
 * This is the function that makes groups every other week
 */
function everyOtherWeek() {
  const props = PropertiesService.getScriptProperties();
  const lastRun = props.getProperty("lastRun");

  const today = new Date();

  const lastRunDate = new Date(lastRun);
  const diffDays = Math.floor((today - lastRunDate) / (1000 * 60 * 60 * 24));

  if (diffDays >= 14) {
    createLunchGroups();
    props.setProperty("lastRun", today.toISOString());
  }
}


/**
 * This is the main function to create lunch groups and send out emails
 */
function createLunchGroups() {
  //Basic config
  const sheetName = 'Form Responses 1';
  const groupSizeMin = 4;
  const groupSizeMax = 5;
  const emailSubject = "You've been matched! Meet your lunch buddies :) "

  //Data extract
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log(`Error: Sheet "${sheetName}" not found.`);
    SpreadsheetApp.getUi().alert(`Error: Sheet "${sheetName}" not found. Please check the sheetName variable in the script.`);
    return;
  }

  const dataRange = sheet.getDataRange();
  const allData = dataRange.getValues();
  const headers = allData.shift();

  //Convert data into array of objects
  const people = allData.map(row => {
    return {
      name: row[1],
      email: row[2],
      phone: row[3],
      insta: row[4]
    };
  });

  //Randomize and create groups
  const shuffledPeople = shuffleArray(people);
  const groups = createOptimalGroups(shuffledPeople, groupSizeMin, groupSizeMax);

  //Send emails
  sendGroupEmails(groups, emailSubject);
  Logger.log('Emails have been sent to all groups.');
}

/**
  * Shuffles an array using the Fisher-Yates algorithm
  * input: the array to shuffle
  * output: the shuffled array
  */
function shuffleArray(array) {
  let currentIndex = array.length, randomIndex;
  while (currentIndex != 0) {
    randomIndex = Math.floor(Math.random() * currentIndex);
    currentIndex--;
    [array[currentIndex], array[randomIndex]] = [array[randomIndex], array[currentIndex]];
  }
  return array;
}

/**
 * Creates optimally sized groups (4-5 people)
 * input: the array of people to group, minimum group size, and maximum group size
 * output: the array of groups
 */
function createOptimalGroups(peopleArray, min, max) {
  const groups = [];
  let people = [...peopleArray];

  while (people.length >= min) {
    let groupSize = Math.floor(Math.random() * (max - min + 1)) + min;
    if (people.length < groupSize + min && people.length > max ) {
      //avoid a small leftover group
      groupSize = Math.ceil(people.length / 2);
    } else if (people.length < groupSize) {
      groupSize = people.length;
    }

    const newGroup = people.splice(0, groupSize);
    groups.push(newGroup);
  }

  if (people.length > 0) {
    people.forEach((person, index) => {
      groups[index % groups.length].push(person);
    });
  }
  return groups;
}

/**
 * Sends formatted email to each group
 * input: array of groups, subject line
 */
function sendGroupEmails(groups,subject) {
  groups.forEach((group, index) => {
    const groupNumber = index + 1

    //recipient list
    const recipients = group.map(person => person.email).join(',');

    let emailBody = `Hello Lunch Buddies Group #${groupNumber}!<br><br>`;
    emailBody += "This is your group for the next two weeks! Please try to schedule at least one meal in the next two weeks. If you don't think you'll like who's in your group, please don't flake and still try to eat with everyone. We can be mature adults lol.<br>";
    emailBody += "<b>Your group members: </b><br>";
    emailBody += "<ul>";

    group.forEach(person => {
      emailBody += `<li><b>${person.name}</b><ul>`;
      emailBody += `<li>Email: ${person.email}</li>`;
      emailBody += `<li>Phone: ${person.phone}</li>`;
      emailBody += `<li>Instagram: ${person.insta}</li>`;
      emailBody += `</ul></li><br>`;
    });

    emailBody += "</ul>";
    emailBody += "Whoever is first in the list above is responsible for either making a message group chat or insta group chat to organize when everyone is free to meet. If the first person in the list is you, congrats! That means it's your j*b. If this applies to you, please do it asap :)<br>";

    emailBody += "<br>Warm regards,<br>";
    emailBody += "Bot Michael<br>";

    MailApp.sendEmail({
      to: recipients,
      subject: `${subject} (Group #${groupNumber})`,
      htmlBody: emailBody
    });

    Logger.log(`Email sent to Group #${groupNumber} with recipients: ${recipients}`);

    })

}









