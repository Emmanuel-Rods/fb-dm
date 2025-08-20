import fs from "fs";
import xlsx from "xlsx";
import puppeteer from "puppeteer";

let results = [];
let resultsWorkbook;
let resultsSheet;

//read config
const config = JSON.parse(fs.readFileSync("config.json", "utf-8"));

//reading from the file
const workbook = xlsx.readFile(config.file.input_file_path);

const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];

const jsonData = xlsx.utils.sheet_to_json(sheet, { header: 1 });

const facebookPages = jsonData
  .slice(1)
  .map((row) => row[config.file.data_column - 1])
  .filter((value) => value !== null && value !== undefined && value !== "");

fs.writeFileSync(
  "output.json",
  JSON.stringify(facebookPages, null, 2),
  "utf-8"
);

// If results.xlsx already exists, load it
if (fs.existsSync("results.xlsx")) {
  resultsWorkbook = xlsx.readFile("results.xlsx");
  resultsSheet = resultsWorkbook.Sheets["Results"];
  results = xlsx.utils.sheet_to_json(resultsSheet); // load old results
} else {
  resultsWorkbook = xlsx.utils.book_new();
}

const { username, password, host, port } = config.proxy;

let chromeArgs = ["--start-maximized"];

async function delay(ms) {
  return new Promise((res) => setTimeout(res, ms));
}

async function run() {
  //proxy
  if (config.proxy.username) {
    chromeArgs.push(`--proxy-server=http://${host}:${port}`);
    console.log("via proxy");
  }

  const browser = await puppeteer.launch({
    headless: config.browser.headless,
    executablePath: config.browser.chrome_path,
    userDataDir: config.browser.chrome_profile_path,
    args: chromeArgs,
    defaultViewport: null,
  });

  //load the cookies
  const cookiesString = fs.readFileSync(`cookies.json`, "utf-8");
  const cookies = JSON.parse(cookiesString);
  await browser.setCookie(...cookies);

  const page = await browser.newPage();

  //proxy
  if (config.proxy.username) {
    await page.authenticate({
      username: username,
      password: password,
    });
  }

  for (let i = 0; i < facebookPages.length; i++) {
    await page.goto(facebookPages[i]);
    await delay(config.profile_delay); // profile delay

    //scrolling
    const maxPosts = config.max_post_scrolls;
    let currentPost = 1;

    while (currentPost <= maxPosts) {
      const post = await page.$(`[aria-posinset="${currentPost}"]`);

      if (!post) {
        console.log("Reached the bottom, no more posts.");
        break;
      }

      // await post.scrollIntoViewIfNeeded();
      await page.evaluate(
        (el) => el.scrollIntoView({ behavior: "smooth", block: "center" }),
        post
      );

      console.log(`Scrolled to post ${currentPost}`);

      await delay(config.scroll_delay); // delay between posts

      //check if button is there
      const button = await post.$('[aria-label="Send message"][role="button"]');
      if (button) {
        console.log(`Found send message button on ${currentPost}, clicking...`);
        await button.click();
        await delay(5000);
        break;
      }
      //ends here
      currentPost++;
    }

    if (currentPost > maxPosts) {
      console.log(`Stopped after scrolling ${maxPosts} posts.`);
    }

    await delay(3000);
    let dmSent = await checkChatAndClose(page);
    saveResult(facebookPages[i], dmSent);
  }

  //update the cookies

  if (config.auto_update_cookies) {
    let newCookies = await browser.cookies();
    if (newCookies.length > 0) {
      fs.writeFileSync(`cookies.json`, JSON.stringify(newCookies, null, 2));
    }
  }

  delay(1000);
  await browser.close();
}

run();

async function checkChatAndClose(page) {
  try {
    const inChat = await page.$('[aria-label="Chat settings"]');
    if (!inChat) {
      console.log("Not in chat.");
      return false;
    }

    // Count messages
    const messages = await page.$$('[data-scope="messages_table"]');
    if (messages.length > 2) {
      console.log("Has Automated message");
    } else {
      console.log("Does not have Automated message");
    }

    // Close the chat
    const closeBtn = await page.$('[aria-label="Close chat"]');
    if (closeBtn) {
      await page.evaluate((el) => el.click(), closeBtn);
      console.log("Chat closed.");
    }

    return messages.length > 2;
  } catch (error) {
    console.log(`Error while handling chats : ${error}`);
  }
}

function saveResult(page, dmSent) {
  results.push({
    page,
    messageStatus: dmSent ? "I" : "X",
  });

  resultsSheet = xlsx.utils.json_to_sheet(results);

  resultsWorkbook.SheetNames = resultsWorkbook.SheetNames.filter(
    (name) => name !== "Results"
  );
  resultsWorkbook.Sheets["Results"] = resultsSheet;
  resultsWorkbook.SheetNames.push("Results");

  xlsx.writeFile(resultsWorkbook, "results.xlsx");

  console.log(` Saved: ${page} -> ${dmSent ? "I" : "X"}`);
}
