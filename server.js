const http = require("http");
const fs = require("fs");
const path = require("path");
const readline = require("readline");
const { Document, Packer, Paragraph } = require("docx");


const fileSavedHTML = `
<!DOCTYPE html>
<html lang="en">
<head>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/7.0.1/css/all.min.css" />

  <style>
    body {
      background: #f3f4f6;
      font-family: Arial, sans-serif;
      display: flex;
      justify-content: center;
      align-items: center;
      height: 100vh;
      margin: 0;
    }

    .success-box {
      background: #fff;
      padding: 30px 40px;
      border-radius: 16px;
      box-shadow: 0 4px 12px rgba(0,0,0,0.1);
      text-align: center;
      animation: fadeIn 0.6s ease-in-out;
    }

    .tick {
      font-size: 60px;
      color: #16a34a; 
      margin-bottom: 10px;
    }

    h1 {
      margin: 0;
      color: #111827;
      font-size: 28px;
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: scale(0.95); }
      to   { opacity: 1; transform: scale(1); }
    }

    .my-icon {
      color: green;
      font-size: 50px; /* you can increase if you want */
    }

  </style>
</head>
<body>

  <div class="success-box">
    <h1>File Saved Successfully!</h1><i class="fa-solid fa-square-check my-icon"></i>
    <h3>Check Your Folder<h3/>
    
  </div>

</body>
</html>
`;

const copyFileHTML = `

<!DOCTYPE html>
<html lang="en">
<head>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/7.0.1/css/all.min.css" />

  <style>
    body {
      background: #f3f4f6;
      font-family: Arial, sans-serif;
      display: flex;
      justify-content: center;
      align-items: center;
      height: 100vh;
      margin: 0;
    }

    .success-box {
      background: #fff;
      padding: 30px 40px;
      border-radius: 16px;
      box-shadow: 0 4px 12px rgba(0,0,0,0.1);
      text-align: center;
      animation: fadeIn 0.6s ease-in-out;
    }

    .tick {
      font-size: 60px;
      color: #16a34a; 
      margin-bottom: 10px;
    }

    h1 {
      margin: 0;
      color: #111827;
      font-size: 28px;
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: scale(0.95); }
      to   { opacity: 1; transform: scale(1); }
    }

    .my-icon {
      color: green;
      font-size: 50px; /* you can increase if you want */
    }

  </style>
</head>
<body>

  <div class="success-box">
    <h1>File Copied Successfully!</h1><i class="fa-solid fa-square-check my-icon"></i>
    <h3>Check Your Folder and Find backup.txt file<h3/>
    
  </div>

</body>
</html>

`;

const deleteFileHTML = `
  <!DOCTYPE html>
<html lang="en">
<head>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/7.0.1/css/all.min.css" />

  <style>
    body {
      background: #f3f4f6;
      font-family: Arial, sans-serif;
      display: flex;
      justify-content: center;
      align-items: center;
      height: 100vh;
      margin: 0;
    }

    .success-box {
      background: #fff;
      padding: 30px 40px;
      border-radius: 16px;
      box-shadow: 0 4px 12px rgba(0,0,0,0.1);
      text-align: center;
      animation: fadeIn 0.6s ease-in-out;
    }

    .tick {
      font-size: 60px;
      color: #16a34a; 
      margin-bottom: 10px;
    }

    h1 {
      margin: 0;
      color: #111827;
      font-size: 28px;
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: scale(0.95); }
      to   { opacity: 1; transform: scale(1); }
    }

    .my-icon {
      color: green;
      font-size: 50px; /* you can increase if you want */
    }

  </style>
</head>
<body>

  <div class="success-box">
    <h1>userdata.text File Deleted Successfully!</h1><i class="fa-solid fa-square-cross my-icon"></i>
    <h3>You Can Check Your Folder<h3/>
    
  </div>

</body>
</html>
`



function createDocx(text, callback) {
  const doc = new Document({
    sections: [{ children: [new Paragraph({text : text, spacing: {after: 20}})] }]
  });

  Packer.toBuffer(doc).then((buffer) => {
    fs.writeFile("userdata.docx", buffer, callback);
  });
}

// --- Create Server ---
const server = http.createServer((req, res) => {

  // Serve HTML Form
  if (req.url === "/" && req.method === "GET") {
    const form = fs.readFileSync("./form.html", "utf-8");
    res.writeHead(200, { "Content-Type": "text/html" });
    return (
        res.end(form)
    );
  }

  // Save Form Data
  if (req.url === "/save" && req.method === "POST") {
    let body = "";
    req.on("data", chunk => body += chunk);
    req.on("end", () => {
      fs.writeFile("userdata.txt", body, (err) => {
        if (err) return res.end("Error saving data");
        res.end(fileSavedHTML);
      });
    });
    return;
  }

  if (req.url === "/read-data") {
    fs.readFile("userdata.txt", "utf-8", (err, data) => {
      if (err) return res.end("No data found");
      res.end(data);
    });
    return;
  }


  if (req.url === "/download-docx") {
    fs.readFile("userdata.txt", "utf-8", (err, data) => {
      if (err) return res.end("No data found");

      createDocx(data, () => {
        const file = fs.readFileSync("userdata.docx");
        res.writeHead(200, {
          "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          "Content-Disposition": "attachment; filename=userdata.docx"
        });
        res.end(file);
      });
    });
    return;
  }


  if (req.url === "/copy-file") {
    fs.copyFile("userdata.txt", "backup.txt", (err) => {
      if (err) return res.end("File not found to copy");
      res.end(copyFileHTML);
    });
    return;
  }

  if (req.url === "/delete-file") {
    fs.unlink("userdata.txt", (err) => {
      if (err) return res.end("File not found to delete");
      res.end(deleteFileHTML);
    });
    return;
  }


  if (req.url === "/rename-file") {
    res.end("Check terminal to rename the file!");

    const rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout
    });

    rl.question("Enter new filename (without extension): ", (newName) => {
      fs.rename("userdata.txt", `${newName}.txt`, (err) => {
        if (err) console.log("File not found to rename");
        else console.log("File renamed successfully!");
        rl.close();
      });
    });
    return;
  }

});

server.listen(3000, () => {
  console.log("Server running on http://localhost:3000");
});
