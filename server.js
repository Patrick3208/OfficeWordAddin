var https = require("https");
var fs = require("fs");
var path = require("path");

var ROOT = __dirname;
var CERT = path.join(__dirname, "localhost.crt");
var KEY = path.join(__dirname, "localhost.key");

var MIME = {
  ".html": "text/html; charset=utf-8",
  ".js":   "application/javascript; charset=utf-8",
  ".css":  "text/css; charset=utf-8",
  ".png":  "image/png",
  ".xml":  "application/xml; charset=utf-8",
  ".json": "application/json; charset=utf-8",
};

https.createServer({
  cert: fs.readFileSync(CERT),
  key:  fs.readFileSync(KEY),
}, function (req, res) {
  var filePath = req.url.split("?")[0];
  if (filePath === "/") filePath = "/taskpane.html";

  var fullPath = path.join(ROOT, filePath);
  if (fullPath.indexOf(ROOT) !== 0) { res.writeHead(403); res.end("Forbidden"); return; }

  fs.readFile(fullPath, function (err, data) {
    if (err) { res.writeHead(404); res.end("Not Found"); return; }
    var ext = path.extname(fullPath).toLowerCase();
    res.writeHead(200, {
      "Content-Type": MIME[ext] || "application/octet-stream",
      "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
    });
    res.end(data);
  });
}).listen(5001, function () {
  console.log("Word Add-in: https://localhost:5001");
});
