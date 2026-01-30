import express from "express";
import dotenv from "dotenv";
import fs from "fs";
import { google } from "googleapis";

dotenv.config();
const app = express();

const SCOPES = [
  "https://www.googleapis.com/auth/calendar",
  "https://www.googleapis.com/auth/drive.readonly",
  "https://www.googleapis.com/auth/documents.readonly"
];

function getOAuthClient() {
  return new google.auth.OAuth2(
    process.env.GOOGLE_CLIENT_ID,
    process.env.GOOGLE_CLIENT_SECRET,
    process.env.GOOGLE_REDIRECT_URI
  );
}

app.get("/auth/google", (req, res) => {
  const client = getOAuthClient();
  const url = client.generateAuthUrl({
    access_type: "offline",
    prompt: "consent",
    scope: SCOPES
  });
  res.redirect(url);
});

app.get("/auth/google/callback", async (req, res) => {
  const code = req.query.code;
  if (!code) return res.status(400).send("Missing code");

  const client = getOAuthClient();
  const { tokens } = await client.getToken(code);

  fs.writeFileSync("tokens.json", JSON.stringify(tokens, null, 2));
  res.send("OAuth successful. tokens.json saved.");
});
const PORT = process.env.PORT || 3000;

app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
app.get("/create-meet", async (req, res) => {
    try {
      const tokens = JSON.parse(fs.readFileSync("tokens.json", "utf-8"));
  
      const client = getOAuthClient();
      client.setCredentials({
        refresh_token: tokens.refresh_token
      });
  
      const calendar = google.calendar({ version: "v3", auth: client });
  
      const start = new Date(Date.now() + 2 * 60 * 1000).toISOString(); // 2 min from now
      const end = new Date(Date.now() + 32 * 60 * 1000).toISOString();  // 30 min meeting
  
      const event = await calendar.events.insert({
        calendarId: "primary",
        conferenceDataVersion: 1,
        requestBody: {
          summary: "Transcript Test Meeting",
          start: { dateTime: start },
          end: { dateTime: end },
          conferenceData: {
            createRequest: {
              requestId: `req-${Date.now()}`
            }
          }
        }
      });
  
      const meetLink =
        event.data.conferenceData.entryPoints.find(e => e.entryPointType === "video").uri;
  
      res.json({
        meetLink,
        eventId: event.data.id
      });
    } catch (err) {
      console.error(err);
      res.status(500).send(err.message);
    }
  });
  
  app.get("/fetch-latest-transcript", async (req, res) => {
    try {
      const tokens = JSON.parse(fs.readFileSync("tokens.json", "utf-8"));
  
      const client = getOAuthClient();
      client.setCredentials({
        refresh_token: tokens.refresh_token
      });
  
      const drive = google.drive({ version: "v3", auth: client });
  
      const filesRes = await drive.files.list({
        q: "mimeType='application/vnd.google-apps.document' and name contains 'Transcript'",
        fields: "files(id, name, createdTime)"
      });
  
      if (!filesRes.data.files.length) {
        return res.json({ message: "No transcript found yet" });
      }
  
      const latest = filesRes.data.files.sort(
        (a, b) => new Date(b.createdTime) - new Date(a.createdTime)
      )[0];
  
      const docs = google.docs({ version: "v1", auth: client });
      const doc = await docs.documents.get({ documentId: latest.id });
  
      let text = "";
      doc.data.body.content.forEach(c => {
        c.paragraph?.elements?.forEach(e => {
          if (e.textRun) text += e.textRun.content;
        });
      });
  
      res.json({
        documentName: latest.name,
        createdTime: latest.createdTime,
        transcript: text.trim()
      });
    } catch (err) {
      console.error(err);
      res.status(500).send(err.message);
    }
  });
  