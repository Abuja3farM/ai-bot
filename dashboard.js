import express from "express";
import fs from "fs";

const app = express();
const PORT = 3000;
const USERS_FILE = "./users.json";

app.use(express.json());
app.use(express.static("public"));

function loadUsers() {
  if (!fs.existsSync(USERS_FILE)) return {};
  return JSON.parse(fs.readFileSync(USERS_FILE));
}

function saveUsers(data) {
  fs.writeFileSync(USERS_FILE, JSON.stringify(data, null, 2));
}

// جلب كل المستخدمين
app.get("/api/users", (req, res) => {
  res.json(loadUsers());
});

// إضافة / تحديث اشتراك
app.post("/api/sub", (req, res) => {
  const { id, days, plan } = req.body;
  const users = loadUsers();

  const d = new Date();
  d.setDate(d.getDate() + days);

  users[id] = {
    plan,
    expiresAt: d.toISOString().slice(0, 10)
  };

  saveUsers(users);
  res.json({ success: true });
});

// حذف مستخدم
app.delete("/api/user/:id", (req, res) => {
  const users = loadUsers();
  delete users[req.params.id];
  saveUsers(users);
  res.json({ success: true });
});

app.listen(PORT, () => {
  console.log(`📊 Dashboard running on http://localhost:${PORT}`);
});
