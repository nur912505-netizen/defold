import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import Database from "better-sqlite3";
import session from "express-session";
import dotenv from "dotenv";

dotenv.config();

const app = express();
const PORT = 3000;
const db = new Database("medcontrol.db");

// Initialize Database
db.exec(`
  CREATE TABLE IF NOT EXISTS employees (
    id TEXT PRIMARY KEY,
    name TEXT,
    department TEXT,
    updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS daily_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    employee_id TEXT,
    check_type TEXT, -- 'pre' or 'post'
    pressure TEXT,
    pulse INTEGER,
    temp REAL,
    alcohol REAL,
    timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
    log_date DATE DEFAULT (DATE('now'))
  );
`);

app.use(express.json({ limit: '50mb' }));
app.use(
  session({
    secret: process.env.SESSION_SECRET || "med-secret",
    resave: false,
    saveUninitialized: false,
    cookie: {
      secure: true,
      sameSite: "none",
      httpOnly: true,
    },
  })
);

// Mock User for no-auth mode
const MOCK_USER = { displayName: "Администратор", email: "admin@medcontrol.local" };

app.get("/api/user", (req, res) => {
  res.json(MOCK_USER);
});

app.post("/api/logout", (req, res) => {
  res.json({ success: true });
});

const isAuthenticated = (req: express.Request, res: express.Response, next: express.NextFunction) => {
  next();
};

// Data Routes
app.post("/api/employees/upload", isAuthenticated, (req, res) => {
  const { employees } = req.body; // Array of { id, name, department }
  
  const deleteOld = db.prepare("DELETE FROM employees");
  const insert = db.prepare("INSERT INTO employees (id, name, department) VALUES (?, ?, ?)");
  
  const transaction = db.transaction((data) => {
    deleteOld.run();
    for (const emp of data) {
      insert.run(emp.id, emp.name, emp.department);
    }
  });
  
  transaction(employees);
  res.json({ success: true, count: employees.length });
});

app.post("/api/logs/upload", isAuthenticated, (req, res) => {
  const { logs, date } = req.body; // logs: Array of { employee_id, check_type, pressure, pulse, temp, alcohol }
  
  const insert = db.prepare(`
    INSERT INTO daily_logs (employee_id, check_type, pressure, pulse, temp, alcohol, log_date)
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `);
  
  const transaction = db.transaction((data, logDate) => {
    // Optional: delete existing logs for this date if re-uploading
    db.prepare("DELETE FROM daily_logs WHERE log_date = ?").run(logDate);
    for (const log of data) {
      insert.run(log.employee_id, log.check_type, log.pressure, log.pulse, log.temp, log.alcohol, logDate);
    }
  });
  
  transaction(logs, date);
  res.json({ success: true, count: logs.length });
});

app.get("/api/report", isAuthenticated, (req, res) => {
  const date = req.query.date as string || new Date().toISOString().split('T')[0];
  
  const allEmployees = db.prepare("SELECT * FROM employees").all();
  const logs = db.prepare("SELECT * FROM daily_logs WHERE log_date = ?").all(date);
  
  const report = allEmployees.map((emp: any) => {
    const empLogs = (logs as any[]).filter(l => l.employee_id === emp.id);
    return {
      ...emp,
      logs: empLogs
    };
  });
  
  res.json({
    date,
    totalEmployees: allEmployees.length,
    checkedIn: new Set((logs as any[]).map(l => l.employee_id)).size,
    data: report
  });
});

async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    app.use(express.static("dist"));
    app.get("*", (req, res) => res.sendFile(path.resolve("dist/index.html")));
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
