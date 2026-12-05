/* Backend: Firebase (real) or Demo (in-browser, for testing: add ?demo=1).
 * Same functions in both, so the screens do not care which one is used.
 *
 * Firestore layout
 *   users/{uid}     { name, email, role: "admin"|"user", active, empCode, phone, quotNext, certNext }
 *   register/{id}   { uid, by, kind: "quotation"|"package"|"certificate", serial, createdAt, ...fields }
 */
import { FIREBASE, OWNER_EMAIL } from "./config.js?v=27";

const DEMO = new URLSearchParams(location.search).has("demo");

/* ════════════════════════ DEMO ════════════════════════ */
function demoBackend() {
  const load = () => JSON.parse(localStorage.getItem("eagle_demo") || '{"users":{},"register":[],"pw":{}}');
  const save = db => localStorage.setItem("eagle_demo", JSON.stringify(db));
  let current = null, listeners = [];
  const db0 = load();
  if (!Object.keys(db0.users).length) {
    db0.users["u_admin"] = { name: "Dr. Yasser Sallam", email: "admin@demo", role: "admin", active: true,
      empCode: "YS", phone: "0540211533", quotNext: "10100", certNext: "0042" };
    db0.pw["admin@demo"] = { uid: "u_admin", pw: "demo1234" };
    save(db0);
  }
  return {
    demo: true,
    onAuth(cb) { listeners.push(cb); setTimeout(() => cb(current), 0); },
    async signIn(email, pw) {
      const db = load(), a = db.pw[email.toLowerCase()];
      if (!a || a.pw !== pw) throw new Error("Wrong e-mail or password.");
      current = { uid: a.uid, email }; listeners.forEach(f => f(current));
    },
    async signOut() { current = null; listeners.forEach(f => f(null)); },
    async resetPassword() { },
    async changePassword(oldPw, newPw) {
      const db = load(), a = db.pw[current.email];
      if (a.pw !== oldPw) throw new Error("Current password is not correct.");
      a.pw = newPw; save(db);
    },
    async getProfile(uid) { return load().users[uid] || null; },
    async updateProfile(uid, data) { const db = load(); Object.assign(db.users[uid], data); save(db); },
    async listUsers() { const u = load().users; return Object.entries(u).map(([uid, v]) => ({ uid, ...v })); },
    async createUser(email, pw, data) {
      const db = load(); const uid = "u_" + Math.random().toString(36).slice(2, 8);
      db.users[uid] = { ...data, email: email.toLowerCase(), active: true, quotNext: "10001", certNext: "0001" };
      db.pw[email.toLowerCase()] = { uid, pw }; save(db); return uid;
    },
    async takeSerials(uid, field, start, count) {
      const db = load(); const used = start;
      db.users[uid][field] = String(+start + count).padStart(String(start).length, "0"); save(db); return used;
    },
    async addRegister(entry) { const db = load(); db.register.unshift({ id: "r" + Date.now(), ym: ymNow(), ...entry, createdAt: Date.now() }); save(db); },
    async listMyQuotations(uid, months = 6) {
      const yms = lastMonths(months), cut = Date.now() - months * 30.5 * 864e5;
      return load().register.filter(x => x.uid === uid && x.kind !== "certificate" && yms.includes(x.ym || ymOf(x.createdAt)) && x.createdAt >= cut);
    },
    async listRegister(uid, isAdmin) { const r = load().register; return isAdmin ? r : r.filter(x => x.uid === uid); },
    async clearRegister() { const db = load(); const n = db.register.length; db.register = []; save(db); return n; },
    async publishCert(no, data) { const db = load(); db.certs = db.certs || {}; db.certs[no] = { ...data, createdAt: Date.now() }; save(db); },
    async addForecast(f) { const db = load(); (db.forecasts = db.forecasts || []).push({ id: "f" + Date.now() + Math.random().toString(36).slice(2, 6), ...f, createdAt: Date.now() }); save(db); },
    async listMyForecasts(uid) { return (load().forecasts || []).filter(x => x.uid === uid); },
    async deleteForecasts(ids) { const db = load(); db.forecasts = (db.forecasts || []).filter(f => !ids.includes(f.id)); save(db); },
    async listForecastsYear(year) { return (load().forecasts || []).filter(x => x.year === year); },
    async listAccountNames() { return Object.values(load().accountNames || {}); },
    async addAccountName(key, name) { const db = load(); db.accountNames = db.accountNames || {}; if (!db.accountNames[key]) db.accountNames[key] = name; save(db); },
  };
}

/* ════════════════════════ FIREBASE ════════════════════════ */
async function firebaseBackend() {
  const { initializeApp, deleteApp } = await import("../lib/firebase-app.js");
  const A = await import("../lib/firebase-auth.js");
  const F = await import("../lib/firebase-firestore.js");
  const app = initializeApp(FIREBASE);
  const auth = A.getAuth(app);
  await A.setPersistence(auth, A.browserLocalPersistence);
  const db = F.getFirestore(app);
  return {
    demo: false,
    onAuth(cb) { A.onAuthStateChanged(auth, u => cb(u ? { uid: u.uid, email: u.email } : null)); },
    async signIn(email, pw) {
      try { await A.signInWithEmailAndPassword(auth, email.trim(), pw); }
      catch (e) { throw new Error(/invalid|wrong|not-found|credential/i.test(e.code) ? "Wrong e-mail or password." : e.message); }
    },
    async signOut() { await A.signOut(auth); },
    async resetPassword(email) { await A.sendPasswordResetEmail(auth, email.trim()); },
    async changePassword(oldPw, newPw) {
      const u = auth.currentUser;
      try { await A.reauthenticateWithCredential(u, A.EmailAuthProvider.credential(u.email, oldPw)); }
      catch { throw new Error("Current password is not correct."); }
      await A.updatePassword(u, newPw);
    },
    async getProfile(uid) {
      const s = await F.getDoc(F.doc(db, "users", uid));
      if (s.exists()) return s.data();
      const u = auth.currentUser;
      if (u && u.email && u.email.toLowerCase() === OWNER_EMAIL.toLowerCase()) {      // owner, first start
        const prof = { name: "Admin", email: u.email.toLowerCase(), role: "admin", active: true,
          empCode: "", phone: "", quotNext: "10001", certNext: "0001" };
        await F.setDoc(F.doc(db, "users", uid), prof);
        return prof;
      }
      return null;
    },
    async updateProfile(uid, data) { await F.updateDoc(F.doc(db, "users", uid), data); },
    async listUsers() {
      const q = await F.getDocs(F.collection(db, "users"));
      return q.docs.map(d => ({ uid: d.id, ...d.data() }));
    },
    async createUser(email, pw, data) {
      // a second Firebase instance, so the admin stays signed in
      const tmp = initializeApp(FIREBASE, "create-" + Date.now());
      try {
        const cred = await A.createUserWithEmailAndPassword(A.getAuth(tmp), email.trim(), pw);
        await F.setDoc(F.doc(db, "users", cred.user.uid), { ...data, email: email.trim().toLowerCase(),
          active: true, quotNext: "10001", certNext: "0001" });
        await A.signOut(A.getAuth(tmp));
        return cred.user.uid;
      } catch (e) {
        throw new Error(/email-already-in-use/.test(e.code) ? "This e-mail already has an account." :
          /weak-password/.test(e.code) ? "Password must be at least 6 characters." : e.message);
      } finally { await deleteApp(tmp); }
    },
    /* Reserve `count` numbers starting at `start` (the number the user typed)
       and store the next free one – one transaction, so nothing is given twice. */
    async takeSerials(uid, field, start, count) {
      const ref = F.doc(db, "users", uid);
      return await F.runTransaction(db, async tr => {
        const width = String(start).length;
        tr.update(ref, { [field]: String(+start + count).padStart(width, "0") });
        return start;
      });
    },
    async addRegister(entry) {
      await F.addDoc(F.collection(db, "register"), { ym: ymNow(), ...entry, createdAt: F.serverTimestamp() });
    },
    /** employee: own quotations / packages of the last `months` months (newest first) */
    async listMyQuotations(uid, months = 6) {
      const col = F.collection(db, "register");
      const yms = lastMonths(months), cut = Date.now() - months * 30.5 * 864e5;
      let snap;
      try { snap = await F.getDocs(F.query(col, F.where("uid", "==", uid), F.where("ym", "in", yms), F.limit(500))); }
      catch (e) { snap = await F.getDocs(F.query(col, F.where("uid", "==", uid), F.limit(1000))); }   // fallback
      return snap.docs.map(d => ({ id: d.id, ...d.data(),
          createdAt: d.data().createdAt?.toMillis ? d.data().createdAt.toMillis() : Date.now() }))
        .filter(r => r.kind !== "certificate" && r.createdAt >= cut)
        .sort((a, b) => b.createdAt - a.createdAt);
    },
    /** forecasts: never changed or deleted – an update is saved as a new version */
    async addForecast(f) { await F.addDoc(F.collection(db, "forecasts"), { ...f, createdAt: F.serverTimestamp() }); },
    async deleteForecasts(ids) {
      for (let i = 0; i < ids.length; i += 400) {
        const batch = F.writeBatch(db);
        ids.slice(i, i + 400).forEach(id => batch.delete(F.doc(db, "forecasts", id)));
        await batch.commit();
      }
    },
    async listMyForecasts(uid) {
      const s = await F.getDocs(F.query(F.collection(db, "forecasts"), F.where("uid", "==", uid)));
      return s.docs.map(d => ({ id: d.id, ...d.data(), createdAt: d.data().createdAt?.toMillis ? d.data().createdAt.toMillis() : Date.now() }));
    },
    async listForecastsYear(year) {          // manager
      const s = await F.getDocs(F.query(F.collection(db, "forecasts"), F.where("year", "==", year)));
      return s.docs.map(d => ({ id: d.id, ...d.data(), createdAt: d.data().createdAt?.toMillis ? d.data().createdAt.toMillis() : Date.now() }));
    },
    /** shared list of account (clinic) names, so everyone writes a name the same way */
    async listAccountNames() {
      const s = await F.getDocs(F.collection(db, "accountNames"));
      return s.docs.map(d => d.data().name).filter(Boolean);
    },
    async addAccountName(key, name) {
      try { await F.setDoc(F.doc(db, "accountNames", key), { name, createdAt: F.serverTimestamp() }); } catch (e) { /* already there */ }
    },
    /** public certificate record (only what the check page shows) – read by anyone who has the number */
    async publishCert(no, data) {
      await F.setDoc(F.doc(db, "certs", no), { ...data, createdAt: F.serverTimestamp() });
    },
    /** admin: delete every record of the register (in groups of 400) – returns how many */
    async clearRegister() {
      const col = F.collection(db, "register");
      let total = 0;
      for (;;) {
        const s = await F.getDocs(F.query(col, F.limit(400)));
        if (s.empty) return total;
        const batch = F.writeBatch(db);
        s.docs.forEach(d => batch.delete(d.ref));
        await batch.commit();
        total += s.size;
      }
    },
    async listRegister(uid, isAdmin) {
      const col = F.collection(db, "register");
      const q = isAdmin ? F.query(col, F.orderBy("createdAt", "desc"), F.limit(300))
                        : F.query(col, F.where("uid", "==", uid), F.limit(300));
      const s = await F.getDocs(q);
      const rows = s.docs.map(d => ({ id: d.id, ...d.data(),
        createdAt: d.data().createdAt?.toMillis ? d.data().createdAt.toMillis() : Date.now() }));
      return rows.sort((a, b) => b.createdAt - a.createdAt);
    },
  };
}

/* "2026-12" style month tags – lets an employee read only recent records */
function ymOf(ms) { const d = new Date(ms); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; }
function ymNow() { return ymOf(Date.now()); }
function lastMonths(n) {
  const out = [], d = new Date(); d.setDate(1);
  for (let i = 0; i <= n; i++) { out.push(ymOf(d.getTime())); d.setMonth(d.getMonth() - 1); }
  return out;
}

export async function getBackend() {
  return DEMO ? demoBackend() : await firebaseBackend();
}
