import { supabase } from "./supabaseClient";

// This mirrors the simple key -> JSON blob pattern the app was originally built on
// (one row per data type: "students", "teachers", "results", etc.), just backed by a
// real Postgres table (see supabase/schema.sql) instead of Claude's artifact storage.
// Because every read/write in App.jsx goes through these two functions, the rest of
// the app's code did not need to change to move to a real database.

// CBT attempts now live in their own table (exam_attempts), one row per attempt.
// App.jsx still uses the key "examAttempts"; the functions below redirect it.
const ATTEMPTS = "examAttempts";
const toRow = (a) => ({ id: a.id, student_id: a.studentId, exam_id: a.examId, data: a });

// Results now live in their own table (student_results), one row per student, subject and term.
const RESULTS = "results";

// Attendance lives in its own table (attendance_records), one row per student per day.
// The app hands over the whole list, so only rows that changed on this device are sent.
const ATTENDANCE = "attendance";
const knownStatus = new Map(); // id -> status as last read or saved by this device
let attendanceQueue = Promise.resolve(); // keeps quick taps saving in order

async function readAttendance() {
  const rows = await readRows("attendance_records");
  if (rows) rows.forEach((a) => knownStatus.set(a.id, a.status));
  return rows;
}

function saveAttendance(list) {
  attendanceQueue = attendanceQueue.then(async () => {
    const changed = list.filter((a) => knownStatus.get(a.id) !== a.status);
    if (!changed.length) return true;
    const rows = changed.map((a) => ({ id: a.id, student_id: a.studentId, day: a.date, data: a }));
    const { error } = await supabase
      .from("attendance_records").upsert(rows, { onConflict: "student_id,day" });
    if (error) {
      console.error("Storage write error for attendance:", error);
      window.alert("Attendance was NOT saved. Check your internet and tap the mark again.");
      return false;
    }
    changed.forEach((a) => knownStatus.set(a.id, a.status));
    return true;
  }).catch((e) => {
    console.error("Storage write error for attendance:", e);
    return false;
  });
  return attendanceQueue;
}

// Fee entries live in their own table (fee_entries), one row per charge or payment.
// Saving a list only adds entries this device has not seen. Deleting is done by deleteFeeRow.
const FEES = "feeLedger";
const knownFees = new Set();

async function readFees() {
  const rows = await readRows("fee_entries");
  if (rows) rows.forEach((e) => knownFees.add(e.id));
  return rows;
}

async function addFees(list) {
  const fresh = list.filter((e) => !knownFees.has(e.id));
  if (!fresh.length) return true;
  fresh.forEach((e) => knownFees.add(e.id)); // stops a quick second save sending them twice
  const rows = fresh.map((e) => ({ id: e.id, student_id: e.studentId, data: e }));
  const { error } = await supabase
    .from("fee_entries").upsert(rows, { onConflict: "id", ignoreDuplicates: true });
  if (error) {
    fresh.forEach((e) => knownFees.delete(e.id));
    console.error("Storage write error for feeLedger:", error);
    window.alert("The fee entry was NOT saved. Close and reopen the app, and check the account before entering it again.");
    return false;
  }
  return true;
}

export async function deleteFeeRow(id) {
  const { error } = await supabase.from("fee_entries").delete().eq("id", id);
  if (error) {
    console.error("Storage delete error for feeLedger:", error);
    window.alert("The fee entry was NOT deleted. Check your internet and try again.");
    return false;
  }
  return true;
}

async function readAttempts() {
  return readRows("exam_attempts");
}

async function readRows(table) {
  const all = [];
  const size = 1000; // Supabase returns at most 1000 rows per request
  for (let from = 0; ; from += size) {
    const { data, error } = await supabase
      .from(table).select("data").order("id").range(from, from + size - 1);
    if (error) {
      console.error(`Storage read error for ${table}:`, error);
      return null;
    }
    all.push(...data.map((r) => r.data));
    if (data.length < size) return all;
  }
}

// Only adds attempts that are not there yet; never changes or removes a saved score.
async function addAttempts(list) {
  if (!list.length) return true;
  const { error } = await supabase
    .from("exam_attempts").upsert(list.map(toRow), { onConflict: "id", ignoreDuplicates: true });
  if (error) {
    console.error("Storage write error for examAttempts:", error);
    return false;
  }
  return true;
}

export async function getItem(key) {
  if (key === ATTEMPTS) return readAttempts();
  if (key === RESULTS) return readRows("student_results");
  if (key === ATTENDANCE) return readAttendance();
  if (key === FEES) return readFees();
  const { data, error } = await supabase.from("app_storage").select("value").eq("key", key).maybeSingle();
  if (error) {
    console.error(`Storage read error for "${key}":`, error);
    return null;
  }
  return data ? data.value : null;
}

export async function setItem(key, value) {
  if (key === ATTEMPTS) return addAttempts(value);
  // Results are only saved one row at a time (upsertResultRow), never as a whole list.
  if (key === RESULTS) return false;
  if (key === ATTENDANCE) return saveAttendance(value);
  if (key === FEES) return addFees(value);
  const { error } = await supabase.from("app_storage").upsert({ key, value, updated_at: new Date().toISOString() });
  if (error) {
    console.error(`Storage write error for "${key}":`, error);
    return false;
  }
  return true;
}

// Adds ONE item to a list stored under `key`, inside the database in a single step,
// so several people saving at the same time never overwrite each other.
// Needs the SQL function append_to_key (see Supabase SQL Editor).
export async function appendItem(key, item) {
  if (key === ATTEMPTS) return addAttempts([item]);
  const { error } = await supabase.rpc("append_to_key", { p_key: key, p_item: item });
  if (error) {
    console.error(`Storage append error for "${key}":`, error);
    return false;
  }
  return true;
}

// Changes fields of ONE item (matched by its id) inside a list stored under `key`, in a
// single database step, so other items and other people's saves are never overwritten.
// Needs the SQL function patch_in_key.
export async function patchItem(key, id, patch) {
  const { error } = await supabase.rpc("patch_in_key", { p_key: key, p_id: id, p_patch: patch });
  if (error) {
    console.error(`Storage patch error for "${key}":`, error);
    return false;
  }
  return true;
}

// Saves ONE result row (matched by student + subject + term) in a single database step.
// Needs the SQL function save_student_result.
export async function upsertResultRow(studentId, subject, term, patch, newId) {
  const { error } = await supabase.rpc("save_student_result", {
    p_student: studentId, p_subject: subject, p_term: term, p_patch: patch, p_new_id: newId,
  });
  if (error) {
    console.error("Storage upsert error for results:", error);
    window.alert("The score was NOT saved. Check your internet and enter it again.");
    return false;
  }
  return true;
}

// Deletes ONE CBT attempt by its id.
export async function deleteAttemptRow(id) {
  const { error } = await supabase.from("exam_attempts").delete().eq("id", id);
  if (error) {
    console.error("Storage delete error for examAttempts:", error);
    return false;
  }
  return true;
}

// Replaces (or adds) ONE item, matched by its id, inside a list stored under `key`, in a single database step.
// Needs the SQL function upsert_in_key.
export async function upsertItem(key, id, item) {
  const { error } = await supabase.rpc("upsert_in_key", { p_key: key, p_id: id, p_item: item });
  if (error) {
    console.error(`Storage upsert error for "${key}":`, error);
    return false;
  }
  return true;
}

// Uploads a compressed image blob to the "photos" bucket in Supabase Storage and
// returns a public URL. Requires the bucket to exist (see supabase/storage-setup.sql).
export async function uploadPhoto(blob, folder = "photos") {
  const fileName = `${folder}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}.jpg`;
  const { error } = await supabase.storage.from("photos").upload(fileName, blob, {
    contentType: "image/jpeg",
    upsert: false,
  });
  if (error) {
    console.error("Photo upload error:", error);
    return null;
  }
  const { data } = supabase.storage.from("photos").getPublicUrl(fileName);
  return data?.publicUrl || null;
}
