// Supabase-Projekt "umfrage-aktivitaeten". URL und Publishable Key sind öffentlich gedacht;
// die Tabelle ist gesperrt, Zugriff nur über die Funktionen submit_antwort / admin_antworten.
const SUPABASE_URL = "https://bducligzredygagssvwq.supabase.co";
const SUPABASE_KEY = "sb_publishable_IEmWNrEtRw65kVFgzlqFUg__AsVmi8-";

async function rpc(fn, body) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${fn}`, {
    method: "POST",
    headers: { "Content-Type": "application/json", apikey: SUPABASE_KEY },
    body: JSON.stringify(body)
  });
  const text = await res.text();
  const data = text ? JSON.parse(text) : null;
  if (res.status === 401) throw new Error("Falsches Passwort (nach 5 Fehlversuchen 15 Minuten gesperrt)");
  if (res.status === 429) throw new Error("Zu viele Fehlversuche – Login 15 Minuten gesperrt");
  if (!res.ok) throw new Error((data && data.message) || "Serverfehler " + res.status);
  return data;
}

const ACTIVITIES = [
  "Mario Kart", "UNO", "Jassen", "Monopoly", "Fifa", "Flip Seven", "MTG",
  "Super Smash", "Schach", "Stadt-Land-Vollpfosten", "Poker/Blackjack",
  "Phase 10", "Imposter", "Töggelikasten", "Tischtennis"
];
