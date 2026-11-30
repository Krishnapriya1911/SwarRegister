export type Person = {
  id: string;
  name: string;
  household: string;
  category: string;
  age: string;
  phone: string;
  area: string;
  followup: string;
  notes: string;
};
export type Visit = {
  id: string;
  person: string;
  household: string;
  category: string;
  date: string;
  observation: string;
  intervention: string;
  quantity: string;
  followup: string;
  notes: string;
  photo?: string;
};
export type Task = {
  id: string;
  title: string;
  description: string;
  total: number;
  done: number;
  status: string;
  priority: string;
  due: string;
  notes?: string;
};
const seedPeople: Person[] = [
  {
    id: "SR-1042",
    name: "Sunita Devi",
    household: "HH-018",
    category: "Maternal health",
    age: "26 years",
    phone: "•••••• 4821",
    area: "Rampur East",
    followup: "2026-12-12",
    notes: "Six months pregnant",
  },
  {
    id: "SR-1043",
    name: "Ravi Kumar",
    household: "HH-024",
    category: "Child health",
    age: "18 months",
    phone: "•••••• 1730",
    area: "Rampur North",
    followup: "2026-12-07",
    notes: "Vaccination follow-up due",
  },
  {
    id: "SR-1044",
    name: "Lakshmi Rao",
    household: "HH-031",
    category: "Nutrition",
    age: "31 years",
    phone: "•••••• 2914",
    area: "Rampur West",
    followup: "2026-12-04",
    notes: "Nutrition visit scheduled",
  },
  {
    id: "SR-1045",
    name: "Asha Kumari",
    household: "HH-012",
    category: "Maternal health",
    age: "23 years",
    phone: "•••••• 5732",
    area: "Rampur East",
    followup: "2026-12-15",
    notes: "Routine check-in",
  },
  {
    id: "SR-1046",
    name: "Meera Singh",
    household: "HH-040",
    category: "Child health",
    age: "3 years",
    phone: "•••••• 8401",
    area: "Rampur South",
    followup: "2026-12-10",
    notes: "Growth monitoring",
  },
];
const seedTasks: Task[] = [
  {
    id: "T-01",
    title: "Maternal health household visits",
    description: "Visit expectant mothers and update care records.",
    total: 5,
    done: 2,
    status: "In progress",
    priority: "High",
    due: "Today",
  },
  {
    id: "T-02",
    title: "Child immunisation follow-ups",
    description: "Check vaccination cards and schedule upcoming doses.",
    total: 3,
    done: 1,
    status: "In progress",
    priority: "High",
    due: "Today",
  },
  {
    id: "T-03",
    title: "Nutrition register updates",
    description: "Record household nutrition visits for this week.",
    total: 4,
    done: 4,
    status: "Completed",
    priority: "Normal",
    due: "Today",
  },
  {
    id: "T-04",
    title: "Daily report submission",
    description: "Review and submit today’s fieldwork summary.",
    total: 1,
    done: 0,
    status: "Pending",
    priority: "Normal",
    due: "Today",
  },
];
function read<T>(key: string, initial: T): T {
  try {
    const x = localStorage.getItem("swar:" + key);
    return x ? JSON.parse(x) : initial;
  } catch {
    return initial;
  }
}
function write<T>(k: string, v: T) {
  localStorage.setItem("swar:" + k, JSON.stringify(v));
}
export const getPeople = () => read("people", seedPeople),
  savePeople = (v: Person[]) => write("people", v);
export const getVisits = () =>
    read<Visit[]>("visits", [
      {
        id: "V-2107",
        person: "Sunita Devi",
        household: "HH-018",
        category: "Maternal health",
        date: new Date().toISOString().slice(0, 10),
        observation: "Routine antenatal check-in",
        intervention: "Iron tablets",
        quantity: "30",
        followup: "2026-12-12",
        notes: "Feeling well; next checkup planned.",
      },
      {
        id: "V-2105",
        person: "Ravi Kumar",
        household: "HH-024",
        category: "Child health",
        date: new Date(Date.now() - 86400000).toISOString().slice(0, 10),
        observation: "Checked immunisation card with caregiver",
        intervention: "Vaccination follow-up scheduled",
        quantity: "",
        followup: "2026-12-07",
        notes: "Next due date reviewed together.",
      },
      {
        id: "V-2104",
        person: "Asha Kumari",
        household: "HH-012",
        category: "Maternal health",
        date: new Date(Date.now() - 86400000 * 2).toISOString().slice(0, 10),
        observation: "Routine household check-in",
        intervention: "Iron tablets",
        quantity: "30",
        followup: "2026-12-15",
        notes: "Shared approved local information.",
      },
      {
        id: "V-2103",
        person: "Meera Singh",
        household: "HH-040",
        category: "Nutrition",
        date: new Date(Date.now() - 86400000 * 3).toISOString().slice(0, 10),
        observation: "Child growth monitoring conversation",
        intervention: "Nutrition counselling",
        quantity: "",
        followup: "2026-12-10",
        notes: "Caregiver questions noted.",
      },
      {
        id: "V-2102",
        person: "Lakshmi Rao",
        household: "HH-031",
        category: "Nutrition",
        date: new Date(Date.now() - 86400000 * 4).toISOString().slice(0, 10),
        observation: "Discussed household nutrition",
        intervention: "Nutrition counselling",
        quantity: "",
        followup: "2026-12-04",
        notes: "Follow-up on next round.",
      },
      {
        id: "V-2101",
        person: "Sunita Devi",
        household: "HH-018",
        category: "Maternal health",
        date: new Date(Date.now() - 86400000 * 6).toISOString().slice(0, 10),
        observation: "Antenatal care follow-up visit",
        intervention: "Iron tablets",
        quantity: "30",
        followup: "2026-12-12",
        notes: "Synthetic demo record.",
      },
      {
        id: "V-2106",
        person: "Lakshmi Rao",
        household: "HH-031",
        category: "Nutrition",
        date: new Date().toISOString().slice(0, 10),
        observation: "Nutrition visit completed",
        intervention: "Nutrition counselling",
        quantity: "",
        followup: "2026-12-04",
        notes: "Discussed a balanced diet.",
      },
    ]),
  saveVisits = (v: Visit[]) => write("visits", v);
export const getTasks = () => read("tasks", seedTasks),
  saveTasks = (v: Task[]) => write("tasks", v);
export const getActivity = () =>
  read<{ id: string; what: string; when: string; icon: string }[]>(
    "activity",
    [],
  );
export function logActivity(what: string, icon = "•") {
  const v = getActivity();
  v.unshift({
    id: crypto.randomUUID(),
    what,
    when: new Date().toISOString(),
    icon,
  });
  write("activity", v.slice(0, 100));
}
export const getSession = () =>
  read("session", null as null | { name: string; role: string; place: string });
export function login() {
  const x = {
    name: "Priya Sharma",
    role: "ASHA Worker",
    place: "Rampur Community Health Centre",
  };
  write("session", x);
  return x;
}
export function logout() {
  localStorage.removeItem("swar:session");
}
