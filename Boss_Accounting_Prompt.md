# MSX Tennis Accounting Automation Prompt

Use this prompt with Claude to automate your weekly accounting. Copy and paste it into Claude, then provide the information it asks for.

---

## The Prompt

I need help automating the MSX Tennis racquets department weekly revenue accounting.

**Here's how the process works:**

1. I provide you with a **date range** (e.g., "May 19-25, 2026")
2. You pull clinic data from the **Google Calendar** for that week
3. For each clinic event, you extract:
   - Clinic name (or person's name for private lessons)
   - Coach initials
   - Number of signups
4. You map each clinic to the correct **revenue category** using the pricing table below
5. You calculate: **Signups × Price per Person = Revenue**
6. You sum revenue by category
7. You output an **Excel sheet** (or summary table) ready for me to enter into our master accounting sheet

**What I'll provide:**
- Access to our Google Calendar ("MSX Tennis Program")
- The pricing table (below)
- The revenue categories (below)
- The date range I want to account for

---

## Revenue Categories & Pricing (2026)

### 1. Private Lessons
- Director: $100/hr private, $55/hr semi-private, $55/30min private
- Head Pro: $95/hr private, $50/hr semi-private, $50/30min private
- Assistant Pro: $95/hr private, $50/hr semi-private, $50/30min private

### 2. Private Lesson Packages
- Family Plan 5-hour: $450
- Family Plan 10-hour: $850

### 3. Women's Clinics
- Pre-Season Spring Clinics (all levels): $50/day
- Women's Bootcamp: $50/day
- Women's Evening Clinic: $50/session
- Women's Thirsty Point Play: $38/session
- Women's Interclub Teams: $380 + $50 seasonal

### 4. Men's Clinics
- Men's Doubles Clinic: $50/session
- Thursday Evening Men's Team Clinic: $50/session
- Men's Interclub Teams (FCTL): $380 + $50 seasonal
- Good Ol' Boys League: Annual fee

### 5. Mixed/Adult Clinics
- BYOC (Build Your Own Clinic): $50 (1.5 hrs) or $35 (1 hr)
- Cardio Tennis: $30/session
- Singles Clinic: $30/session
- Advanced Singles Clinic: $40/session
- Offense/Defense Clinic: $38/session
- Point Play Clinic: $38/session
- Beginner/Advanced Beginner Point Play: $38/session
- Live Ball Clinic: $38/session

### 6. Junior Clinics
- Spring Pre-Season (all ages): $35/day
- Summer Main Season (daily clinics): $35/day
- High Performance: $45/day
- Junior Pre-Team: $30/day or $120/week
- Junior Team: $120/week or $500/season
- Tennis Games & Drills (9-12): $75/day or $300/week
- Fall Season (all ages): $35/day

### 7. Events & Tournaments
- Club Championships (Women's/Men's Doubles): $45/player
- Junior Club Championships: $20/player
- Adults' Doubles In-House League: $25/season
- Up & Down the River: Free (no revenue)

### 8. Pickleball (if applicable)
- Beginner/Intermediate Clinic: $40/clinic
- Advanced Clinic: $40/clinic
- Open Play: Free
- League: (pricing TBD)

---

## Calendar Event Format

Events on our calendar follow this structure:
```
[Clinic Name/Person Name(s)] ([Coach Initials]) [# signups]
```

**Examples:**
- "Women's Clinic 3.0+ (AC) 5 signups"
- "Men's Doubles Clinic (OZ) 4 signups"
- "Junior Clinic - Green Ball (AN) 8 signups"
- "John Smith & Jane Doe (AC) 2 signups" (for private lessons)

---

## Important Flags

When you encounter these, please flag them:
- ⚠️ **No signups listed** — I'll need to verify attendance manually
- ⚠️ **Weather cancellation** — Don't include in revenue (I'll handle make-ups separately)
- ⚠️ **Walk-in notation** — May need manual billing adjustment
- ⚠️ **Cancellation** — May need refund processing
- ⚠️ **Junior packages** — Track by hours used, not per-session

---

## What I Want as Output

Please provide:

1. **Summary table by category** showing:
   - Category name
   - Number of clinics/events
   - Total signups/attendance
   - Total revenue for that category

2. **Detailed breakdown** (optional) with each clinic/event listed:
   - Clinic name
   - Date
   - Signups
   - Price per person
   - Total revenue

3. **Any flags** you encounter (missing data, cancellations, etc.)

4. **Excel file** (if possible) formatted so I can paste into my master accounting sheet

---

## How to Use This

1. Copy this entire prompt
2. Paste it into Claude
3. Tell Claude: "I want to run weekly accounting for [DATE RANGE]. Here's my setup..."
4. Provide the date range
5. Give Claude access to your Google Calendar (or share the events from that week)
6. Claude will pull the data and output the revenue summary

---

## Questions for Claude

When you give Claude this prompt, also specify:

- **Date range:** "Run accounting for May 19-25, 2026"
- **Calendar access:** Share your Google Calendar or list the events manually
- **Output format:** "Please give me a summary table + detailed breakdown + Excel file"

---

**Save this prompt** and use it every week to automate your accounting. It should save you 30-45 minutes per week.
