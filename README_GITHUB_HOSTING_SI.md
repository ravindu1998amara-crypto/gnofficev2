# GN Office System v10 – GitHub + Render Hosting

## වැදගත්
මෙය Flask + SQLite backend සහිත වෙබ් යෙදුමකි. ඒ නිසා GitHub Pages පමණක් භාවිතයෙන්
සම්පූර්ණ පද්ධතිය ක්‍රියාත්මක කළ නොහැක. GitHub repository එක source code තබාගැනීමටත්,
Render වැනි Python hosting සේවාවක් යෙදුම ධාවනය කිරීමටත් භාවිතා කරන්න.

## Deploy කිරීම
1. GitHub හි අලුත් **Private repository** එකක් සාදන්න.
2. ZIP එක Extract කර එහි ඇතුළත `GN_Office_Offline` folder එකේ අන්තර්ගතය
   (app.py, templates, static, requirements.txt, Procfile, render.yaml ආදිය)
   repository root එකට upload/push කරන්න. `instance`, `uploads`, `backups`
   තුළ ඇති සැබෑ දත්ත repository එකට upload නොකරන්න.
3. Render හි **New > Blueprint** තෝරා GitHub repository එක connect කරන්න.
4. `render.yaml` අනුව web service එක සහ persistent disk එක සාදන්න.
5. Deploy අවසන් වූ පසු Render ලබාදෙන HTTPS URL එකෙන් `/login` විවෘත කරන්න.

## දත්ත සුරැකීම
Hosted database සහ uploads `/var/data` යටතේ තබාගැනීමට `GN_DATA_DIR=/var/data`
සකසා ඇත. Render persistent disk එකක් සම්බන්ධ කර තිබිය යුතුය. Disk නැති හෝ
ephemeral hosting එකක SQLite දත්ත deploy/restart අවස්ථාවල අහිමි විය හැක.
එක් instance එකක් පමණක් භාවිතා කරන්න; මෙය PostgreSQL හෝ බහු-instance සැකසුමක් නොවේ.

## ආරක්ෂාව – සැබෑ GN දත්ත සඳහා අනිවාර්ය අවවාදය
- මෙම සංස්කරණයේ public registration මඟින් ලියාපදිංචි වන අයට Administrator ප්‍රවේශය
  ලැබෙන සැකසුම තිබේ. URL එක දන්නා ඕනෑම අයෙකුට ලියාපදිංචි විය හැකි නම් මෙය
  සැබෑ පුද්ගලික/නිල දත්ත සඳහා ආරක්ෂිත නොවේ.
- සැබෑ දත්ත upload කිරීමට පෙර public registration අක්‍රිය කිරීම හෝ ආරාධනා-පමණක්
  කිරීම, වෙන වෙනම අනුමත කළ accounts/roles, CSRF protection, HTTPS, access control,
  encrypted/offsite backups සහ ආරක්ෂක පරීක්ෂාවක් අවශ්‍යය.
- GitHub repository එක **Private** ලෙස තබන්න. Database, uploaded documents,
  backups, secrets සහ `.env` කිසිවිටෙක GitHub වෙත commit නොකරන්න.
- `GN_SECRET_KEY` Render විසින් generate කරයි. එය source code තුළ ලියන්න එපා.
- Render persistent disk සහ hosting සඳහා ගාස්තු අදාළ විය හැක.

## දේශීය Offline භාවිතය
`run_gn_offline.bat` සහ `setup_windows.bat` වෙනස් කර නැත. Hosted වෙනස්කම් දේශීය
භාවිතයේ මුල් data folder සැකසුම පවත්වාගෙන යයි.
