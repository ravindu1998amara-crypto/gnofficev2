-- Schema snapshot for reference. app.py applies safe migrations at startup.
CREATE INDEX idx_persons_family ON persons(family_id);
CREATE INDEX idx_persons_name ON persons(full_name);
CREATE TABLE app_settings (
            key TEXT PRIMARY KEY, value TEXT NOT NULL
        );
CREATE TABLE audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            action TEXT NOT NULL,
            entity TEXT NOT NULL,
            entity_id INTEGER,
            details TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
CREATE TABLE documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ref_no TEXT NOT NULL UNIQUE,
            doc_type TEXT NOT NULL,
            subject TEXT NOT NULL,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            family_id INTEGER REFERENCES families(id) ON DELETE SET NULL,
            received_date TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Pending',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        , direction TEXT NOT NULL DEFAULT 'ලැබුණු ලිපිය', sender_receiver TEXT DEFAULT '', sent_date TEXT DEFAULT '', due_date TEXT DEFAULT '', file_name TEXT DEFAULT '', stored_name TEXT DEFAULT '');
CREATE TABLE families (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            family_no TEXT NOT NULL UNIQUE,
            address TEXT NOT NULL,
            area TEXT DEFAULT '',
            head_person_id INTEGER,
            registered_on TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Active',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
CREATE TABLE institutions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            institution_type TEXT NOT NULL,
            name TEXT NOT NULL,
            address TEXT NOT NULL,
            contact_person TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            email TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Active',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
CREATE TABLE persons (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            family_id INTEGER NOT NULL REFERENCES families(id) ON DELETE RESTRICT,
            full_name TEXT NOT NULL,
            name_english TEXT DEFAULT '',
            dob TEXT DEFAULT '',
            sex TEXT DEFAULT '',
            relationship TEXT DEFAULT '',
            civil_status TEXT DEFAULT '',
            occupation TEXT DEFAULT '',
            education TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            nic TEXT DEFAULT '',
            whatsapp TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Resident',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        , residence_type TEXT DEFAULT 'ස්ථිර පදිංචි', residence_id INTEGER REFERENCES residences(id),
            child_school_status TEXT DEFAULT '', child_school_name TEXT DEFAULT '', child_grade TEXT DEFAULT '',
            child_special_education TEXT DEFAULT '', child_guardian TEXT DEFAULT '', child_welfare_needs TEXT DEFAULT '',
            disability_status TEXT NOT NULL DEFAULT 'නැත', disability_type TEXT DEFAULT '', disability_id_card TEXT DEFAULT '',
            disability_allowance TEXT DEFAULT '', disability_support_needs TEXT DEFAULT '', disability_equipment TEXT DEFAULT '',
            disability_caregiver TEXT DEFAULT '');
CREATE TABLE residence_stays (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            residence_id INTEGER NOT NULL REFERENCES residences(id) ON DELETE RESTRICT,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            person_name TEXT NOT NULL,
            phone TEXT DEFAULT '',
            arrival_date TEXT DEFAULT '',
            departure_date TEXT DEFAULT '',
            reason TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Living',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
CREATE TABLE residences (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            residence_no TEXT NOT NULL UNIQUE,
            residence_type TEXT NOT NULL,
            address TEXT NOT NULL,
            area TEXT DEFAULT '',
            owner_name TEXT DEFAULT '',
            owner_phone TEXT DEFAULT '',
            room_count INTEGER DEFAULT 0,
            status TEXT NOT NULL DEFAULT 'Active',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
CREATE TABLE tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            task_type TEXT DEFAULT 'සාමාන්‍ය රාජකාරිය',
            due_date TEXT DEFAULT '',
            priority TEXT NOT NULL DEFAULT 'මධ්‍යම',
            status TEXT NOT NULL DEFAULT 'කළ යුතුයි',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );

CREATE INDEX idx_persons_nic ON persons(nic);
CREATE INDEX idx_persons_phone ON persons(phone);
