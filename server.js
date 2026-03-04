const express = require('express');
const session = require('express-session');
const MongoStore = require('connect-mongo').default || require('connect-mongo');
const path = require('path');
const mongoose = require('mongoose');
const fs = require('fs');
require('dotenv').config();

const app = express();
const PORT = process.env.PORT || 3000;

// --- Database Configuration (MongoDB or Local File fallback) ---
const MONGODB_URI = process.env.MONGODB_URI;
const USERS_FILE = path.join(__dirname, 'data', 'users.json');

// Mongoose Schema
const userSchema = new mongoose.Schema({
    username: { type: String, required: true, unique: true },
    password: { type: String, required: true },
    role: { type: String, default: 'user' },
    name: { type: String, required: true },
    contact: { type: String, required: true },
    expiry: { type: String, default: '' }
});
const User = MONGODB_URI ? mongoose.model('User', userSchema) : null;

if (MONGODB_URI) {
    mongoose.connect(MONGODB_URI)
        .then(async () => {
            console.log('MongoDB is connected!');
            // 최고 관리자 계정 기본 세팅 (없을 경우)
            const adminExists = await User.findOne({ username: 'admin' });
            if (!adminExists) {
                await User.create({
                    username: 'admin',
                    password: 'password123',
                    role: 'admin',
                    name: '최고 관리자',
                    contact: '-',
                    expiry: '2099-12-31'
                });
            }
        })
        .catch(err => console.error('MongoDB connection error:', err));
} else {
    console.log('MONGODB_URI is not set. Using local users.json file as fallback.');
}

app.use(express.urlencoded({ extended: true }));
app.use(express.json());

// --- Session Configuration ---
const sessionConfig = {
    secret: process.env.SESSION_SECRET || 'analyzer-super-secret-key',
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 * 24 } // 1일 유지
};

// MongoDB가 연결된 경우 세션 저장소를 MongoDB로 설정 (Vercel 환경 지원)
if (MONGODB_URI) {
    sessionConfig.store = MongoStore.create({ mongoUrl: MONGODB_URI });
}

app.use(session(sessionConfig));

// 정적 파일 라우팅
app.use(express.static(path.join(__dirname, 'public')));

// 미들웨어
function requireAuth(req, res, next) {
    if (req.session.user) next();
    else res.redirect('/login');
}
function requireAdmin(req, res, next) {
    if (req.session.user && req.session.user.role === 'admin') next();
    else res.status(403).send('관리자만 접근할 수 있습니다.');
}

// ----------------------------------------------------
// 페이지 라우팅
// ----------------------------------------------------
app.get('/', requireAuth, (req, res) => res.sendFile(path.join(__dirname, 'views', 'dashboard.html')));
app.get('/login', (req, res) => {
    if (req.session.user) return res.redirect('/');
    res.sendFile(path.join(__dirname, 'views', 'login.html'));
});
app.get('/signup', (req, res) => {
    if (req.session.user) return res.redirect('/');
    res.sendFile(path.join(__dirname, 'views', 'signup.html'));
});
app.get('/admin', requireAdmin, (req, res) => res.sendFile(path.join(__dirname, 'views', 'admin.html')));


// ----------------------------------------------------
// 데이터베이스 추상화 헬퍼
// ----------------------------------------------------
async function findUser(username) {
    if (MONGODB_URI) return await User.findOne({ username });
    const users = JSON.parse(fs.readFileSync(USERS_FILE, 'utf8') || '[]');
    return users.find(u => u.username === username);
}

async function getAllUsers() {
    if (MONGODB_URI) return await User.find({}, '-password');
    const users = JSON.parse(fs.readFileSync(USERS_FILE, 'utf8') || '[]');
    return users.map(u => { delete u.password; return u; });
}

async function createUser(userData) {
    if (MONGODB_URI) {
        await User.create(userData);
    } else {
        const users = JSON.parse(fs.readFileSync(USERS_FILE, 'utf8') || '[]');
        users.push(userData);
        fs.writeFileSync(USERS_FILE, JSON.stringify(users, null, 2));
    }
}

async function updateUserExpiry(username, expiry) {
    if (MONGODB_URI) {
        await User.updateOne({ username }, { expiry });
    } else {
        const users = JSON.parse(fs.readFileSync(USERS_FILE, 'utf8') || '[]');
        const idx = users.findIndex(u => u.username === username);
        if (idx !== -1) {
            users[idx].expiry = expiry;
            fs.writeFileSync(USERS_FILE, JSON.stringify(users, null, 2));
        }
    }
}

async function deleteUserDb(username) {
    if (MONGODB_URI) {
        await User.deleteOne({ username });
    } else {
        let users = JSON.parse(fs.readFileSync(USERS_FILE, 'utf8') || '[]');
        users = users.filter(u => u.username !== username);
        fs.writeFileSync(USERS_FILE, JSON.stringify(users, null, 2));
    }
}

// ----------------------------------------------------
// API 라우팅
// ----------------------------------------------------
app.post('/api/signup', async (req, res) => {
    try {
        const { username, password, name, contact } = req.body;
        if (!username || !password || !name || !contact) return res.status(400).json({ success: false, message: '모든 정보를 입력해주세요.' });

        const existingUser = await findUser(username);
        if (existingUser) return res.status(400).json({ success: false, message: '이미 사용 중인 아이디입니다.' });

        await createUser({ username, password, name, contact, role: 'user', expiry: '' });
        res.json({ success: true });
    } catch (err) {
        console.error(err);
        res.status(500).json({ success: false, message: '서버 오류가 발생했습니다.' });
    }
});

app.post('/api/login', async (req, res) => {
    try {
        const { username, password } = req.body;
        const user = await findUser(username);

        if (user && user.password === password) {
            if (user.role !== 'admin') {
                if (!user.expiry) return res.status(403).json({ success: false, message: '관리자의 승인(사용기간 설정)을 대기 중입니다.' });
                const today = new Date().toISOString().split('T')[0];
                if (user.expiry < today) return res.status(403).json({ success: false, message: '사용 기간이 만료되었습니다. 관리자에게 문의하세요.' });
            }

            req.session.user = { username: user.username, role: user.role };
            res.json({ success: true, redirect: user.role === 'admin' ? '/admin' : '/' });
        } else {
            res.status(401).json({ success: false, message: '아이디 또는 비밀번호가 잘못되었습니다.' });
        }
    } catch (err) {
        res.status(500).json({ success: false, message: 'Server error' });
    }
});

app.post('/api/logout', (req, res) => {
    req.session.destroy();
    res.json({ success: true });
});

app.get('/api/users', requireAdmin, async (req, res) => {
    try {
        const users = await getAllUsers();
        res.json(users);
    } catch (err) {
        res.status(500).json({ success: false });
    }
});

app.put('/api/users/:username/expiry', requireAdmin, async (req, res) => {
    try {
        const { username } = req.params;
        const { expiry } = req.body;
        await updateUserExpiry(username, expiry);
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ success: false });
    }
});

app.delete('/api/users/:username', requireAdmin, async (req, res) => {
    try {
        const { username } = req.params;
        if (username === 'admin') return res.status(400).json({ success: false, message: '기본 관리자는 삭제할 수 없습니다.' });

        await deleteUserDb(username);
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ success: false });
    }
});

// Vercel Serverless를 위한 Export
module.exports = app;

// 로컬 구동용 Listener
if (require.main === module) {
    app.listen(PORT, () => {
        console.log(`Server is running at http://localhost:${PORT}`);
    });
}
