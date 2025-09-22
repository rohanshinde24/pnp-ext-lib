# 📦 PnP Extension Library Transfer Guide

## 🚀 **Method 1: Git Clone (Recommended)**

### **On New PC:**

```bash
# 1. Clone the repository
git clone [your-git-repo-url] pnp-ext-lib

# 2. Navigate to project
cd pnp-ext-lib

# 3. Install dependencies
npm install

# 4. Build the project
npm run build

# 5. Test locally
gulp serve
```

## 📁 **Method 2: Complete Folder Transfer**

### **What to Transfer:**

```
pnp-ext-lib/
├── src/                          # ✅ Source code
├── config/                       # ✅ Configuration files
├── package.json                  # ✅ Dependencies
├── package-lock.json             # ✅ Lock file
├── tsconfig.json                 # ✅ TypeScript config
├── gulpfile.js                   # ✅ Build script
├── .git/                         # ✅ Git history (if using git)
└── node_modules/                 # ❌ Don't transfer (reinstall)
```

### **Steps:**

1. **Zip the project** (excluding node_modules):

   ```bash
   # On current PC
   cd /Users/rohanshinde/Documents/Advancement
   zip -r pnp-ext-lib.zip pnp-ext-lib -x "pnp-ext-lib/node_modules/*"
   ```

2. **Transfer to new PC** via:

   - USB drive
   - Cloud storage (OneDrive, Google Drive, etc.)
   - Email (if small enough)
   - Network share

3. **On new PC:**

   ```bash
   # Extract the zip
   unzip pnp-ext-lib.zip

   # Navigate to project
   cd pnp-ext-lib

   # Install dependencies
   npm install

   # Build the project
   npm run build
   ```

## 🔧 **Method 3: NPM Package (Advanced)**

### **Create NPM Package:**

```bash
# 1. Update package.json
npm version patch

# 2. Build for production
npm run build

# 3. Pack the library
npm pack

# 4. This creates: search-ext-lib-0.0.1.tgz
```

### **Install on New PC:**

```bash
# Install from local package
npm install /path/to/search-ext-lib-0.0.1.tgz

# Or install from Git
npm install git+https://github.com/your-username/your-repo.git
```

## ✅ **Verification Steps**

### **After Transfer:**

```bash
# 1. Check if everything is installed
npm list

# 2. Build the project
npm run build

# 3. Test locally
gulp serve

# 4. Check for errors
npm run test
```

## 🐛 **Common Issues & Solutions**

### **Issue 1: Node Version Mismatch**

```bash
# Check Node version
node --version

# Install correct version (if needed)
nvm install 18.19.1
nvm use 18.19.1
```

### **Issue 2: Missing Dependencies**

```bash
# Clear cache and reinstall
rm -rf node_modules package-lock.json
npm install
```

### **Issue 3: Build Errors**

```bash
# Clean and rebuild
npm run clean
npm run build
```

### **Issue 4: TypeScript Errors**

```bash
# Check TypeScript version
npx tsc --version

# Reinstall TypeScript
npm install typescript@latest
```

## 📋 **Pre-Transfer Checklist**

- [ ] All source code is committed to Git
- [ ] package.json is up to date
- [ ] No sensitive data in code
- [ ] Build works on current PC
- [ ] Tests pass
- [ ] Documentation is updated

## 🚀 **Post-Transfer Checklist**

- [ ] Dependencies installed successfully
- [ ] Build completes without errors
- [ ] Local development server starts
- [ ] All tests pass
- [ ] Git history is preserved
- [ ] Can deploy to SharePoint

## 💡 **Pro Tips**

1. **Use .gitignore** to exclude node_modules
2. **Document Node version** in README
3. **Use npm ci** instead of npm install for production
4. **Keep package-lock.json** for consistent installs
5. **Test on clean environment** before transferring
