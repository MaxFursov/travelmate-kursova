const express = require('express');
const router = express.Router();
const passport = require('passport');
const { body, validationResult } = require('express-validator');
const User = require('../models/User');
const { isAuthenticated } = require('../middleware/auth');

// ── Validation rules ──────────────────────────────────────────────────────────
const registerValidation = [
  body('name')
    .trim()
    .notEmpty().withMessage('Name is required')
    .isLength({ min: 2, max: 100 }).withMessage('Name must be between 2 and 100 characters'),
  body('email')
    .trim()
    .normalizeEmail()
    .isEmail().withMessage('Please enter a valid email address'),
  body('password')
    .isLength({ min: 6 }).withMessage('Password must be at least 6 characters')
    .matches(/\d/).withMessage('Password must contain at least one number'),
  body('confirmPassword')
    .custom((value, { req }) => {
      if (value !== req.body.password) {
        throw new Error('Passwords do not match');
      }
      return true;
    })
];

// ── POST /auth/register ───────────────────────────────────────────────────────
router.post('/register', registerValidation, async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  const { name, email, password } = req.body;

  try {
    // Check if user already exists
    const existingUser = await User.findOne({ email: email.toLowerCase() });
    if (existingUser) {
      return res.status(400).json({ errors: [{ msg: 'An account with this email already exists.' }] });
    }

    // Create new user (password hashed via pre-save hook)
    const user = new User({ name, email, password });
    await user.save();

    // Automatically log the user in after registration
    req.login(user, (err) => {
      if (err) {
        return res.status(500).json({ error: 'Registration succeeded but auto-login failed.' });
      }
      return res.status(201).json({
        message: 'Account created successfully.',
        user: user.toJSON()
      });
    });
  } catch (err) {
    console.error('Register error:', err);
    res.status(500).json({ error: 'Server error during registration.' });
  }
});

// ── POST /auth/login ──────────────────────────────────────────────────────────
router.post('/login', [
  body('email').trim().normalizeEmail().isEmail().withMessage('Valid email is required'),
  body('password').notEmpty().withMessage('Password is required')
], (req, res, next) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  passport.authenticate('local', (err, user, info) => {
    if (err) return next(err);
    if (!user) {
      return res.status(401).json({ error: info.message || 'Invalid credentials.' });
    }
    req.login(user, (loginErr) => {
      if (loginErr) return next(loginErr);
      return res.json({
        message: 'Logged in successfully.',
        user: user.toJSON()
      });
    });
  })(req, res, next);
});

// ── POST /auth/logout ─────────────────────────────────────────────────────────
router.post('/logout', (req, res, next) => {
  req.logout((err) => {
    if (err) return next(err);
    req.session.destroy((destroyErr) => {
      if (destroyErr) {
        return res.status(500).json({ error: 'Could not destroy session.' });
      }
      res.clearCookie('connect.sid');
      res.json({ message: 'Logged out successfully.' });
    });
  });
});

// ── GET /auth/status ──────────────────────────────────────────────────────────
router.get('/status', (req, res) => {
  if (req.isAuthenticated()) {
    return res.json({ authenticated: true, user: req.user });
  }
  res.json({ authenticated: false, user: null });
});

// ── PUT /auth/profile ─────────────────────────────────────────────────────────
router.put('/profile', isAuthenticated, [
  body('name').trim().notEmpty().withMessage('Name is required')
    .isLength({ min: 2, max: 100 }).withMessage('Name must be 2–100 characters'),
  body('email').trim().normalizeEmail().isEmail().withMessage('Valid email is required'),
  body('bio').optional().isLength({ max: 500 }).withMessage('Bio cannot exceed 500 characters'),
  body('preferredCurrency').optional().isIn(['USD', 'EUR', 'UAH', 'GBP'])
], async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const { name, email, bio, preferredCurrency } = req.body;
    const user = await User.findById(req.user._id);

    if (!user) return res.status(404).json({ error: 'User not found.' });

    // Check if email is taken by another user
    if (email !== user.email) {
      const existing = await User.findOne({ email });
      if (existing) return res.status(400).json({ errors: [{ msg: 'Email already in use.' }] });
    }

    user.name = name;
    user.email = email;
    if (bio !== undefined) user.bio = bio;
    if (preferredCurrency) user.preferredCurrency = preferredCurrency;

    await user.save();
    res.json({ message: 'Profile updated successfully.', user: user.toJSON() });
  } catch (err) {
    console.error('Profile update error:', err);
    res.status(500).json({ error: 'Server error updating profile.' });
  }
});

// ── PUT /auth/change-password ─────────────────────────────────────────────────
router.put('/change-password', isAuthenticated, [
  body('currentPassword').notEmpty().withMessage('Current password is required'),
  body('newPassword').isLength({ min: 6 }).withMessage('New password must be at least 6 characters')
    .matches(/\d/).withMessage('New password must contain at least one number'),
  body('confirmNewPassword').custom((value, { req }) => {
    if (value !== req.body.newPassword) throw new Error('Passwords do not match');
    return true;
  })
], async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const user = await User.findById(req.user._id);
    const isMatch = await user.comparePassword(req.body.currentPassword);
    if (!isMatch) {
      return res.status(400).json({ errors: [{ msg: 'Current password is incorrect.' }] });
    }
    user.password = req.body.newPassword;
    await user.save();
    res.json({ message: 'Password changed successfully.' });
  } catch (err) {
    console.error('Change password error:', err);
    res.status(500).json({ error: 'Server error changing password.' });
  }
});

// ── DELETE /auth/account ──────────────────────────────────────────────────────
router.delete('/account', isAuthenticated, async (req, res) => {
  try {
    await User.findByIdAndDelete(req.user._id);
    req.logout((err) => {
      if (err) console.error('Logout after delete error:', err);
    });
    res.json({ message: 'Account deleted successfully.' });
  } catch (err) {
    console.error('Delete account error:', err);
    res.status(500).json({ error: 'Server error deleting account.' });
  }
});

module.exports = router;
