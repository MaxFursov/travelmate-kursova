const express = require('express');
const router = express.Router();
const { body, validationResult } = require('express-validator');
const Destination = require('../models/Destination');
const Trip = require('../models/Trip');
const { isAuthenticated } = require('../middleware/auth');

router.use(isAuthenticated);

// ── GET /api/destinations/:id ─────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const destination = await Destination.findById(req.params.id).populate('trip');
    if (!destination) return res.status(404).json({ error: 'Destination not found.' });

    // Verify ownership via trip
    if (destination.trip.owner.toString() !== req.user._id.toString()) {
      return res.status(403).json({ error: 'Access denied.' });
    }

    res.json({ destination });
  } catch (err) {
    console.error('Get destination error:', err);
    res.status(500).json({ error: 'Failed to fetch destination.' });
  }
});

// ── PUT /api/destinations/:id ─────────────────────────────────────────────────
router.put('/:id', [
  body('city').optional().trim().notEmpty().withMessage('City cannot be empty'),
  body('country').optional().trim().notEmpty().withMessage('Country cannot be empty')
], async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const destination = await Destination.findById(req.params.id).populate('trip');
    if (!destination) return res.status(404).json({ error: 'Destination not found.' });

    if (destination.trip.owner.toString() !== req.user._id.toString()) {
      return res.status(403).json({ error: 'Access denied.' });
    }

    Object.assign(destination, req.body);
    await destination.save();

    res.json({ message: 'Destination updated.', destination });
  } catch (err) {
    console.error('Update destination error:', err);
    res.status(500).json({ error: 'Failed to update destination.' });
  }
});

module.exports = router;
