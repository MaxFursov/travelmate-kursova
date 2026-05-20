const express = require('express');
const router = express.Router();
const { body, param, validationResult } = require('express-validator');
const Trip = require('../models/Trip');
const Destination = require('../models/Destination');
const { isAuthenticated } = require('../middleware/auth');

// All trip routes require authentication
router.use(isAuthenticated);

// ── Validation helpers ────────────────────────────────────────────────────────
const tripValidation = [
  body('title').trim().notEmpty().withMessage('Trip title is required')
    .isLength({ max: 200 }).withMessage('Title cannot exceed 200 characters'),
  body('country').trim().notEmpty().withMessage('Country is required'),
  body('city').trim().notEmpty().withMessage('City is required'),
  body('startDate').isISO8601().withMessage('Valid start date is required'),
  body('endDate').isISO8601().withMessage('Valid end date is required')
    .custom((endDate, { req }) => {
      if (new Date(endDate) <= new Date(req.body.startDate)) {
        throw new Error('End date must be after start date');
      }
      return true;
    }),
  body('type').optional().isIn(['vacation', 'business', 'adventure', 'cultural', 'backpacking']),
  body('status').optional().isIn(['draft', 'upcoming', 'active', 'completed']),
  body('budget.total').optional().isNumeric().withMessage('Budget must be a number'),
  body('budget.currency').optional().isIn(['USD', 'EUR', 'UAH', 'GBP'])
];

// ── GET /api/trips ────────────────────────────────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const filter = { owner: req.user._id };

    // Optional status filter
    if (req.query.status && ['draft', 'upcoming', 'active', 'completed'].includes(req.query.status)) {
      filter.status = req.query.status;
    }

    const trips = await Trip.find(filter)
      .populate('destinations')
      .sort({ createdAt: -1 });

    res.json({ trips, count: trips.length });
  } catch (err) {
    console.error('Get trips error:', err);
    res.status(500).json({ error: 'Failed to fetch trips.' });
  }
});

// ── POST /api/trips ───────────────────────────────────────────────────────────
router.post('/', tripValidation, async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const tripData = {
      ...req.body,
      owner: req.user._id
    };

    const trip = new Trip(tripData);
    await trip.save();

    res.status(201).json({ message: 'Trip created successfully.', trip });
  } catch (err) {
    console.error('Create trip error:', err);
    res.status(500).json({ error: 'Failed to create trip.' });
  }
});

// ── GET /api/trips/:id ────────────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const trip = await Trip.findOne({ _id: req.params.id, owner: req.user._id })
      .populate('destinations');

    if (!trip) return res.status(404).json({ error: 'Trip not found.' });

    res.json({ trip });
  } catch (err) {
    console.error('Get trip error:', err);
    res.status(500).json({ error: 'Failed to fetch trip.' });
  }
});

// ── PUT /api/trips/:id ────────────────────────────────────────────────────────
router.put('/:id', tripValidation, async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const trip = await Trip.findOneAndUpdate(
      { _id: req.params.id, owner: req.user._id },
      { ...req.body, updatedAt: new Date() },
      { new: true, runValidators: true }
    ).populate('destinations');

    if (!trip) return res.status(404).json({ error: 'Trip not found.' });

    res.json({ message: 'Trip updated successfully.', trip });
  } catch (err) {
    console.error('Update trip error:', err);
    res.status(500).json({ error: 'Failed to update trip.' });
  }
});

// ── DELETE /api/trips/:id ─────────────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    const trip = await Trip.findOneAndDelete({ _id: req.params.id, owner: req.user._id });

    if (!trip) return res.status(404).json({ error: 'Trip not found.' });

    // Clean up related destinations
    await Destination.deleteMany({ trip: req.params.id });

    res.json({ message: 'Trip deleted successfully.' });
  } catch (err) {
    console.error('Delete trip error:', err);
    res.status(500).json({ error: 'Failed to delete trip.' });
  }
});

// ── POST /api/trips/:id/destinations ─────────────────────────────────────────
router.post('/:id/destinations', [
  body('city').trim().notEmpty().withMessage('City is required'),
  body('country').trim().notEmpty().withMessage('Country is required'),
  body('arrivalDate').optional().isISO8601().withMessage('Valid arrival date required'),
  body('departureDate').optional().isISO8601().withMessage('Valid departure date required')
], async (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) {
    return res.status(400).json({ errors: errors.array() });
  }

  try {
    const trip = await Trip.findOne({ _id: req.params.id, owner: req.user._id });
    if (!trip) return res.status(404).json({ error: 'Trip not found.' });

    const destination = new Destination({
      ...req.body,
      trip: trip._id
    });
    await destination.save();

    trip.destinations.push(destination._id);
    await trip.save();

    res.status(201).json({ message: 'Destination added.', destination });
  } catch (err) {
    console.error('Add destination error:', err);
    res.status(500).json({ error: 'Failed to add destination.' });
  }
});

// ── DELETE /api/trips/:id/destinations/:destId ────────────────────────────────
router.delete('/:id/destinations/:destId', async (req, res) => {
  try {
    const trip = await Trip.findOne({ _id: req.params.id, owner: req.user._id });
    if (!trip) return res.status(404).json({ error: 'Trip not found.' });

    const destination = await Destination.findOneAndDelete({
      _id: req.params.destId,
      trip: req.params.id
    });

    if (!destination) return res.status(404).json({ error: 'Destination not found.' });

    // Remove from trip's destinations array
    trip.destinations = trip.destinations.filter(
      d => d.toString() !== req.params.destId
    );
    await trip.save();

    res.json({ message: 'Destination removed.' });
  } catch (err) {
    console.error('Remove destination error:', err);
    res.status(500).json({ error: 'Failed to remove destination.' });
  }
});

module.exports = router;
