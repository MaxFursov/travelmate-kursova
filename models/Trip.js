const mongoose = require('mongoose');

const tripSchema = new mongoose.Schema({
  title: {
    type: String,
    required: [true, 'Trip title is required'],
    trim: true,
    minlength: [2, 'Title must be at least 2 characters'],
    maxlength: [200, 'Title cannot exceed 200 characters']
  },
  description: {
    type: String,
    default: '',
    maxlength: [2000, 'Description cannot exceed 2000 characters']
  },
  country: {
    type: String,
    required: [true, 'Country is required'],
    trim: true
  },
  city: {
    type: String,
    required: [true, 'City is required'],
    trim: true
  },
  startDate: {
    type: Date,
    required: [true, 'Start date is required']
  },
  endDate: {
    type: Date,
    required: [true, 'End date is required']
  },
  type: {
    type: String,
    enum: ['vacation', 'business', 'adventure', 'cultural', 'backpacking'],
    default: 'vacation'
  },
  status: {
    type: String,
    enum: ['draft', 'upcoming', 'active', 'completed'],
    default: 'draft'
  },
  budget: {
    total: { type: Number, default: 0 },
    currency: { type: String, default: 'USD', enum: ['USD', 'EUR', 'UAH', 'GBP'] },
    breakdown: {
      accommodation: { planned: { type: Number, default: 0 }, actual: { type: Number, default: 0 } },
      transport:     { planned: { type: Number, default: 0 }, actual: { type: Number, default: 0 } },
      food:          { planned: { type: Number, default: 0 }, actual: { type: Number, default: 0 } },
      activities:    { planned: { type: Number, default: 0 }, actual: { type: Number, default: 0 } },
      other:         { planned: { type: Number, default: 0 }, actual: { type: Number, default: 0 } }
    }
  },
  destinations: [{ type: mongoose.Schema.Types.ObjectId, ref: 'Destination' }],
  owner: {
    type: mongoose.Schema.Types.ObjectId,
    ref: 'User',
    required: [true, 'Trip must have an owner']
  },
  createdAt: { type: Date, default: Date.now },
  updatedAt: { type: Date, default: Date.now }
});

// Update `updatedAt` before each save
tripSchema.pre('save', function(next) {
  this.updatedAt = new Date();
  next();
});

// Virtual: number of days
tripSchema.virtual('durationDays').get(function() {
  if (!this.startDate || !this.endDate) return 0;
  const diff = this.endDate - this.startDate;
  return Math.ceil(diff / (1000 * 60 * 60 * 24));
});

// Ensure virtuals are serialized
tripSchema.set('toJSON', { virtuals: true });
tripSchema.set('toObject', { virtuals: true });

module.exports = mongoose.model('Trip', tripSchema);
