const mongoose = require('mongoose');

const itineraryItemSchema = new mongoose.Schema({
  trip: {
    type: mongoose.Schema.Types.ObjectId,
    ref: 'Trip',
    required: [true, 'Itinerary item must belong to a trip']
  },
  day: {
    type: Number,
    required: [true, 'Day number is required'],
    min: [1, 'Day must be at least 1']
  },
  date: {
    type: Date
  },
  time: {
    type: String,
    trim: true
  },
  activity: {
    type: String,
    required: [true, 'Activity description is required'],
    trim: true,
    maxlength: [500, 'Activity cannot exceed 500 characters']
  },
  location: {
    type: String,
    trim: true,
    default: ''
  },
  notes: {
    type: String,
    default: '',
    maxlength: [1000, 'Notes cannot exceed 1000 characters']
  },
  category: {
    type: String,
    enum: ['transport', 'accommodation', 'food', 'sightseeing', 'activity', 'other'],
    default: 'other'
  }
}, {
  timestamps: true
});

// Index for faster queries by trip + day
itineraryItemSchema.index({ trip: 1, day: 1 });

module.exports = mongoose.model('ItineraryItem', itineraryItemSchema);
