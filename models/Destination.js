const mongoose = require('mongoose');

const destinationSchema = new mongoose.Schema({
  city: {
    type: String,
    required: [true, 'City is required'],
    trim: true
  },
  country: {
    type: String,
    required: [true, 'Country is required'],
    trim: true
  },
  arrivalDate: {
    type: Date
  },
  departureDate: {
    type: Date
  },
  accommodation: {
    type: String,
    trim: true,
    default: ''
  },
  notes: {
    type: String,
    default: '',
    maxlength: [1000, 'Notes cannot exceed 1000 characters']
  },
  trip: {
    type: mongoose.Schema.Types.ObjectId,
    ref: 'Trip',
    required: [true, 'Destination must belong to a trip']
  }
}, {
  timestamps: true
});

module.exports = mongoose.model('Destination', destinationSchema);
