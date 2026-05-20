/**
 * Authentication & Authorization middleware
 * Practical work #6 style
 */

/**
 * Ensure the request comes from an authenticated user.
 * Responds with 401 JSON if not authenticated.
 */
const isAuthenticated = (req, res, next) => {
  if (req.isAuthenticated()) {
    return next();
  }
  // If it's an API request return JSON, otherwise redirect to login
  if (req.originalUrl.startsWith('/api/')) {
    return res.status(401).json({ error: 'Authentication required. Please log in.' });
  }
  return res.redirect('/login.html');
};

/**
 * Role-based access control middleware factory.
 * Usage: router.get('/admin', isAuthenticated, hasRole('admin'), handler)
 *
 * @param {...string} roles - Allowed roles
 */
const hasRole = (...roles) => {
  return (req, res, next) => {
    if (!req.isAuthenticated()) {
      return res.status(401).json({ error: 'Authentication required.' });
    }
    if (!roles.includes(req.user.role)) {
      return res.status(403).json({ error: 'You do not have permission to perform this action.' });
    }
    return next();
  };
};

/**
 * Ensure that the authenticated user owns the resource identified by
 * req.params.id (comparing against req.user._id).
 * Intended to be used after isAuthenticated.
 */
const isOwner = (Model) => async (req, res, next) => {
  try {
    const doc = await Model.findById(req.params.id);
    if (!doc) {
      return res.status(404).json({ error: 'Resource not found.' });
    }
    if (doc.owner.toString() !== req.user._id.toString() && req.user.role !== 'admin') {
      return res.status(403).json({ error: 'You do not have permission to access this resource.' });
    }
    req.resource = doc;
    return next();
  } catch (err) {
    return next(err);
  }
};

module.exports = { isAuthenticated, hasRole, isOwner };
