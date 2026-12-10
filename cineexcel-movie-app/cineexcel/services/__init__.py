"""Business-logic services.

Routes stay thin: they parse HTTP input, call a service function, then render
or redirect. Validation and rules live here so they can be read and tested
without going through HTTP.
"""
