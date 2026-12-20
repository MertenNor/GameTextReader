"""Copy this file to private_config.py and fill it in, if you run your own services. Without private_config.py everything below is
off: no download counting, and the feedback window offers only GitHub."""

# The address of a service that counts layout downloads, with no slash at the end. Empty: nothing is counted or sent.
COUNTER_URL = ""

# A feedback form that takes answers by plain web request (a Google Form): its address ending in /formResponse, and the name of each
# of its questions ("entry.123456"). Empty: the feedback window offers only GitHub.
FEEDBACK_FORM_URL = ""
FEEDBACK_FORM_FIELDS = {"heard": "", "kind": "", "contact": "", "message": ""}
