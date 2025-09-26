from django.shortcuts import render
from .models import Feedback


# Create your views here.
def feedback(request):
    """
    Render the feedback page.
    """
    feedbacks = Feedback.objects.all()
    return render(request, 'feedback/feedback.html', {'feedbackslist': feedbacks})
