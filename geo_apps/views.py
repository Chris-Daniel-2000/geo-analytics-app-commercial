from django.shortcuts import render

def home(request):
    return render(request, 'home.html')

def steps(request):
    return render(request, 'steps.html')